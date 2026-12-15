// Vívora — boletos do Banco Inter para pedidos do Aton vindos do Mercos (vendas a prazo).
//
// Rota /api/boletos (POST {acao, ...}), só para usuários logados e autorizados.
//   pedido   {pedido}                  → dados do pedido no Aton + boletos que já existem
//   parcelas {pedido, condicao}        → simulação das parcelas (nada é gravado)
//   emitir   {pedido, condicao, esperado} → registra as parcelas no Inter
//   listar   {}                        → boletos emitidos pelo Vívora, com a situação no Inter
//   pdf      {id}                      → PDF do boleto (base64)
//   cancelar {id, motivo}              → cancela no Inter
//
// Regras:
//   - só pedidos com origem MERCOS e com nota fiscal emitida
//   - vencimento = emissão da nota + dias da condição; valor dividido igualmente (centavos na última)
//   - "seu número" do boleto = nº da nota; com mais de uma parcela, nota.01, nota.02… (igual ao manual)
//   - multa 2% e juros 2% ao mês (igual aos boletos emitidos à mão)
//   - nunca emite em duplicidade: a tabela vivo_boletos tem chave única (pedido, parcela) e a linha
//     é gravada ANTES de chamar o Inter; além disso, se já existir no Inter um boleto não cancelado
//     com o mesmo "seu número" (emitido à mão), a emissão é bloqueada.

const { allowOrigin, sendJson } = require("./_google");
const { requireUser, SUPABASE_URL, SUPABASE_ANON_KEY } = require("./_auth");
const { aton, textoLimpo, dataIso, totalNota, ehMercos, resumoMercos } = require("./_aton");
const inter = require("./_inter");

// Condições a prazo (dias de cada parcela). Cartão e Pix não geram boleto.
const CONDICOES = {
  "7 Dias": [7],
  "14 Dias": [14],
  "14/21 Dias": [14, 21],
  "21 Dias": [21],
  "28/35 Dias": [28, 35],
  "30 Dias": [30],
  "45 Dias": [45],
  "60 Dias - Inativo": [60],
};
const MULTA = { codigo: "PERCENTUAL", taxa: 2 };
const MORA = { codigo: "TAXAMENSAL", taxa: 2 };
const VALOR_MINIMO = 2.5; // mínimo do Inter por boleto
const SITUACOES_ATIVAS = new Set(["A_RECEBER", "ATRASADO", "RECEBIDO", "MARCADO_RECEBIDO", "EM_PROCESSAMENTO"]);

// ---------- utilidades ----------
const digitos = (v) => String(v || "").replace(/\D/g, "");
const corta = (v, n) => textoLimpo(v).slice(0, n);
const centavos = (v) => Math.round(Number(v) * 100);

function hojeSP() {
  return new Date().toLocaleDateString("sv-SE", { timeZone: "America/Sao_Paulo" }); // AAAA-MM-DD
}
function somaDias(iso, dias) {
  const d = new Date(iso + "T12:00:00Z");
  d.setUTCDate(d.getUTCDate() + dias);
  return d.toISOString().slice(0, 10);
}

// Quando a nota já traz as duplicatas (<cobr><dup>), os boletos seguem a nota: mesmo vencimento
// e mesmo valor de cada duplicata. A tabela de condições só vale para notas sem duplicatas.
const CONDICAO_NOTA = "Conforme a nota fiscal";

function duplicatasNota(xml) {
  const cobr = /<cobr>([\s\S]*?)<\/cobr>/.exec(String(xml || ""));
  if (!cobr) return [];
  const out = [];
  const re = /<dup>([\s\S]*?)<\/dup>/g;
  let m;
  while ((m = re.exec(cobr[1]))) {
    const tag = (t) => { const x = new RegExp("<" + t + ">([^<]*)</" + t + ">").exec(m[1]); return x ? x[1].trim() : ""; };
    const vencimento = dataIso(tag("dVenc"));
    const valor = Number(tag("vDup"));
    if (vencimento && valor > 0) out.push({ numero: tag("nDup"), vencimento, valor });
  }
  return out.sort((a, b) => (a.vencimento < b.vencimento ? -1 : a.vencimento > b.vencimento ? 1 : 0));
}

const diasEntre = (a, b) => Math.round((new Date(b + "T12:00:00Z") - new Date(a + "T12:00:00Z")) / 864e5);
const seuNumeroDe = (nota, i, n) => (n === 1 ? String(nota) : `${nota}.${String(i + 1).padStart(2, "0")}`);

function parcelasDoPedido(r, condicao) {
  if (r.duplicatas.length) {
    if (condicao !== CONDICAO_NOTA) throw new Error(`A nota já traz as duplicatas: use "${CONDICAO_NOTA}".`);
    const n = r.duplicatas.length;
    return r.duplicatas.map((d, i) => ({
      parcela: i + 1,
      dias: diasEntre(r.nota.emissao, d.vencimento),
      valor: Math.round(d.valor * 100) / 100,
      vencimento: d.vencimento,
      seuNumero: seuNumeroDe(r.nota.numero, i, n),
    }));
  }
  if (condicao === CONDICAO_NOTA) throw new Error("A nota não traz duplicatas: escolha a condição do pedido.");
  return calcularParcelas(r.total, r.nota.emissao, condicao, r.nota.numero);
}

function calcularParcelas(total, emissao, condicao, nota) {
  const dias = CONDICOES[condicao];
  if (!dias) throw new Error(`Condição "${condicao}" não está na tabela: emita manualmente.`);
  const totalC = centavos(total);
  const base = Math.floor(totalC / dias.length);
  return dias.map((d, i) => {
    const valorC = i === dias.length - 1 ? totalC - base * (dias.length - 1) : base;
    return {
      parcela: i + 1,
      dias: d,
      valor: valorC / 100,
      vencimento: somaDias(emissao, d),
      seuNumero: seuNumeroDe(nota, i, dias.length),
    };
  });
}

// ---------- Supabase (com o token do próprio usuário: vale o RLS) ----------
async function sb(req, method, path, body, prefer) {
  const headers = {
    apikey: SUPABASE_ANON_KEY,
    Authorization: req.headers.authorization,
    "Content-Type": "application/json",
  };
  if (prefer) headers.Prefer = prefer;
  const r = await fetch(`${SUPABASE_URL}/rest/v1/${path}`, { method, headers, body: body ? JSON.stringify(body) : undefined });
  const text = await r.text();
  let j = null;
  try { j = text ? JSON.parse(text) : null; } catch (e) { /* sem JSON */ }
  if (!r.ok) {
    const err = new Error(j && j.message ? `Banco de dados: ${j.message}` : `Banco de dados HTTP ${r.status}`);
    err.code = j && j.code;
    throw err;
  }
  return j;
}

// ---------- Aton ----------
async function buscarPedido(numero) {
  const n = Number(digitos(numero));
  if (!n) throw new Error("Informe o número do pedido do Aton.");
  const j = await aton("/pedidosvenda/consulta", { pedido: n }, process.env.ATON_TOKEN);
  const p = j && j.resultado && (j.resultado.pedidos || [])[0];
  if (!p || Number(p.pedido) !== n) throw new Error(`Pedido ${n} não encontrado no Aton.`);
  return p;
}


// Comprador da nota (<dest> do XML). É a fonte preferida para o pagador: o boleto cobra essa
// nota, e às vezes o endereço vem vazio no pedido do Aton mas está completo na nota.
function destinatarioNota(xml) {
  const dest = /<dest>([\s\S]*?)<\/dest>/.exec(String(xml || ""));
  if (!dest) return null;
  const tag = (t, onde = dest[1]) => { const m = new RegExp("<" + t + ">([^<]*)</" + t + ">").exec(onde); return m ? m[1].trim() : ""; };
  const end = (/<enderDest>([\s\S]*?)<\/enderDest>/.exec(dest[1]) || [])[1] || "";
  return {
    nome: tag("xNome"), doc: digitos(tag("CNPJ") || tag("CPF")), email: tag("email"),
    endereco: tag("xLgr", end), numero: tag("nro", end), complemento: tag("xCpl", end), bairro: tag("xBairro", end),
    cidade: tag("xMun", end), uf: tag("UF", end), cep: digitos(tag("CEP", end)), telefone: digitos(tag("fone", end)),
  };
}

function resumoPedido(p) {
  const nf = p.nota_fiscal || {};
  const a = p.destinatario || {};
  const x = destinatarioNota(nf.xml);
  // endereço da nota quando ela tiver; senão, o do pedido no Aton
  const usaNota = !!(x && x.endereco && x.cep);
  const d = usaNota ? x : {
    nome: a.nome || a.razao_social, doc: a.cpf_cnpj || a.cnpj || a.cpf, email: a.email,
    endereco: a.endereco || a.logradouro, numero: a.numero, complemento: a.complemento, bairro: a.bairro,
    cidade: a.cidade || a.municipio, uf: a.uf || a.estado, cep: a.cep, telefone: a.telefone || a.fone || a.celular,
  };
  const doc = digitos((x && x.doc) || d.doc);
  const totalNf = totalNota(nf.xml);
  const totalPedido = Number(p.total_pedido) || 0;
  return {
    pedido: Number(p.pedido),
    origem: textoLimpo(p.origem_nome),
    pedidoMercos: textoLimpo(p.pedido_origem_mktp),
    status: textoLimpo(p.status),
    posicao: textoLimpo(p.posicao),
    dataPedido: dataIso(p.data_pedido),
    mercos: ehMercos(p),
    totalPedido,
    totalNota: totalNf,
    total: totalNf != null ? totalNf : totalPedido, // o boleto cobra a nota
    duplicatas: duplicatasNota(nf.xml),
    nota: nf.numero ? {
      numero: String(Number(digitos(nf.numero)) || nf.numero),
      serie: nf.serie != null ? String(nf.serie) : "",
      emissao: dataIso(nf.emissao || nf.data_emissao),
    } : null,
    pagador: {
      nome: textoLimpo((x && x.nome) || d.nome),
      doc,
      tipoPessoa: doc.length === 14 ? "JURIDICA" : "FISICA",
      endereco: textoLimpo(d.endereco),
      numero: textoLimpo(d.numero),
      complemento: textoLimpo(d.complemento),
      bairro: textoLimpo(d.bairro),
      cidade: textoLimpo(d.cidade),
      uf: textoLimpo(d.uf).toUpperCase().slice(0, 2),
      cep: digitos(d.cep),
      email: textoLimpo((x && x.email) || a.email).split(/[;,\s]/)[0] || "",
      telefone: digitos(d.telefone || a.telefone),
      fonte: usaNota ? "nota" : "pedido",
    },
    itens: (p.itens || []).length,
  };
}

// Problemas que impedem a emissão
function bloqueios(r) {
  const b = [];
  if (!r.mercos) b.push(`Pedido não é do Mercos (origem: ${r.origem || "—"}).`);
  if (/CANCEL/i.test(r.status) || /CANCEL/i.test(r.posicao)) b.push(`Pedido cancelado (${r.status || r.posicao}).`);
  if (!r.nota || !r.nota.emissao) b.push("Pedido ainda sem nota fiscal emitida.");
  if (!(r.total > 0)) b.push("Pedido sem valor.");
  const pg = r.pagador;
  if (![11, 14].includes(pg.doc.length)) b.push("CPF/CNPJ do cliente inválido no Aton.");
  if (!pg.nome) b.push("Cliente sem nome no Aton.");
  if (pg.cep.length !== 8) b.push("CEP do cliente inválido no Aton.");
  if (!pg.cidade || pg.uf.length !== 2) b.push("Cidade/UF do cliente faltando no Aton.");
  if (!pg.endereco) b.push("Endereço do cliente faltando no Aton.");
  return b;
}

// Boletos que já existem para este pedido/nota: no Vívora e no Inter (inclusive emitidos à mão)
async function existentes(req, r) {
  const doVivora = await sb(req, "GET", `vivo_boletos?pedido=eq.${r.pedido}&select=*&order=parcela`);
  let noInter = [];
  if (r.nota && r.nota.emissao) {
    const ini = somaDias(r.nota.emissao, -7);
    const todos = await inter.listarCobrancas(ini, hojeSP());
    const nota = r.nota.numero;
    noInter = todos.filter((c) => c.seuNumero === nota || c.seuNumero.startsWith(nota + "."));
  }
  return { doVivora, noInter };
}

// ---------- ações ----------
async function pedido(req, body) {
  const r = resumoPedido(await buscarPedido(body.pedido));
  const ex = await existentes(req, r);
  const avisos = [];
  if (r.totalNota != null && Math.abs(r.totalNota - r.totalPedido) >= 0.01) {
    avisos.push(`Total da nota (R$ ${r.totalNota.toFixed(2)}) é diferente do total do pedido (R$ ${r.totalPedido.toFixed(2)}): o boleto usa o da nota.`);
  }
  const b = bloqueios(r);
  const ativosInter = ex.noInter.filter((c) => SITUACOES_ATIVAS.has(c.situacao));
  if (ativosInter.length) {
    b.push(`Já existe boleto no Inter para a nota ${r.nota.numero} (${ativosInter.map((c) => c.seuNumero).join(", ")}). Para emitir de novo, cancele o anterior no Inter.`);
  } else if (ex.doVivora.some((x) => x.status === "emitido" || x.status === "emitindo")) {
    b.push("Este pedido já tem boletos emitidos pelo Vívora.");
  }
  if (r.duplicatas.length) {
    const soma = r.duplicatas.reduce((acc, d) => acc + centavos(d.valor), 0) / 100;
    if (Math.abs(soma - r.total) >= 0.01) avisos.push(`A soma das duplicatas da nota (R$ ${soma.toFixed(2)}) é diferente do total da nota (R$ ${r.total.toFixed(2)}): os boletos seguem as duplicatas.`);
  }
  const condicoes = r.duplicatas.length ? [CONDICAO_NOTA] : Object.keys(CONDICOES);
  return { ...r, condicoes, condicaoNota: r.duplicatas.length ? CONDICAO_NOTA : null, bloqueios: b, avisos, existentes: ex };
}

async function parcelas(req, body) {
  const r = resumoPedido(await buscarPedido(body.pedido));
  const b = bloqueios(r);
  if (b.length) throw new Error(b.join(" "));
  const lista = parcelasDoPedido(r, body.condicao);
  return { parcelas: lista, total: lista.reduce((acc, p) => acc + centavos(p.valor), 0) / 100 };
}

async function emitir(req, body) {
  // Tudo é recalculado aqui a partir do Aton; o navegador só confirma o que viu.
  const r = resumoPedido(await buscarPedido(body.pedido));
  const b = bloqueios(r);
  if (b.length) throw new Error(b.join(" "));
  const lista = parcelasDoPedido(r, body.condicao);

  const esperado = Array.isArray(body.esperado) ? body.esperado : [];
  const confere = esperado.length === lista.length && lista.every((p, i) =>
    esperado[i] && centavos(esperado[i].valor) === centavos(p.valor) && esperado[i].vencimento === p.vencimento);
  if (!confere) throw new Error("Os dados do pedido mudaram desde a conferência. Busque o pedido de novo.");

  const hoje = hojeSP();
  const vencida = lista.find((p) => p.vencimento < hoje);
  if (vencida) throw new Error(`A parcela ${vencida.parcela} venceria em ${vencida.vencimento}, que já passou. Emita manualmente com nova data.`);
  const pequena = lista.find((p) => p.valor < VALOR_MINIMO);
  if (pequena) throw new Error(`Parcela ${pequena.parcela} abaixo do mínimo do Inter (R$ ${VALOR_MINIMO.toFixed(2)}).`);

  const ex = await existentes(req, r);
  const ativosInter = ex.noInter.filter((c) => SITUACOES_ATIVAS.has(c.situacao));
  if (ativosInter.length) {
    throw new Error(`Já existe boleto no Inter para a nota ${r.nota.numero} (${ativosInter.map((c) => c.seuNumero).join(", ")}). Nada foi emitido.`);
  }
  const bloqueadas = ex.doVivora.filter((x) => x.status !== "erro" && x.status !== "cancelado");
  if (bloqueadas.length) throw new Error("Este pedido já tem boletos emitidos pelo Vívora. Nada foi emitido.");

  const pg = r.pagador;
  const pagador = {
    cpfCnpj: pg.doc,
    tipoPessoa: pg.tipoPessoa,
    nome: corta(pg.nome, 100),
    endereco: corta(pg.endereco, 100),
    cidade: corta(pg.cidade, 60),
    uf: pg.uf,
    cep: pg.cep,
  };
  if (pg.numero) pagador.numero = corta(pg.numero, 10);
  if (pg.complemento) pagador.complemento = corta(pg.complemento, 30);
  if (pg.bairro) pagador.bairro = corta(pg.bairro, 60);
  if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(pg.email) && pg.email.length <= 50) pagador.email = pg.email;
  if (pg.telefone.length >= 10 && pg.telefone.length <= 11) { pagador.ddd = pg.telefone.slice(0, 2); pagador.telefone = pg.telefone.slice(2); }

  const resultado = [];
  for (const p of lista) {
    const linha = {
      pedido: r.pedido, parcela: p.parcela, parcelas: lista.length, condicao: body.condicao,
      nota: r.nota.numero, serie: r.nota.serie, emissao_nota: r.nota.emissao,
      seu_numero: p.seuNumero, pagador_nome: pagador.nome, pagador_doc: pg.doc,
      valor: p.valor, vencimento: p.vencimento, status: "emitindo", erro: null, inter_codigo: null,
      atualizado_em: new Date().toISOString(),
    };
    // 1) Reserva a parcela no banco (a chave única impede emissão dupla)
    let reservada = null;
    const anterior = ex.doVivora.find((x) => x.parcela === p.parcela);
    try {
      if (anterior) {
        // só retoma linhas que falharam ou foram canceladas, e de forma atômica
        const rows = await sb(req, "PATCH", `vivo_boletos?id=eq.${anterior.id}&status=in.(erro,cancelado)`, linha, "return=representation");
        reservada = rows && rows[0];
      } else {
        const rows = await sb(req, "POST", "vivo_boletos", linha, "return=representation");
        reservada = rows && rows[0];
      }
    } catch (e) {
      if (e.code === "23505") reservada = null; else throw e;
    }
    if (!reservada) { resultado.push({ parcela: p.parcela, ok: false, erro: "Parcela já emitida por outra pessoa agora há pouco." }); continue; }

    // 2) Registra no Inter
    try {
      const dados = {
        seuNumero: p.seuNumero,
        valorNominal: p.valor,
        dataVencimento: p.vencimento,
        numDiasAgenda: 60,
        pagador,
        multa: MULTA,
        mora: MORA,
        mensagem: { linha1: corta(`NF ${r.nota.numero} - Pedido ${r.pedido} - Parcela ${p.parcela}/${lista.length}`, 78) },
      };
      const resp = await inter.emitirCobranca(dados);
      await sb(req, "PATCH", `vivo_boletos?id=eq.${reservada.id}`, { status: "emitido", inter_codigo: resp.codigoSolicitacao, atualizado_em: new Date().toISOString() });
      resultado.push({ parcela: p.parcela, ok: true, id: reservada.id, codigo: resp.codigoSolicitacao });
    } catch (e) {
      const msg = String(e.message || e).slice(0, 500);
      await sb(req, "PATCH", `vivo_boletos?id=eq.${reservada.id}`, { status: "erro", erro: msg, atualizado_em: new Date().toISOString() }).catch(() => {});
      resultado.push({ parcela: p.parcela, ok: false, erro: msg });
      break; // não segue para as próximas parcelas se uma falhou
    }
  }
  return { resultado };
}

async function listar(req) {
  const rows = await sb(req, "GET", "vivo_boletos?select=*&order=criado_em.desc,parcela.asc&limit=300");
  // Situação atual no Inter (pago, atrasado…) para os boletos emitidos
  const comCodigo = rows.filter((x) => x.inter_codigo);
  if (comCodigo.length) {
    try {
      const ini = comCodigo.reduce((m, x) => (x.criado_em.slice(0, 10) < m ? x.criado_em.slice(0, 10) : m), hojeSP());
      const mapa = new Map((await inter.listarCobrancas(somaDias(ini, -1), hojeSP())).map((c) => [c.codigo, c.situacao]));
      for (const x of rows) if (x.inter_codigo) x.situacao = mapa.get(x.inter_codigo) || null;
    } catch (e) {
      return { boletos: rows, avisoInter: `Não consegui consultar a situação no Inter: ${e.message}` };
    }
  }
  return { boletos: rows };
}

async function linhaPorId(req, id) {
  const n = Number(id);
  if (!Number.isInteger(n) || n <= 0) throw new Error("Boleto inválido.");
  const rows = await sb(req, "GET", `vivo_boletos?id=eq.${n}&select=*`);
  if (!rows || !rows[0]) throw new Error("Boleto não encontrado.");
  if (!rows[0].inter_codigo) throw new Error("Este boleto não chegou a ser registrado no Inter.");
  return rows[0];
}

async function pdf(req, body) {
  const x = await linhaPorId(req, body.id);
  const j = await inter.pdfCobranca(x.inter_codigo);
  return { pdf: j.pdf, nome: `boleto-${x.seu_numero}.pdf` };
}

async function cancelar(req, body) {
  const x = await linhaPorId(req, body.id);
  if (x.status === "cancelado") return { ok: true };
  const motivo = String(body.motivo || "").trim() || "Cancelado pelo Vívora";
  await inter.cancelarCobranca(x.inter_codigo, motivo);
  await sb(req, "PATCH", `vivo_boletos?id=eq.${x.id}`, { status: "cancelado", erro: null, atualizado_em: new Date().toISOString() });
  return { ok: true };
}

// Lista de pendentes: o navegador guarda os pedidos do Mercos (lidos junto com as vendas do Aton)
// e pergunta aqui: (1) os que ainda estavam sem nota já foram faturados? (2) quais notas já têm
// boleto no Inter (inclusive manual) ou no Vívora?
async function pendentes(req, body) {
  const semNota = (Array.isArray(body.semNota) ? body.semNota : []).map(Number).filter((n) => Number.isInteger(n) && n > 0).slice(0, 30);
  const atualizados = [];
  for (let i = 0; i < semNota.length; i += 3) {
    const lote = await Promise.all(semNota.slice(i, i + 3).map((n) => buscarPedido(n).then((p) => resumoMercos(p)).catch(() => null)));
    atualizados.push(...lote.filter(Boolean));
  }
  const hoje = hojeSP();
  const cobrancas = await inter.listarCobrancas(somaDias(hoje, -60), hoje);
  const boletosInter = {}; // nota → situações dos boletos não cancelados
  for (const c of cobrancas) {
    if (!SITUACOES_ATIVAS.has(c.situacao)) continue;
    const nota = c.seuNumero.split(".")[0];
    (boletosInter[nota] || (boletosInter[nota] = [])).push(c.situacao);
  }
  const rows = await sb(req, "GET", `vivo_boletos?select=pedido,status&criado_em=gte.${somaDias(hoje, -90)}`);
  const pedidosVivora = [...new Set(rows.filter((x) => x.status === "emitido" || x.status === "emitindo").map((x) => x.pedido))];
  return { atualizados, boletosInter, pedidosVivora };
}

const ACOES = { pedido, parcelas, emitir, listar, pdf, cancelar, pendentes };

async function handler(req, res) {
  if (!allowOrigin(req, res)) return;
  if (!(await requireUser(req, res))) return;
  if (req.method !== "POST") return sendJson(res, 405, { error: "Use POST." });
  try {
    if (!process.env.ATON_TOKEN) throw new Error("Variável ATON_TOKEN não configurada no servidor.");
    let body = req.body;
    if (typeof body === "string") { try { body = JSON.parse(body); } catch (e) { body = {}; } }
    body = body || {};
    const acao = ACOES[body.acao];
    if (!acao) return sendJson(res, 400, { error: "Ação desconhecida." });
    sendJson(res, 200, await acao(req, body), "no-store");
  } catch (e) {
    let msg = String(e.message || e);
    if (process.env.ATON_TOKEN) msg = msg.split(process.env.ATON_TOKEN).join("***");
    sendJson(res, 502, { error: msg });
  }
}

module.exports = handler;
module.exports.config = { maxDuration: 60 };
module.exports._interno = { calcularParcelas, parcelasDoPedido, duplicatasNota, CONDICAO_NOTA, resumoPedido, bloqueios, totalNota, buscarPedido, CONDICOES }; // usado em testes
