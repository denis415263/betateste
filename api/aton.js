// Vívora — leitura do Aton ERP (cadastro, estoque e pedidos de venda). SOMENTE consultas.
//
// Roda como função do Vercel (rota /api/aton). O token fica na variável ATON_TOKEN e nunca
// vai para o navegador. Cada chamada faz pouco trabalho (algumas páginas da API do Aton);
// quem orquestra a sincronização é o navegador, chamando esta rota várias vezes.
//
// Regras (validadas contra o relatório "Análise Crítica" do Aton):
//   - estoque = soma dos armazéns 1, 2, 3, 4 e 11 (Natueu, Full Natubr, Full Baruk Weley,
//     Natuway e Full Shopee Natueu)
//   - vendas = pedidos EMITIDOS pela data do pedido, todas as empresas e canais, sem os
//     pedidos com status "CANCELADO NO MARKETPLACE". Kits já vêm desmembrados nos itens.
//   - na API do Aton, "offset" é o número da página (começa em 1) e "limit" vai até 50.

const { allowOrigin, sendJson } = require("./_google");
const { requireUser } = require("./_auth");
const { aton, textoLimpo, ehMercos, resumoMercos } = require("./_aton");

const ARMAZENS = [1, 2, 3, 4, 11];
const STATUS_FORA = "CANCELADO NO MARKETPLACE";
const LIMIT = 50;
const DIA_BR = /^\d{2}\/\d{2}\/\d{4}$/;

const inteiro = (v, min, max, padrao) => {
  const n = Math.floor(Number(v));
  return Number.isFinite(n) ? Math.min(max, Math.max(min, n)) : padrao;
};

// Cadastro: produtos ativos (com marca e kit para o navegador filtrar)
async function produtos(body, token) {
  const pagina = inteiro(body.pagina, 1, 100000, 1);
  const paginas = inteiro(body.paginas, 1, 10, 5);
  const itens = [];
  let total = 0, p = pagina;
  for (; p < pagina + paginas; p++) {
    const j = await aton("/produtos/listagemgeral", { offset: p, limit: LIMIT }, token);
    const r = j.resultado;
    if (!r || !r.produtos || !r.produtos.length) { p = Infinity; break; }
    total = r.total;
    for (const x of r.produtos) {
      itens.push({ id: x.codigo_aton, sku: String(x.cod_interno || "").trim(), marca: textoLimpo(x.marca), descricao: textoLimpo(x.descricao), ativo: !!x.ativo, kit: !!x.kit });
    }
    if (p * LIMIT >= total) { p = Infinity; break; }
  }
  return { total, itens, proxima: Number.isFinite(p) ? p : null };
}

// Estoque atual de uma lista de produtos, por armazém
async function estoque(body, token) {
  const ids = (Array.isArray(body.ids) ? body.ids : []).map(Number).filter((n) => Number.isInteger(n) && n > 0).slice(0, 100);
  const out = {};
  await Promise.all(ARMAZENS.map(async (arm) => {
    for (let i = 0; i < ids.length; i += LIMIT) {
      const lote = ids.slice(i, i + LIMIT);
      const j = await aton("/produtos/consultarestoque", { produtos: lote.map((codid) => ({ codid, armazem_id: arm })) }, token);
      for (const e of (j.resultado && j.resultado.estoque) || []) {
        if (!out[e.codigo_aton]) out[e.codigo_aton] = {};
        out[e.codigo_aton][arm] = Number(e.estoque_atual) || 0;
      }
    }
  }));
  return { estoque: out };
}

// Produtos com estoque alterado num período, em um armazém
async function estoqueAlterado(body, token) {
  if (!DIA_BR.test(body.dataIni || "") || !DIA_BR.test(body.dataFim || "")) throw new Error("datas inválidas");
  const armazem = Number(body.armazem);
  if (!ARMAZENS.includes(armazem)) throw new Error("armazém fora da lista");
  const pagina = inteiro(body.pagina, 1, 100000, 1);
  const paginas = inteiro(body.paginas, 1, 10, 5);
  const itens = [];
  let total = 0, p = pagina;
  for (; p < pagina + paginas; p++) {
    const j = await aton("/produtos/consultarestoquealterado", { data_inicial: body.dataIni, data_final: body.dataFim, armazem, offset: p, limit: LIMIT }, token);
    const r = j.resultado;
    const lista = (r && r.lista_estoques_alterados) || [];
    if (!lista.length) { p = Infinity; break; }
    total = r.total;
    for (const e of lista) itens.push([e.codigo_aton, Number(e.estoque_atual) || 0]);
    if (p * LIMIT >= total) { p = Infinity; break; }
  }
  return { total, itens, proxima: Number.isFinite(p) ? p : null };
}

// Pedidos emitidos de um dia (data do pedido), já somados por SKU
async function pedidos(body, token) {
  if (!DIA_BR.test(body.dia || "")) throw new Error("dia inválido");
  const pagina = inteiro(body.pagina, 1, 100000, 1);
  const paginas = inteiro(body.paginas, 1, 6, 4);
  const porSku = {};
  const mercos = []; // pedidos do Mercos, para a lista de boletos pendentes
  let total = 0, n = 0, fora = 0, p = pagina;
  for (; p < pagina + paginas; p++) {
    const j = await aton("/pedidosvenda/consulta", { tipo_data: "data_pedido", data_inicial: body.dia, data_final: body.dia, posicao: "EMITIDO", offset: p, limit: LIMIT }, token);
    const r = j.resultado;
    const lista = (r && r.pedidos) || [];
    if (!lista.length) { p = Infinity; break; }
    total = r.total;
    for (const ped of lista) {
      if (ehMercos(ped)) mercos.push(resumoMercos(ped));
      if (String(ped.status || "").toUpperCase() === STATUS_FORA) { fora++; continue; }
      n++;
      for (const it of ped.itens || []) {
        const sku = String(it.codigo_interno || "").trim();
        if (sku) porSku[sku] = (porSku[sku] || 0) + (Number(it.quantidade) || 0);
      }
    }
    if (p * LIMIT >= total) { p = Infinity; break; }
  }
  return { total, pedidos: n, cancelados: fora, porSku, mercos, proxima: Number.isFinite(p) ? p : null };
}

const ACOES = { produtos, estoque, estoqueAlterado, pedidos };

async function handler(req, res) {
  if (!allowOrigin(req, res)) return;
  if (!(await requireUser(req, res))) return;
  if (req.method !== "POST") return sendJson(res, 405, { error: "Use POST." });
  try {
    const token = process.env.ATON_TOKEN;
    if (!token) throw new Error("Variável ATON_TOKEN não configurada no Vercel.");
    let body = req.body;
    if (typeof body === "string") { try { body = JSON.parse(body); } catch (e) { body = {}; } }
    body = body || {};
    const acao = ACOES[body.acao];
    if (!acao) return sendJson(res, 400, { error: "Ação desconhecida." });
    sendJson(res, 200, await acao(body, token), "no-store");
  } catch (e) {
    sendJson(res, 502, { error: String(e.message || e).replace(process.env.ATON_TOKEN || "\u0000", "***") });
  }
}

module.exports = handler;
module.exports.config = { maxDuration: 60 };
module.exports._acoes = ACOES; // usado em testes
