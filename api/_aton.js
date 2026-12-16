// Vívora — chamada HTTP à API do Aton ERP (compartilhada pelas rotas /api/aton e /api/boletos).
// O token vem de quem chama (variável ATON_TOKEN) e nunca vai para o navegador.

const BASE = "https://api.ambarxcall.com.br/AtonSNIsapi.dll/atonerp";

async function aton(path, body, token, tentativa = 0) {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), 20000);
  try {
    const r = await fetch(BASE + path, {
      method: "POST",
      headers: { "Content-Type": "application/json", Authorization: token, Integrador: "ATONAPI" },
      body: JSON.stringify(body),
      signal: ctrl.signal,
    });
    const text = await r.text();
    let j = null;
    try { j = JSON.parse(text); } catch (e) { /* sem JSON */ }
    // O Aton às vezes responde "Solicitação Inválida" (400, sem JSON) a uma chamada válida, quando
    // chega muito seguida da anterior; repetir depois de uma pausa resolve. Idem para 429/5xx.
    if ((!j || r.status === 429 || r.status >= 500) && !r.ok && tentativa < 4) {
      await espera(700 * (tentativa + 1));
      return aton(path, body, token, tentativa + 1);
    }
    if (!j) throw new Error(`Aton respondeu HTTP ${r.status}: ${text.slice(0, 80)}`);
    if (!r.ok) throw new Error(`Aton: ${j.mensagem || "HTTP " + r.status}`);
    return j;
  } catch (e) {
    if (tentativa < 4 && (e.name === "AbortError" || /fetch failed|ECONN|ETIMEDOUT/i.test(String(e.message)))) {
      await espera(700 * (tentativa + 1));
      return aton(path, body, token, tentativa + 1);
    }
    throw e;
  } finally {
    clearTimeout(timer);
  }
}
const espera = (ms) => new Promise((r) => setTimeout(r, ms));

// Descrições do Aton às vezes vêm com entidades HTML (&amp; etc.)
const textoLimpo = (v) => String(v || "").replace(/&amp;/g, "&").replace(/&quot;/g, "\"").replace(/&#39;|&apos;/g, "'").replace(/&lt;/g, "<").replace(/&gt;/g, ">").trim();

// "DD/MM/AAAA[ hh:mm]" ou "AAAA-MM-DD..." → "AAAA-MM-DD" (o Aton usa 30/12/1899 para "sem data")
function dataIso(v) {
  const s = String(v || "").trim();
  let m = /^(\d{2})\/(\d{2})\/(\d{4})/.exec(s);
  if (m) return m[3] === "1899" ? null : `${m[3]}-${m[2]}-${m[1]}`;
  m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if (m) return m[1] === "1899" ? null : `${m[1]}-${m[2]}-${m[3]}`;
  return null;
}

// Valor total da nota (vNF) a partir do XML, quando houver
function totalNota(xml) {
  const m = /<ICMSTot>[\s\S]*?<vNF>([\d.]+)<\/vNF>/.exec(String(xml || ""));
  return m ? Number(m[1]) : null;
}

const digitos = (v) => String(v || "").replace(/\D/g, "");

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

const ehMercos = (p) => /MERCOS/i.test((p && p.origem_nome) || "");

// Resumo de um pedido do Mercos para a lista de boletos pendentes (sem o XML)
// "Rua X, 123 - Sala 4" (rua, número e complemento) para listas
function enderecoCurto(a) {
  const rua = textoLimpo(a && a.endereco);
  if (!rua) return "";
  const num = textoLimpo(a.numero), cpl = textoLimpo(a.complemento);
  return rua + (num ? ", " + num : "") + (cpl ? " - " + cpl : "");
}

function resumoMercos(p) {
  const nf = p.nota_fiscal || {};
  const emissao = dataIso(nf.emissao || nf.data_emissao);
  const d = p.destinatario || {};
  const vnf = totalNota(nf.xml);
  const end = destinatarioNota(nf.xml);
  return {
    pedido: Number(p.pedido),
    data: dataIso(p.data_pedido),
    mercos: textoLimpo(p.pedido_origem_mktp),
    cliente: textoLimpo(d.nome || d.razao_social),
    nota: emissao && nf.numero ? String(Number(String(nf.numero).replace(/\D/g, "")) || nf.numero) : null,
    emissao,
    total: vnf != null ? vnf : Number(p.total_pedido) || 0,
    status: textoLimpo(p.status),
    endereco: enderecoCurto(end && end.endereco ? end : { endereco: d.logradouro || d.endereco, numero: d.numero, complemento: d.complemento }),
    bairro: textoLimpo((end && end.bairro) || d.bairro),
    cidade: textoLimpo((end && end.cidade) || d.cidade),
    uf: textoLimpo((end && end.uf) || d.uf),
    cep: digitos((end && end.cep) || d.cep),
    transportadora: textoLimpo((p.transportadora && p.transportadora.nome) || ""),
    frete: textoLimpo((p.transportadora && p.transportadora.tipo_frete) || ""),
  };
}

module.exports = { enderecoCurto, aton, textoLimpo, espera, dataIso, totalNota, ehMercos, resumoMercos, destinatarioNota, digitos };
