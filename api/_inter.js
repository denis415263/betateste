// Vívora — cliente da API de Cobrança (boleto com Pix) do Banco Inter.
//
// A integração no Inter tem SÓ os escopos de cobrança (consultar / emitir e cancelar): ela não
// consegue pagar nem transferir. A conexão usa certificado (mTLS) + OAuth.
//
// Variáveis de ambiente:
//   INTER_CLIENT_ID, INTER_CLIENT_SECRET, INTER_CONTA_CORRENTE
//   INTER_CERT e INTER_KEY  → conteúdo do .crt e do .key (Vercel)
//   ou INTER_CERT_PATH e INTER_KEY_PATH → caminho dos arquivos (computador local)

const https = require("https");
const fs = require("fs");

const HOST = "cdpj.partners.bancointer.com.br";
const ESCOPOS = "boleto-cobranca.read boleto-cobranca.write";

let agente = null;
function agent() {
  if (agente) return agente;
  const e = process.env;
  const cert = e.INTER_CERT ? e.INTER_CERT.replace(/\\n/g, "\n") : e.INTER_CERT_PATH ? fs.readFileSync(e.INTER_CERT_PATH) : null;
  const key = e.INTER_KEY ? e.INTER_KEY.replace(/\\n/g, "\n") : e.INTER_KEY_PATH ? fs.readFileSync(e.INTER_KEY_PATH) : null;
  if (!cert || !key || !e.INTER_CLIENT_ID || !e.INTER_CLIENT_SECRET || !e.INTER_CONTA_CORRENTE) {
    throw new Error("Integração com o Inter não configurada no servidor.");
  }
  agente = new https.Agent({ cert, key, keepAlive: true });
  return agente;
}

// Nunca deixa credenciais aparecerem em mensagens de erro
function mascara(s) {
  let t = String(s || "");
  for (const v of [process.env.INTER_CLIENT_ID, process.env.INTER_CLIENT_SECRET]) if (v) t = t.split(v).join("***");
  return t;
}

function http(method, path, { headers = {}, body = null, timeout = 25000 } = {}) {
  return new Promise((resolve, reject) => {
    const r = https.request({ host: HOST, path, method, headers, agent: agent(), timeout }, (res) => {
      const partes = [];
      res.on("data", (c) => partes.push(c));
      res.on("end", () => resolve({ status: res.statusCode, text: Buffer.concat(partes).toString("utf8") }));
    });
    r.on("timeout", () => r.destroy(new Error("O Inter demorou para responder.")));
    r.on("error", (e) => reject(new Error(mascara(e.message))));
    if (body) r.write(body);
    r.end();
  });
}

// O token vale 1 hora; guardo enquanto a função estiver "quente" para não pedir a cada chamada.
let tokenCache = { valor: null, expira: 0 };
async function token() {
  if (tokenCache.valor && Date.now() < tokenCache.expira) return tokenCache.valor;
  const form = new URLSearchParams({
    client_id: process.env.INTER_CLIENT_ID,
    client_secret: process.env.INTER_CLIENT_SECRET,
    grant_type: "client_credentials",
    scope: ESCOPOS,
  }).toString();
  const r = await http("POST", "/oauth/v2/token", {
    headers: { "Content-Type": "application/x-www-form-urlencoded", "Content-Length": Buffer.byteLength(form) },
    body: form,
  });
  if (r.status !== 200) throw new Error(`Inter recusou o login (HTTP ${r.status}).`);
  const j = JSON.parse(r.text);
  tokenCache = { valor: j.access_token, expira: Date.now() + (Number(j.expires_in || 3600) - 120) * 1000 };
  return tokenCache.valor;
}

// Mensagem de erro legível a partir da resposta do Inter
function erroInter(r) {
  let j = null;
  try { j = JSON.parse(r.text); } catch (e) { /* sem JSON */ }
  const partes = [];
  if (j) {
    if (j.title) partes.push(j.title);
    if (j.detail) partes.push(j.detail);
    for (const v of j.violacoes || []) partes.push(`${v.propriedade || ""}: ${v.razao || ""}${v.valor ? ` (${v.valor})` : ""}`);
  }
  return new Error(mascara(`Inter HTTP ${r.status}${partes.length ? " — " + partes.join("; ") : ""}`).slice(0, 500));
}

async function api(method, path, corpo) {
  const tk = await token();
  const body = corpo ? JSON.stringify(corpo) : null;
  const headers = { Authorization: `Bearer ${tk}`, "x-conta-corrente": process.env.INTER_CONTA_CORRENTE };
  if (body) { headers["Content-Type"] = "application/json"; headers["Content-Length"] = Buffer.byteLength(body); }
  const r = await http(method, path, { headers, body });
  if (r.status === 401) tokenCache = { valor: null, expira: 0 };
  if (r.status < 200 || r.status >= 300) throw erroInter(r);
  return r.text ? JSON.parse(r.text) : {};
}

const iso = (d) => d.toISOString().slice(0, 10);

// Cobranças emitidas entre duas datas (AAAA-MM-DD), todas as páginas
async function listarCobrancas(dataInicial, dataFinal) {
  const todas = [];
  for (let pagina = 0; pagina < 50; pagina++) {
    const q = new URLSearchParams({ dataInicial, dataFinal, filtrarDataPor: "EMISSAO", itensPorPagina: "1000", paginaAtual: String(pagina) });
    const j = await api("GET", `/cobranca/v3/cobrancas?${q}`);
    todas.push(...(j.cobrancas || []));
    if (j.ultimaPagina !== false || pagina + 1 >= (j.totalPaginas || 1)) break;
  }
  return todas.map((c) => ({
    codigo: c.cobranca.codigoSolicitacao,
    seuNumero: String(c.cobranca.seuNumero || ""),
    situacao: c.cobranca.situacao,
    emissao: c.cobranca.dataEmissao,
    vencimento: c.cobranca.dataVencimento,
    valor: Number(c.cobranca.valorNominal),
  }));
}

const emitirCobranca = (dados) => api("POST", "/cobranca/v3/cobrancas", dados);
const consultarCobranca = (codigo) => api("GET", `/cobranca/v3/cobrancas/${encodeURIComponent(codigo)}`);
const pdfCobranca = (codigo) => api("GET", `/cobranca/v3/cobrancas/${encodeURIComponent(codigo)}/pdf`);
const cancelarCobranca = (codigo, motivo) =>
  api("POST", `/cobranca/v3/cobrancas/${encodeURIComponent(codigo)}/cancelar`, { motivoCancelamento: String(motivo).slice(0, 50) });

module.exports = { listarCobrancas, emitirCobranca, consultarCobranca, pdfCobranca, cancelarCobranca, iso };
