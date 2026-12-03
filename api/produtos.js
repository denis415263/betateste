// Vívora — leitura da tabela de produtos no Google Sheets ("NOVA TABELA PRODUTOS 2.0").
//
// Roda como função do Vercel (rota /api/produtos), só leitura. Substitui o upload da
// Pasta1.xlsx na tela "Tabela de preços": mesma aba, mesmas colunas, mas localizadas
// pelo NOME do cabeçalho (não pela posição).
//
// Reserva: SKU sem custo de nota na aba da Natueu usa a coluna "Custo -Desc" (F) da aba
// "Tabela Simples Nacional - Weley". Esses SKUs voltam com custoFonte = "weley".
//
// Variáveis de ambiente opcionais: PRODUTOS_SHEET_ID, PRODUTOS_SHEET_TAB e PRODUTOS_SHEET_TAB_RESERVA.
// A planilha precisa estar compartilhada (leitor) com o e-mail da conta de serviço.

const { getAccessToken, gget, allowOrigin, sendJson } = require("./_google");
const { requireUser } = require("./_auth");

const DEFAULT_SHEET_ID = "1zAh_1cNKSEUdTtbGijETG3EQNAqPCxLZT3vJkN7JI8Q";
const DEFAULT_TAB = "Tabela Regime Normal - Natueu";
const DEFAULT_TAB_RESERVA = "Tabela Simples Nacional - Weley";

// Campo → nomes aceitos no cabeçalho (já normalizados)
const COLUMNS = {
  sku:           ["REF"],
  codFabricante: ["CODFABRICANTE"],
  precoCusto:    ["CUSTOTOTAL+IPI", "CUSTOTOTALIPI"],   // custo de nota (antiga coluna K)
  custoLiquido:  ["TOTALCUSTOATON", "CUSTOATON"],      // custo líquido ATON (antiga coluna S)
  fabricante:    ["FABRICANTE"],
};

// Aba da Weley: só o custo de nota, pela coluna "Custo -Desc" (F)
const COLUMNS_RESERVA = {
  sku:           ["REF"],
  codFabricante: ["CODFABRICANTE"],
  precoCusto:    ["CUSTODESC"],
  fabricante:    ["FABRICANTE"],
};

function norm(s) {
  return String(s ?? "")
    .normalize("NFD").replace(/[̀-ͯ]/g, "")
    .toUpperCase().replace(/[\s_.\-]+/g, "");
}

// Aceita número puro (UNFORMATTED_VALUE) ou texto pt-BR ("R$ 1.234,56")
function num(v) {
  if (typeof v === "number") return isFinite(v) ? v : null;
  let s = String(v ?? "").replace(/R\$/g, "").replace(/\s/g, "").trim();
  if (!s || s.startsWith("#")) return null;
  if (s.includes(",")) s = s.replace(/\./g, "").replace(",", ".");
  const n = parseFloat(s);
  return isFinite(n) ? n : null;
}

function parseProdutos(values, columns = COLUMNS) {
  const rows = values || [];
  const headerIdx = rows.findIndex((r) => (r || []).some((c) => norm(c) === "REF"));
  if (headerIdx < 0) throw new Error("cabeçalho com a coluna REF não encontrado na aba");
  const header = rows[headerIdx].map(norm);
  const col = {};
  for (const [field, names] of Object.entries(columns)) col[field] = header.findIndex((h) => names.includes(h));
  if (col.sku < 0) throw new Error("coluna REF não encontrada");

  const out = {};
  for (let r = headerIdx + 1; r < rows.length; r++) {
    const row = rows[r] || [];
    const sku = String(row[col.sku] ?? "").trim();
    if (!sku) continue;
    const rec = {};
    const pc = col.precoCusto >= 0 ? num(row[col.precoCusto]) : null;
    const cl = col.custoLiquido >= 0 ? num(row[col.custoLiquido]) : null;
    if (pc !== null) rec.precoCusto = Math.round(pc * 10000) / 10000;
    if (cl !== null) rec.custoLiquido = Math.round(cl * 10000) / 10000;
    if (col.codFabricante >= 0 && String(row[col.codFabricante] ?? "").trim()) rec.codFabricante = String(row[col.codFabricante]).trim();
    if (col.fabricante >= 0 && String(row[col.fabricante] ?? "").trim()) rec.fabricante = String(row[col.fabricante]).trim();
    out[sku] = rec;
  }
  return { rows: out, missing: Object.keys(columns).filter((k) => col[k] < 0) };
}

// Natueu primeiro; a Weley só preenche o custo de nota de SKU que ficou sem ele.
function mergeReserva(principal, reserva) {
  const rows = {};
  for (const [sku, rec] of Object.entries(principal)) rows[sku] = rec.precoCusto != null ? { ...rec, custoFonte: "natueu" } : { ...rec };
  let usados = 0;
  for (const [sku, rec] of Object.entries(reserva || {})) {
    if (rec.precoCusto == null) continue;
    const atual = rows[sku];
    if (atual && atual.precoCusto != null) continue;
    rows[sku] = atual
      ? { ...atual, precoCusto: rec.precoCusto, custoFonte: "weley" }
      : { precoCusto: rec.precoCusto, ...(rec.codFabricante ? { codFabricante: rec.codFabricante } : {}), ...(rec.fabricante ? { fabricante: rec.fabricante } : {}), custoFonte: "weley" };
    usados++;
  }
  return { rows, usados };
}

function rangeUrl(id, tab) {
  return `https://sheets.googleapis.com/v4/spreadsheets/${id}/values/${encodeURIComponent(`'${tab}'!A1:AZ5000`)}?valueRenderOption=UNFORMATTED_VALUE`;
}

async function handler(req, res) {
  if (!allowOrigin(req, res)) return;
  if (!(await requireUser(req, res))) return;
  try {
    const token = await getAccessToken();
    const id = process.env.PRODUTOS_SHEET_ID || DEFAULT_SHEET_ID;
    const tab = process.env.PRODUTOS_SHEET_TAB || DEFAULT_TAB;
    const tabReserva = process.env.PRODUTOS_SHEET_TAB_RESERVA || DEFAULT_TAB_RESERVA;
    // A aba reserva é opcional: se falhar, a sincronização segue só com a da Natueu.
    const [data, dataReserva] = await Promise.all([
      gget(rangeUrl(id, tab), token),
      gget(rangeUrl(id, tabReserva), token).catch((e) => ({ error: String(e.message || e) })),
    ]);
    const parsed = parseProdutos(data.values);
    let reserva = null, reservaErro = dataReserva.error || null;
    if (!reservaErro) {
      try { reserva = parseProdutos(dataReserva.values, COLUMNS_RESERVA); }
      catch (e) { reservaErro = String(e.message || e); }
    }
    const merged = mergeReserva(parsed.rows, reserva ? reserva.rows : null);
    const missingColumns = [...parsed.missing];
    if (reserva) for (const k of reserva.missing) missingColumns.push(`${k} (aba ${tabReserva})`);
    sendJson(res, 200, {
      generatedAt: new Date().toISOString(),
      sheetTab: tab,
      sheetTabReserva: tabReserva,
      total: Object.keys(merged.rows).length,
      reservaUsados: merged.usados,
      reservaErro,
      missingColumns,
      rows: merged.rows,
    }, "no-store");
  } catch (e) {
    sendJson(res, 500, { error: String(e.message || e) });
  }
}

module.exports = handler;
module.exports.parseProdutos = parseProdutos;
module.exports.mergeReserva = mergeReserva;
module.exports.COLUMNS_RESERVA = COLUMNS_RESERVA;
