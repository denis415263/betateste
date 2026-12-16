import React, { useState, useEffect, useMemo, useCallback } from "react";
import { createClient } from "@supabase/supabase-js";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import {
  Upload, Package, ShoppingCart, Search,
  ChevronDown, ChevronRight, AlertTriangle, CheckCircle2,
  Settings, FileSpreadsheet, History, Trash2, Box, TrendingUp, TrendingDown, Minus, BarChart3, ExternalLink, Truck
} from "lucide-react";

const K_PRODUCTS = "vivo:products";
const K_HISTORY = "vivo:history";
const K_SETTINGS = "vivo:settings";
const K_ORDERS = "vivo:orders";
const K_ATON = "vivo:aton"; // cadastro, estoque por armazém e vendas por dia lidos do Aton ERP
const K_MERCOS = "vivo:mercos"; // pedidos do Mercos (para a lista de boletos pendentes)
const K_ROTAS = "vivo:rotas"; // rotas de entrega própria: base, valor do km, tipo de entrega por pedido e rotas salvas

function normalizeHeader(h) {
  return String(h || "")
    .toLowerCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-z0-9]+/g, "_")
    .replace(/^_|_$/g, "");
}

const HEADER_MAP = {
  fornecedor: ["fornecedor", "fabricante", "fornecedor_fabricante", "marca"],
  codigo: ["codigo_interno", "codigo", "cod_interno", "sku", "cod"],
  item: ["item", "produto", "descricao", "nome_produto", "nome"],
  estoque: ["estoque_atual", "estoque", "saldo_estoque", "qtd_estoque"],
  vendas30: ["vendas_30_dias", "vendas30", "qtd_vendida_30_dias", "vendas_ultimos_30_dias", "30_dias"],
  vendas90: ["vendas_90_dias", "vendas90", "qtd_vendida_90_dias", "vendas_ultimos_90_dias", "90_dias"],
  vendas180: ["vendas_180_dias", "vendas180", "qtd_vendida_180_dias", "vendas_ultimos_180_dias", "180_dias"],
  precoCusto: [], // nunca vem do relatório — só da Pasta1.xlsx (Tabela de preços)
  custoErp: ["vlr_custo", "valor_custo", "preco_custo", "preco_de_custo", "custo_unitario", "custo_medio", "vlr_de_custo", "custo"],
  dt_ult_entrada: ["dt_ult_entrada", "dt_ult__entrada", "data_ultima_entrada", "ult_entrada", "ultima_entrada", "dt_ultima_entrada"],
};

function mapRowToFields(row) {
  const normRow = {};
  for (const key of Object.keys(row)) {
    normRow[normalizeHeader(key)] = row[key];
  }
  const out = {};
  for (const field of Object.keys(HEADER_MAP)) {
    for (const candidate of HEADER_MAP[field]) {
      if (normRow[candidate] !== undefined) {
        out[field] = normRow[candidate];
        break;
      }
    }
  }
  return out;
}

function toNumber(v) {
  if (v === null || v === undefined || v === "") return 0;
  if (typeof v === "number") return v;
  const cleaned = String(v).replace(/\./g, "").replace(",", ".").replace(/[^\d.-]/g, "");
  const n = parseFloat(cleaned);
  return isNaN(n) ? 0 : n;
}

function fmtNumber(n) {
  return new Intl.NumberFormat("pt-BR", { maximumFractionDigits: 0 }).format(Math.round(n || 0));
}

function fmtCurrency(n) {
  return new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL" }).format(n || 0);
}

function fmtDate(ts) {
  return new Date(ts).toLocaleDateString("pt-BR", { day: "2-digit", month: "2-digit", year: "2-digit", hour: "2-digit", minute: "2-digit" });
}

function fmtDateShort(ts) {
  return new Date(ts).toLocaleDateString("pt-BR", { day: "2-digit", month: "2-digit" });
}

// Custo de nota (col K) — usado em pedidos de compra e geração de pedido
function custoNota(p) { return p.precoCusto || 0; }

// Arredonda quantidade para o múltiplo mais próximo de cxMaster
// Acima ou igual à metade → sobe; abaixo → desce. Mínimo = cxMaster.
function roundToCx(qty, cxMaster) {
  if (!cxMaster || cxMaster <= 0) return Math.ceil(qty);
  if (qty <= 0) return 0;
  const lower = Math.floor(qty / cxMaster) * cxMaster;
  const upper = lower + cxMaster;
  const mid   = lower + cxMaster / 2;
  return qty >= mid ? upper : Math.max(lower, cxMaster);
}

// Converte data no formato DD/MM/AAAA para timestamp (ms)
function parseBrDate(str) {
  if (!str) return null;
  const s = String(str).trim();
  const m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) return null;
  const d = new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  return isNaN(d.getTime()) ? null : d.getTime();
}

// Formata timestamp como DD/MM/AAAA
function fmtBrDate(ts) {
  if (!ts) return "—";
  return new Date(ts).toLocaleDateString("pt-BR", { day: "2-digit", month: "2-digit", year: "numeric" });
}

// Calcula status de validade de um produto
// Retorna { status: "vermelho"|"amarelo"|"verde"|"semDados", diasRestantes, vencimento }
function getValidadeStatus(p) {
  const ultimaEntrada = p.ultimaEntrada;
  const validadeMeses = p.validadeMeses;
  if (!ultimaEntrada || !validadeMeses || validadeMeses <= 0) return { status: "semDados" };
  if (!p.estoque || p.estoque === 0) return { status: "semDados" }; // estoque zero → ignora

  // Adiciona validadeMeses meses à data de última entrada
  const dt = new Date(ultimaEntrada);
  dt.setMonth(dt.getMonth() + Number(validadeMeses));
  const vencimento = dt.getTime();

  const hoje = Date.now();
  const diasRestantes = Math.floor((vencimento - hoje) / (1000 * 60 * 60 * 24));

  let status;
  if (diasRestantes <= 60) status = "vermelho";
  else if (diasRestantes <= 90) status = "amarelo";
  else status = "verde";

  return { status, diasRestantes, vencimento };
}

// Ícone colorido de validade
function ValidadeIcon({ status, size = 14 }) {
  if (status === "semDados") return <span style={{ color: "#ccc", fontSize: size }}>○</span>;
  if (status === "vermelho") return <span title="Vence em ≤60 dias" style={{ fontSize: size }}>🔴</span>;
  if (status === "amarelo")  return <span title="Vence em ≤90 dias" style={{ fontSize: size }}>🟡</span>;
  return <span title="Vence em >90 dias" style={{ fontSize: size }}>✅</span>;
}

// Input editável para validade em meses (por SKU)
function ValidadeMesesInput({ product, products, persistProducts }) {
  const [editing, setEditing] = useState(false);
  const [val, setVal]         = useState("");

  function startEdit(e) {
    e.stopPropagation();
    setVal(product.validadeMeses !== undefined && product.validadeMeses !== null ? String(product.validadeMeses) : "");
    setEditing(true);
  }

  function save() {
    if (!editing) return; // evita disparo duplo (Enter + blur)
    const n = parseInt(val, 10);
    const validadeMeses = !isNaN(n) && n > 0 ? n : null;
    setEditing(false); // fecha na hora — a tela atualiza via setProducts, gravação segue em segundo plano
    if (validadeMeses === (product.validadeMeses ?? null)) return; // nada mudou, não grava
    const next = { ...products, [product.codigo]: { ...products[product.codigo], validadeMeses } };
    persistProducts(next);
  }

  function handleKey(e) {
    if (e.key === "Enter") save();
    if (e.key === "Escape") setEditing(false);
  }

  if (editing) {
    return (
      <input
        autoFocus
        type="number"
        min={1}
        style={{ width: 52, fontSize: 11, fontFamily: "monospace", textAlign: "right", padding: "1px 4px" }}
        value={val}
        onChange={(e) => setVal(e.target.value)}
        onBlur={save}
        onKeyDown={handleKey}
        onClick={(e) => e.stopPropagation()}
      />
    );
  }

  const v = product.validadeMeses;
  return (
    <span
      title="Clique para editar validade em meses"
      style={{ cursor: "pointer", fontFamily: "monospace", fontSize: 11, color: v ? "var(--ink)" : "#aaa", borderBottom: "1px dashed #ccc", padding: "0 2px" }}
      onClick={startEdit}
    >
      {v ? `${v}m` : "—"}
    </span>
  );
}

// Tags de item — independentes da tag do fornecedor
const ITEM_TAG_OPTIONS = [
  { value: "",          label: "—" },
  { value: "escalando", label: "Escalando" },
  { value: "liquidacao",label: "Liquidação" },
  { value: "inativo",   label: "Inativo" },
];
const ITEM_TAG_STYLES = {
  escalando:  { background: "#e1ecd9", color: "#3c6b2a" },
  liquidacao: { background: "var(--rust-soft)", color: "var(--rust)" },
  inativo:    { background: "#e8e8e8", color: "#555" },
};
const ITEM_TAG_LABELS = { escalando: "Escalando", liquidacao: "Liquidação", inativo: "Inativo" };

// Colunas congeladas (sticky) à esquerda: largura fixa + deslocamento acumulado
function stickyCol(left, width) {
  return { left, width, minWidth: width, maxWidth: width };
}

function ItemTagBadge({ tag }) {
  if (!tag) return null;
  return (
    <span style={{ ...ITEM_TAG_STYLES[tag], padding: "1px 6px", borderRadius: 100, fontSize: 10, fontWeight: 600, whiteSpace: "nowrap" }}>
      {ITEM_TAG_LABELS[tag]}
    </span>
  );
}

function ItemTagSelect({ product, products, persistProducts, disabled }) {
  const tag = product.itemTag || "";
  const canInactivate = !product.estoque || product.estoque === 0;

  async function handleChange(e) {
    const value = e.target.value;
    if (value === "inativo" && !canInactivate) {
      alert("Só é possível marcar como Inativo quando o estoque for zero.");
      return;
    }
    const next = { ...products, [product.codigo]: { ...products[product.codigo], itemTag: value || null } };
    await persistProducts(next);
  }

  return (
    <select
      className="vivo-select-tag"
      style={tag ? { ...ITEM_TAG_STYLES[tag], border: "none", borderRadius: 6, padding: "3px 6px", fontSize: 11 } : { fontSize: 11 }}
      value={tag}
      onChange={handleChange}
      onClick={(e) => e.stopPropagation()}
    >
      {ITEM_TAG_OPTIONS.map((t) => (
        <option key={t.value} value={t.value} disabled={t.value === "inativo" && !canInactivate}>
          {t.label}{t.value === "inativo" && !canInactivate ? " (estoque > 0)" : ""}
        </option>
      ))}
    </select>
  );
}


// Custo líquido (col S) — usado em relatórios financeiros, capital imobilizado, estoque R$
function custoLiq(p) { return p.custoLiquido || p.precoCusto || 0; }

// Fornecedores com a etiqueta "Inativo" (settings.supplierTags)
function inactiveBrandSet(settings) {
  return new Set(Object.entries(settings?.supplierTags || {}).filter(([, t]) => t === "inativo").map(([f]) => f));
}

function uid() {
  return Math.random().toString(36).slice(2, 10);
}

function resolveCoverageDays(product, settings) {
  if (product.coverageDaysOverride !== null && product.coverageDaysOverride !== undefined) {
    return product.coverageDaysOverride;
  }
  const supplierDays = settings.supplierCoverageDays?.[product.fornecedor];
  if (supplierDays !== undefined && supplierDays !== null) {
    return supplierDays;
  }
  return settings.defaultCoverageDays;
}

function coverageSource(product, settings) {
  if (product.coverageDaysOverride !== null && product.coverageDaysOverride !== undefined) return "produto";
  const supplierDays = settings.supplierCoverageDays?.[product.fornecedor];
  if (supplierDays !== undefined && supplierDays !== null) return "fornecedor";
  return "padrao";
}

const MS_PER_DAY = 1000 * 60 * 60 * 24;

function dayKey(ts) {
  const d = new Date(ts);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

function dedupeByCalendarDay(points) {
  const byDay = {};
  for (const p of points) {
    const key = dayKey(p.ts);
    if (!byDay[key] || p.ts > byDay[key].ts) byDay[key] = p;
  }
  return Object.values(byDay).sort((a, b) => a.ts - b.ts);
}

function buildIntervalSeries(salesHistory, metricKey) {
  const withMetric = (salesHistory || [])
    .filter((h) => h[metricKey] !== undefined && h[metricKey] !== null)
    .sort((a, b) => a.ts - b.ts);
  const points = dedupeByCalendarDay(withMetric);

  const intervals = [];
  for (let i = 1; i < points.length; i++) {
    const prev = points[i - 1];
    const curr = points[i];
    const days = (curr.ts - prev.ts) / MS_PER_DAY;
    if (days <= 0) continue;
    const delta = curr[metricKey] - prev[metricKey];
    const estimatedDailyAvg = delta / days;
    intervals.push({
      from: prev.ts,
      to: curr.ts,
      days: Math.round(days * 10) / 10,
      delta,
      estimatedDailyAvg,
    });
  }
  return intervals;
}

function getTrendSummary(salesHistory) {
  const series = buildIntervalSeries(salesHistory, "vendas30");
  if (series.length === 0) return { status: "sem_dados", lastAvg: null, prevAvg: null, deltaPct: null };
  const last = series[series.length - 1];
  if (series.length === 1) return { status: "primeira_leitura", lastAvg: last.estimatedDailyAvg, prevAvg: null, deltaPct: null };
  const prev = series[series.length - 2];
  const deltaPct = prev.estimatedDailyAvg > 0
    ? ((last.estimatedDailyAvg - prev.estimatedDailyAvg) / prev.estimatedDailyAvg) * 100
    : null;
  let status = "estavel";
  if (deltaPct !== null) {
    if (deltaPct > 8) status = "subindo";
    else if (deltaPct < -8) status = "caindo";
  }
  return { status, lastAvg: last.estimatedDailyAvg, prevAvg: prev.estimatedDailyAvg, deltaPct };
}

const STOCK_QUALITY_THRESHOLD_DAYS = 90;

function getStockQuality(product) {
  const avgDay = (product.vendas30 || 0) / 30;
  const estoque = product.estoque || 0;
  const stockDays = avgDay > 0 ? estoque / avgDay : (estoque > 0 ? Infinity : 0);
  const isExcess = stockDays > STOCK_QUALITY_THRESHOLD_DAYS;
  const idealMax = avgDay * STOCK_QUALITY_THRESHOLD_DAYS;
  const excessUnits = Math.max(0, estoque - idealMax);
  const capitalImobilizado = excessUnits * custoLiq(product);
  return { avgDay, stockDays, capitalImobilizado, isExcess };
}

const MONITORING_STABLE_TOLERANCE_PCT = 5;

function getMonitoringStatus(product) {
  const startedAt = product.monitoringStartedAt;
  const startV30 = product.monitoringStartV30;
  const currentV30 = product.vendas30 ?? null;

  const days = startedAt ? Math.max(0, Math.round((Date.now() - startedAt) / MS_PER_DAY)) : null;

  if (startV30 === null || startV30 === undefined || currentV30 === null) {
    return { days, startV30, currentV30, status: "sem_dados", deltaPct: null };
  }

  let deltaPct;
  if (startV30 === 0) {
    deltaPct = currentV30 > 0 ? 100 : 0;
  } else {
    deltaPct = ((currentV30 - startV30) / startV30) * 100;
  }

  let status = "igual";
  if (deltaPct > MONITORING_STABLE_TOLERANCE_PCT) status = "acelerando";
  else if (deltaPct < -MONITORING_STABLE_TOLERANCE_PCT) status = "caindo";

  return { days, startV30, currentV30, status, deltaPct };
}

function getMissingFromLastImport(products, history) {
  if (!history || history.length === 0) return { lastImportTs: null, missing: [] };
  const lastImportTs = history[0].ts;
  const missing = Object.values(products).filter(
    (p) => !p.inactive && p.lastUpdated !== lastImportTs
  );
  return { lastImportTs, missing };
}

const QUALITY_REASON_TAGS = ["Negociação Fornecedor", "Item Novo", "Ruptura ou Reposição", "Queda Vendas"];
const QUALITY_SITUATION_TAGS = ["Liquidação", "Ads", "Sem Ação"];
const QUALITY_MARGIN_OPTIONS = [15, 10, 5, 0, -5, -10, -15, -20, -25, -30];

function tagColorClass(kind, value) {
  if (!value && value !== 0) return "";
  if (kind === "reason") {
    if (value === "Negociação Fornecedor") return " vivo-tag-blue";
    if (value === "Item Novo") return " vivo-tag-teal";
    if (value === "Ruptura ou Reposição") return " vivo-tag-amber";
    if (value === "Queda Vendas") return " vivo-tag-rust";
    return "";
  }
  if (kind === "situation") {
    if (value === "Liquidação") return " vivo-tag-rust";
    if (value === "Ads") return " vivo-tag-blue";
    if (value === "Sem Ação") return " vivo-tag-neutral";
    return "";
  }
  if (kind === "margin") {
    const n = Number(value);
    if (n >= 10) return " vivo-tag-olive";
    if (n >= 0) return " vivo-tag-amber";
    return " vivo-tag-rust";
  }
  return "";
}

// ── Storage ──────────────────────────────────────────────────────────────────
// Artifact Claude  → window.storage (compartilhado via link publicado)
// Vercel / local   → Supabase (banco de dados real, persiste em qualquer device)
// ─────────────────────────────────────────────────────────────────────────────

const IS_CLAUDE_ARTIFACT = typeof window !== "undefined" &&
  typeof window.storage !== "undefined" &&
  typeof window.storage.get === "function";

const SUPABASE_URL  = "https://rartvdhsnvrnsczuleqq.supabase.co";
const SUPABASE_KEY  = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6InJhcnR2ZGhzbnZybnNjenVsZXFxIiwicm9sZSI6ImFub24iLCJpYXQiOjE3ODcxNDg5ODgsImV4cCI6MjEwMjcyNDk4OH0.BCAxD7WHwk_NbbwhFZVJ3RgVS_Zr8O7UBH3oT6aWD4E";
const SUPABASE_TABLE = "vivo_storage";

// Login pelo Supabase Auth. A chave acima é pública: quem protege os dados é o RLS, que só
// libera vivo_storage para usuários logados e presentes em vivo_usuarios.
const supabase = IS_CLAUDE_ARTIFACT ? null : createClient(SUPABASE_URL, SUPABASE_KEY);

async function sessionToken() {
  const { data } = await supabase.auth.getSession();
  const token = data.session && data.session.access_token;
  if (!token) throw new Error("Sessão expirada. Entre novamente.");
  return token;
}

async function sbHeaders() {
  return {
    "Content-Type": "application/json",
    "apikey": SUPABASE_KEY,
    "Authorization": `Bearer ${await sessionToken()}`,
    "Prefer": "resolution=merge-duplicates",
  };
}

// Chamada às funções /api/* com o token da sessão
async function apiFetch(url, opts = {}) {
  const headers = { ...(opts.headers || {}) };
  if (supabase) headers.Authorization = `Bearer ${await sessionToken()}`;
  return fetch(url, { ...opts, headers });
}

// O usuário logado está na lista de autorizados? (o RLS só devolve a própria linha)
async function sbIsAuthorized() {
  const res = await fetch(`${SUPABASE_URL}/rest/v1/vivo_usuarios?select=user_id&limit=1`, { headers: await sbHeaders() });
  if (!res.ok) throw new Error(`Erro ${res.status} ao verificar o acesso`);
  const rows = await res.json();
  return rows.length > 0;
}

// Falha de leitura precisa virar erro: tratar como "sem dados" abriria o app vazio, e a
// próxima gravação apagaria os dados reais.
async function sbGet(key, fallback) {
  const res = await fetch(
    `${SUPABASE_URL}/rest/v1/${SUPABASE_TABLE}?key=eq.${encodeURIComponent(key)}&select=value`,
    { headers: await sbHeaders() }
  );
  if (!res.ok) throw new Error(`Erro ${res.status} ao ler ${key}`);
  const rows = await res.json();
  if (!rows || rows.length === 0) return fallback;
  return JSON.parse(rows[0].value);
}

async function sbSet(key, value) {
  const res = await fetch(
    `${SUPABASE_URL}/rest/v1/${SUPABASE_TABLE}`,
    {
      method: "POST",
      headers: await sbHeaders(),
      body: JSON.stringify({ key, value: JSON.stringify(value) }),
    }
  );
  if (!res.ok) throw new Error(`Erro ${res.status} ao gravar ${key}`);
}

function withTimeout(promise, ms, fallback) {
  return new Promise((resolve) => {
    let done = false;
    const timer = setTimeout(() => {
      if (!done) { done = true; resolve(fallback); }
    }, ms);
    promise.then((v) => { if (!done) { done = true; clearTimeout(timer); resolve(v); } })
           .catch(() => { if (!done) { done = true; clearTimeout(timer); resolve(fallback); } });
  });
}

async function storageGet(key, fallback) {
  if (IS_CLAUDE_ARTIFACT) {
    try {
      const res = await withTimeout(window.storage.get(key, true), 5000, null);
      if (!res) return fallback;
      return JSON.parse(res.value);
    } catch (e) {
      return fallback;
    }
  }
  return sbGet(key, fallback);
}

async function storageSetRaw(key, value) {
  if (IS_CLAUDE_ARTIFACT) {
    try {
      await withTimeout(window.storage.set(key, JSON.stringify(value), true), 5000, null);
    } catch (e) {
      console.error("storageSet (claude) error", key, e);
    }
    return;
  }
  return sbSet(key, value);
}

// Fila de gravação por chave: garante ordem (uma gravação antiga nunca sobrescreve
// uma mais nova) e coalesce edições rápidas em sequência — só o valor mais recente
// é enviado quando a gravação anterior termina.
const _writeQueue = {}; // key -> { running: Promise|null, pending: value|undefined }
let _onSaveResult = null; // avisa o App se a última gravação funcionou (mensagem de erro ou null)
async function storageSet(key, value) {
  const q = _writeQueue[key] || (_writeQueue[key] = { running: null, pending: undefined });
  if (q.running) {
    q.pending = value; // substitui qualquer valor pendente anterior
    return q.running;
  }
  q.running = (async () => {
    let current = value;
    while (true) {
      try { await storageSetRaw(key, current); if (_onSaveResult) _onSaveResult(null); }
      catch (e) { console.error("storageSet error", key, e); if (_onSaveResult) _onSaveResult(String(e.message || e)); }
      if (q.pending === undefined) break;
      current = q.pending;
      q.pending = undefined;
    }
    q.running = null;
  })();
  return q.running;
}

async function storageGetPrivate(key, fallback) {
  return fallback;
}


const APP_VERSION = "2026-06-25.3";

function MigrationBanner({ migration, onMigrate }) {
  if (migration.done) {
    return (
      <div className="vivo-migration-banner vivo-migration-success">
        <CheckCircle2 size={16} />
        <span>Dados migrados com sucesso.</span>
      </div>
    );
  }
  return (
    <div className="vivo-migration-banner">
      <AlertTriangle size={16} />
      <span>Dados ainda não estão no espaço compartilhado. Clique para migrar.</span>
      <button className="vivo-btn vivo-btn-primary" onClick={onMigrate} disabled={migration.running}>
        {migration.running ? "Migrando…" : "Migrar dados agora"}
      </button>
      {migration.error && <span className="vivo-migration-error">{migration.error}</span>}
    </div>
  );
}

function AuthShell({ children }) {
  return (
    <div className="vivo-root vivo-auth">
      <style>{VIVO_CSS}</style>
      <div className="vivo-auth-card vivo-card">
        <div className="vivo-auth-brand">Vívora</div>
        {children}
      </div>
    </div>
  );
}

function LoginScreen() {
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState(null);
  async function submit(e) {
    e.preventDefault();
    setBusy(true);
    setError(null);
    const { error: err } = await supabase.auth.signInWithPassword({ email: email.trim(), password });
    if (err) {
      setError(err.status === 400 ? "E-mail ou senha incorretos." : "Não foi possível entrar. Tente de novo.");
      setBusy(false);
    }
  }
  return (
    <AuthShell>
      <form onSubmit={submit} className="vivo-auth-form">
        <label>E-mail<input type="email" autoComplete="username" required autoFocus value={email} onChange={(e) => setEmail(e.target.value)} /></label>
        <label>Senha<input type="password" autoComplete="current-password" required value={password} onChange={(e) => setPassword(e.target.value)} /></label>
        {error && <div className="vivo-auth-error">{error}</div>}
        <button className="vivo-btn vivo-btn-primary" type="submit" disabled={busy}>{busy ? "Entrando…" : "Entrar"}</button>
      </form>
    </AuthShell>
  );
}

function AuthMessage({ text, onRetry, onLogout }) {
  return (
    <AuthShell>
      <p className="vivo-auth-text">{text}</p>
      <div style={{ display: "flex", gap: 8 }}>
        {onRetry && <button className="vivo-btn vivo-btn-primary" onClick={onRetry}>Tentar de novo</button>}
        {onLogout && <button className="vivo-btn vivo-btn-ghost" onClick={onLogout}>Sair</button>}
      </div>
    </AuthShell>
  );
}

export default function App() {
  const [products, setProducts] = useState({});
  const [history, setHistory] = useState([]);
  const [settings, setSettings] = useState({ defaultCoverageDays: 30, supplierCoverageDays: {} });
  const [orders, setOrders] = useState([]);
  const [generatedOrder, setGeneratedOrder] = useState(null);
  const [selectedSupplierFromBrands, setSelectedSupplierFromBrands] = useState(null);
  const [loaded, setLoaded] = useState(false);
  const [mainTab, setMainTab] = useState("compras");
  const [subTab, setSubTab]   = useState("overview");
  // Sessão: undefined = verificando, null = sem login. Acesso: checking | out | denied | error | in
  const [sessionUser, setSessionUser] = useState(undefined);
  const [access, setAccess] = useState(supabase ? "checking" : "in");
  const [accessAttempt, setAccessAttempt] = useState(0);
  const [loadError, setLoadError] = useState(null);
  const [loadAttempt, setLoadAttempt] = useState(0);
  const [saveError, setSaveError] = useState(null);
  const authed = access === "in";
  const userId = sessionUser ? sessionUser.id : sessionUser;
  const [migration, setMigration] = useState({ checked: false, available: false, running: false, done: false, error: null });

  function goTo(mainId, subId, opts = {}) {
    // Se navegar para suppliers sem vir de Brands (sem opts.supplierOverride), limpa o pré-selecionado
    if (subId === "suppliers" && !opts.fromBrands) setSelectedSupplierFromBrands(null);
    setMainTab(mainId);
    setSubTab(subId);
  }

  useEffect(() => {
    if (!supabase) return undefined;
    const { data: { subscription } } = supabase.auth.onAuthStateChange((_event, session) => {
      setSessionUser(session ? session.user : null);
    });
    return () => subscription.unsubscribe();
  }, []);

  useEffect(() => {
    if (!supabase || userId === undefined) return undefined;
    if (userId === null) {
      // Saiu: nada do usuário anterior fica na memória
      _mcPromise = null;
      setProducts({}); setHistory([]); setOrders([]); setGeneratedOrder(null);
      setSettings({ defaultCoverageDays: 30, supplierCoverageDays: {} });
      setLoaded(false); setLoadError(null); setSaveError(null);
      setAccess("out");
      return undefined;
    }
    let cancelled = false;
    setAccess("checking");
    sbIsAuthorized()
      .then((ok) => { if (!cancelled) setAccess(ok ? "in" : "denied"); })
      .catch((e) => { console.error("sbIsAuthorized", e); if (!cancelled) setAccess("error"); });
    return () => { cancelled = true; };
  }, [userId, accessAttempt]);

  useEffect(() => {
    _onSaveResult = setSaveError;
    return () => { _onSaveResult = null; };
  }, []);

  const logout = useCallback(() => { supabase.auth.signOut(); }, []);

  useEffect(() => {
    if (!authed) return;
    let cancelled = false;
    (async () => {
      setLoadError(null);
      let p, h, s, o;
      try {
        [p, h, s, o] = await Promise.all([
          storageGet(K_PRODUCTS, {}),
          storageGet(K_HISTORY, []),
          storageGet(K_SETTINGS, { defaultCoverageDays: 30, supplierCoverageDays: {} }),
          storageGet(K_ORDERS, []),
        ]);
      } catch (e) {
        console.error("Falha ao carregar os dados", e);
        if (!cancelled) setLoadError(String(e.message || e));
        return;
      }
      if (cancelled) return;

      let needsMigration = false;
      const migratedProducts = { ...p };
      for (const codigo of Object.keys(migratedProducts)) {
        const prod = migratedProducts[codigo];
        if (prod.monitoringStartV90 !== undefined && prod.monitoringStartV30 === undefined) {
          migratedProducts[codigo] = { ...prod, monitoringStartV30: prod.monitoringStartV90 };
          needsMigration = true;
        }
      }
      if (needsMigration && IS_CLAUDE_ARTIFACT) {
        await withTimeout(window.storage.set(K_PRODUCTS, JSON.stringify(migratedProducts), true), 8000, null);
      }
      const finalProducts = needsMigration ? migratedProducts : p;

      setProducts(finalProducts);
      setHistory(h);
      setSettings({ defaultCoverageDays: 30, supplierCoverageDays: {}, ...s });
      setOrders(o);
      setLoaded(true);

      if (Object.keys(finalProducts).length === 0) {
        const privateProducts = await storageGetPrivate(K_PRODUCTS, {});
        if (!cancelled) {
          setMigration((m) => ({ ...m, checked: true, available: Object.keys(privateProducts).length > 0 }));
        }
      } else {
        setMigration((m) => ({ ...m, checked: true, available: false }));
      }
    })();
    return () => { cancelled = true; };
  }, [authed, loadAttempt]);

  async function runMigration() {
    setMigration((m) => ({ ...m, running: true, error: null }));
    try {
      const [p, h, s, o] = await Promise.all([
        storageGetPrivate(K_PRODUCTS, {}),
        storageGetPrivate(K_HISTORY, []),
        storageGetPrivate(K_SETTINGS, { defaultCoverageDays: 30, supplierCoverageDays: {} }),
        storageGetPrivate(K_ORDERS, []),
      ]);
      await Promise.all([
        storageSet(K_PRODUCTS, p),
        storageSet(K_HISTORY, h),
        storageSet(K_SETTINGS, s),
        storageSet(K_ORDERS, o),
      ]);
      setProducts(p);
      setHistory(h);
      setSettings({ defaultCoverageDays: 30, supplierCoverageDays: {}, ...s });
      setOrders(o);
      setMigration((m) => ({ ...m, running: false, done: true, available: false }));
    } catch (e) {
      setMigration((m) => ({ ...m, running: false, error: "Não foi possível migrar." }));
    }
  }

  const persistProducts = useCallback(async (next) => {
    setProducts(next);
    await storageSet(K_PRODUCTS, next);
  }, []);
  const persistHistory = useCallback(async (next) => {
    setHistory(next);
    await storageSet(K_HISTORY, next);
  }, []);
  const persistSettings = useCallback(async (next) => {
    setSettings(next);
    await storageSet(K_SETTINGS, next);
  }, []);
  const persistOrders = useCallback(async (next) => {
    setOrders(next);
    await storageSet(K_ORDERS, next);
  }, []);

  // Tabela de preços (1x por dia) e Aton (a cada 6 h): sincronizam sozinhas depois de carregar os dados.
  // Aplicam sobre o estado mais recente (refs) para não desfazer edições feitas durante a leitura.
  const productsRef = React.useRef(products);
  productsRef.current = products;
  const settingsRef = React.useRef(settings);
  settingsRef.current = settings;
  const historyRef = React.useRef(history);
  historyRef.current = history;
  const sessaoRef = React.useRef(null);
  sessaoRef.current = authed && loaded ? userId : null;
  const autoSyncDone = React.useRef(false);

  const [atonStatus, setAtonStatus] = useState(null);
  const atonRodando = React.useRef(false);
  const runAtonSync = useCallback(async (manual) => {
    if (atonRodando.current || IS_CLAUDE_ARTIFACT) return;
    const sessao = sessaoRef.current;
    if (!sessao) return;
    atonRodando.current = true;
    setAtonStatus({ running: true, etapa: "Preparando" });
    let atual = null;
    try {
      const salvo = (await storageGet(K_ATON, null)) || {};
      if (!manual && salvo.trava && Date.now() - salvo.trava < ATON_TRAVA_MS) { setAtonStatus(null); return; } // outra sessão sincronizando
      atual = { ...salvo, trava: Date.now() };
      await storageSet(K_ATON, atual);
      const salvar = async (st) => {
        if (sessaoRef.current !== sessao) throw new Error("Sessão encerrada durante a sincronização.");
        atual = { ...st, trava: Date.now() };
        await storageSet(K_ATON, atual);
      };
      const st = await atonSincronizar(atual, (p) => setAtonStatus({ running: true, ...p }), salvar);
      // Só aplica se a mesma sessão continua aberta e os dados estão carregados (nunca sobre um estado vazio)
      if (sessaoRef.current !== sessao || !Object.keys(productsRef.current).length) throw new Error("Sessão encerrada durante a sincronização.");
      const now = Date.now();
      const { next, completa, novos, atualizados } = atonAplicar(productsRef.current, st, now);
      await persistProducts(next);
      if (completa) {
        const hoje = dayKey(now);
        const evento = { id: uid(), ts: now, fonte: "aton", fileName: "Aton ERP (API) — estoque e vendas 30D", totalRows: atualizados + novos, importedRows: atualizados + novos, skippedNoSupplier: 0, newCount: novos, updatedCount: atualizados };
        await persistHistory([evento, ...historyRef.current.filter((e) => !(e.fonte === "aton" && dayKey(e.ts) === hoje))]);
      }
      const info = { ts: now, completa, novos, atualizados, dias: Object.keys(st.vendasDia).length, auto: !manual };
      await persistSettings({ ...settingsRef.current, atonSync: info });
      atual = { ...st, trava: 0 };
      await storageSet(K_ATON, atual);
      setAtonStatus({ running: false, ok: true, ...info });
    } catch (e) {
      console.warn("Sincronização com o Aton falhou", e);
      setAtonStatus({ running: false, erro: String(e.message || e) });
      if (atual && sessaoRef.current === sessao) { try { await storageSet(K_ATON, { ...atual, trava: 0 }); } catch (x) { /* ignora */ } }
    } finally {
      atonRodando.current = false;
    }
  }, [persistProducts, persistHistory, persistSettings]);

  useEffect(() => {
    if (!authed) { autoSyncDone.current = false; return; }
    if (!loaded || autoSyncDone.current || IS_CLAUDE_ARTIFACT) return;
    autoSyncDone.current = true;
    if (!Object.keys(productsRef.current).length) return;
    (async () => {
      if (produtosSyncVencido(settingsRef.current)) {
        try {
          const j = await fetchProdutosSync();
          const { next, info } = applyProdutosSync(productsRef.current, j);
          await persistProducts(next);
          await persistSettings({ ...settingsRef.current, produtosSync: { ...info, auto: true } });
        } catch (e) {
          console.warn("Sincronização automática da tabela de preços falhou", e);
        }
      }
      const ultimo = settingsRef.current.atonSync ? settingsRef.current.atonSync.ts : 0;
      if (Date.now() - (ultimo || 0) > ATON_INTERVALO_MS) await runAtonSync(false);
    })();
  }, [authed, loaded, persistProducts, persistSettings, runAtonSync]);

  // Marca inativa (etiqueta do fornecedor) tira os SKUs dela das telas de análise, sem
  // alterar o cadastro. Essas telas recebem viewProducts; ao gravar, os SKUs escondidos
  // voltam para o objeto (senão seriam apagados, já que as telas gravam o objeto inteiro).
  const { viewProducts, hiddenProducts } = useMemo(() => {
    const inativas = inactiveBrandSet(settings);
    if (!inativas.size) return { viewProducts: products, hiddenProducts: {} };
    const view = {}, hidden = {};
    for (const [codigo, p] of Object.entries(products)) (inativas.has(p.fornecedor) ? hidden : view)[codigo] = p;
    return { viewProducts: view, hiddenProducts: hidden };
  }, [products, settings]);
  const hiddenRef = React.useRef(hiddenProducts);
  hiddenRef.current = hiddenProducts;
  const persistViewProducts = useCallback(async (next) => {
    await persistProducts({ ...hiddenRef.current, ...next });
  }, [persistProducts]);

  if (access === "out") return <LoginScreen />;
  if (access === "denied") return <AuthMessage text="Seu usuário não tem acesso ao Vívora. Fale com o administrador." onLogout={logout} />;
  if (access === "error") return <AuthMessage text="Não foi possível verificar seu acesso." onRetry={() => setAccessAttempt((n) => n + 1)} onLogout={logout} />;
  if (loadError) return <AuthMessage text={`Não foi possível carregar os dados (${loadError}). Nada foi alterado.`} onRetry={() => setLoadAttempt((n) => n + 1)} onLogout={supabase ? logout : null} />;

  if (!loaded) {
    return (
      <div className="vivo-root vivo-loading">
        <style>{VIVO_CSS}</style>
        <div className="vivo-loading-mark">VIVO</div>
        <div className="vivo-loading-text">Carregando…</div>
      </div>
    );
  }

  return (
    <div className="vivo-root">
      <style>{VIVO_CSS}</style>
      {migration.available && (
        <MigrationBanner migration={migration} onMigrate={runMigration} />
      )}
      {saveError && (
        <div className="vivo-save-error" role="alert">
          <AlertTriangle size={16} />
          <span>A última alteração não foi salva ({saveError}). Recarregue a página antes de continuar.</span>
          <button className="vivo-btn vivo-btn-primary" onClick={() => window.location.reload()}>Recarregar</button>
        </div>
      )}
      <TopNav
        mainTab={mainTab}
        subTab={subTab}
        goTo={goTo}
        monitoredCount={Object.values(viewProducts).filter((p) => p.monitoringActive).length}
        userEmail={sessionUser ? sessionUser.email : null}
        onLogout={supabase ? logout : null}
      />
      {atonStatus && (atonStatus.running || atonStatus.erro) && !(mainTab === "relatorios" && subTab === "import") && (
        <div className={"vivo-aton-pill" + (atonStatus.erro ? " is-error" : "")} role="status">
          {atonStatus.erro
            ? <>Aton: falhou ({atonStatus.erro}) <button onClick={() => setAtonStatus(null)} aria-label="Fechar">×</button></>
            : <>Sincronizando com o Aton: {atonStatus.etapa}{atonStatus.total ? ` ${atonStatus.feito || 0}/${atonStatus.total}` : ""}</>}
        </div>
      )}
      <main className="vivo-main">
        {mainTab === "relatorios" && subTab === "import" && (
          <ImportTab
            products={products}
            persistProducts={persistProducts}
            history={history}
            persistHistory={persistHistory}
            goToProducts={() => goTo("compras", "suppliers")}
            atonInfo={settings.atonSync || null}
            atonStatus={atonStatus}
            onAtonSync={() => runAtonSync(true)}
          />
        )}
        {mainTab === "relatorios" && subTab === "prices" && (
          <PriceTableTab products={products} persistProducts={persistProducts} settings={settings} persistSettings={persistSettings} />
        )}
        {mainTab === "relatorios" && subTab === "history" && (
          <HistoryTab history={history} persistHistory={persistHistory} />
        )}
        {mainTab === "relatorios" && subTab === "cleanup" && (
          <CleanupTab
            products={products}
            persistProducts={persistProducts}
            history={history}
            settings={settings}
            orders={orders}
            persistHistory={persistHistory}
            persistSettings={persistSettings}
            persistOrders={persistOrders}
          />
        )}
        {mainTab === "compras" && subTab === "overview" && (
          <OverviewTab products={viewProducts} persistProducts={persistViewProducts} settings={settings} />
        )}
        {mainTab === "compras" && (subTab === "overview-a" || subTab === "overview-b") && (
          <CarteiraOverviewTab key={subTab} carteira={subTab === "overview-a" ? "A" : "B"} products={viewProducts} persistProducts={persistViewProducts} settings={settings} persistSettings={persistSettings} />
        )}
        {mainTab === "compras" && subTab === "brands" && (
          <BrandsTab
            products={products}
            settings={settings}
            persistSettings={persistSettings}
            onSelectSupplier={(f) => { setSelectedSupplierFromBrands(f); goTo("compras", "suppliers", { fromBrands: true }); }}
          />
        )}
        {mainTab === "compras" && subTab === "suppliers" && (
          <SuppliersTab
            products={products}
            settings={settings}
            persistSettings={persistSettings}
            persistProducts={persistProducts}
            initialSupplier={selectedSupplierFromBrands}
            onGenerateOrder={(order) => { setGeneratedOrder(order); goTo("compras", "generated-order"); }}
          />
        )}
        {mainTab === "compras" && subTab === "generated-order" && (
          <GeneratedOrderTab
            generatedOrder={generatedOrder}
            products={products}
            settings={settings}
            persistProducts={persistProducts}
          />
        )}
        {mainTab === "performance" && subTab === "tendencias" && (
          <PerformanceTab products={viewProducts} />
        )}
        {mainTab === "qualidade" && subTab === "analise" && (
          <StockQualityTab products={viewProducts} persistProducts={persistViewProducts} />
        )}
        {mainTab === "qualidade" && subTab === "monitorados" && (
          <MonitoredTab products={viewProducts} persistProducts={persistViewProducts} />
        )}
        {mainTab === "indicadores" && subTab === "reembolso-lv" && <ReembolsoLvTab />}
        {mainTab === "distribuicao" && subTab === "boletos" && <BoletosTab />}
        {mainTab === "distribuicao" && subTab === "rotas" && <RotasTab />}
      </main>
    </div>
  );
}

const NAV_STRUCTURE = [
  {
    id: "compras",
    label: "Fornecedores",
    icon: ShoppingCart,
    subItems: [
      { id: "overview", label: "Visão Geral" },
      { id: "overview-a", label: "Carteira A", parent: "overview" },
      { id: "overview-b", label: "Carteira B", parent: "overview" },
      { id: "brands", label: "Visão Marcas" },
      { id: "suppliers", label: "Compras" },
      { id: "generated-order", label: "Pedido Gerado" },
    ],
  },
  {
    id: "performance",
    label: "Performance",
    icon: TrendingUp,
    subItems: [
      { id: "tendencias", label: "Tendência de vendas" },
    ],
  },
  {
    id: "qualidade",
    label: "Qualidade de Estoque",
    icon: AlertTriangle,
    subItems: [
      { id: "analise", label: "Análise" },
      { id: "monitorados", label: "Monitorados" },
    ],
  },
  {
    id: "relatorios",
    label: "Relatórios",
    icon: Upload,
    subItems: [
      { id: "import", label: "Subir relatório" },
      { id: "prices", label: "Tabela de preços" },
      { id: "history", label: "Histórico de importações" },
      { id: "cleanup", label: "Limpeza de itens" },
    ],
  },
  {
    // Indicadores por área. Para uma nova subaba (Atendimento, Comercial, Financeiro…):
    // acrescente o item aqui e a rota correspondente em App (mainTab === "indicadores").
    id: "indicadores",
    label: "Indicadores",
    icon: BarChart3,
    subItems: [
      { id: "reembolso-lv", label: "Reembolso LV" },
    ],
  },
  {
    // Distribuição: subitens agrupados por área ("section" vira um título no menu)
    id: "distribuicao",
    label: "Distribuição",
    icon: Truck,
    subItems: [
      { id: "boletos", label: "Boletos", section: "Financeiro" },
      { id: "rotas", label: "Rotas", section: "Logística" },
    ],
  },
];

function TopNav({ mainTab, subTab, goTo, monitoredCount, userEmail, onLogout }) {
  const countFor = (subId) => {
    if (subId === "monitorados") return monitoredCount;
    return null;
  };

  const activeMain = NAV_STRUCTURE.find((m) => m.id === mainTab);

  return (
    <aside className="vivo-sidebar">
      {/* Brand */}
      <div className="vivo-sidebar-brand">
        <span className="vivo-brand-mark">●</span>
        <div>
          <div className="vivo-brand-name">Vívora</div>
          <div className="vivo-brand-sub">Compras &amp; Estoque</div>
        </div>
      </div>

      {/* Itens de navegação */}
      <nav className="vivo-sidebar-nav">
        {NAV_STRUCTURE.map((m) => (
          <div key={m.id} className="vivo-sidebar-group">
            <button
              className={"vivo-sidebar-main-btn" + (mainTab === m.id ? " is-active" : "")}
              onClick={() => goTo(m.id, m.subItems[0].id)}
            >
              <m.icon size={16} strokeWidth={2} />
              <span>{m.label}</span>
            </button>
            {mainTab === m.id && (
              <div className="vivo-sidebar-sub">
                {m.subItems.map((s, i) => {
                  // Subitens aninhados (ex.: carteiras) só aparecem com o item pai aberto
                  if (s.parent && subTab !== s.parent && !subTab.startsWith(s.parent + "-")) return null;
                  const count = countFor(s.id);
                  const titulo = s.section && (i === 0 || m.subItems[i - 1].section !== s.section) ? s.section : null;
                  return (
                    <React.Fragment key={s.id}>
                    {titulo && <div className="vivo-sidebar-section">{titulo}</div>}
                    <button
                      key={s.id}
                      className={"vivo-sidebar-sub-btn" + (s.parent ? " is-nested" : "") + (subTab === s.id ? " is-active" : "")}
                      onClick={() => goTo(m.id, s.id)}
                    >
                      {s.label}
                      {typeof count === "number" && count > 0 && (
                        <span className="vivo-sub-tab-count">{count}</span>
                      )}
                    </button>
                    </React.Fragment>
                  );
                })}
              </div>
            )}
          </div>
        ))}
      </nav>

      <div className="vivo-sidebar-footer">
        {userEmail && <div className="vivo-sidebar-user" title={userEmail}>{userEmail}</div>}
        {onLogout && <button className="vivo-sidebar-logout" onClick={onLogout}>Sair</button>}
        <div>v{APP_VERSION}</div>
      </div>
    </aside>
  );
}

// Lê a tabela de produtos (/api/produtos) e devolve os produtos com os custos aplicados.
// Usada pelo botão da Tabela de preços e pela sincronização automática diária.
async function fetchProdutosSync() {
  const r = await apiFetch("/api/produtos", { cache: "no-store" });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(j.error || `Erro ${r.status}`);
  return j;
}
function applyProdutosSync(products, j) {
  const next = { ...products };
  let updated = 0, reserva = 0;
  for (const codigo of Object.keys(next)) {
    const row = j.rows[codigo];
    if (!row) continue;
    const { fabricante, ...custos } = row;
    next[codigo] = { ...next[codigo], ...custos };
    updated++;
    if (row.custoFonte === "weley") reserva++;
  }
  const notFound = Object.keys(j.rows).filter((sku) => !products[sku]).length;
  return { next, info: { ts: Date.now(), updated, notFound, reserva, totalTabela: j.total } };
}
// ───────── Aton ERP: estoque e vendas 30D pela API (substitui o upload diário do relatório) ─────────
// Regras validadas contra o relatório "Análise Crítica" do Aton:
//   estoque = armazéns 1, 2, 3, 4 e 11; vendas 30D = pedidos emitidos (data do pedido) dos 30 dias
//   que terminam ontem, sem "cancelado no marketplace"; só produtos ativos, não-kit e com marca.
const ATON_ARMAZENS = [1, 2, 3, 4, 11];
const ATON_JANELA_DIAS = 30;
const ATON_REBUSCA_DIAS = 3;                 // dias recentes lidos de novo (pedidos emitidos/cancelados depois)
const ATON_INTERVALO_MS = 6 * 3600 * 1000;   // sincronização automática no máximo a cada 6 h
const ATON_MAPA_MS = 7 * 86400000;           // cadastro relido 1x por semana
const ATON_ESTOQUE_COMPLETO_MS = 7 * 86400000; // estoque completo 1x por semana; no resto, só o que mudou
const ATON_TRAVA_MS = 20 * 60000;            // evita duas sincronizações ao mesmo tempo

async function atonCall(acao, params) {
  const r = await apiFetch("/api/aton", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ acao, ...params }) });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(j.error || `Erro ${r.status} ao consultar o Aton`);
  return j;
}
function atonDiaBr(d) {
  return `${String(d.getDate()).padStart(2, "0")}/${String(d.getMonth() + 1).padStart(2, "0")}/${d.getFullYear()}`;
}
// Os 30 dias que terminam ontem (como o relatório do Aton)
function atonJanela(now = new Date()) {
  const out = [];
  for (let i = ATON_JANELA_DIAS; i >= 1; i--) {
    const d = new Date(now.getFullYear(), now.getMonth(), now.getDate() - i);
    out.push({ key: dayKey(d), br: atonDiaBr(d) });
  }
  return out;
}

// Lê o Aton e devolve o estado atualizado. salvar(estado) grava o progresso a cada etapa,
// para uma sincronização interrompida continuar de onde parou.
async function atonSincronizar(inicial, onProgress, salvar) {
  const st = { mapa: null, mapaEm: 0, estoque: {}, estoqueEm: null, estoqueCompletoEm: 0, vendasDia: {}, ...inicial };

  // 1. Cadastro: SKU → [código Aton, marca, descrição] dos produtos ativos que não são kit
  if (!st.mapa || Date.now() - (st.mapaEm || 0) > ATON_MAPA_MS) {
    const mapa = {};
    let pagina = 1, lidos = 0, total = null;
    while (pagina) {
      onProgress({ etapa: "Cadastro de produtos", feito: lidos, total });
      const r = await atonCall("produtos", { pagina, paginas: 10 });
      total = r.total;
      for (const p of r.itens) { lidos++; if (p.ativo && !p.kit && p.sku) mapa[p.sku] = [p.id, p.marca, p.descricao]; }
      pagina = r.proxima;
    }
    st.mapa = mapa;
    st.mapaEm = Date.now();
    await salvar(st);
  }

  // 2. Estoque por armazém: completo 1x por semana; no resto, só o que mudou desde a última leitura
  const ids = Object.values(st.mapa).map((m) => m[0]);
  const hojeBr = atonDiaBr(new Date());
  const completo = !st.estoqueEm || Date.now() - (st.estoqueCompletoEm || 0) > ATON_ESTOQUE_COMPLETO_MS;
  const ler = completo ? ids : ids.filter((id) => !st.estoque[id]);
  if (ler.length) {
    const novo = completo ? {} : { ...st.estoque };
    for (let i = 0; i < ler.length; i += 100) {
      onProgress({ etapa: "Estoque", feito: i, total: ler.length });
      const lote = ler.slice(i, i + 100);
      const r = await atonCall("estoque", { ids: lote });
      for (const id of lote) novo[id] = r.estoque[id] || {};
    }
    st.estoque = novo;
    if (completo) st.estoqueCompletoEm = Date.now();
  }
  if (!completo) {
    for (const [i, armazem] of ATON_ARMAZENS.entries()) {
      onProgress({ etapa: "Estoque alterado", feito: i, total: ATON_ARMAZENS.length });
      let pagina = 1;
      while (pagina) {
        const r = await atonCall("estoqueAlterado", { dataIni: st.estoqueEm, dataFim: hojeBr, armazem, pagina, paginas: 10 });
        for (const [id, qtd] of r.itens) if (st.estoque[id]) st.estoque[id] = { ...st.estoque[id], [armazem]: qtd };
        pagina = r.proxima;
      }
    }
  }
  st.estoqueEm = hojeBr;
  await salvar(st);

  // 3. Vendas por dia: dias que faltam na janela + os últimos dias de novo
  const janela = atonJanela();
  const recentes = new Set(janela.slice(-ATON_REBUSCA_DIAS).map((d) => d.key));
  const buscar = janela.filter((d) => !st.vendasDia[d.key] || recentes.has(d.key));
  for (const [i, d] of buscar.entries()) {
    onProgress({ etapa: "Vendas", feito: i, total: buscar.length, detalhe: d.br });
    const porSku = {};
    const mercos = [];
    let pagina = 1;
    while (pagina) {
      const r = await atonCall("pedidos", { dia: d.br, pagina, paginas: 4 });
      for (const [sku, q] of Object.entries(r.porSku)) porSku[sku] = (porSku[sku] || 0) + q;
      if (r.mercos) mercos.push(...r.mercos);
      pagina = r.proxima;
    }
    st.vendasDia = { ...st.vendasDia, [d.key]: porSku };
    await salvar(st);
    // Pedidos do Mercos do dia, para a lista de boletos pendentes (falha aqui não para a sincronização)
    try { await mercosMesclar(mercos, [d.key]); } catch (e) { console.error("mercos", e); }
  }
  const naJanela = new Set(janela.map((d) => d.key));
  st.vendasDia = Object.fromEntries(Object.entries(st.vendasDia).filter(([k]) => naJanela.has(k)));
  st.syncEm = Date.now();
  return st;
}

// Aplica o estado do Aton nos produtos do Vívora, como a importação do relatório faria.
// Vendas 30D só mudam quando os 30 dias estão completos; o estoque muda sempre.
function atonAplicar(products, st, now = Date.now()) {
  const janela = atonJanela(new Date(now));
  const completa = janela.every((d) => st.vendasDia && st.vendasDia[d.key]);
  const vendas = {};
  if (completa) for (const d of janela) for (const [sku, q] of Object.entries(st.vendasDia[d.key])) vendas[sku] = (vendas[sku] || 0) + q;
  const hoje = dayKey(now);
  const next = { ...products };
  let novos = 0, atualizados = 0;
  for (const [sku, [id, marca, descricao]] of Object.entries(st.mapa || {})) {
    if (!marca) continue; // no relatório, item sem fabricante fica de fora
    const arm = st.estoque && st.estoque[id];
    if (!arm) continue;
    const est = ATON_ARMAZENS.reduce((acc, k) => acc + (Number(arm[k]) || 0), 0);
    const ex = next[sku];
    if (!ex) {
      const v30 = vendas[sku] || 0;
      if (!completa || (est <= 0 && !v30)) continue; // só cria SKU novo que tenha estoque ou venda
      novos++;
      next[sku] = {
        codigo: sku, fornecedor: marca, item: descricao || sku, estoque: est,
        precoCusto: undefined, custoLiquido: undefined, vendas30: v30,
        coverageDaysOverride: null, lastUpdated: now, firstSeen: now, fonte: "aton",
        salesHistory: [{ ts: now, vendas30: v30, estoque: est }],
      };
      continue;
    }
    atualizados++;
    const v30 = completa ? (vendas[sku] || 0) : ex.vendas30;
    const upd = { ...ex, fornecedor: marca || ex.fornecedor, item: descricao || ex.item, estoque: est, lastUpdated: now, fonte: "aton" };
    // SKU inativado no Vívora só volta se tiver estoque ou venda
    if (ex.inactive && (est > 0 || v30 > 0)) { upd.inactive = false; upd.inactivatedAt = undefined; }
    if (completa) {
      upd.vendas30 = v30;
      const snap = { ts: now, vendas30: v30, estoque: est, custoLiquido: ex.custoLiquido, precoCusto: ex.precoCusto };
      upd.salesHistory = [...(ex.salesHistory || []).filter((h) => dayKey(h.ts) !== hoje), snap];
    }
    next[sku] = upd;
  }
  return { next, completa, novos, atualizados };
}

// Sincroniza no máximo uma vez por dia (data local)
function produtosSyncVencido(settings, now = new Date()) {
  const ts = settings?.produtosSync?.ts;
  if (!ts) return true;
  return new Date(ts).toDateString() !== now.toDateString();
}

function PriceTableTab({ products, persistProducts, settings, persistSettings }) {
  const [status, setStatus] = useState(null);
  const [loading, setLoading] = useState(false);
  const [syncing, setSyncing] = useState(false);
  const [error, setError] = useState(null);
  const lastSync = settings?.produtosSync || null;

  // Lê a tabela de produtos no Google Sheets (/api/produtos) e aplica os mesmos campos
  // do upload da Pasta1.xlsx.
  async function syncFromSheets() {
    setSyncing(true);
    setStatus(null);
    setError(null);
    try {
      const j = await fetchProdutosSync();
      const { next, info } = applyProdutosSync(products, j);
      await persistProducts(next);
      if (persistSettings) await persistSettings({ ...settings, produtosSync: info });
      setStatus({ ...info, source: "sheets", missingColumns: j.missingColumns || [], reservaErro: j.reservaErro || null });
    } catch (err) {
      setError("Não foi possível sincronizar com a planilha: " + (err.message || err));
    } finally {
      setSyncing(false);
    }
  }

  async function handleFile(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    setLoading(true);
    setStatus(null);
    setError(null);

    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: "array" });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

      const priceMap = {};
      for (let i = 2; i < rows.length; i++) {
        const row = rows[i];
        const sku   = row[2] !== null && row[2] !== undefined ? String(row[2]).trim() : null;
        const costK  = row[10];
        const costS  = row[18];
        const codFab = row[1];
        if (!sku) continue;
        priceMap[sku] = {};
        if (costK !== null && costK !== undefined && !isNaN(Number(costK)))
          priceMap[sku].precoCusto    = Math.round(Number(costK) * 10000) / 10000;
        if (costS !== null && costS !== undefined && !isNaN(Number(costS)))
          priceMap[sku].custoLiquido  = Math.round(Number(costS) * 10000) / 10000;
        if (codFab !== null && codFab !== undefined && String(codFab).trim())
          priceMap[sku].codFabricante = String(codFab).trim();
      }

      const totalTabela = Object.keys(priceMap).length;
      let updated = 0;
      let notFound = 0;

      const next = { ...products };
      for (const codigo of Object.keys(next)) {
        if (priceMap[codigo] !== undefined) {
          next[codigo] = { ...next[codigo], ...priceMap[codigo] };
          updated++;
        }
      }

      for (const sku of Object.keys(priceMap)) {
        if (!products[sku]) notFound++;
      }

      await persistProducts(next);
      setStatus({ updated, notFound, totalTabela, totalProdutos: Object.keys(products).length });
    } catch (err) {
      setError("Não foi possível ler o arquivo.");
      console.error(err);
    } finally {
      setLoading(false);
      e.target.value = "";
    }
  }

  const updatedCount = Object.values(products).filter((p) => p.precoCusto).length;
  const weleyCount = Object.values(products).filter((p) => p.precoCusto && p.custoFonte === "weley" && !p.inactive).length;
  const liquidoCount = Object.values(products).filter((p) => p.custoLiquido).length;
  const missingCount = Object.values(products).filter((p) => !p.precoCusto && !p.inactive).length;

  return (
    <div className="vivo-page">
      <header className="vivo-page-head">
        <h1>Tabela de preços de custo</h1>
        <p>
          Importa dois custos distintos por SKU:<br/>
          <strong>Custo de nota (K)</strong> — usado em pedidos de compra e geração de pedido.<br/>
          <strong>Custo líquido ATON (S)</strong> — usado em relatórios financeiros, capital imobilizado e estoque R$.
        </p>
      </header>

      <div className="vivo-price-status-cards">
        <div className="vivo-kpi-card">
          <span className="vivo-kpi-label">Com custo de nota (K)</span>
          <span className="vivo-kpi-value vivo-above-min">{updatedCount}</span>
        </div>
        <div className="vivo-kpi-card">
          <span className="vivo-kpi-label">Com custo líquido (S)</span>
          <span className="vivo-kpi-value vivo-above-min">{liquidoCount}</span>
        </div>
        <div className="vivo-kpi-card">
          <span className="vivo-kpi-label">Sem nenhum custo</span>
          <span className={"vivo-kpi-value" + (missingCount > 0 ? " vivo-kpi-warn" : "")}>{missingCount}</span>
        </div>
      </div>

      <div className="vivo-card vivo-price-upload-card" style={{ marginBottom: 12 }}>
        <p className="vivo-settings-hint" style={{ margin: "0 0 14px" }}>
          Sincroniza direto do Google Sheets: planilha <strong>NOVA TABELA PRODUTOS 2.0</strong>, aba “Tabela Regime Normal - Natueu”
          (colunas REF, Cód Fabricante, Custo Total + IPI e Total Custo ATON). Os valores existentes serão sobrescritos.
          SKU sem custo nessa aba usa o custo da aba “Tabela Simples Nacional - Weley” (coluna F, Custo -Desc).
          A sincronização também roda sozinha uma vez por dia, ao abrir o Vívora.
          {lastSync && <><br/>Última sincronização: {fmtDate(lastSync.ts)}{lastSync.auto ? " (automática)" : ""} · {lastSync.updated} produtos atualizados{weleyCount > 0 ? ` · ${weleyCount} com custo da Weley` : ""}.</>}
        </p>
        <button className={"vivo-btn vivo-btn-primary" + (syncing ? " vivo-btn-loading" : "")} onClick={syncFromSheets} disabled={syncing || loading}>
          {syncing ? "Sincronizando…" : "Sincronizar com a planilha"}
        </button>
      </div>

      <div className="vivo-card vivo-price-upload-card">
        <p className="vivo-settings-hint" style={{ margin: "0 0 14px" }}>
          Alternativa manual: selecione <strong>Pasta1.xlsx</strong> (ou versão atualizada). Os preços existentes serão sobrescritos.
        </p>
        <label className={"vivo-btn" + (loading ? " vivo-btn-loading" : "")}>
          {loading ? "Importando…" : "Selecionar planilha de preços"}
          <input type="file" accept=".xlsx,.xls,.csv" style={{ display: "none" }} onChange={handleFile} disabled={loading} />
        </label>
      </div>

      {status && (
        <div className="vivo-card vivo-price-result">
          <div className="vivo-price-result-item vivo-above-min">
            <CheckCircle2 size={16} />
            <strong>{status.updated}</strong> produtos atualizados (custo de nota + custo líquido)
          </div>
          <div className="vivo-price-result-item" style={{ color: "var(--ink-soft)" }}>
            <Package size={16} />
            {status.notFound} SKUs da tabela não encontrados nos produtos importados
          </div>
          {status.source === "sheets" && status.reserva > 0 && (
            <div className="vivo-price-result-item" style={{ color: "var(--ink-soft)" }}>
              <Package size={16} />
              {status.reserva} produtos sem custo na aba da Natueu receberam o custo da Weley (coluna F)
            </div>
          )}
          {status.source === "sheets" && status.reservaErro && (
            <div className="vivo-price-result-item" style={{ color: "var(--amber)" }}>
              <AlertTriangle size={16} />
              Não foi possível ler a aba da Weley: {status.reservaErro}
            </div>
          )}
          {status.source === "sheets" && status.missingColumns.length > 0 && (
            <div className="vivo-price-result-item" style={{ color: "var(--amber)" }}>
              <AlertTriangle size={16} />
              Colunas não encontradas na planilha: {status.missingColumns.join(", ")}.
            </div>
          )}
        </div>
      )}

      {error && (
        <div className="vivo-alert vivo-alert-warning" style={{ marginTop: 16 }}>
          <AlertTriangle size={16} /> {error}
        </div>
      )}
    </div>
  );
}

const PERIOD_LABELS = { 30: "30 dias", 90: "90 dias", 180: "180 dias" };

function detectPeriod(fileName, rows) {
  const name = fileName.toLowerCase();
  if (name.includes("180")) return 180;
  if (name.includes("90")) return 90;
  if (name.includes("30")) return 30;
  if (rows && rows.length > 0) {
    const mapped = mapRowToFields(rows[0]);
    if (mapped.vendas180 !== undefined) return 180;
    if (mapped.vendas90 !== undefined) return 90;
    if (mapped.vendas30 !== undefined) return 30;
  }
  return 30;
}

function AtonSyncCard({ info, status, onSync }) {
  const rodando = status && status.running;
  const pct = rodando && status.total ? Math.round((100 * (status.feito || 0)) / status.total) : null;
  return (
    <div className="vivo-card" style={{ padding: "14px 16px", marginBottom: 18 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
        <div>
          <strong style={{ fontSize: 13 }}>Sincronização com o Aton ERP</strong>
          <div className="vivo-settings-hint" style={{ margin: "2px 0 0" }}>
            Estoque (armazéns 1, 2, 3, 4 e 11) e vendas 30D (pedidos emitidos, sem cancelados no marketplace) lidos direto do Aton,
            no lugar do relatório. Roda sozinha a cada 6 horas ao abrir o Vívora. O upload abaixo continua disponível para comparação.
          </div>
          <div className="vivo-settings-hint" style={{ margin: "6px 0 0" }}>
            {rodando
              ? <>Sincronizando: <strong>{status.etapa}</strong>{status.total ? ` — ${status.feito || 0} de ${status.total}${pct !== null ? ` (${pct}%)` : ""}` : ""}{status.detalhe ? ` · ${status.detalhe}` : ""}. Pode continuar usando o Vívora.</>
              : info
                ? <>Última sincronização: <strong>{fmtDate(info.ts)}</strong>{info.auto ? " (automática)" : ""} · {info.atualizados} SKUs atualizados{info.novos ? ` · ${info.novos} novos` : ""}{info.completa ? "" : ` · vendas 30D ainda incompletas (${info.dias} de ${ATON_JANELA_DIAS} dias lidos)`}</>
                : "Ainda não sincronizado."}
          </div>
          {status && status.erro && (
            <div className="vivo-settings-hint" style={{ margin: "6px 0 0", color: "var(--rust)" }}>Falhou: {status.erro}. Nada foi alterado nos produtos.</div>
          )}
        </div>
        <button className={"vivo-btn vivo-btn-primary" + (rodando ? " vivo-btn-loading" : "")} onClick={onSync} disabled={rodando}>
          {rodando ? "Sincronizando…" : "Sincronizar agora"}
        </button>
      </div>
    </div>
  );
}

function ImportTab({ products, persistProducts, history, persistHistory, goToProducts, atonInfo, atonStatus, onAtonSync }) {
  const [pendingFiles, setPendingFiles] = useState([]);
  const [error, setError] = useState("");
  const [dragOver, setDragOver] = useState(false);
  const [loading, setLoading] = useState(false);

  const readFile = useCallback((file) => {
    return new Promise((resolve, reject) => {
      const isCSV = /\.csv$/i.test(file.name);
      if (isCSV) {
        Papa.parse(file, {
          header: true,
          skipEmptyLines: true,
          complete: (res) => resolve(res.data),
          error: (err) => reject(err),
        });
      } else {
        const reader = new FileReader();
        reader.onload = (e) => {
          try {
            const wb = XLSX.read(e.target.result, { type: "array" });
            const sheet = wb.Sheets[wb.SheetNames[0]];
            resolve(XLSX.utils.sheet_to_json(sheet, { defval: "" }));
          } catch (err) {
            reject(err);
          }
        };
        reader.onerror = () => reject(new Error("Não foi possível ler o arquivo."));
        reader.readAsArrayBuffer(file);
      }
    });
  }, []);

  const handleFiles = useCallback(async (fileList) => {
    setError("");
    setLoading(true);
    const files = Array.from(fileList).slice(0, 6);
    try {
      const results = [];
      for (const file of files) {
        const rawRows = await readFile(file);
        if (!rawRows || rawRows.length === 0) {
          results.push({ id: uid(), fileName: file.name, period: 30, error: "Nenhuma linha encontrada." });
          continue;
        }
        const mapped = rawRows.map((r) => mapRowToFields(r)).filter((r) => r.codigo || r.item);
        const withSupplier = mapped.filter((r) => r.fornecedor && String(r.fornecedor).trim() !== "");
        const withoutSupplier = mapped.length - withSupplier.length;
        const period = detectPeriod(file.name, rawRows);
        results.push({
          id: uid(),
          fileName: file.name,
          period,
          total: mapped.length,
          withSupplier,
          withoutSupplierCount: withoutSupplier,
        });
      }
      setPendingFiles((prev) => [...prev, ...results]);
    } catch (err) {
      setError("Erro ao ler arquivo(s): " + (err.message || err));
    } finally {
      setLoading(false);
    }
  }, [readFile]);

  function onDrop(e) {
    e.preventDefault();
    setDragOver(false);
    if (e.dataTransfer.files?.length) handleFiles(e.dataTransfer.files);
  }

  function updatePeriod(id, period) {
    setPendingFiles((prev) => prev.map((f) => (f.id === id ? { ...f, period: Number(period) } : f)));
  }

  function removeFile(id) {
    setPendingFiles((prev) => prev.filter((f) => f.id !== id));
  }

  function clearAll() {
    setPendingFiles([]);
    setError("");
  }

  const periodsUsed = pendingFiles.filter((f) => !f.error).map((f) => f.period);
  const duplicatePeriods = periodsUsed.length !== new Set(periodsUsed).size;
  const validFiles = pendingFiles.filter((f) => !f.error && f.withSupplier && f.withSupplier.length > 0);

  async function confirmImport() {
    if (validFiles.length === 0) return;
    const now = Date.now();
    const next = { ...products };

    const merged = {};
    for (const file of validFiles) {
      for (const row of file.withSupplier) {
        const codigo = String(row.codigo || "").trim() || String(row.item || "").trim();
        if (!codigo) continue;
        const fornecedor = String(row.fornecedor).replace(/[\r\n]+/g, " ").trim();
        const item = String(row.item || "").trim() || codigo;
        const estoque = toNumber(row.estoque);
        // custo do ERP vai para custoLiquido — precoCusto só vem da Pasta1.xlsx (Tabela de preços)
        const custoErp = row.custoErp !== undefined && row.custoErp !== "" ? toNumber(row.custoErp) : undefined;
        // Data última entrada — formato DD/MM/AAAA
        const ultimaEntradaRaw = row.dt_ult_entrada !== undefined && row.dt_ult_entrada !== "" ? parseBrDate(String(row.dt_ult_entrada)) : undefined;

        if (!merged[codigo]) {
          merged[codigo] = { codigo, fornecedor, item, estoque, custoErp, vendas: {} };
        }
        merged[codigo].estoque = estoque;
        merged[codigo].fornecedor = fornecedor || merged[codigo].fornecedor;
        merged[codigo].item = item || merged[codigo].item;
        if (custoErp !== undefined) merged[codigo].custoErp = custoErp;
        if (ultimaEntradaRaw !== undefined) merged[codigo].ultimaEntrada = ultimaEntradaRaw;

        let salesValue;
        if (file.period === 30) salesValue = row.vendas30 !== undefined ? row.vendas30 : row.vendas90 !== undefined ? row.vendas90 : row.vendas180;
        else if (file.period === 90) salesValue = row.vendas90 !== undefined ? row.vendas90 : row.vendas30 !== undefined ? row.vendas30 : row.vendas180;
        else salesValue = row.vendas180 !== undefined ? row.vendas180 : row.vendas90 !== undefined ? row.vendas90 : row.vendas30;

        merged[codigo].vendas[file.period] = toNumber(salesValue);
      }
    }

    let newCount = 0;
    let updatedCount = 0;

    for (const codigo of Object.keys(merged)) {
      const m = merged[codigo];
      const existing = next[codigo];
      const v30 = m.vendas[30];
      const v90 = m.vendas[90];
      const v180 = m.vendas[180];

      // custoLiquido: prefere o da tabela (existing.custoLiquido), senão usa o do ERP
      const custoLiquidoFinal = existing?.custoLiquido ?? m.custoErp ?? undefined;
      const salesSnapshot = {
        ts: now, vendas30: v30, vendas90: v90, vendas180: v180,
        estoque: m.estoque,
        custoLiquido: custoLiquidoFinal,
        precoCusto: existing?.precoCusto ?? undefined, // nunca sobrescreve, só preserva
      };

      if (existing) {
        updatedCount++;
        next[codigo] = {
          ...existing,
          // Item voltou a aparecer no relatório → reativa (inativação só vale para itens ausentes)
          inactive: false,
          inactivatedAt: undefined,
          fornecedor: m.fornecedor || existing.fornecedor,
          item: m.item || existing.item,
          estoque: m.estoque,
          // precoCusto NUNCA é sobrescrito pela importação do relatório
          precoCusto: existing.precoCusto,
          // custoLiquido: mantém o da tabela se existir, senão usa o do ERP
          custoLiquido: existing.custoLiquido ?? m.custoErp ?? existing.custoLiquido,
          // ultima entrada: atualiza se vier no relatório
          ultimaEntrada: m.ultimaEntrada ?? existing.ultimaEntrada,
          vendas30: v30 !== undefined ? v30 : existing.vendas30,
          vendas90: v90 !== undefined ? v90 : existing.vendas90,
          vendas180: v180 !== undefined ? v180 : existing.vendas180,
          lastUpdated: now,
          // Substitui snapshot do mesmo dia se já existir, evitando duplicatas
          salesHistory: (() => {
            const todayKey = dayKey(now);
            const prev = (existing.salesHistory || []).filter((s) => dayKey(s.ts) !== todayKey);
            return [...prev, salesSnapshot];
          })(),
        };
      } else {
        newCount++;
        next[codigo] = {
          codigo,
          fornecedor: m.fornecedor,
          item: m.item,
          estoque: m.estoque,
          precoCusto: undefined, // será preenchido pela Tabela de preços
          custoLiquido: m.custoErp, // usa custo do ERP como líquido até a tabela ser importada
          ultimaEntrada: m.ultimaEntrada ?? undefined,
          vendas30: v30,
          vendas90: v90,
          vendas180: v180,
          coverageDaysOverride: null,
          lastUpdated: now,
          firstSeen: now,
          salesHistory: [salesSnapshot],
        };
      }
    }

    await persistProducts(next);

    const totalSkipped = validFiles.reduce((acc, f) => acc + (f.withoutSupplierCount || 0), 0);
    const totalRows = validFiles.reduce((acc, f) => acc + (f.total || 0), 0);
    const event = {
      id: uid(),
      ts: now,
      fileName: validFiles.map((f) => `${f.fileName} (${f.period}d)`).join(" + "),
      totalRows,
      importedRows: Object.keys(merged).length,
      skippedNoSupplier: totalSkipped,
      newCount,
      updatedCount,
    };
    await persistHistory([event, ...history]);

    setPendingFiles([]);
    goToProducts();
  }

  return (
    <div className="vivo-page">
      <header className="vivo-page-head">
        <h1>Importar relatório</h1>
        <p>Envie as planilhas exportadas do seu ERP (.xlsx ou .csv). Linhas sem fornecedor preenchido são descartadas automaticamente.</p>
      </header>

      {onAtonSync && <AtonSyncCard info={atonInfo} status={atonStatus} onSync={onAtonSync} />}

      <div
        className={"vivo-dropzone" + (dragOver ? " is-drag" : "")}
        onDragOver={(e) => { e.preventDefault(); setDragOver(true); }}
        onDragLeave={() => setDragOver(false)}
        onDrop={onDrop}
      >
        <FileSpreadsheet size={28} strokeWidth={1.5} />
        <p className="vivo-dropzone-title">Arraste os arquivos aqui</p>
        <p className="vivo-dropzone-sub">ou</p>
        <label className="vivo-btn vivo-btn-primary">
          Escolher arquivos
          <input
            type="file"
            accept=".csv,.xlsx,.xls"
            multiple
            style={{ display: "none" }}
            onChange={(e) => e.target.files?.length && handleFiles(e.target.files)}
          />
        </label>
        <p className="vivo-dropzone-hint">Cada planilha deve ter Fornecedor, Item, Código, Estoque e coluna de vendas (30, 90 ou 180 dias).</p>
      </div>

      {loading && <p className="vivo-loading-text" style={{ marginTop: 12 }}>Lendo arquivos…</p>}

      {error && (
        <div className="vivo-alert vivo-alert-error">
          <AlertTriangle size={16} /> {error}
        </div>
      )}

      {pendingFiles.length > 0 && (
        <div className="vivo-card vivo-preview">
          <div className="vivo-preview-head">
            <div>
              <h3>{pendingFiles.length} arquivo(s) carregado(s)</h3>
              <p className="vivo-settings-hint" style={{ margin: 0 }}>
                Confirme o período de vendas de cada arquivo antes de importar.
              </p>
            </div>
            <div style={{ display: "flex", gap: 8 }}>
              <button className="vivo-btn vivo-btn-ghost" onClick={clearAll}>Limpar tudo</button>
              <button
                className="vivo-btn vivo-btn-primary"
                onClick={confirmImport}
                disabled={validFiles.length === 0 || duplicatePeriods}
              >
                Confirmar importação
              </button>
            </div>
          </div>

          {duplicatePeriods && (
            <div className="vivo-alert vivo-alert-error" style={{ marginTop: 0, marginBottom: 14 }}>
              <AlertTriangle size={16} /> Dois arquivos estão marcados com o mesmo período.
            </div>
          )}

          <div className="vivo-pending-files">
            {pendingFiles.map((f) => (
              <div className="vivo-pending-file" key={f.id}>
                <div className="vivo-pending-file-name">
                  <FileSpreadsheet size={15} />
                  <span>{f.fileName}</span>
                </div>
                {f.error ? (
                  <span className="vivo-pending-file-error"><AlertTriangle size={13} /> {f.error}</span>
                ) : (
                  <>
                    <div className="vivo-pending-file-stats">
                      <span><strong>{f.total}</strong> linhas</span>
                      <span className="ok"><CheckCircle2 size={13} /> <strong>{f.withSupplier.length}</strong> com fornecedor</span>
                      {f.withoutSupplierCount > 0 && (
                        <span className="warn"><AlertTriangle size={13} /> <strong>{f.withoutSupplierCount}</strong> ignoradas</span>
                      )}
                    </div>
                    <label className="vivo-period-select">
                      Período de vendas:
                      <select value={f.period} onChange={(e) => updatePeriod(f.id, e.target.value)} className="vivo-select">
                        <option value={30}>30 dias</option>
                        <option value={90}>90 dias</option>
                        <option value={180}>180 dias</option>
                      </select>
                    </label>
                  </>
                )}
                <button className="vivo-icon-btn vivo-icon-danger" onClick={() => removeFile(f.id)} title="Remover arquivo">
                  <Trash2 size={14} />
                </button>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

function ProductsTab({ products, persistProducts, settings }) {
  const [search, setSearch] = useState("");
  const [supplierFilter, setSupplierFilter] = useState("all");
  const [sortBy, setSortBy] = useState("fornecedor_codigo");
  const [expanded, setExpanded] = useState(null);

  const list = useMemo(() => Object.values(products).filter((p) => !p.inactive && !String(p.codigo || "").startsWith("__")), [products]);
  const suppliers = useMemo(() => {
    const s = new Set(list.map((p) => p.fornecedor));
    return Array.from(s).sort();
  }, [list]);

  const filtered = useMemo(() => {
    let out = list;
    if (supplierFilter !== "all") out = out.filter((p) => p.fornecedor === supplierFilter);
    if (search.trim()) {
      const q = search.toLowerCase();
      out = out.filter((p) => p.item.toLowerCase().includes(q) || p.codigo.toLowerCase().includes(q));
    }
    out = [...out].sort((a, b) => {
      if (sortBy === "fornecedor_codigo") {
        const f = a.fornecedor.localeCompare(b.fornecedor, "pt-BR");
        if (f !== 0) return f;
        return a.codigo.localeCompare(b.codigo, "pt-BR", { numeric: true });
      }
      if (sortBy === "item") return a.item.localeCompare(b.item, "pt-BR");
      if (sortBy === "estoque") return (a.estoque || 0) - (b.estoque || 0);
      if (sortBy === "vendas30") return (b.vendas30 || 0) - (a.vendas30 || 0);
      if (sortBy === "fornecedor") return a.fornecedor.localeCompare(b.fornecedor, "pt-BR");
      return 0;
    });
    return out;
  }, [list, supplierFilter, search, sortBy]);

  const { page, setPage, totalPages, pageItems, totalCount } = usePagination(filtered);

  if (list.length === 0) {
    return (
      <div className="vivo-page">
        <EmptyState icon={Box} title="Nenhum produto importado ainda" text="Vá em Importar relatório e envie a primeira planilha." />
      </div>
    );
  }

  return (
    <div className="vivo-page">
      <header className="vivo-page-head">
        <h1>Produtos</h1>
        <p>{list.length} produtos cadastrados.</p>
      </header>
      <div className="vivo-toolbar">
        <div className="vivo-search">
          <Search size={15} />
          <input placeholder="Buscar…" value={search} onChange={(e) => setSearch(e.target.value)} />
        </div>
        <select className="vivo-select" value={supplierFilter} onChange={(e) => setSupplierFilter(e.target.value)}>
          <option value="all">Todos os fornecedores</option>
          {suppliers.map((s) => <option key={s} value={s}>{s}</option>)}
        </select>
      </div>
      <div className="vivo-table-wrap vivo-card">
        <table className="vivo-table">
          <thead>
            <tr>
              <th>Item</th>
              <th style={{ width: 110, minWidth: 110, maxWidth: 110 }}>Fornecedor</th>
              <th className="mono">Código</th>
              <th className="num">Estoque</th>
              <th className="num">Custo Nota</th>
              <th className="num">Custo Líq.</th>
              <th className="num">Vendas 30d</th>
            </tr>
          </thead>
          <tbody>
            {pageItems.map((p) => (
              <tr key={p.codigo}>
                <ItemCell name={p.item} />
                <td className="vivo-td-supplier" title={p.fornecedor}>{p.fornecedor}</td>
                <td className="mono">{p.codigo}</td>
                <td className="num mono">{fmtNumber(p.estoque)}</td>
                <td className="num mono">{p.precoCusto ? fmtCurrency(p.precoCusto) : "—"}</td>
                <td className="num mono">{p.custoLiquido ? fmtCurrency(p.custoLiquido) : "—"}</td>
                <td className="num mono">{p.vendas30 ?? "—"}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <PaginationControls page={page} setPage={setPage} totalPages={totalPages} totalCount={totalCount} />
    </div>
  );
}

function PerformanceTab({ products }) {
  const [supplierFilter, setSupplierFilter] = useState("all");
  const [trendFilter, setTrendFilter] = useState("all");
  const [sortBy, setSortBy] = useState("deltaPct");

  const list = useMemo(() => Object.values(products).filter((p) => !p.inactive && !String(p.codigo || "").startsWith("__")), [products]);
  const suppliers = useMemo(() => {
    const s = new Set(list.map((p) => p.fornecedor));
    return Array.from(s).sort();
  }, [list]);

  const computed = useMemo(() => list.map((p) => ({ ...p, trend: getTrendSummary(p.salesHistory || []) })), [list]);

  const filtered = useMemo(() => {
    let out = computed;
    if (supplierFilter !== "all") out = out.filter((p) => p.fornecedor === supplierFilter);
    if (trendFilter !== "all") out = out.filter((p) => p.trend.status === trendFilter);
    return [...out].sort((a, b) => (b.trend.deltaPct ?? -Infinity) - (a.trend.deltaPct ?? -Infinity));
  }, [computed, supplierFilter, trendFilter]);

  const { page, setPage, totalPages, pageItems, totalCount } = usePagination(filtered);

  const counts = useMemo(() => {
    const c = { subindo: 0, caindo: 0, estavel: 0, primeira_leitura: 0, sem_dados: 0 };
    computed.forEach((p) => { c[p.trend.status] = (c[p.trend.status] || 0) + 1; });
    return c;
  }, [computed]);

  if (list.length === 0) {
    return <div className="vivo-page"><EmptyState icon={TrendingUp} title="Nenhum dado ainda" text="Importe relatórios em pelo menos duas datas diferentes." /></div>;
  }

  return (
    <div className="vivo-page">
      <header className="vivo-page-head">
        <h1>Tendência de vendas</h1>
      </header>
      <div className="vivo-trend-summary">
        <button className={"vivo-trend-chip vivo-trend-chip-up" + (trendFilter === "subindo" ? " is-active" : "")} onClick={() => setTrendFilter(trendFilter === "subindo" ? "all" : "subindo")}>
          <TrendingUp size={14} /> {counts.subindo} subindo
        </button>
        <button className={"vivo-trend-chip vivo-trend-chip-down" + (trendFilter === "caindo" ? " is-active" : "")} onClick={() => setTrendFilter(trendFilter === "caindo" ? "all" : "caindo")}>
          <TrendingDown size={14} /> {counts.caindo} caindo
        </button>
        <button className={"vivo-trend-chip vivo-trend-chip-flat" + (trendFilter === "estavel" ? " is-active" : "")} onClick={() => setTrendFilter(trendFilter === "estavel" ? "all" : "estavel")}>
          <Minus size={14} /> {counts.estavel} estável
        </button>
      </div>
      <div className="vivo-toolbar">
        <select className="vivo-select" value={supplierFilter} onChange={(e) => setSupplierFilter(e.target.value)}>
          <option value="all">Todos os fornecedores</option>
          {suppliers.map((s) => <option key={s} value={s}>{s}</option>)}
        </select>
      </div>
      <div className="vivo-table-wrap vivo-card">
        <table className="vivo-table">
          <thead>
            <tr>
              <th>Item</th>
              <th style={{ width: 110, minWidth: 110, maxWidth: 110 }}>Fornecedor</th>
              <th className="mono">Código</th>
              <th className="num">Média /dia (atual)</th>
              <th className="num">Variação</th>
              <th>Tendência</th>
            </tr>
          </thead>
          <tbody>
            {pageItems.map((p) => (
              <tr key={p.codigo}>
                <ItemCell name={p.item} />
                <td className="vivo-td-supplier" title={p.fornecedor}>{p.fornecedor}</td>
                <td className="mono">{p.codigo}</td>
                <td className="num mono">{p.trend.lastAvg !== null ? p.trend.lastAvg.toFixed(2) : "—"}</td>
                <td className={"num mono" + (p.trend.deltaPct > 0 ? " vivo-trend-up" : p.trend.deltaPct < 0 ? " vivo-trend-down" : "")}>
                  {p.trend.deltaPct !== null ? `${p.trend.deltaPct > 0 ? "+" : ""}${p.trend.deltaPct.toFixed(0)}%` : "—"}
                </td>
                <td><TrendBadge status={p.trend.status} /></td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <PaginationControls page={page} setPage={setPage} totalPages={totalPages} totalCount={totalCount} />
    </div>
  );
}

function TrendBadge({ status }) {
  if (status === "subindo") return <span className="vivo-badge vivo-badge-up"><TrendingUp size={12} /> Subindo</span>;
  if (status === "caindo") return <span className="vivo-badge vivo-badge-down"><TrendingDown size={12} /> Caindo</span>;
  if (status === "estavel") return <span className="vivo-badge vivo-badge-flat"><Minus size={12} /> Estável</span>;
  return <span className="vivo-badge vivo-badge-muted">Sem dados</span>;
}

// Janela dos gráficos históricos: 6 meses
const CHART_WINDOW_DAYS = 180;

function buildCapitalSeries(products, supplierFilter, excessCodes, days = CHART_WINDOW_DAYS) {
  const now = Date.now();
  const cutoff = now - days * MS_PER_DAY;
  const productList = Object.values(products).filter((p) =>
    !p.inactive && excessCodes.has(p.codigo) && (supplierFilter === "all" || p.fornecedor === supplierFilter)
  );
  const byDay = {};
  for (const p of productList) {
    const custo = custoLiq(p);
    for (const snap of (p.salesHistory || [])) {
      if (snap.ts < cutoff) continue;
      const dk = dayKey(snap.ts);
      if (!byDay[dk]) byDay[dk] = { ts: snap.ts, items: {} };
      if (!byDay[dk].items[p.codigo] || snap.ts > byDay[dk].items[p.codigo].ts) {
        byDay[dk].items[p.codigo] = { ts: snap.ts, estoque: snap.estoque ?? 0, custo };
      }
      if (snap.ts > byDay[dk].ts) byDay[dk].ts = snap.ts;
    }
  }
  return Object.entries(byDay)
    .map(([dk, { ts, items }]) => ({ dk, ts, capital: Object.values(items).reduce((acc, i) => acc + (i.estoque * i.custo), 0) }))
    .sort((a, b) => a.ts - b.ts);
}

function buildTotalStockSeries(products, supplierFilter, days = CHART_WINDOW_DAYS) {
  const now = Date.now();
  const cutoff = now - days * MS_PER_DAY;
  const productList = Object.values(products).filter((p) => !p.inactive && (supplierFilter === "all" || p.fornecedor === supplierFilter));
  const byDay = {};
  for (const p of productList) {
    for (const snap of (p.salesHistory || [])) {
      if (snap.ts < cutoff) continue;
      // Usa custo do snapshot se disponível, senão usa o custo atual (fallback)
      const custo = snap.custoLiquido || snap.precoCusto || custoLiq(p);
      const dk = dayKey(snap.ts);
      if (!byDay[dk]) byDay[dk] = { ts: snap.ts, items: {} };
      if (!byDay[dk].items[p.codigo] || snap.ts > byDay[dk].items[p.codigo].ts) {
        byDay[dk].items[p.codigo] = { ts: snap.ts, estoque: snap.estoque ?? 0, custo };
      }
      if (snap.ts > byDay[dk].ts) byDay[dk].ts = snap.ts;
    }
  }
  return Object.entries(byDay)
    .map(([dk, { ts, items }]) => ({ dk, ts, capital: Object.values(items).reduce((acc, i) => acc + (i.estoque * i.custo), 0) }))
    .sort((a, b) => a.ts - b.ts);
}

function buildExcessStockSeries(products, supplierFilter, thresholdDays = 90, days = CHART_WINDOW_DAYS) {
  const now = Date.now();
  const cutoff = now - days * MS_PER_DAY;
  const productList = Object.values(products).filter((p) => !p.inactive && (supplierFilter === "all" || p.fornecedor === supplierFilter));
  const byDay = {};
  for (const p of productList) {
    for (const snap of (p.salesHistory || [])) {
      if (snap.ts < cutoff) continue;
      const custo = snap.custoLiquido || snap.precoCusto || custoLiq(p);
      const dk = dayKey(snap.ts);
      if (!byDay[dk]) byDay[dk] = { ts: snap.ts, items: {} };
      if (!byDay[dk].items[p.codigo] || snap.ts > byDay[dk].items[p.codigo].ts) {
        byDay[dk].items[p.codigo] = { ts: snap.ts, estoque: snap.estoque ?? 0, vendas30: snap.vendas30 ?? 0, custo };
      }
      if (snap.ts > byDay[dk].ts) byDay[dk].ts = snap.ts;
    }
  }
  return Object.entries(byDay)
    .map(([dk, { ts, items }]) => {
      const excess = Object.values(items).reduce((acc, i) => {
        const avgDay = (i.vendas30 || 0) / 30;
        const idealMax = avgDay * thresholdDays;
        const excessUnits = Math.max(0, i.estoque - idealMax);
        return acc + excessUnits * i.custo;
      }, 0);
      return { dk, ts, capital: excess };
    })
    .sort((a, b) => a.ts - b.ts);
}

function CapitalChart({ products, supplierFilter, excessCodes }) {
  const [hover, setHover] = useState(null);
  const svgRef = React.useRef(null);

  const series = useMemo(() => buildCapitalSeries(products, supplierFilter, excessCodes, CHART_WINDOW_DAYS), [products, supplierFilter, excessCodes]);

  if (series.length < 2) {
    return <div className="vivo-capital-chart vivo-capital-chart-empty"><span>Dados insuficientes para o gráfico</span></div>;
  }

  const W = 420, H = 72, PAD = { top: 8, right: 12, bottom: 20, left: 12 };
  const innerW = W - PAD.left - PAD.right;
  const innerH = H - PAD.top - PAD.bottom;
  const values = series.map((s) => s.capital);
  const minV = Math.min(...values);
  const maxV = Math.max(...values);
  const range = maxV - minV || 1;
  const last = series[series.length - 1];
  const first = series[0];
  const tsRange = last.ts - first.ts || 1;
  const toX = (ts) => PAD.left + ((ts - first.ts) / tsRange) * innerW;
  const toY = (v) => PAD.top + innerH - ((v - minV) / range) * innerH;
  const points = series.map((s) => `${toX(s.ts)},${toY(s.capital)}`).join(" ");
  const areaPoints = `${toX(first.ts)},${PAD.top + innerH} ${points} ${toX(last.ts)},${PAD.top + innerH}`;
  const delta = last.capital - first.capital;
  const deltaPct = first.capital > 0 ? (delta / first.capital) * 100 : 0;
  const trend = Math.abs(deltaPct) < 3 ? "flat" : delta > 0 ? "up" : "down";
  const trendColor = trend === "up" ? "var(--rust)" : trend === "down" ? "var(--olive-dark)" : "var(--ink-soft)";

  function handleMouseMove(e) {
    const svg = svgRef.current;
    if (!svg) return;
    const rect = svg.getBoundingClientRect();
    const vbX = (e.clientX - rect.left) * (W / rect.width);
    let closest = 0, minDist = Infinity;
    series.forEach((s, i) => { const dist = Math.abs(toX(s.ts) - vbX); if (dist < minDist) { minDist = dist; closest = i; } });
    setHover({ i: closest, x: toX(series[closest].ts), y: toY(series[closest].capital), capital: series[closest].capital, ts: series[closest].ts });
  }

  const tooltipLeft = hover ? toX(hover.ts) < PAD.left + innerW * 0.65 : false;
  const hoverDelta = hover && hover.i > 0 ? hover.capital - series[hover.i - 1].capital : null;
  const displayPoint = hover || { capital: last.capital, ts: last.ts, x: toX(last.ts), y: toY(last.capital) };

  return (
    <div className="vivo-capital-chart">
      <div className="vivo-capital-chart-header">
        <div>
          <span className="vivo-capital-chart-label">Capital imobilizado (excesso, custo líquido)</span>
          {supplierFilter !== "all" && <span className="vivo-capital-chart-supplier"> · {supplierFilter}</span>}
        </div>
        <div className="vivo-capital-chart-summary">
          {hover ? (
            <>
              <span style={{ fontWeight: 600, color: "var(--ink)" }}>{fmtCurrency(hover.capital)}</span>
              <span className="vivo-capital-chart-delta" style={{ color: "var(--ink-soft)" }}>
                {fmtDateShort(hover.ts)}
                {hoverDelta !== null && <span style={{ color: hoverDelta > 0 ? "var(--rust)" : "var(--olive-dark)", marginLeft: 6 }}>{hoverDelta > 0 ? "+" : ""}{fmtCurrency(hoverDelta)}</span>}
              </span>
            </>
          ) : (
            <>
              <span style={{ color: trendColor, fontWeight: 600 }}>{trend === "up" ? "▲" : trend === "down" ? "▼" : "●"} {fmtCurrency(last.capital)}</span>
              <span className="vivo-capital-chart-delta" style={{ color: trendColor }}>{deltaPct > 0 ? "+" : ""}{deltaPct.toFixed(1)}% desde {fmtDateShort(first.ts)}</span>
            </>
          )}
        </div>
      </div>
      <div style={{ position: "relative" }}>
        <svg ref={svgRef} viewBox={`0 0 ${W} ${H}`} className="vivo-capital-chart-svg" preserveAspectRatio="none" onMouseMove={handleMouseMove} onMouseLeave={() => setHover(null)} style={{ cursor: "crosshair" }}>
          <defs>
            <linearGradient id="capGrad" x1="0" y1="0" x2="0" y2="1">
              <stop offset="0%" stopColor={trendColor} stopOpacity="0.18" />
              <stop offset="100%" stopColor={trendColor} stopOpacity="0.02" />
            </linearGradient>
          </defs>
          <polygon points={areaPoints} fill="url(#capGrad)" />
          <polyline points={points} fill="none" stroke={trendColor} strokeWidth="1.8" strokeLinejoin="round" strokeLinecap="round" />
          {hover && <line x1={hover.x} y1={PAD.top} x2={hover.x} y2={PAD.top + innerH} stroke="var(--ink-soft)" strokeWidth="1" strokeDasharray="3,2" />}
          <circle cx={displayPoint.x} cy={displayPoint.y} r={hover ? 4 : 3} fill={hover ? "var(--ink)" : trendColor} stroke="var(--card)" strokeWidth="1.5" />
          <text x={toX(first.ts)} y={H - 4} fontSize="9" fill="var(--ink-soft)" textAnchor="start">{fmtDateShort(first.ts)}</text>
          <text x={toX(last.ts)} y={H - 4} fontSize="9" fill="var(--ink-soft)" textAnchor="end">{fmtDateShort(last.ts)}</text>
        </svg>
        {hover && (
          <div className="vivo-chart-tooltip" style={{ left: tooltipLeft ? `calc(${(hover.x / W) * 100}% + 8px)` : "auto", right: tooltipLeft ? "auto" : `calc(${((W - hover.x) / W) * 100}% + 8px)`, top: "4px" }}>
            <div className="vivo-chart-tooltip-date">{new Date(hover.ts).toLocaleDateString("pt-BR", { day: "2-digit", month: "short" })}</div>
            <div className="vivo-chart-tooltip-value">{fmtCurrency(hover.capital)}</div>
            {hoverDelta !== null && <div className="vivo-chart-tooltip-delta" style={{ color: hoverDelta > 0 ? "var(--rust)" : hoverDelta < 0 ? "var(--olive-dark)" : "var(--ink-soft)" }}>{hoverDelta > 0 ? "+" : ""}{fmtCurrency(hoverDelta)} vs anterior</div>}
          </div>
        )}
      </div>
    </div>
  );
}

function StockQualityTab({ products, persistProducts }) {
  const [search, setSearch] = useState("");
  const [supplierFilter, setSupplierFilter] = useState("all");
  const [sortBy, setSortBy] = useState("stockDays_desc");
  const [scrollWidth, setScrollWidth] = useState(0);
  const [selected, setSelected] = useState({});
  const topScrollRef = React.useRef(null);
  const tableWrapRef = React.useRef(null);

  const measureScrollWidth = useCallback(() => { if (tableWrapRef.current) setScrollWidth(tableWrapRef.current.scrollWidth); }, []);
  useEffect(() => { measureScrollWidth(); window.addEventListener("resize", measureScrollWidth); return () => window.removeEventListener("resize", measureScrollWidth); }, [measureScrollWidth]);
  function syncFromTop(e) { if (tableWrapRef.current) tableWrapRef.current.scrollLeft = e.target.scrollLeft; }
  function syncFromTable(e) { if (topScrollRef.current) topScrollRef.current.scrollLeft = e.target.scrollLeft; }

  const list = useMemo(() => Object.values(products).filter((p) => !p.inactive && !String(p.codigo || "").startsWith("__")), [products]);
  const computed = useMemo(() => list.map((p) => ({ ...p, quality: getStockQuality(p) })).filter((p) => p.quality.isExcess), [list]);
  const excessCodes = useMemo(() => new Set(computed.map((p) => p.codigo)), [computed]);
  const suppliers = useMemo(() => Array.from(new Set(computed.map((p) => p.fornecedor))).sort(), [computed]);
  const capitalBySupplier = useMemo(() => { const map = {}; for (const p of computed) map[p.fornecedor] = (map[p.fornecedor] || 0) + p.quality.capitalImobilizado; return map; }, [computed]);

  const filtered = useMemo(() => {
    let out = computed;
    if (supplierFilter !== "all") out = out.filter((p) => p.fornecedor === supplierFilter);
    if (search.trim()) { const q = search.toLowerCase(); out = out.filter((p) => p.item.toLowerCase().includes(q) || p.codigo.toLowerCase().includes(q)); }
    const sorted = [...out];
    if (sortBy === "stockDays_desc") sorted.sort((a, b) => b.quality.stockDays - a.quality.stockDays);
    else if (sortBy === "capital_desc") sorted.sort((a, b) => b.quality.capitalImobilizado - a.quality.capitalImobilizado);
    else if (sortBy === "sku_asc") sorted.sort((a, b) => String(a.codigo).localeCompare(String(b.codigo), "pt-BR", { numeric: true }));
    return sorted;
  }, [computed, supplierFilter, search, sortBy]);

  const { page, setPage, totalPages, pageItems, totalCount } = usePagination(filtered);
  useEffect(() => { const id = setTimeout(measureScrollWidth, 0); return () => clearTimeout(id); }, [pageItems, measureScrollWidth]);
  const totalCapital = filtered.reduce((acc, p) => acc + p.quality.capitalImobilizado, 0);

  async function updateClassification(codigo, field, value) {
    const next = { ...products };
    next[codigo] = { ...next[codigo], [field]: value === "" ? null : value };
    await persistProducts(next);
  }

  async function toggleMonitoring(codigo) {
    const next = { ...products };
    const p = next[codigo];
    const isOn = !!p.monitoringActive;
    if (isOn) {
      next[codigo] = { ...p, monitoringActive: false, monitoringStartedAt: null, monitoringStartV30: null };
    } else {
      next[codigo] = { ...p, monitoringActive: true, monitoringStartedAt: Date.now(), monitoringStartV30: p.vendas30 ?? null };
    }
    await persistProducts(next);
  }

  function toggleSelect(codigo) { setSelected((s) => ({ ...s, [codigo]: !s[codigo] })); }
  function selectAllVisible() { const next = { ...selected }; filtered.forEach((p) => { next[p.codigo] = true; }); setSelected(next); }
  function clearSelection() { setSelected({}); }
  const selectedCount = filtered.filter((p) => selected[p.codigo]).length;

  async function sendSelectedToMonitoring() {
    if (selectedCount === 0) return;
    const next = { ...products };
    const now = Date.now();
    for (const p of filtered) {
      if (!selected[p.codigo]) continue;
      const existing = next[p.codigo];
      if (existing.monitoringActive) continue;
      next[p.codigo] = { ...existing, monitoringActive: true, monitoringStartedAt: now, monitoringStartV30: existing.vendas30 ?? null };
    }
    await persistProducts(next);
    setSelected({});
  }

  if (list.length === 0) return <div className="vivo-page"><EmptyState icon={AlertTriangle} title="Nenhum produto importado" text="Importe relatórios para começar." /></div>;
  if (computed.length === 0) return <div className="vivo-page"><header className="vivo-page-head"><h1>Qualidade de Estoque</h1></header><EmptyState icon={CheckCircle2} title="Nenhum item em excesso" text="Bom sinal." /></div>;

  return (
    <div className="vivo-page">
      <header className="vivo-page-head">
        <h1>Qualidade de Estoque</h1>
        <p>Itens com mais de {STOCK_QUALITY_THRESHOLD_DAYS} dias de estoque. Capital imobilizado calculado pelo <strong>custo líquido</strong>.</p>
      </header>

      <div className="vivo-toolbar">
        <div className="vivo-search"><Search size={15} /><input placeholder="Buscar…" value={search} onChange={(e) => setSearch(e.target.value)} /></div>
        <select className="vivo-select" value={supplierFilter} onChange={(e) => setSupplierFilter(e.target.value)}>
          <option value="all">Todos os fornecedores</option>
          {suppliers.map((s) => <option key={s} value={s}>{s} — {fmtCurrency(capitalBySupplier[s])}</option>)}
        </select>
        <select className="vivo-select" value={sortBy} onChange={(e) => setSortBy(e.target.value)}>
          <option value="stockDays_desc">Tempo de estoque (maior)</option>
          <option value="sku_asc">SKU (A→Z)</option>
          <option value="capital_desc">Capital imobilizado (maior)</option>
        </select>
      </div>

      <div className="vivo-quality-summary">
        <span><strong>{filtered.length}</strong> itens em excesso</span>
        <span>•</span>
        <span>Capital imobilizado (custo líquido): <strong className="vivo-capital-danger">{fmtCurrency(totalCapital)}</strong></span>
      </div>

      <CapitalChart products={products} supplierFilter={supplierFilter} excessCodes={excessCodes} />

      <div className="vivo-action-row">
        <button className="vivo-btn vivo-btn-ghost" onClick={selectAllVisible}>Selecionar todos</button>
        <button className="vivo-btn vivo-btn-ghost" onClick={clearSelection}>Limpar</button>
        <div className="vivo-action-spacer" />
        <span className="vivo-action-summary">{selectedCount} selecionado(s)</span>
        <button className="vivo-btn vivo-btn-primary" onClick={sendSelectedToMonitoring} disabled={selectedCount === 0}>Enviar para Monitorados</button>
      </div>

      <div className="vivo-top-scrollbar" ref={topScrollRef} onScroll={syncFromTop}><div style={{ width: scrollWidth, height: 1 }} /></div>

      <div className="vivo-table-wrap vivo-table-wrap-sticky vivo-card" ref={tableWrapRef} onScroll={syncFromTable}>
        <table className="vivo-table vivo-table-quality vivo-table-compact">
          <thead>
            <tr>
              <th></th>
              <th>Item</th>
              <th style={{ width: 110, minWidth: 110, maxWidth: 110 }}>Fornecedor</th>
              <th className="mono">Código</th>
              <th className="num">Estoque</th>
              <th className="num">Vendas 30D</th>
              <th className="num">Custo Líq.</th>
              <th className="num">Capital Imob.</th>
              <th className="num">Tempo estoque</th>
              <th>Motivo</th>
              <th>Ação</th>
              <th>Margem MC</th>
              <th>Monitoramento</th>
            </tr>
          </thead>
          <tbody>
            {pageItems.map((p) => (
              <tr key={p.codigo} className={selected[p.codigo] ? "is-selected" : ""}>
                <td><input type="checkbox" checked={!!selected[p.codigo]} onChange={() => toggleSelect(p.codigo)} /></td>
                <ItemCell name={p.item} />
                <td className="vivo-td-supplier" title={p.fornecedor}>{p.fornecedor}</td>
                <td className="mono">{p.codigo}</td>
                <td className="num mono">{fmtNumber(p.estoque)}</td>
                <td className="num mono">{p.vendas30 ?? "—"}</td>
                <td className="num mono">{custoLiq(p) ? fmtCurrency(custoLiq(p)) : <span className="vivo-no-price">—</span>}</td>
                <td className="num mono vivo-capital-danger">{fmtCurrency(p.quality.capitalImobilizado)}</td>
                <td className="num mono vivo-stockdays">{p.quality.stockDays === Infinity ? "sem vendas" : `${Math.round(p.quality.stockDays)}d`}</td>
                <td>
                  <select className={"vivo-select-tag" + tagColorClass("reason", p.qualityReason)} value={p.qualityReason || ""} onChange={(e) => updateClassification(p.codigo, "qualityReason", e.target.value)}>
                    <option value="">—</option>
                    {QUALITY_REASON_TAGS.map((t) => <option key={t} value={t}>{t}</option>)}
                  </select>
                </td>
                <td>
                  <select className={"vivo-select-tag" + tagColorClass("situation", p.qualitySituation)} value={p.qualitySituation || ""} onChange={(e) => updateClassification(p.codigo, "qualitySituation", e.target.value)}>
                    <option value="">—</option>
                    {QUALITY_SITUATION_TAGS.map((t) => <option key={t} value={t}>{t}</option>)}
                  </select>
                </td>
                <td>
                  <select className={"vivo-select-tag" + tagColorClass("margin", p.qualityMargin)} value={p.qualityMargin ?? ""} onChange={(e) => updateClassification(p.codigo, "qualityMargin", e.target.value === "" ? "" : Number(e.target.value))}>
                    <option value="">—</option>
                    {QUALITY_MARGIN_OPTIONS.map((m) => <option key={m} value={m}>{m > 0 ? `+${m}` : m}%</option>)}
                  </select>
                </td>
                <td>
                  <button className={"vivo-toggle-btn" + (p.monitoringActive ? " is-on" : "")} onClick={() => toggleMonitoring(p.codigo)}>
                    {p.monitoringActive ? "Ativo" : "Ativar"}
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <PaginationControls page={page} setPage={setPage} totalPages={totalPages} totalCount={totalCount} />
    </div>
  );
}

function MonitoredTab({ products, persistProducts }) {
  const [supplierFilter, setSupplierFilter] = useState("all");
  const [selected, setSelected] = useState({});
  const [scrollWidth, setScrollWidth] = useState(0);
  const topScrollRef = React.useRef(null);
  const tableWrapRef = React.useRef(null);

  const measureScrollWidth = useCallback(() => { if (tableWrapRef.current) setScrollWidth(tableWrapRef.current.scrollWidth); }, []);
  useEffect(() => { measureScrollWidth(); window.addEventListener("resize", measureScrollWidth); return () => window.removeEventListener("resize", measureScrollWidth); }, [measureScrollWidth]);
  function syncFromTop(e) { if (tableWrapRef.current) tableWrapRef.current.scrollLeft = e.target.scrollLeft; }
  function syncFromTable(e) { if (topScrollRef.current) topScrollRef.current.scrollLeft = e.target.scrollLeft; }

  const list = useMemo(() => Object.values(products), [products]);
  const allMonitored = useMemo(() => list.filter((p) => p.monitoringActive).map((p) => ({ ...p, quality: getStockQuality(p), monitoring: getMonitoringStatus(p) })).sort((a, b) => (b.monitoringStartedAt || 0) - (a.monitoringStartedAt || 0)), [list]);
  const suppliers = useMemo(() => Array.from(new Set(allMonitored.map((p) => p.fornecedor))).sort(), [allMonitored]);
  const monitored = useMemo(() => supplierFilter === "all" ? allMonitored : allMonitored.filter((p) => p.fornecedor === supplierFilter), [allMonitored, supplierFilter]);
  const { page, setPage, totalPages, pageItems, totalCount } = usePagination(monitored);
  useEffect(() => { const id = setTimeout(measureScrollWidth, 0); return () => clearTimeout(id); }, [pageItems, measureScrollWidth]);

  function toggleSelect(codigo) { setSelected((s) => ({ ...s, [codigo]: !s[codigo] })); }
  function selectAllVisible() { const next = { ...selected }; monitored.forEach((p) => { next[p.codigo] = true; }); setSelected(next); }
  function clearSelection() { setSelected({}); }
  const selectedCount = monitored.filter((p) => selected[p.codigo]).length;

  async function deactivateMonitoring(codigo) {
    const next = { ...products };
    next[codigo] = { ...next[codigo], monitoringActive: false, monitoringStartedAt: null, monitoringStartV30: null };
    await persistProducts(next);
  }

  async function saveNotes(codigo, text) {
    const next = { ...products };
    next[codigo] = { ...next[codigo], monitoringNotes: text };
    await persistProducts(next);
  }

  async function deactivateSelected() {
    if (selectedCount === 0) return;
    const next = { ...products };
    for (const p of monitored) {
      if (!selected[p.codigo]) continue;
      next[p.codigo] = { ...next[p.codigo], monitoringActive: false, monitoringStartedAt: null, monitoringStartV30: null };
    }
    await persistProducts(next);
    setSelected({});
  }

  if (allMonitored.length === 0) return <div className="vivo-page"><header className="vivo-page-head"><h1>Monitorados</h1></header><EmptyState icon={AlertTriangle} title="Nenhum item em monitoramento" text='Ative o monitoramento na aba Qualidade de Estoque.' /></div>;

  return (
    <div className="vivo-page">
      <header className="vivo-page-head">
        <h1>Monitorados</h1>
        <p>{allMonitored.length} itens em acompanhamento.</p>
      </header>
      <div className="vivo-toolbar">
        <select className="vivo-select" value={supplierFilter} onChange={(e) => setSupplierFilter(e.target.value)}>
          <option value="all">Todas as marcas</option>
          {suppliers.map((s) => <option key={s} value={s}>{s}</option>)}
        </select>
      </div>
      <div className="vivo-action-row">
        <button className="vivo-btn vivo-btn-ghost" onClick={selectAllVisible}>Selecionar todos</button>
        <button className="vivo-btn vivo-btn-ghost" onClick={clearSelection}>Limpar</button>
        <div className="vivo-action-spacer" />
        <span className="vivo-action-summary">{selectedCount} selecionado(s)</span>
        <button className="vivo-btn vivo-btn-danger" onClick={deactivateSelected} disabled={selectedCount === 0}>Desativar monitoramento</button>
      </div>
      <div className="vivo-top-scrollbar" ref={topScrollRef} onScroll={syncFromTop}><div style={{ width: scrollWidth, height: 1 }} /></div>
      <div className="vivo-table-wrap vivo-table-wrap-sticky vivo-card" ref={tableWrapRef} onScroll={syncFromTable}>
        <table className="vivo-table vivo-table-compact">
          <thead>
            <tr>
              <th></th>
              <th>Item</th>
              <th style={{ width: 110, minWidth: 110, maxWidth: 110 }}>Fornecedor</th>
              <th className="mono">Código</th>
              <th className="num">Estoque</th>
              <th>Desde</th>
              <th className="num">Dias</th>
              <th className="num">V30D Início</th>
              <th className="num">V30D Atual</th>
              <th>Situação</th>
              <th>Observações</th>
              <th>Desativar</th>
            </tr>
          </thead>
          <tbody>
            {pageItems.map((p) => (
              <tr key={p.codigo} className={selected[p.codigo] ? "is-selected" : ""}>
                <td><input type="checkbox" checked={!!selected[p.codigo]} onChange={() => toggleSelect(p.codigo)} /></td>
                <ItemCell name={p.item} />
                <td className="vivo-td-supplier" title={p.fornecedor}>{p.fornecedor}</td>
                <td className="mono">{p.codigo}</td>
                <td className="num mono">{fmtNumber(p.estoque)}</td>
                <td className="mono">{p.monitoringStartedAt ? fmtDateShort(p.monitoringStartedAt) : "—"}</td>
                <td className="num mono">{p.monitoring.days !== null ? p.monitoring.days : "—"}</td>
                <td className="num mono">{p.monitoring.startV30 ?? "—"}</td>
                <td className="num mono">{p.monitoring.currentV30 ?? "—"}</td>
                <td><MonitoringStatusBadge status={p.monitoring.status} deltaPct={p.monitoring.deltaPct} /></td>
                <td><NotesField value={p.monitoringNotes || ""} onSave={(text) => saveNotes(p.codigo, text)} /></td>
                <td><button className="vivo-toggle-btn vivo-toggle-btn-off" onClick={() => deactivateMonitoring(p.codigo)}>Desativar</button></td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <PaginationControls page={page} setPage={setPage} totalPages={totalPages} totalCount={totalCount} />
    </div>
  );
}

function NotesField({ value, onSave }) {
  const [draft, setDraft] = useState(value);
  useEffect(() => { setDraft(value); }, [value]);
  function commit() { if (draft !== value) onSave(draft); }
  return (
    <input type="text" className="vivo-notes-input" placeholder="Observação…" value={draft}
      onChange={(e) => setDraft(e.target.value)} onBlur={commit}
      onKeyDown={(e) => { if (e.key === "Enter") { commit(); e.target.blur(); } }} />
  );
}

function MonitoringStatusBadge({ status, deltaPct }) {
  const pctLabel = deltaPct !== null && deltaPct !== undefined ? ` (${deltaPct > 0 ? "+" : ""}${deltaPct.toFixed(0)}%)` : "";
  if (status === "acelerando") return <span className="vivo-monitor-badge vivo-monitor-up"><TrendingUp size={13} /> Acelerando{pctLabel}</span>;
  if (status === "caindo") return <span className="vivo-monitor-badge vivo-monitor-down"><TrendingDown size={13} /> Caindo{pctLabel}</span>;
  if (status === "igual") return <span className="vivo-monitor-badge vivo-monitor-flat"><Minus size={13} /> Igual{pctLabel}</span>;
  return <span className="vivo-monitor-badge vivo-monitor-muted">Sem dados</span>;
}

function calcSupplierPurchase(products, fornecedor, days) {
  return Object.values(products)
    .filter((p) => !p.inactive && p.itemTag !== "inativo" && p.fornecedor === fornecedor)
    .reduce((acc, p) => {
      const avgDay = (p.vendas30 || 0) / 30;
      const idealStock = avgDay * days;
      const needed = Math.max(0, idealStock - (p.estoque || 0));
      return acc + needed * custoNota(p); // custo de nota para pedidos
    }, 0);
}

// Cor do MC %: ≤0% vermelho forte, 5% laranja, 10% verde-claro, ≥15% verde. Interpola entre os pontos.
function mcPctColor(pct) {
  if (pct === null || pct === undefined || !isFinite(pct)) return null;
  const v = pct * 100;
  const stops = [[0, 0], [5, 28], [10, 85], [15, 130]];
  let hue;
  if (v <= stops[0][0]) hue = 0;
  else if (v >= stops[stops.length - 1][0]) hue = 130;
  else {
    for (let i = 1; i < stops.length; i++) {
      const [x0, h0] = stops[i - 1], [x1, h1] = stops[i];
      if (v <= x1) { hue = h0 + (h1 - h0) * (v - x0) / (x1 - x0); break; }
    }
  }
  const forte = v <= 0;
  return { background: `hsl(${hue.toFixed(0)}, ${forte ? 78 : 65}%, ${forte ? 84 : 88}%)`, color: `hsl(${hue.toFixed(0)}, 70%, ${forte ? 30 : 26}%)`, fontWeight: 600 };
}

function GeneratedOrderTab({ generatedOrder, products, settings, persistProducts }) {
  const defaultDays = generatedOrder?.days || 30;
  const [skuDays, setSkuDays]   = useState({});
  const [drawerProduct, setDrawerProduct] = useState(null);
  const [showOrderSheet, setShowOrderSheet] = useState(false);
  useEffect(() => { setSkuDays({}); setShowOrderSheet(false); }, [generatedOrder]);
  const mc = useMcData();
  const mcRef = mcPickRefMonth(mc.data);

  async function saveCxMaster(codigo, value) {
    const val = value === "" ? null : Math.max(1, Number(value) || 1);
    const next = { ...products, [codigo]: { ...products[codigo], cxMaster: val } };
    await persistProducts(next);
  }

  if (!generatedOrder) return <div className="vivo-page"><EmptyState icon={ShoppingCart} title="Nenhum pedido gerado" text="Vá em Fornecedores, defina a cobertura e clique em Gerar Pedido." /></div>;

  const { fornecedor, ts } = generatedOrder;
  const mcMonth = mcRef.month;
  const mcItem = (codigo) => (mcMonth ? mcMonth.items[String(codigo).toUpperCase()] : null);

  const items = useMemo(() => {
    return Object.values(products)
      .filter((p) => !p.inactive && p.itemTag !== "inativo" && p.fornecedor === fornecedor)
      .map((p) => {
        const days    = skuDays[p.codigo] !== undefined ? skuDays[p.codigo] : defaultDays;
        const avgDay  = (p.vendas30 || 0) / 30;
        const rawNeeded = Math.max(0, avgDay * days - (p.estoque || 0));
        const needed  = p.cxMaster ? roundToCx(rawNeeded, p.cxMaster) : (rawNeeded > 0 ? Math.ceil(rawNeeded) : 0);
        const valorCompra = needed * custoNota(p);
        return { ...p, days, avgDay, rawNeeded, needed, valorCompra };
      })
      .sort((a, b) => b.valorCompra - a.valorCompra);
  }, [products, fornecedor, defaultDays, skuDays]);

  const totalPedido = items.reduce((acc, i) => acc + i.valorCompra, 0);
  const totalItensNecessidade = items.filter((i) => i.needed > 0).length;
  const semCusto = items.filter((i) => !custoNota(i));
  const semCustoNoPedido = semCusto.filter((i) => i.needed > 0).length;
  const comCustoWeley = items.filter((i) => custoNota(i) && i.custoFonte === "weley").length;

  function setDaysForSku(codigo, value) { setSkuDays((prev) => ({ ...prev, [codigo]: Math.max(1, Number(value) || 1) })); }

  // Itens que entram no pedido (quantidade > 0) — usados na tela "Gerar Pedido"
  const orderItems = items.filter((i) => i.needed > 0);

  function exportToExcel(list = items) {
    const total = list.reduce((acc, i) => acc + i.valorCompra, 0);
    const rows = list.map((p) => ({
      "Cód Fabricante":    p.codFabricante || "",
      "Item":              p.item,
      "Fornecedor":        p.fornecedor,
      "SKU":               p.codigo,
      "Unidades":   p.needed > 0 ? p.needed : 0,
      "Qt Caixas":         (p.cxMaster && p.needed > 0) ? p.needed / p.cxMaster : "",
      "Custo de Nota (R$)": custoNota(p),
      "Valor Compra (R$)":  Number(p.valorCompra.toFixed(2)),
    }));
    rows.push({
      "Cód Fabricante": "", "Item": "TOTAL", "Fornecedor": fornecedor, "SKU": "",
      "Unidades": "", "Qt Caixas": "",
      "Custo de Nota (R$)": "", "Valor Compra (R$)": Number(total.toFixed(2)),
    });
    const ws = XLSX.utils.json_to_sheet(rows);
    ws["!cols"] = [{ wch: 16 }, { wch: 40 }, { wch: 20 }, { wch: 14 }, { wch: 16 }, { wch: 12 }, { wch: 18 }, { wch: 18 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Pedido");
    XLSX.writeFile(wb, `pedido-${fornecedor.toLowerCase().replace(/\s+/g, "-")}-${new Date().toISOString().slice(0, 10)}.xlsx`);
  }

  return (
    <div className="vivo-page">
      <header className="vivo-page-head">
        <h1>Pedido Gerado — {fornecedor}</h1>
        <p>Gerado em {fmtDate(ts)}. Valores calculados pelo <strong>custo de nota</strong>. Cobertura padrão: <strong>{defaultDays} dias</strong> — ajuste por SKU abaixo.</p>
      </header>
      <div className="vivo-generated-order-summary">
        <div className="vivo-generated-order-total">
          <span>Valor total (custo de nota)</span>
          <strong>{fmtCurrency(totalPedido)}</strong>
        </div>
        <div className="vivo-generated-order-meta">
          <span>{items.length} itens · {totalItensNecessidade} precisam de reposição</span>
        </div>
        <button className="vivo-btn vivo-btn-primary" onClick={() => setShowOrderSheet(true)} disabled={orderItems.length === 0} style={{ marginLeft: "auto" }}
          title={orderItems.length === 0 ? "Nenhum item precisa de reposição" : undefined}>Gerar Pedido</button>
      </div>
      {semCusto.length > 0 && (
        <div className="vivo-alert vivo-alert-warning" style={{ marginBottom: 12 }}>
          <AlertTriangle size={16} />
          <span>
            <strong>{semCusto.length} item(ns) sem custo de nota</strong>
            {semCustoNoPedido > 0 ? ` — ${semCustoNoPedido} precisa(m) de reposição e não entra(m) no valor do pedido.` : "."}
            {" "}Cadastre na NOVA TABELA PRODUTOS 2.0 (aba da Natueu ou da Weley); a tabela é lida uma vez por dia ou pelo botão Sincronizar em Tabela de preços.
          </span>
        </div>
      )}
      {comCustoWeley > 0 && (
        <p className="vivo-settings-hint" style={{ margin: "0 0 10px" }}>
          {comCustoWeley} item(ns) usam o custo da tabela da Weley (coluna F), porque não têm custo na aba da Natueu — marcados com “W”.
        </p>
      )}
      <McBrandMonthCard fornecedor={fornecedor} settings={settings} capitalExcPct={brandExcessPct(products, fornecedor)} />
      <div className="vivo-table-wrap vivo-card">
        <table className="vivo-table vivo-table-compact">
          <thead>
            <tr>
              <th>Item</th>
              <th style={{ width: 70 }}>Tag</th>
              <th className="num" style={{ width: 58 }} title={`MC % do item em ${mcRef.label}. Vermelho: abaixo de 5% (0% ou menos, muito ruim). Verde: acima de 10% (15% ou mais, muito bom).`}>MC %</th>
              <th className="mono">SKU</th>
              <th className="num" style={{ width: 56 }}>Cx<br />Master</th>
              <th className="num" style={{ width: 56 }}>Estoque</th>
              <th className="num" style={{ width: 56 }}>Vendas<br />30D</th>
              <th className="num" style={{ width: 56 }}>Cob.<br />(dias)</th>
              <th className="num" style={{ width: 60 }}>Qtd.<br />Nec.</th>
              <th className="num">Custo<br />Nota</th>
              <th className="num">Valor<br />Compra</th>
              <th className="num" title={`MC total do item em ${mcRef.label}, somando todos os canais (planilha de MC)`}>MC R$<br />{mcRef.label}</th>
            </tr>
          </thead>
          <tbody>
            {items.map((p) => (
              <tr
                key={p.codigo}
                className={(p.needed === 0 ? "vivo-row-zero" : "") + (drawerProduct?.codigo === p.codigo ? " is-selected" : "")}
                style={{ cursor: "pointer" }}
                onClick={() => setDrawerProduct(drawerProduct?.codigo === p.codigo ? null : p)}
              >
                <ItemCell name={p.item} />
                <td style={{ width: 70 }} onClick={(e) => e.stopPropagation()}><ItemTagBadge tag={p.itemTag} /></td>
                {(() => {
                  const mi = mcItem(p.codigo);
                  const pct = mi && mi.fat ? mi.mc / mi.fat : null;
                  const cor = mcPctColor(pct);
                  if (!cor) return <td className="num mono" style={{ color: "#bbb" }}>—</td>;
                  return <td className="num mono"><span style={{ ...cor, display: "inline-block", minWidth: 44, padding: "1px 6px", borderRadius: 5, textAlign: "right" }}>{fmtPct(pct)}</span></td>;
                })()}
                <td className="mono">{p.codigo}</td>
                <td className="num" onClick={(e) => e.stopPropagation()}>
                  <input
                    type="number" min="1"
                    className={"vivo-input-mini" + (p.cxMaster ? " vivo-sku-days-custom" : "")}
                    placeholder="—"
                    value={p.cxMaster || ""}
                    onChange={(e) => saveCxMaster(p.codigo, e.target.value)}
                    style={{ width: 46, padding: "4px 5px" }}
                  />
                </td>
                <td className="num mono">{fmtNumber(p.estoque || 0)}</td>
                <td className="num mono">{p.vendas30 ?? "—"}</td>
                <td className="num" onClick={(e) => e.stopPropagation()}>
                  <input type="number" min="1" className={"vivo-input-mini" + (skuDays[p.codigo] !== undefined ? " vivo-sku-days-custom" : "")} value={p.days} onChange={(e) => setDaysForSku(p.codigo, e.target.value)} style={{ width: 46, padding: "4px 5px" }} />
                </td>
                <td className="num mono">
                  {p.needed > 0
                    ? <span title={p.cxMaster ? `Calculado: ${Math.ceil(p.rawNeeded)} un — arredondado para múltiplo de ${p.cxMaster}` : ""}>{fmtNumber(p.needed)}</span>
                    : "—"}
                </td>
                <td className="num mono">
                  {custoNota(p)
                    ? <>{p.custoFonte === "weley" && <span title="Custo da tabela da Weley (coluna F, Custo -Desc): SKU sem custo na aba da Natueu" style={{ fontSize: 9, fontWeight: 700, color: "var(--amber)", marginRight: 4 }}>W</span>}{fmtCurrency(custoNota(p))}</>
                    : <span className="vivo-below-min" title="Sem custo de nota na NOVA TABELA PRODUTOS 2.0">sem custo</span>}
                </td>
                <td className={"num mono" + (p.valorCompra > 0 ? " vivo-value-positive" : "")}>{p.needed > 0 && !custoNota(p) ? <span style={{ color: "#bbb" }}>—</span> : fmtCurrency(p.valorCompra)}</td>
                {(() => {
                  const mi = mcItem(p.codigo);
                  if (!mi) return <td className="num mono" style={{ color: "#bbb" }}>—</td>;
                  return <td className={"num mono" + (mi.mc < 0 ? " vivo-below-min" : "")}>{fmtCurrency(mi.mc)}</td>;
                })()}
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {drawerProduct && (
        <SkuDrawer
          product={drawerProduct}
          products={products}
          persistProducts={persistProducts}
          onClose={() => setDrawerProduct(null)}
        />
      )}

      {showOrderSheet && (
        <OrderSheet fornecedor={fornecedor} items={orderItems} onClose={() => setShowOrderSheet(false)} onExport={() => exportToExcel(orderItems)} />
      )}
    </div>
  );
}

// Desenha o pedido como imagem (PNG) — usado pelo botão "Copiar print".
// O nome do item quebra em até 3 linhas (o que diferencia os produtos costuma estar no fim).
function drawOrderCanvas(fornecedor, items, total) {
  const S = 2; // resolução dobrada para a imagem ficar nítida
  const PAD = 24, TITLE_H = 56, HEAD_H = 30, LINE_H = 15, CELL_PAD = 6, MIN_ROW = 26, MAX_LINES = 3;
  const cols = [
    { key: "codFab", label: "Cód. Fabricante", w: 120 },
    { key: "item",   label: "Item",            w: 380, wrap: true },
    { key: "sku",    label: "SKU",             w: 90 },
    { key: "un",     label: "Unidades",        w: 80,  right: true },
    { key: "cx",     label: "Caixas",          w: 64,  right: true },
    { key: "custo",  label: "Custo nota",      w: 100, right: true },
    { key: "valor",  label: "Valor",           w: 110, right: true },
  ];
  const font = (size, weight = 400) => `${weight} ${size}px -apple-system, "Segoe UI", Roboto, Arial, sans-serif`;
  const tableW = cols.reduce((acc, c) => acc + c.w, 0);
  const W = tableW + PAD * 2;

  // Medição antes de dimensionar o canvas (redimensionar apaga o conteúdo)
  const measure = document.createElement("canvas").getContext("2d");
  measure.font = font(12);
  const fit = (ctx, text, w) => {
    let t = String(text ?? "");
    if (ctx.measureText(t).width <= w) return t;
    while (t.length > 1 && ctx.measureText(t + "…").width > w) t = t.slice(0, -1);
    return t + "…";
  };
  const wrap = (ctx, text, w) => {
    const words = String(text ?? "").split(/\s+/).filter(Boolean);
    const lines = [];
    let cur = "";
    for (const word of words) {
      const next = cur ? cur + " " + word : word;
      if (ctx.measureText(next).width <= w || !cur) cur = next;
      else { lines.push(cur); cur = word; }
    }
    if (cur) lines.push(cur);
    if (lines.length > MAX_LINES) {
      const rest = lines.slice(MAX_LINES - 1).join(" ");
      lines.length = MAX_LINES - 1;
      lines.push(fit(ctx, rest, w));
    }
    return lines.map((l) => fit(ctx, l, w));
  };

  const rows = items.map((p) => {
    const values = {
      codFab: p.codFabricante || "", item: p.item, sku: p.codigo,
      un: fmtNumber(p.needed), cx: p.cxMaster ? fmtNumber(p.needed / p.cxMaster) : "",
      custo: fmtCurrency(custoNota(p)), valor: fmtCurrency(p.valorCompra),
    };
    const itemLines = wrap(measure, values.item, cols[1].w - 16);
    return { values, itemLines, h: Math.max(MIN_ROW, itemLines.length * LINE_H + CELL_PAD * 2) };
  });
  const H = PAD + TITLE_H + HEAD_H + rows.reduce((acc, r) => acc + r.h, 0) + MIN_ROW + PAD;

  const canvas = document.createElement("canvas");
  canvas.width = W * S; canvas.height = H * S;
  const ctx = canvas.getContext("2d");
  ctx.scale(S, S);
  ctx.fillStyle = "#ffffff"; ctx.fillRect(0, 0, W, H);

  ctx.fillStyle = "#2b2620"; ctx.font = font(18, 700); ctx.textBaseline = "alphabetic";
  ctx.fillText(`Pedido de compra — ${fornecedor}`, PAD, PAD + 18);
  ctx.fillStyle = "#6b6358"; ctx.font = font(12.5);
  ctx.fillText(`${new Date().toLocaleDateString("pt-BR")} · ${items.length} itens · Total ${fmtCurrency(total)} (custo de nota)`, PAD, PAD + 40);

  const drawRow = (y, h, values, { bold = false, bg = null, itemLines = null } = {}) => {
    if (bg) { ctx.fillStyle = bg; ctx.fillRect(PAD, y, tableW, h); }
    ctx.font = font(12, bold ? 700 : 400); ctx.fillStyle = "#2b2620"; ctx.textBaseline = "middle";
    let x = PAD;
    for (const c of cols) {
      if (c.wrap && itemLines) {
        ctx.textAlign = "left";
        const top = y + (h - itemLines.length * LINE_H) / 2 + LINE_H / 2;
        itemLines.forEach((line, i) => ctx.fillText(line, x + 8, top + i * LINE_H));
      } else {
        const t = fit(ctx, values[c.key] ?? "", c.w - 16);
        ctx.textAlign = c.right ? "right" : "left";
        ctx.fillText(t, c.right ? x + c.w - 8 : x + 8, y + h / 2);
      }
      x += c.w;
    }
    ctx.textAlign = "left";
    ctx.strokeStyle = "#e6ddc9"; ctx.lineWidth = 1;
    ctx.beginPath(); ctx.moveTo(PAD, y + h + 0.5); ctx.lineTo(PAD + tableW, y + h + 0.5); ctx.stroke();
  };

  let y = PAD + TITLE_H;
  drawRow(y, HEAD_H, Object.fromEntries(cols.map((c) => [c.key, c.label])), { bold: true, bg: "#f3efe6" });
  y += HEAD_H;
  for (const r of rows) { drawRow(y, r.h, r.values, { itemLines: r.itemLines }); y += r.h; }
  drawRow(y, MIN_ROW, { item: "TOTAL", valor: fmtCurrency(total) }, { bold: true, bg: "#faf7f0" });
  return canvas;
}

// Tela "Gerar Pedido": só os itens com quantidade, pronta para enviar ao fornecedor
function OrderSheet({ fornecedor, items, onClose, onExport }) {
  const [copyState, setCopyState] = useState(null); // null | "copiando" | "ok" | "baixado" | erro
  const total = items.reduce((acc, i) => acc + i.valorCompra, 0);

  useEffect(() => {
    const onKey = (e) => { if (e.key === "Escape") onClose(); };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [onClose]);

  async function copyPrint() {
    setCopyState("copiando");
    const canvas = drawOrderCanvas(fornecedor, items, total);
    const blob = await new Promise((resolve) => canvas.toBlob(resolve, "image/png"));
    try {
      if (!navigator.clipboard || typeof ClipboardItem === "undefined") throw new Error("sem suporte");
      await navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]);
      setCopyState("ok");
    } catch (e) {
      // Navegador sem permissão para copiar imagem: baixa o PNG
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url; a.download = `pedido-${fornecedor.toLowerCase().replace(/\s+/g, "-")}-${new Date().toISOString().slice(0, 10)}.png`;
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      setCopyState("baixado");
    }
    setTimeout(() => setCopyState(null), 3500);
  }

  return (
    <div className="vivo-order-sheet-backdrop" onClick={onClose}>
      <div className="vivo-order-sheet vivo-card" onClick={(e) => e.stopPropagation()} role="dialog" aria-label={`Pedido de compra — ${fornecedor}`}>
        <div className="vivo-order-sheet-head">
          <div>
            <h2>Pedido de compra — {fornecedor}</h2>
            <p>{new Date().toLocaleDateString("pt-BR")} · {items.length} itens · Total <strong>{fmtCurrency(total)}</strong> (custo de nota)</p>
          </div>
          <div className="vivo-order-sheet-actions">
            {copyState === "ok" && <span className="vivo-order-sheet-msg">Imagem copiada — é só colar (Ctrl+V)</span>}
            {copyState === "baixado" && <span className="vivo-order-sheet-msg">O navegador não deixou copiar; a imagem foi baixada</span>}
            <button className="vivo-btn vivo-btn-primary" onClick={copyPrint} disabled={copyState === "copiando"}>{copyState === "copiando" ? "Gerando…" : "Copiar print"}</button>
            <button className="vivo-btn vivo-btn-secondary" onClick={onExport}>Exportar Excel</button>
            <button className="vivo-btn vivo-btn-ghost" onClick={onClose} title="Fechar (Esc)">Fechar</button>
          </div>
        </div>
        <div className="vivo-table-wrap">
          <table className="vivo-table vivo-table-compact">
            <thead>
              <tr>
                <th>Cód. Fabricante</th>
                <th>Item</th>
                <th className="mono">SKU</th>
                <th className="num">Unidades</th>
                <th className="num">Caixas</th>
                <th className="num">Custo nota</th>
                <th className="num">Valor</th>
              </tr>
            </thead>
            <tbody>
              {items.map((p) => (
                <tr key={p.codigo}>
                  <td className="mono">{p.codFabricante || "—"}</td>
                  <td>{p.item}</td>
                  <td className="mono">{p.codigo}</td>
                  <td className="num mono">{fmtNumber(p.needed)}</td>
                  <td className="num mono">{p.cxMaster ? fmtNumber(p.needed / p.cxMaster) : "—"}</td>
                  <td className="num mono">{fmtCurrency(custoNota(p))}</td>
                  <td className="num mono">{fmtCurrency(p.valorCompra)}</td>
                </tr>
              ))}
              <tr className="vivo-order-sheet-total">
                <td></td><td>TOTAL</td><td></td><td></td><td></td><td></td>
                <td className="num mono">{fmtCurrency(total)}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

// ====================== INDICADORES — REEMBOLSO LV ======================
// Dados vêm de /api/reembolsos (função no Vercel que lê a lista "Reembolso" do ClickUp,
// só tarefas com Canal de Venda = Loja Virtual). Reembolso feito = tarefa concluída,
// com a data de conclusão; tarefas abertas são pendentes.
function useApiData(url) {
  const [state, setState] = useState({ loading: true, data: null, error: null });
  const load = useCallback((force) => {
    setState((st) => ({ ...st, loading: true, error: null }));
    apiFetch(url, force ? { cache: "no-store" } : undefined)
      .then(async (r) => {
        const j = await r.json().catch(() => ({}));
        if (!r.ok) throw new Error(j.error || `Erro ${r.status}`);
        return j;
      })
      .then((data) => setState({ loading: false, data, error: null }))
      .catch((e) => setState({ loading: false, data: null, error: String(e.message || e) }));
  }, [url]);
  useEffect(() => { load(false); }, [load]);
  return { ...state, reload: () => load(true) };
}

function monthKeyOf(ts) {
  const d = new Date(ts);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
}

// Tag com a cor da opção no ClickUp (fundo claro, texto escuro)
function ClickupTag({ opt }) {
  if (!opt) return <span style={{ color: "#bbb" }}>—</span>;
  const c = opt.color || "#87909e";
  return <span className="vivo-cu-tag" style={{ background: c + "22", borderColor: c + "66" }}><i style={{ background: c }} />{opt.name}</span>;
}

// Barras horizontais simples (lista de categorias do mês)
function BreakdownBars({ rows, format }) {
  const max = Math.max(...rows.map((r) => r.value), 0) || 1;
  if (!rows.length) return <div className="vivo-mc-note" style={{ marginTop: 0 }}>Nada no mês.</div>;
  return (
    <div className="vivo-breakdown">
      {rows.map((r) => (
        <div key={r.label} className="vivo-breakdown-row">
          <span className="vivo-breakdown-label" title={r.label}>{r.label}</span>
          <span className="vivo-breakdown-track"><i style={{ width: `${(r.value / max) * 100}%`, background: r.color || "var(--olive-dark)" }} /></span>
          <span className="vivo-breakdown-value">{format(r.value)}</span>
        </div>
      ))}
    </div>
  );
}

// Valor reembolsado e prejuízo, mês a mês (mesma unidade: um eixo só, barras lado a lado)
const REEMB_COLORS = { reembolso: "#2a78d6", prejuizo: "#eb6834" };
function ReembolsoMonthlyChart({ series }) {
  const [wrapRef, width] = useElementWidth();
  const [hover, setHover] = useState(null);
  const W = Math.max(width, 280), H = 170, T = 12, B = 8;
  const PAD = { left: 64, right: 16 };
  const n = series.length;
  const band = n ? (W - PAD.left - PAD.right) / n : 1;
  const cx = (i) => PAD.left + i * band + band / 2;
  const max = Math.max(1, ...series.map((s) => Math.max(s.reembolso, s.prejuizo))) * 1.1;
  const y = (v) => T + (H - T - B) * (1 - v / max);
  const bw = Math.max(6, Math.min(22, band * 0.28));
  const bar = (xc, v) => {
    const x0 = xc - bw / 2, x1 = xc + bw / 2, y0 = y(0), y1 = y(v), r = Math.min(4, Math.abs(y0 - y1), bw / 2);
    if (y0 - y1 < 0.5) return "";
    return `M${x0},${y0} L${x0},${y1 + r} Q${x0},${y1} ${x0 + r},${y1} L${x1 - r},${y1} Q${x1},${y1} ${x1},${y1 + r} L${x1},${y0} Z`;
  };
  function onMove(e) {
    const rect = e.currentTarget.getBoundingClientRect();
    const i = Math.floor((e.clientX - rect.left - PAD.left) / band);
    setHover(i >= 0 && i < n ? i : null);
  }
  const h = hover !== null ? series[hover] : null;
  const tipLeft = hover !== null && cx(hover) < W * 0.6;
  return (
    <div>
      <div className="vivo-dual-legend">
        <span><i style={{ background: REEMB_COLORS.reembolso, height: 8, width: 10 }} />Valor reembolsado</span>
        <span><i style={{ background: REEMB_COLORS.prejuizo, height: 8, width: 10 }} />Prejuízo (frete + produto)</span>
      </div>
      <div ref={wrapRef} className="vivo-mc-panels" onMouseMove={onMove} onMouseLeave={() => setHover(null)}>
        {width > 0 && (<>
          <svg width={W} height={H} style={{ display: "block" }}>
            {hover !== null && <rect x={PAD.left + hover * band} y={0} width={band} height={H} fill="var(--ink)" opacity="0.045" />}
            {[1, 0.5].map((t) => (
              <g key={t}>
                <line x1={PAD.left} x2={W - PAD.right} y1={y(t * max / 1.1)} y2={y(t * max / 1.1)} stroke="var(--line)" strokeDasharray="3,3" />
                <text x={PAD.left - 8} y={y(t * max / 1.1) + 3} fontSize="10" fill="var(--ink-soft)" textAnchor="end">{fmtCompactBRL(t * max / 1.1)}</text>
              </g>
            ))}
            <line x1={PAD.left} x2={W - PAD.right} y1={y(0)} y2={y(0)} stroke="var(--ink-soft)" strokeWidth="1" opacity="0.5" />
            <text x={PAD.left - 8} y={y(0) + 3} fontSize="10" fill="var(--ink-soft)" textAnchor="end">0</text>
            {series.map((s, i) => (
              <g key={s.key}>
                <path d={bar(cx(i) - bw / 2 - 1, s.reembolso)} fill={REEMB_COLORS.reembolso} />
                <path d={bar(cx(i) + bw / 2 + 1, s.prejuizo)} fill={REEMB_COLORS.prejuizo} />
              </g>
            ))}
          </svg>
          <svg width={W} height={20} style={{ display: "block" }}>
            {series.map((s, i) => (
              <text key={s.key} x={cx(i)} y={13} fontSize="10" fill={hover === i || s.selected ? "var(--ink)" : "var(--ink-soft)"} fontWeight={hover === i || s.selected ? 600 : 400} textAnchor="middle">{s.label}</text>
            ))}
          </svg>
          {h && (
            <div className="vivo-chart-tooltip" style={{ top: 10, left: tipLeft ? cx(hover) + band / 2 + 6 : "auto", right: tipLeft ? "auto" : W - cx(hover) + band / 2 + 6 }}>
              <div className="vivo-chart-tooltip-date">{h.fullLabel}</div>
              <div className="vivo-mc-tip-row"><span>Reembolsos</span><b>{h.count}</b></div>
              <div className="vivo-mc-tip-row"><span>Valor reembolsado</span><b>{fmtCurrency(h.reembolso)}</b></div>
              <div className="vivo-mc-tip-row"><span>Prejuízo</span><b>{fmtCurrency(h.prejuizo)}</b></div>
            </div>
          )}
        </>)}
      </div>
    </div>
  );
}

// ===== Boletos (Banco Inter) para pedidos do Mercos =====
// A rota /api/boletos busca o pedido no Aton, calcula as parcelas e registra no Inter.
// Tudo é recalculado no servidor; aqui o usuário só confere e confirma.
async function boletosCall(acao, params = {}) {
  const r = await apiFetch("/api/boletos", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ acao, ...params }),
  });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(j.error || `Erro ${r.status}`);
  return j;
}

const fmtDataIso = (iso) => (iso ? iso.slice(0, 10).split("-").reverse().join("/") : "—");
const fmtDoc = (d) => {
  const s = String(d || "");
  if (s.length === 14) return s.replace(/^(\d{2})(\d{3})(\d{3})(\d{4})(\d{2})$/, "$1.$2.$3/$4-$5");
  if (s.length === 11) return s.replace(/^(\d{3})(\d{3})(\d{3})(\d{2})$/, "$1.$2.$3-$4");
  return s || "—";
};
const SITUACAO_BOLETO = {
  A_RECEBER: ["A receber", "vivo-badge-warn"],
  ATRASADO: ["Atrasado", "vivo-badge-danger"],
  RECEBIDO: ["Pago", "vivo-badge-ok"],
  MARCADO_RECEBIDO: ["Marcado como pago", "vivo-badge-ok"],
  CANCELADO: ["Cancelado", "vivo-badge-muted"],
  EXPIRADO: ["Expirado", "vivo-badge-muted"],
  EM_PROCESSAMENTO: ["Processando", "vivo-badge-flat"],
};
function SituacaoBoleto({ situacao, status }) {
  if (status === "emitindo") return <span className="vivo-badge vivo-badge-flat">Emitindo…</span>;
  if (status === "erro") return <span className="vivo-badge vivo-badge-danger">Erro</span>;
  if (status === "cancelado") return <span className="vivo-badge vivo-badge-muted">Cancelado</span>;
  const [label, cls] = SITUACAO_BOLETO[situacao] || [situacao || "Emitido", "vivo-badge-flat"];
  return <span className={"vivo-badge " + cls}>{label}</span>;
}

function baixarPdf(base64, nome) {
  const bin = atob(base64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  const url = URL.createObjectURL(new Blob([bytes], { type: "application/pdf" }));
  const a = document.createElement("a");
  a.href = url; a.download = nome; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

// ----- Pedidos do Mercos sem boleto -----
// Os pedidos do Mercos chegam junto com a leitura de vendas do Aton (sincronização de 6 em 6 h) e
// também quando a tela de Boletos é aberta (pedidos de hoje e de ontem). Ficam em vivo:mercos.
const MERCOS_JANELA_DIAS = 30;      // pedidos mais antigos que isso saem da lista
const MERCOS_GUARDA_DIAS = 45;      // e são apagados depois disso
const MERCOS_RELEITURA_MS = 10 * 60000; // ao abrir a tela, relê hoje/ontem se a última leitura tem mais de 10 min
const MERCOS_PRIMEIRA_DIAS = 7;     // primeira vez: lê os últimos 7 dias

function mercosVazio() { return { pedidos: {}, descartados: {}, lidoEm: {} }; }

// Junta pedidos novos ao que está salvo (lendo antes, para não apagar o que outra aba gravou).
// Uma mesclagem por vez: a sincronização e a tela de Boletos podem gravar ao mesmo tempo.
let _mercosFila = Promise.resolve();
function mercosMesclar(novos, diasLidos = [], mudar = null) {
  const vez = _mercosFila.then(() => mercosMesclarAgora(novos, diasLidos, mudar));
  _mercosFila = vez.catch(() => {});
  return vez;
}
async function mercosMesclarAgora(novos, diasLidos, mudar) {
  const st = { ...mercosVazio(), ...((await storageGet(K_MERCOS, null)) || {}) };
  const pedidos = { ...st.pedidos };
  for (const p of novos) {
    const ant = pedidos[p.pedido];
    pedidos[p.pedido] = ant ? { ...ant, ...p, ...(ant.nota && !p.nota ? { nota: ant.nota, emissao: ant.emissao } : {}) } : p;
  }
  const limite = dayKey(Date.now() - MERCOS_GUARDA_DIAS * 86400000);
  for (const [k, p] of Object.entries(pedidos)) if (p.data && p.data < limite) delete pedidos[k];
  const lidoEm = { ...st.lidoEm };
  for (const d of diasLidos) lidoEm[d] = Date.now();
  for (const d of Object.keys(lidoEm)) if (d < limite) delete lidoEm[d];
  let next = { ...st, pedidos, lidoEm };
  if (mudar) next = mudar(next);
  await storageSet(K_MERCOS, next);
  return next;
}

// Lê do Aton os pedidos de alguns dias (todas as páginas) e devolve só os do Mercos.
// Uma página por chamada, até 3 ao mesmo tempo: a 1ª página de cada dia diz quantas faltam.
const MERCOS_PARALELO = 3;
async function mercosLerDias(dias, onProgress) {
  const achados = [];
  const fila = dias.map((d) => ({ d, pagina: 1 }));
  let feitas = 0, previstas = dias.length, emAndamento = 0;
  await new Promise((resolve, reject) => {
    let falhou = false;
    const proxima = () => {
      if (falhou) return;
      if (!fila.length && emAndamento === 0) return resolve();
      while (fila.length && emAndamento < MERCOS_PARALELO) {
        const t = fila.shift();
        emAndamento++;
        atonCall("pedidos", { dia: t.d.br, pagina: t.pagina, paginas: 1 })
          .then((r) => {
            achados.push(...(r.mercos || []));
            if (t.pagina === 1) {
              const paginas = Math.ceil((r.total || 0) / 50);
              for (let p = 2; p <= paginas; p++) { fila.push({ d: t.d, pagina: p }); previstas++; }
            }
            feitas++;
            onProgress(feitas / previstas);
            emAndamento--;
            proxima();
          })
          .catch((e) => { falhou = true; reject(e); });
      }
    };
    proxima();
  });
  return achados;
}

// Lê os pedidos novos do Mercos (ontem/hoje; na primeira vez, 7 dias) e devolve a lista salva atualizada.
// Usado pela lista de boletos pendentes e pela tela de Rotas.
async function mercosAtualizar(forcar, setLendo, setSt) {
  let base = { ...mercosVazio(), ...((await storageGet(K_MERCOS, null)) || {}) };
  setSt(base);
  const hoje = new Date();
  const dia = (n) => { const d = new Date(hoje.getFullYear(), hoje.getMonth(), hoje.getDate() - n); return { key: dayKey(d), br: atonDiaBr(d) }; };
  const primeira = Object.keys(base.lidoEm).length === 0;
  const inicioHoje = new Date(hoje.getFullYear(), hoje.getMonth(), hoje.getDate()).getTime();
  const ontem = dia(1), hojeD = dia(0);
  const dias = primeira
    ? Array.from({ length: MERCOS_PRIMEIRA_DIAS + 1 }, (_, i) => dia(i))
    : [
        // ontem: só se ainda não foi lido depois da meia-noite (aí já está completo)
        ...(!base.lidoEm[ontem.key] || base.lidoEm[ontem.key] < inicioHoje ? [ontem] : []),
        // hoje: ao clicar em "atualizar agora" ou se a última leitura tem mais de 10 min
        ...(forcar || !base.lidoEm[hojeD.key] || Date.now() - base.lidoEm[hojeD.key] > MERCOS_RELEITURA_MS ? [hojeD] : []),
      ];
  if (dias.length) {
    const rotulo = dias.length === 1 ? (dias[0].key === dayKey(hoje) ? "hoje" : "ontem") : dias.length === 2 ? "ontem e hoje" : `últimos ${dias.length} dias`;
    setLendo(`Lendo pedidos do Aton (${rotulo})… 0%`);
    const achados = await mercosLerDias(dias, (f) => setLendo(`Lendo pedidos do Aton (${rotulo})… ${Math.round(f * 100)}%`));
    base = await mercosMesclar(achados, dias.map((d) => d.key));
    setSt(base);
  }
  return base;
}

function PendentesMercos({ onGerar, atualizarSinal }) {
  const [st, setSt] = useState(null);
  const [checagem, setChecagem] = useState(null); // { boletosInter, pedidosVivora, em }
  const [lendo, setLendo] = useState(null);       // texto de progresso
  const [erro, setErro] = useState(null);
  const [verDescartados, setVerDescartados] = useState(false);
  const rodando = React.useRef(false);

  // Pergunta ao servidor quem já tem boleto e atualiza os pedidos que estavam sem nota
  const checar = useCallback(async (base) => {
    const limite = dayKey(Date.now() - MERCOS_JANELA_DIAS * 86400000);
    const semNota = Object.values(base.pedidos)
      .filter((p) => !p.nota && p.data >= limite && !/CANCEL/i.test(p.status || "") && !base.descartados[p.pedido])
      .map((p) => p.pedido);
    const j = await boletosCall("pendentes", { semNota });
    let atual = base;
    if (j.atualizados.length) { atual = await mercosMesclar(j.atualizados); setSt(atual); }
    setChecagem({ boletosInter: j.boletosInter, pedidosVivora: new Set(j.pedidosVivora), em: Date.now() });
    return atual;
  }, []);

  const atualizar = useCallback(async (forcar) => {
    if (rodando.current) return;
    rodando.current = true;
    setErro(null);
    try {
      const base = await mercosAtualizar(forcar, setLendo, setSt);
      setLendo("Conferindo boletos no Inter…");
      await checar(base);
    } catch (e) {
      setErro(String(e.message || e));
    } finally {
      setLendo(null);
      rodando.current = false;
    }
  }, [checar]);

  useEffect(() => { atualizar(false); }, [atualizar]);
  // depois de emitir um boleto, só reconfere (sem reler o Aton)
  useEffect(() => { if (atualizarSinal && st) checar(st).catch((e) => setErro(String(e.message || e))); }, [atualizarSinal]); // eslint-disable-line react-hooks/exhaustive-deps

  const descartar = async (p, voltar = false) => {
    if (!voltar && !window.confirm(`O pedido ${p.pedido} (${p.cliente}) não gera boleto (cartão, Pix ou outro)?\n\nEle sai da lista de pendentes.`)) return;
    try {
      const next = await mercosMesclar([], [], (s) => {
        const descartados = { ...s.descartados };
        if (voltar) delete descartados[p.pedido]; else descartados[p.pedido] = Date.now();
        return { ...s, descartados };
      });
      setSt(next);
    } catch (e) { window.alert("Não foi possível salvar: " + e.message); }
  };

  const limite = dayKey(Date.now() - MERCOS_JANELA_DIAS * 86400000);
  const todos = st ? Object.values(st.pedidos).filter((p) => p.data >= limite && !/CANCEL/i.test(p.status || "")) : [];
  const temBoleto = (p) => checagem && ((p.nota && checagem.boletosInter[p.nota]) || checagem.pedidosVivora.has(p.pedido));
  const pend = checagem ? todos.filter((p) => !temBoleto(p) && !st.descartados[p.pedido]) : [];
  const descartados = st ? todos.filter((p) => st.descartados[p.pedido] && !temBoleto(p)) : [];
  const comBoleto = checagem ? todos.filter(temBoleto).length : 0;
  const lista = (verDescartados ? descartados : pend).sort((a, b) => (b.data || "").localeCompare(a.data || "") || b.pedido - a.pedido);
  const ultima = st && Object.values(st.lidoEm).length ? Math.max(...Object.values(st.lidoEm)) : null;

  return (
    <div className="vivo-card" style={{ padding: 18, marginBottom: 20 }}>
      <div style={{ display: "flex", gap: 12, alignItems: "baseline", flexWrap: "wrap", marginBottom: 10 }}>
        <div className="vivo-capital-chart-label">{verDescartados ? "Pedidos Mercos marcados como “não gera boleto”" : "Pedidos Mercos sem boleto"}</div>
        {checagem && !verDescartados && <span className="vivo-mc-note" style={{ margin: 0 }}>{pend.length} pendente{pend.length === 1 ? "" : "s"} · {comBoleto} já com boleto · últimos {MERCOS_JANELA_DIAS} dias</span>}
        <span style={{ flex: 1 }} />
        {lendo ? <span className="vivo-mc-note" style={{ margin: 0 }}>{lendo}</span> : (
          <span className="vivo-mc-note" style={{ margin: 0 }}>
            {ultima && <>Lido às {new Date(ultima).toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" })} · </>}
            <a href="#" onClick={(e) => { e.preventDefault(); atualizar(true); }}>atualizar agora</a>
            {(descartados.length > 0 || verDescartados) && <> · <a href="#" onClick={(e) => { e.preventDefault(); setVerDescartados(!verDescartados); }}>{verDescartados ? "voltar aos pendentes" : `não geram boleto (${descartados.length})`}</a></>}
          </span>
        )}
      </div>
      {erro && <div className="vivo-mc-note vivo-mc-error">Não foi possível atualizar a lista: {erro}</div>}
      {!checagem && !erro && <div className="vivo-mc-note">Carregando pedidos do Mercos…</div>}
      {checagem && lista.length === 0 && <div className="vivo-mc-note">{verDescartados ? "Nenhum pedido marcado." : "Nenhum pedido do Mercos sem boleto. ✅"}</div>}
      {checagem && lista.length > 0 && (
        <table className="vivo-table vivo-table-compact">
          <thead><tr><th className="num">Data</th><th className="mono">Pedido</th><th>Mercos</th><th>Cliente</th><th>Nota</th><th className="num">Valor</th><th></th></tr></thead>
          <tbody>
            {lista.map((p) => (
              <tr key={p.pedido}>
                <td className="num">{fmtDataIso(p.data)}</td>
                <td className="mono">{p.pedido}</td>
                <td>{p.mercos ? `nº ${p.mercos}` : "—"}</td>
                <td>{p.cliente}</td>
                <td>{p.nota ? `${p.nota} · ${fmtDataIso(p.emissao)}` : <span className="vivo-badge vivo-badge-flat">aguardando nota</span>}</td>
                <td className="num">{fmtCurrency(p.total)}</td>
                <td style={{ whiteSpace: "nowrap" }}>
                  {verDescartados ? (
                    <button className="vivo-btn vivo-btn-ghost" style={{ padding: "2px 8px", fontSize: 11 }} onClick={() => descartar(p, true)}>Voltar para pendentes</button>
                  ) : (<>
                    <button className="vivo-btn vivo-btn-primary" style={{ padding: "2px 10px", fontSize: 11 }} disabled={!p.nota} title={p.nota ? "" : "O pedido ainda não tem nota fiscal"} onClick={() => onGerar(p.pedido)}>Gerar boleto</button>
                    <button className="vivo-btn vivo-btn-ghost" style={{ padding: "2px 8px", fontSize: 11, marginLeft: 4 }} onClick={() => descartar(p)}>Não gera boleto</button>
                  </>)}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      )}
    </div>
  );
}

function BoletosTab() {
  const [numero, setNumero] = useState("");
  const [buscando, setBuscando] = useState(false);
  const [pedido, setPedido] = useState(null);
  const [erro, setErro] = useState(null);
  const [condicao, setCondicao] = useState("");
  const [simulacao, setSimulacao] = useState(null);
  const [calculando, setCalculando] = useState(false);
  const [emitindo, setEmitindo] = useState(false);
  const [resultado, setResultado] = useState(null);
  const [lista, setLista] = useState({ loading: true, boletos: [], erro: null, aviso: null });
  const [acaoLinha, setAcaoLinha] = useState(null); // id do boleto com PDF/cancelamento em andamento

  const carregarLista = useCallback(() => {
    setLista((s) => ({ ...s, loading: true, erro: null }));
    boletosCall("listar")
      .then((j) => setLista({ loading: false, boletos: j.boletos || [], erro: null, aviso: j.avisoInter || null }))
      .catch((e) => setLista({ loading: false, boletos: [], erro: e.message, aviso: null }));
  }, []);
  useEffect(() => { carregarLista(); }, [carregarLista]);

  const [sinalPendentes, setSinalPendentes] = useState(0);
  const buscaRef = React.useRef(null);

  const buscar = async (e, direto) => {
    if (e) e.preventDefault();
    const n = String(direto || numero).replace(/\D/g, "");
    if (!n) return;
    setBuscando(true); setErro(null); setPedido(null); setCondicao(""); setSimulacao(null); setResultado(null);
    let p = null;
    try { p = await boletosCall("pedido", { pedido: n }); setPedido(p); }
    catch (err) { setErro(err.message); }
    finally { setBuscando(false); }
    // Nota com duplicatas: os boletos seguem a nota, já mostra as parcelas
    if (p && p.condicaoNota && !p.bloqueios.length) escolherCondicao(p.condicaoNota, p);
  };

  const escolherCondicao = async (c, ped = pedido) => {
    setCondicao(c); setSimulacao(null); setResultado(null); setErro(null);
    if (!c || !ped) return;
    setCalculando(true);
    try { setSimulacao(await boletosCall("parcelas", { pedido: ped.pedido, condicao: c })); }
    catch (err) { setErro(err.message); }
    finally { setCalculando(false); }
  };

  const emitir = async () => {
    if (!simulacao || emitindo) return;
    const ps = simulacao.parcelas;
    const resumo = ps.map((p) => `• Parcela ${p.parcela}: ${fmtCurrency(p.valor)} vence ${fmtDataIso(p.vencimento)}`).join("\n");
    if (!window.confirm(`Emitir ${ps.length} boleto${ps.length > 1 ? "s" : ""} no Inter para ${pedido.pagador.nome}?\n\n${resumo}\n\nTotal ${fmtCurrency(simulacao.total)}`)) return;
    setEmitindo(true); setErro(null);
    try {
      const j = await boletosCall("emitir", { pedido: pedido.pedido, condicao, esperado: ps.map((p) => ({ valor: p.valor, vencimento: p.vencimento })) });
      setResultado(j.resultado);
    } catch (err) { setErro(err.message); }
    finally { setEmitindo(false); carregarLista(); setSinalPendentes((x) => x + 1); }
  };

  const pdf = async (b) => {
    setAcaoLinha(b.id);
    try { const j = await boletosCall("pdf", { id: b.id }); baixarPdf(j.pdf, j.nome); }
    catch (err) { window.alert("Não foi possível baixar o PDF: " + err.message); }
    finally { setAcaoLinha(null); }
  };

  const cancelar = async (b) => {
    const motivo = window.prompt(`Cancelar o boleto ${b.seu_numero} (${fmtCurrency(Number(b.valor))}, ${b.pagador_nome}) no Inter?\n\nMotivo:`, "Cancelado pelo Vívora");
    if (motivo === null) return;
    setAcaoLinha(b.id);
    try { await boletosCall("cancelar", { id: b.id, motivo }); carregarLista(); setSinalPendentes((x) => x + 1); }
    catch (err) { window.alert("Não foi possível cancelar: " + err.message); }
    finally { setAcaoLinha(null); }
  };

  const ex = pedido && pedido.existentes;
  const temBloqueio = pedido && pedido.bloqueios.length > 0;
  const emitidoOk = resultado && resultado.every((r) => r.ok);

  return (
    <div className="vivo-page">
      <header className="vivo-page-head">
        <h1>Boletos</h1>
        <p>Emite boletos no Banco Inter para pedidos do Aton vindos do Mercos (vendas a prazo). Se a nota trouxer as duplicatas, os boletos seguem a nota; senão, vencimento = emissão da nota + dias da condição. Cartão e Pix não geram boleto.</p>
      </header>

      <PendentesMercos
        atualizarSinal={sinalPendentes}
        onGerar={(n) => {
          setNumero(String(n));
          buscar(null, n);
          if (buscaRef.current) buscaRef.current.scrollIntoView({ behavior: "smooth", block: "start" });
        }}
      />

      <div className="vivo-card" style={{ padding: 18, marginBottom: 20 }} ref={buscaRef}>
        <form onSubmit={buscar} style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
          <div className="vivo-search" style={{ minWidth: 260 }}>
            <Search size={15} />
            <input placeholder="Nº do pedido no Aton" value={numero} onChange={(e) => setNumero(e.target.value)} inputMode="numeric" autoFocus />
          </div>
          <button type="submit" className="vivo-btn vivo-btn-primary" disabled={buscando || !numero.trim()}>{buscando ? "Buscando…" : "Buscar pedido"}</button>
        </form>

        {erro && <div className="vivo-mc-note vivo-mc-error" style={{ marginTop: 12 }}>{erro}</div>}

        {pedido && (
          <div style={{ marginTop: 16 }}>
            <div className="vivo-boleto-dados">
              <div><span>Pedido Aton</span><strong>{pedido.pedido}</strong></div>
              <div><span>Origem</span><strong>{pedido.origem || "—"}{pedido.pedidoMercos ? ` nº ${pedido.pedidoMercos}` : ""}</strong></div>
              <div><span>Cliente</span><strong>{pedido.pagador.nome || "—"}</strong><em>{fmtDoc(pedido.pagador.doc)} · {pedido.pagador.cidade}/{pedido.pagador.uf}</em></div>
              <div><span>Nota fiscal</span><strong>{pedido.nota ? `${pedido.nota.numero}${pedido.nota.serie ? "-" + pedido.nota.serie : ""}` : "—"}</strong><em>{pedido.nota ? `emitida em ${fmtDataIso(pedido.nota.emissao)}` : "sem nota"}</em></div>
              <div><span>Valor a cobrar</span><strong>{fmtCurrency(pedido.total)}</strong>{pedido.totalNota != null && <em>valor da nota</em>}</div>
            </div>

            {pedido.bloqueios.map((b) => <div key={b} className="vivo-mc-note vivo-mc-error" style={{ marginTop: 8 }}>⛔ {b}</div>)}
            {pedido.avisos.map((a) => <div key={a} className="vivo-mc-note" style={{ marginTop: 8, color: "#7a4a10" }}>⚠️ {a}</div>)}

            {ex && (ex.noInter.length > 0 || ex.doVivora.length > 0) && (
              <div style={{ marginTop: 12 }}>
                <div className="vivo-capital-chart-label" style={{ marginBottom: 6 }}>Boletos que já existem para esta nota</div>
                <table className="vivo-table vivo-table-compact">
                  <thead><tr><th>Seu número</th><th>Onde</th><th className="num">Vencimento</th><th className="num">Valor</th><th>Situação</th></tr></thead>
                  <tbody>
                    {ex.noInter.map((c) => (
                      <tr key={c.codigo}><td className="mono">{c.seuNumero}</td><td>Inter</td><td className="num">{fmtDataIso(c.vencimento)}</td><td className="num">{fmtCurrency(c.valor)}</td><td><SituacaoBoleto situacao={c.situacao} /></td></tr>
                    ))}
                    {ex.doVivora.filter((x) => !x.inter_codigo).map((x) => (
                      <tr key={"v" + x.id}><td className="mono">{x.seu_numero}</td><td>Vívora</td><td className="num">{fmtDataIso(x.vencimento)}</td><td className="num">{fmtCurrency(Number(x.valor))}</td><td><SituacaoBoleto status={x.status} /></td></tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}

            {!temBloqueio && !emitidoOk && (
              <div style={{ marginTop: 16, display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
                <label className="vivo-period-select">
                  Condição:
                  <select className="vivo-select" value={condicao} onChange={(e) => escolherCondicao(e.target.value)} disabled={emitindo}>
                    {!pedido.condicaoNota && <option value="">Escolha a condição do pedido…</option>}
                    {pedido.condicoes.map((c) => <option key={c} value={c}>{c}</option>)}
                  </select>
                </label>
                {calculando && <span className="vivo-mc-note" style={{ margin: 0 }}>Calculando…</span>}
                {pedido.condicaoNota && <span className="vivo-mc-note" style={{ margin: 0 }}>A nota já traz as duplicatas: os boletos seguem os vencimentos e valores da nota.</span>}
              </div>
            )}

            {simulacao && !emitidoOk && (
              <div style={{ marginTop: 12 }}>
                <table className="vivo-table vivo-table-compact">
                  <thead><tr><th>Parcela</th><th>Seu número</th><th className="num">Dias</th><th className="num">Vencimento</th><th className="num">Valor</th></tr></thead>
                  <tbody>
                    {simulacao.parcelas.map((p) => (
                      <tr key={p.parcela}><td>{p.parcela}/{simulacao.parcelas.length}</td><td className="mono">{p.seuNumero}</td><td className="num">{p.dias}</td><td className="num">{fmtDataIso(p.vencimento)}</td><td className="num">{fmtCurrency(p.valor)}</td></tr>
                    ))}
                  </tbody>
                </table>
                <div style={{ marginTop: 12, display: "flex", gap: 12, alignItems: "center" }}>
                  <button className="vivo-btn vivo-btn-primary" onClick={emitir} disabled={emitindo}>
                    {emitindo ? "Emitindo no Inter…" : `Emitir ${simulacao.parcelas.length > 1 ? simulacao.parcelas.length + " boletos" : "boleto"} no Inter`}
                  </button>
                  <span className="vivo-mc-note" style={{ margin: 0 }}>Multa 2% e juros 2% ao mês, iguais aos boletos manuais.</span>
                </div>
              </div>
            )}

            {resultado && (
              <div style={{ marginTop: 12 }}>
                {resultado.map((r) => (
                  <div key={r.parcela} className={"vivo-mc-note" + (r.ok ? "" : " vivo-mc-error")} style={{ marginTop: 4, color: r.ok ? "#3c6b2a" : undefined }}>
                    {r.ok ? `✅ Parcela ${r.parcela} emitida no Inter.` : `⛔ Parcela ${r.parcela}: ${r.erro}`}
                  </div>
                ))}
                {emitidoOk && <div className="vivo-mc-note" style={{ marginTop: 6 }}>Baixe o PDF na lista abaixo para enviar ao cliente.</div>}
              </div>
            )}
          </div>
        )}
      </div>

      <div className="vivo-toolbar" style={{ marginBottom: 8, display: "flex", gap: 12, alignItems: "center" }}>
        <div className="vivo-capital-chart-label">Emitidos pelo Vívora</div>
        <a href="#" className="vivo-mc-note" style={{ margin: 0 }} onClick={(e) => { e.preventDefault(); carregarLista(); }}>{lista.loading ? "atualizando…" : "atualizar"}</a>
      </div>
      {lista.erro && <div className="vivo-mc-note vivo-mc-error">Não foi possível carregar os boletos: {lista.erro}</div>}
      {lista.aviso && <div className="vivo-mc-note" style={{ color: "#7a4a10" }}>⚠️ {lista.aviso}</div>}
      {!lista.erro && !lista.loading && lista.boletos.length === 0 && <div className="vivo-mc-note">Nenhum boleto emitido pelo Vívora ainda.</div>}
      {lista.boletos.length > 0 && (
        <div className="vivo-table-wrap vivo-card">
          <table className="vivo-table vivo-table-compact">
            <thead>
              <tr>
                <th className="num">Emitido</th><th className="mono">Pedido</th><th className="mono">Seu número</th><th>Cliente</th>
                <th>Condição</th><th className="num">Vencimento</th><th className="num">Valor</th><th>Situação</th><th></th>
              </tr>
            </thead>
            <tbody>
              {lista.boletos.map((b) => (
                <tr key={b.id} title={b.erro || ""}>
                  <td className="num">{fmtDataIso(b.criado_em)}</td>
                  <td className="mono">{b.pedido}</td>
                  <td className="mono">{b.seu_numero}</td>
                  <td>{b.pagador_nome}</td>
                  <td>{b.condicao} · {b.parcela}/{b.parcelas}</td>
                  <td className="num">{fmtDataIso(b.vencimento)}</td>
                  <td className="num">{fmtCurrency(Number(b.valor))}</td>
                  <td><SituacaoBoleto situacao={b.situacao} status={b.status} /></td>
                  <td style={{ whiteSpace: "nowrap" }}>
                    {b.inter_codigo && b.status !== "cancelado" && (<>
                      <button className="vivo-btn vivo-btn-ghost" style={{ padding: "2px 8px", fontSize: 11 }} disabled={acaoLinha === b.id} onClick={() => pdf(b)}>PDF</button>
                      {(b.situacao === "A_RECEBER" || b.situacao === "ATRASADO") && (
                        <button className="vivo-btn vivo-btn-ghost" style={{ padding: "2px 8px", fontSize: 11, marginLeft: 4 }} disabled={acaoLinha === b.id} onClick={() => cancelar(b)}>Cancelar</button>
                      )}
                    </>)}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

// ===== Rotas de entrega própria (pedidos do Mercos) =====
// O servidor (/api/rotas) busca os endereços nas notas, escolhe a ordem de MENOS KM saindo da base
// e voltando, e devolve o trajeto e o mapa. Aqui ficam a seleção, o resultado para imprimir
// (comprovante para pagar o motorista por km) e as rotas salvas (vivo:rotas).
const ROTAS_BASE_PADRAO = "Rua Divino das Laranjeiras, 61, São Paulo - SP, 04154-050";
const ROTAS_VALOR_KM_PADRAO = 2;
const ROTAS_MAX_PARADAS = 24;
const ROTAS_LINK_PARADAS = 9; // paradas por link do Google Maps (o celular não aceita muitas)
const TIPOS_ENTREGA = [
  { value: "", label: "Entrega própria" },
  { value: "transportadora", label: "Transportadora" },
  { value: "retira", label: "Cliente retira" },
  { value: "entregue", label: "Já entregue" },
];

// frete[pedido] = { paga: "cif" | "fob", valor (transportadora), e um retrato do pedido para o relatório }
function rotasVazio() { return { config: { base: ROTAS_BASE_PADRAO, valorKm: ROTAS_VALOR_KM_PADRAO }, tipos: {}, frete: {}, rotas: [] }; }
const retratoPedido = (p) => ({ data: p.data, cliente: p.cliente, total: p.total, bairro: p.bairro || "", cidade: p.cidade || "" });

// Lê, muda e grava vivo:rotas — uma alteração por vez
let _rotasFila = Promise.resolve();
function rotasMudar(fn) {
  const vez = _rotasFila.then(async () => {
    const st = { ...rotasVazio(), ...((await storageGet(K_ROTAS, null)) || {}) };
    const next = fn(st);
    await storageSet(K_ROTAS, next);
    return next;
  });
  _rotasFila = vez.catch(() => {});
  return vez;
}

async function rotasCall(acao, params = {}) {
  const r = await apiFetch("/api/rotas", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ acao, ...params }) });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) throw new Error(j.error || `Erro ${r.status}`);
  return j;
}

const fmtKm = (m) => `${(m / 1000).toLocaleString("pt-BR", { minimumFractionDigits: 1, maximumFractionDigits: 1 })} km`;
const fmtDuracao = (s) => { const h = Math.floor(s / 3600), m = Math.round((s % 3600) / 60); return h ? `${h}h${String(m).padStart(2, "0")}` : `${m} min`; };
const grandeSP = (p) => !p.cep || p.cep.startsWith("0"); // CEPs 01000-000 a 09999-999 = capital e Grande SP

// Links do Google Maps com a rota na ordem calculada (divididos em partes de até 9 paradas)
function linksGoogleMaps(rota) {
  const pts = [rota.base, ...rota.paradas, rota.base].map((p) => `${p.lat},${p.lng}`);
  const links = [];
  for (let i = 0; i < pts.length - 1; i += ROTAS_LINK_PARADAS + 1) {
    const trecho = pts.slice(i, i + ROTAS_LINK_PARADAS + 2);
    const q = new URLSearchParams({ api: "1", origin: trecho[0], destination: trecho[trecho.length - 1], travelmode: "driving" });
    if (trecho.length > 2) q.set("waypoints", trecho.slice(1, -1).join("|"));
    links.push(`https://www.google.com/maps/dir/?${q}`);
  }
  return links;
}

// Custo de cada entrega: custo da rota dividido na proporção da distância base ↔ cliente.
// Em centavos, com as sobras distribuídas para a soma bater exatamente com o total.
// Paradas FOB (o cliente paga o frete) ficam fora do rateio: peso zero.
function ratearCusto(total, paradas) {
  const totalC = Math.round(total * 100);
  const cif = paradas.map((p) => !p.fob);
  const nCif = cif.filter(Boolean).length;
  if (!nCif) return paradas.map(() => 0);
  const pesos = paradas.map((p, i) => (cif[i] ? Math.max(0, p.distBase || 0) : 0));
  const soma = pesos.reduce((x, y) => x + y, 0);
  const brutos = paradas.map((_, i) => (!cif[i] ? 0 : soma > 0 ? (totalC * pesos[i]) / soma : totalC / nCif));
  const base = brutos.map(Math.floor);
  let falta = totalC - base.reduce((x, y) => x + y, 0);
  const ordem = brutos.map((v, i) => [v - Math.floor(v), i]).filter(([, i]) => cif[i]).sort((x, y) => y[0] - x[0]);
  for (let k = 0; falta > 0; k++, falta--) base[ordem[k % ordem.length][1]]++;
  return base.map((c) => c / 100);
}

// Custo da rota = km × R$/km + pedágios (rotas antigas não têm pedágio calculado)
function custoDaRota(rota, valorKm) { return Math.round(((rota.metros / 1000) * valorKm + (rota.pedagio || 0)) * 100) / 100; }
// Texto curto do pedágio de um trecho (só para rotas calculadas com pedágio)
function textoPedagio(rota, t) { return rota.pedagio == null || !t ? null : t.pedagio > 0 ? `com pedágio ${fmtCurrency(t.pedagio)}` : "sem pedágio"; }

function textoWhatsApp(rota) {
  const linhas = [`*Rota ${fmtDataIso(rota.data)}* — ${rota.paradas.length} parada${rota.paradas.length > 1 ? "s" : ""} — ${fmtKm(rota.metros)}`, ""];
  rota.paradas.forEach((p) => {
    const tp = textoPedagio(rota, p);
    linhas.push(`${p.rotulo}. ${p.cliente} (pedido ${p.pedido})`, `   ${p.endereco}`, ...(tp ? [`   Caminho até aqui: ${tp}`] : []));
  });
  const tv = textoPedagio(rota, rota.volta);
  linhas.push("", `Volta para a base${tv ? ` (${tv})` : ""}.`);
  if (rota.pedagio != null) {
    const todos = [...rota.paradas, rota.volta];
    linhas.push(todos.every((t) => !(t.pedagio > 0)) ? "No Google Maps, ative *Evitar pedágios*." : "Nos trechos *sem pedágio*, ative *Evitar pedágios* no Google Maps.");
  }
  linhas.push("", ...linksGoogleMaps(rota).map((l, i, a) => (a.length > 1 ? `Mapa parte ${i + 1}: ${l}` : `Mapa: ${l}`)));
  return linhas.join("\n");
}

function RotaResultado({ rota, valorKm, onFechar, fechada, fechando, frete }) {
  const custo = custoDaRota(rota, valorKm);
  const temPedagio = rota.pedagio != null;
  const custoKm = Math.round((rota.metros / 1000) * valorKm * 100) / 100;
  // rota fechada guarda o FOB de cada parada; rota nova usa o que está marcado na lista
  const ehFob = (p) => (p.paga ? p.paga === "fob" : !!(frete && frete[p.pedido] && frete[p.pedido].paga === "fob"));
  const rateio = ratearCusto(custo, rota.paradas.map((p) => ({ ...p, fob: ehFob(p) })));
  const nFob = rota.paradas.filter(ehFob).length;
  const links = linksGoogleMaps(rota);
  const copiar = async () => {
    try { await navigator.clipboard.writeText(textoWhatsApp(rota)); window.alert("Texto copiado. Cole no WhatsApp do motorista."); }
    catch (e) { window.prompt("Copie o texto:", textoWhatsApp(rota)); }
  };
  return (
    <div className="vivo-card vivo-rota-print" style={{ padding: 18, marginBottom: 20 }}>
      <div style={{ display: "flex", gap: 12, alignItems: "baseline", flexWrap: "wrap", marginBottom: 12 }}>
        <h2 className="vivo-rota-titulo">Rota de entrega — {fmtDataIso(rota.data)}</h2>
        <span style={{ flex: 1 }} />
        <span className="vivo-no-print" style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
          <button className="vivo-btn vivo-btn-ghost" onClick={() => window.print()}>Imprimir</button>
          {links.map((l, i) => <a key={l} className="vivo-btn vivo-btn-ghost" href={l} target="_blank" rel="noreferrer">Abrir no Google Maps{links.length > 1 ? ` (${i + 1}/${links.length})` : ""}</a>)}
          <button className="vivo-btn vivo-btn-ghost" onClick={copiar}>Copiar para WhatsApp</button>
          {onFechar && !fechada && <button className="vivo-btn vivo-btn-primary" onClick={onFechar} disabled={fechando}>{fechando ? "Fechando…" : "Fechar rota"}</button>}
          {fechada && <span className="vivo-badge vivo-badge-ok" style={{ alignSelf: "center" }}>Rota fechada</span>}
        </span>
      </div>

      <div className="vivo-rota-resumo">
        <div><span>Distância total</span><strong>{fmtKm(rota.metros)}</strong></div>
        <div><span>Valor por km</span><strong>{fmtCurrency(valorKm)}</strong></div>
        {temPedagio && <div><span>Motorista (km)</span><strong>{fmtCurrency(custoKm)}</strong></div>}
        {temPedagio && <div><span>Pedágios</span><strong>{fmtCurrency(rota.pedagio)}</strong></div>}
        <div><span>Custo da rota</span><strong>{fmtCurrency(custo)}</strong></div>
        <div><span>Paradas</span><strong>{rota.paradas.length}</strong></div>
        <div><span>Tempo estimado</span><strong>{fmtDuracao(rota.segundos)}</strong><em>sem trânsito, sem paradas</em></div>
      </div>

      {rota.mapa && <img className="vivo-rota-mapa" src={`data:image/png;base64,${rota.mapa}`} alt="Mapa da rota" />}

      <div style={{ overflowX: "auto", marginTop: 12 }}>
      <table className="vivo-table vivo-table-compact">
        <thead><tr><th>#</th><th className="mono">Pedido</th><th>Cliente</th><th>Endereço</th><th className="num">Trecho</th><th className="num">Dist. da base</th><th className="num">Custo da entrega</th></tr></thead>
        <tbody>
          <tr><td><strong>B</strong></td><td colSpan={3}>Saída da base — {rota.base.texto}</td><td className="num">—</td><td></td><td></td></tr>
          {rota.paradas.map((p, i) => (
            <tr key={p.pedido}>
              <td><strong>{p.rotulo}</strong></td>
              <td className="mono">{p.pedido}</td>
              <td style={{ whiteSpace: "normal", minWidth: 140 }}>{p.cliente}</td>
              <td style={{ whiteSpace: "normal", minWidth: 220 }}>{p.endereco}{p.avisos && p.avisos.length > 0 && <div className="vivo-no-print" style={{ color: "#7a4a10", fontSize: 11 }}>⚠️ {p.avisos.join("; ")}: confira no mapa</div>}</td>
              <td className="num">{fmtKm(p.metros)}{textoPedagio(rota, p) && <div style={{ fontSize: 11, color: p.pedagio > 0 ? "#7a4a10" : "#8a8272" }}>{textoPedagio(rota, p)}</div>}</td>
              <td className="num">{p.distBase != null ? fmtKm(p.distBase) : "—"}</td>
              <td className="num">{ehFob(p) ? <span className="vivo-badge vivo-badge-muted">FOB · cliente paga</span> : fmtCurrency(p.custo != null ? p.custo : rateio[i])}</td>
            </tr>
          ))}
          <tr><td><strong>B</strong></td><td colSpan={3}>Volta para a base</td><td className="num">{fmtKm(rota.volta.metros)}{textoPedagio(rota, rota.volta) && <div style={{ fontSize: 11, color: rota.volta.pedagio > 0 ? "#7a4a10" : "#8a8272" }}>{textoPedagio(rota, rota.volta)}</div>}</td><td></td><td></td></tr>
          <tr><td colSpan={4} style={{ textAlign: "right" }}><strong>Total</strong></td><td className="num"><strong>{fmtKm(rota.metros)}</strong>{temPedagio && rota.pedagio > 0 && <div style={{ fontSize: 11 }}>+ {fmtCurrency(rota.pedagio)} pedágio</div>}</td><td></td><td className="num"><strong>{fmtCurrency(custo)}</strong></td></tr>
        </tbody>
      </table>
      </div>
      <div className="vivo-mc-note" style={{ marginTop: 8 }}>
        {temPedagio
          ? <>Ordem das paradas e caminho de cada trecho escolhidos pelo menor gasto (km × valor do km + pedágio), comparando o caminho com e sem pedágio. Distâncias e pedágios (carro de passeio) estimados pelo Google Maps, sem trânsito.
            {" "}Custo = {fmtKm(rota.metros)} × {fmtCurrency(valorKm)} = {fmtCurrency(custoKm)}{rota.pedagio > 0 ? ` + ${fmtCurrency(rota.pedagio)} de pedágio = ${fmtCurrency(custo)}` : ""}.</>
          : <>Ordem calculada para a menor distância saindo da base e voltando. Distâncias de carro calculadas pelo Google Maps (sem trânsito).
            {" "}Custo = {fmtKm(rota.metros)} × {fmtCurrency(valorKm)} = {fmtCurrency(custo)}.</>} Custo de cada entrega = custo da rota dividido na proporção da distância de carro da base até o cliente (média de ida e volta){nFob > 0 ? `, só entre as paradas CIF (${nFob} parada${nFob > 1 ? "s" : ""} FOB fora do rateio)` : ""}.
      </div>
    </div>
  );
}

// Endereço da lista: mostra ~15 caracteres e abre o resto com um clique (sem marcar a linha)
function EnderecoCurto({ texto }) {
  const [aberto, setAberto] = useState(false);
  if (!texto) return <span>—</span>;
  if (texto.length <= 17) return <span>{texto}</span>;
  return (
    <span title={texto} style={{ whiteSpace: aberto ? "normal" : "nowrap", cursor: "pointer", display: "inline-block", maxWidth: aberto ? 260 : "none" }}
      onClick={(e) => { e.stopPropagation(); setAberto((x) => !x); }}>
      {aberto ? texto : texto.slice(0, 15).trimEnd()}
      <span style={{ color: "#8a6a2a", marginLeft: 2 }}>{aberto ? " ▴" : "…"}</span>
    </span>
  );
}

// Campo de valor do frete: grava ao sair do campo (aceita "12,50")
function ValorFrete({ valor, onSalvar }) {
  const [txt, setTxt] = useState(valor != null ? String(valor).replace(".", ",") : "");
  useEffect(() => { setTxt(valor != null ? String(valor).replace(".", ",") : ""); }, [valor]);
  const gravar = () => {
    const t = txt.trim();
    // "1.234,56" ou "12,50" (vírgula decimal) e também "12.50"
    const v = t === "" ? null : Number(t.includes(",") ? t.replace(/\./g, "").replace(",", ".") : t);
    if (t !== "" && !(v >= 0)) { window.alert("Valor de frete inválido."); return; }
    if (v !== valor) onSalvar(v);
  };
  return (
    <span className="vivo-search" style={{ display: "inline-flex", minWidth: 0, width: 92, padding: "2px 6px", marginLeft: 4, verticalAlign: "middle" }}>
      <span style={{ fontSize: 11 }}>R$</span>
      <input value={txt} onChange={(e) => setTxt(e.target.value)} onBlur={gravar} onKeyDown={(e) => { if (e.key === "Enter") e.target.blur(); }} inputMode="decimal" placeholder="frete" style={{ width: 56, fontSize: 12 }} />
    </span>
  );
}

function RotasTab() {
  const [mercos, setMercos] = useState(null);
  const [st, setSt] = useState(null);
  const [lendo, setLendo] = useState(null);
  const [erro, setErro] = useState(null);
  const [sel, setSel] = useState(() => new Set());
  const [soGrandeSP, setSoGrandeSP] = useState(true);
  const [verOcultos, setVerOcultos] = useState(false);
  const [montando, setMontando] = useState(false);
  const [rota, setRota] = useState(null);       // rota calculada (ou salva, para reimprimir)
  const [rotaFechada, setRotaFechada] = useState(false);
  const [fechando, setFechando] = useState(false);
  const [mesRelatorio, setMesRelatorio] = useState(() => monthKeyOf(Date.now()));
  const [baseTxt, setBaseTxt] = useState("");
  const [valorTxt, setValorTxt] = useState("");
  const rodando = React.useRef(false);

  const atualizar = useCallback(async (forcar) => {
    if (rodando.current) return;
    rodando.current = true;
    setErro(null);
    try {
      const s = { ...rotasVazio(), ...((await storageGet(K_ROTAS, null)) || {}) };
      setSt(s); setBaseTxt(s.config.base); setValorTxt(String(s.config.valorKm).replace(".", ","));
      let base = await mercosAtualizar(forcar, setLendo, setMercos);
      // pedidos lidos antes de a lista guardar o endereço: completa pelo Aton (20 por vez)
      const limiteJanela = dayKey(Date.now() - MERCOS_JANELA_DIAS * 86400000);
      const faltam = Object.values(base.pedidos).filter((p) => p.data >= limiteJanela && p.endereco === undefined && !/CANCEL/i.test(p.status || "")).map((p) => p.pedido);
      for (let i = 0; i < faltam.length && i < 100; i += 20) {
        setLendo(`Completando endereços… ${Math.min(faltam.length, i + 20)}/${Math.min(faltam.length, 100)}`);
        const j = await rotasCall("enderecos", { pedidos: faltam.slice(i, i + 20) });
        if (j.enderecos.length) { base = await mercosMesclar(j.enderecos); setMercos(base); }
      }
    } catch (e) { setErro(String(e.message || e)); }
    finally { setLendo(null); rodando.current = false; }
  }, []);
  useEffect(() => { atualizar(false); }, [atualizar]);

  const valorKm = st ? Number(st.config.valorKm) || 0 : ROTAS_VALOR_KM_PADRAO;
  const emRota = useMemo(() => {
    const m = {};
    for (const r of (st && st.rotas) || []) for (const p of r.paradas) m[p.pedido] = r.data;
    return m;
  }, [st]);
  const limite = dayKey(Date.now() - MERCOS_JANELA_DIAS * 86400000);
  const todos = mercos ? Object.values(mercos.pedidos).filter((p) => p.data >= limite && !/CANCEL/i.test(p.status || "")) : [];
  const oculto = (p) => !!(st && st.tipos[p.pedido]) || !!emRota[p.pedido];
  const lista = todos
    .filter((p) => (verOcultos ? oculto(p) : !oculto(p)))
    .filter((p) => !soGrandeSP || grandeSP(p))
    .sort((a, b) => (b.data || "").localeCompare(a.data || "") || b.pedido - a.pedido);
  const ocultos = todos.filter(oculto).length;

  const salvarConfig = async () => {
    const v = Number(String(valorTxt).replace(",", "."));
    if (!baseTxt.trim() || !(v >= 0)) { window.alert("Confira o endereço da base e o valor por km."); return; }
    try { setSt(await rotasMudar((s) => ({ ...s, config: { base: baseTxt.trim(), valorKm: v } }))); }
    catch (e) { window.alert("Não foi possível salvar: " + e.message); }
  };

  const mudarTipo = async (p, tipo) => {
    try {
      setSt(await rotasMudar((s) => {
        const tipos = { ...s.tipos }; if (tipo) tipos[p.pedido] = tipo; else delete tipos[p.pedido];
        const frete = { ...(s.frete || {}) }; frete[p.pedido] = { ...(frete[p.pedido] || {}), ...retratoPedido(p) };
        return { ...s, tipos, frete };
      }));
      if (tipo) setSel((x) => { const n = new Set(x); n.delete(p.pedido); return n; });
    } catch (e) { window.alert("Não foi possível salvar: " + e.message); }
  };

  const mudarFrete = async (p, mudanca) => {
    try {
      setSt(await rotasMudar((s) => {
        const frete = { ...(s.frete || {}) };
        frete[p.pedido] = { ...(frete[p.pedido] || {}), ...retratoPedido(p), ...mudanca };
        return { ...s, frete };
      }));
    } catch (e) { window.alert("Não foi possível salvar: " + e.message); }
  };
  const fretePg = (n) => (st && st.frete && st.frete[n] && st.frete[n].paga) || "cif";

  const alternar = (n) => setSel((x) => { const s = new Set(x); if (s.has(n)) s.delete(n); else s.add(n); return s; });

  const montar = async () => {
    if (!sel.size) return;
    if (sel.size > ROTAS_MAX_PARADAS) { window.alert(`No máximo ${ROTAS_MAX_PARADAS} paradas por rota.`); return; }
    setMontando(true); setErro(null); setRota(null); setRotaFechada(false);
    try {
      const r = await rotasCall("montar", { base: st.config.base, valorKm, pedidos: [...sel] });
      setRota({ ...r, data: dayKey(Date.now()) });
    } catch (e) { setErro(e.message); }
    finally { setMontando(false); }
  };

  // Fechar a rota: congela km, valor do km e o custo de cada entrega; os pedidos dela ficam bloqueados
  const fechar = async () => {
    if (!rota) return;
    const custo = custoDaRota(rota, valorKm);
    if (!window.confirm(`Fechar a rota de ${fmtDataIso(rota.data)}?\n\n${rota.paradas.length} paradas · ${fmtKm(rota.metros)} · ${fmtCurrency(custo)}\n\nOs pedidos dela não poderão entrar em outra rota.`)) return;
    setFechando(true);
    try {
      const rateio = ratearCusto(custo, rota.paradas.map((p) => ({ ...p, fob: fretePg(p.pedido) === "fob" })));
      const info = mercos ? mercos.pedidos : {};
      const registro = {
        id: Date.now(), data: rota.data, fechadaEm: Date.now(), valorKm, custo,
        base: { texto: rota.base.texto, lat: rota.base.lat, lng: rota.base.lng },
        paradas: rota.paradas.map((p, i) => ({
          pedido: p.pedido, cliente: p.cliente, nota: p.nota, endereco: p.endereco, bairro: p.bairro, cidade: p.cidade,
          lat: p.lat, lng: p.lng, rotulo: p.rotulo, metros: p.metros, pedagio: p.pedagio, distBase: p.distBase, custo: rateio[i], paga: fretePg(p.pedido),
          valorPedido: p.total != null ? p.total : (info[p.pedido] && info[p.pedido].total) || null,
        })),
        volta: rota.volta, metros: rota.metros, segundos: rota.segundos, pedagio: rota.pedagio, polyline: rota.polyline,
      };
      setSt(await rotasMudar((s) => {
        // trava: nenhum pedido pode estar em duas rotas fechadas
        const jaEmRota = new Set(s.rotas.flatMap((x) => x.paradas.map((p) => p.pedido)));
        const repetidos = registro.paradas.filter((p) => jaEmRota.has(p.pedido)).map((p) => p.pedido);
        if (repetidos.length) throw new Error(`pedido(s) já em outra rota fechada: ${repetidos.join(", ")}`);
        return { ...s, rotas: [registro, ...s.rotas] };
      }));
      setRota({ ...rota, ...registro, mapa: rota.mapa });
      setRotaFechada(true); setSel(new Set());
    } catch (e) { window.alert("Não foi possível fechar a rota: " + e.message); }
    finally { setFechando(false); }
  };

  const abrirSalva = async (r) => {
    setErro(null); setRotaFechada(true);
    setRota({ ...r, mapa: null });
    window.scrollTo({ top: 0, behavior: "smooth" });
    try { const j = await rotasCall("mapa", { base: r.base, paradas: r.paradas, polyline: r.polyline }); setRota((x) => (x && x.id === r.id ? { ...x, mapa: j.mapa } : x)); }
    catch (e) { setErro("Não foi possível carregar o mapa: " + e.message); }
  };

  const reabrir = async (r) => {
    if (!window.confirm(`Reabrir a rota de ${fmtDataIso(r.data)} (${r.paradas.length} paradas, ${fmtKm(r.metros)}, ${fmtCurrency(r.custo != null ? r.custo : (r.metros / 1000) * r.valorKm)})?\n\nEla sai das rotas fechadas e do relatório de custo, e os pedidos voltam para a lista.`)) return;
    try { setSt(await rotasMudar((s) => ({ ...s, rotas: s.rotas.filter((x) => x.id !== r.id) }))); if (rota && rota.id === r.id) setRota(null); }
    catch (e) { window.alert("Não foi possível reabrir: " + e.message); }
  };

  // Relatório: custo de cada entrega das rotas fechadas no mês escolhido
  // Todas as entregas com custo conhecido: paradas das rotas fechadas (mês da rota) e pedidos de
  // transportadora ou retirada (mês do pedido). FOB = o cliente paga, custo zero para a Natueu.
  const todasEntregas = useMemo(() => {
    if (!st) return [];
    const out = [];
    const naRota = new Set();
    for (const r of st.rotas || []) for (const p of r.paradas) {
      naRota.add(p.pedido);
      const fob = p.paga === "fob";
      out.push({ chave: r.id + "-" + p.pedido, data: r.data, pedido: p.pedido, cliente: p.cliente, bairro: p.bairro, cidade: p.cidade,
        tipo: fob ? "Rota própria · FOB" : "Rota própria", grupo: "rota", fob, distBase: p.distBase, custo: fob ? 0 : p.custo || 0, valorPedido: p.valorPedido });
    }
    for (const [n, tipo] of Object.entries(st.tipos || {})) {
      if (naRota.has(Number(n)) || (tipo !== "transportadora" && tipo !== "retira")) continue;
      const f = (st.frete || {})[n] || {};
      if (!f.data) continue;
      const fob = (f.paga || "cif") === "fob";
      const semValor = tipo === "transportadora" && !fob && !(f.valor >= 0);
      out.push({ chave: "t-" + n, data: f.data, pedido: Number(n), cliente: f.cliente, bairro: f.bairro, cidade: f.cidade,
        tipo: tipo === "retira" ? "Cliente retira" : fob ? "Transportadora · FOB" : "Transportadora · CIF", grupo: tipo,
        fob, semValor, distBase: null, custo: tipo === "retira" || fob ? 0 : f.valor || 0, valorPedido: f.total });
    }
    return out;
  }, [st]);
  const meses = useMemo(() => {
    const s = new Set([monthKeyOf(Date.now())]);
    for (const e of todasEntregas) s.add(e.data.slice(0, 7));
    return [...s].sort().reverse();
  }, [todasEntregas]);
  const entregasMes = todasEntregas.filter((e) => e.data.slice(0, 7) === mesRelatorio)
    .sort((x, y) => y.data.localeCompare(x.data) || x.pedido - y.pedido);
  const pagas = entregasMes.filter((e) => e.grupo !== "retira" && !e.fob && !e.semValor); // a Natueu pagou o frete
  const somaCusto = pagas.reduce((x, p) => x + (p.custo || 0), 0);
  const somaValor = pagas.reduce((x, p) => x + (p.valorPedido || 0), 0);
  const custoRota = pagas.filter((e) => e.grupo === "rota").reduce((x, p) => x + p.custo, 0);
  const custoTransp = pagas.filter((e) => e.grupo === "transportadora").reduce((x, p) => x + p.custo, 0);
  const nSemCusto = entregasMes.filter((e) => e.fob || e.grupo === "retira").length;
  const nSemValor = entregasMes.filter((e) => e.semValor).length;
  const rotasMes = ((st && st.rotas) || []).filter((r) => r.data.slice(0, 7) === mesRelatorio);
  const kmMes = rotasMes.reduce((x, r) => x + r.metros, 0);
  const pct = (c, v) => (v > 0 ? `${((c / v) * 100).toLocaleString("pt-BR", { maximumFractionDigits: 1 })}%` : "—");

  return (
    <div className="vivo-page">
      <header className="vivo-page-head vivo-no-print">
        <h1>Rotas</h1>
        <p>Selecione os pedidos do Mercos de entrega própria e o Vívora monta a rota de menor gasto (km do motorista + pedágio), saindo da base e voltando. Ao fechar a rota, os pedidos ficam bloqueados e o custo é dividido entre as entregas pela distância de cada cliente até a base.</p>
      </header>

      {erro && <div className="vivo-mc-note vivo-mc-error vivo-no-print" style={{ marginBottom: 12 }}>{erro}</div>}

      {rota && <RotaResultado rota={rota} valorKm={rota.valorKm != null ? rota.valorKm : valorKm} onFechar={rota.id ? null : fechar} fechada={rotaFechada} fechando={fechando} frete={st && st.frete} />}
      {rota && rota.problemas && rota.problemas.length > 0 && (
        <div className="vivo-card vivo-no-print" style={{ padding: 14, marginBottom: 20 }}>
          <div className="vivo-capital-chart-label" style={{ marginBottom: 6 }}>Pedidos que ficaram fora da rota</div>
          {rota.problemas.map((p) => <div key={p.pedido} className="vivo-mc-note vivo-mc-error">⛔ {p.pedido}{p.cliente ? ` (${p.cliente})` : ""}: {p.erro}</div>)}
        </div>
      )}

      <div className="vivo-card vivo-no-print" style={{ padding: 18, marginBottom: 20 }}>
        <div style={{ display: "flex", gap: 12, alignItems: "baseline", flexWrap: "wrap", marginBottom: 10 }}>
          <div className="vivo-capital-chart-label">{verOcultos ? "Pedidos fora da rota (transportadora, retirada, entregues ou já em rota)" : "Pedidos do Mercos para entregar"}</div>
          <label className="vivo-checkbox"><input type="checkbox" checked={soGrandeSP} onChange={(e) => setSoGrandeSP(e.target.checked)} /> Só capital e Grande SP</label>
          <span style={{ flex: 1 }} />
          {lendo ? <span className="vivo-mc-note" style={{ margin: 0 }}>{lendo}</span> : (
            <span className="vivo-mc-note" style={{ margin: 0 }}>
              <a href="#" onClick={(e) => { e.preventDefault(); atualizar(true); }}>atualizar agora</a>
              {(ocultos > 0 || verOcultos) && <> · <a href="#" onClick={(e) => { e.preventDefault(); setVerOcultos(!verOcultos); }}>{verOcultos ? "voltar à lista" : `fora da rota (${ocultos})`}</a></>}
            </span>
          )}
        </div>
        {!mercos && !erro && <div className="vivo-mc-note">Carregando pedidos do Mercos…</div>}
        {mercos && lista.length === 0 && <div className="vivo-mc-note">Nenhum pedido{soGrandeSP ? " da capital e Grande SP" : ""} nesta lista.</div>}
        {mercos && lista.length > 0 && (
          <table className="vivo-table vivo-table-compact">
            <thead><tr><th></th><th className="num">Data</th><th className="mono">Pedido</th><th>Cliente</th><th>Endereço</th><th>Bairro</th><th>Cidade</th><th className="num">Valor</th><th>Entrega</th><th>Frete</th></tr></thead>
            <tbody>
              {lista.map((p) => (
                <tr key={p.pedido} onClick={(e) => { if (!verOcultos && e.target.tagName !== "SELECT" && e.target.tagName !== "OPTION") alternar(p.pedido); }} style={{ cursor: verOcultos ? "default" : "pointer" }}>
                  <td>{!verOcultos && <input type="checkbox" checked={sel.has(p.pedido)} onChange={() => alternar(p.pedido)} onClick={(e) => e.stopPropagation()} />}</td>
                  <td className="num">{fmtDataIso(p.data)}</td>
                  <td className="mono">{p.pedido}</td>
                  <td style={{ whiteSpace: "normal", minWidth: 140 }}>{p.cliente}</td>
                  <td><EnderecoCurto texto={p.endereco} /></td>
                  <td style={{ whiteSpace: "normal" }}>{p.bairro || "—"}</td>
                  <td style={{ whiteSpace: "normal" }}>{p.cidade ? `${p.cidade}${p.uf ? "/" + p.uf : ""}` : "—"}</td>
                  <td className="num">{fmtCurrency(p.total)}</td>
                  <td>
                    {emRota[p.pedido] ? <span className="vivo-badge vivo-badge-flat">em rota de {fmtDataIso(emRota[p.pedido])}</span> : (
                      <select className="vivo-select" style={{ padding: "2px 6px", fontSize: 12 }} value={(st && st.tipos[p.pedido]) || ""} onChange={(e) => mudarTipo(p, e.target.value)}>
                        {TIPOS_ENTREGA.map((t) => <option key={t.value} value={t.value}>{t.label}</option>)}
                      </select>
                    )}
                  </td>
                  <td style={{ whiteSpace: "nowrap" }} onClick={(e) => e.stopPropagation()}>
                    {(st && st.tipos[p.pedido]) === "retira" || (st && st.tipos[p.pedido]) === "entregue" ? <span className="mono">—</span> : (<>
                      <select className="vivo-select" style={{ padding: "2px 6px", fontSize: 12 }} value={fretePg(p.pedido)} onChange={(e) => mudarFrete(p, { paga: e.target.value })} title="CIF: a Natueu paga o frete · FOB: o cliente paga">
                        <option value="cif">CIF</option>
                        <option value="fob">FOB</option>
                      </select>
                      {(st && st.tipos[p.pedido]) === "transportadora" && (
                        <ValorFrete valor={st.frete && st.frete[p.pedido] ? st.frete[p.pedido].valor : null} onSalvar={(v) => mudarFrete(p, { valor: v })} />
                      )}
                    </>)}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}
        {!verOcultos && (
          <div style={{ marginTop: 14, display: "flex", gap: 12, alignItems: "center", flexWrap: "wrap" }}>
            <button className="vivo-btn vivo-btn-primary" onClick={montar} disabled={!sel.size || montando || !st}>
              {montando ? "Calculando a melhor rota…" : `Montar rota${sel.size ? ` (${sel.size} parada${sel.size > 1 ? "s" : ""})` : ""}`}
            </button>
            {sel.size > 0 && !montando && <a href="#" className="vivo-mc-note" style={{ margin: 0 }} onClick={(e) => { e.preventDefault(); setSel(new Set()); }}>limpar seleção</a>}
          </div>
        )}
      </div>

      <div className="vivo-card vivo-no-print" style={{ padding: 18, marginBottom: 20 }}>
        <div className="vivo-capital-chart-label" style={{ marginBottom: 10 }}>Base e valor do km</div>
        <div style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
          <div className="vivo-search" style={{ flex: 1, minWidth: 320 }}><input value={baseTxt} onChange={(e) => setBaseTxt(e.target.value)} placeholder="Endereço da base" /></div>
          <label className="vivo-period-select">R$ por km:
            <div className="vivo-search" style={{ minWidth: 0, width: 90 }}><input value={valorTxt} onChange={(e) => setValorTxt(e.target.value)} inputMode="decimal" /></div>
          </label>
          <button className="vivo-btn vivo-btn-ghost" onClick={salvarConfig} disabled={!st || (baseTxt === st.config.base && Number(String(valorTxt).replace(",", ".")) === st.config.valorKm)}>Salvar</button>
        </div>
      </div>

      {st && st.rotas.length > 0 && (
        <div className="vivo-no-print">
          <div className="vivo-capital-chart-label" style={{ margin: "0 0 8px" }}>Rotas fechadas</div>
          <div className="vivo-table-wrap vivo-card">
            <table className="vivo-table vivo-table-compact">
              <thead><tr><th className="num">Data</th><th className="num">Paradas</th><th className="num">Distância</th><th className="num">Custo</th><th>Clientes</th><th></th></tr></thead>
              <tbody>
                {st.rotas.map((r) => (
                  <tr key={r.id}>
                    <td className="num">{fmtDataIso(r.data)}</td>
                    <td className="num">{r.paradas.length}</td>
                    <td className="num">{fmtKm(r.metros)}</td>
                    <td className="num">{fmtCurrency(r.custo != null ? r.custo : (r.metros / 1000) * r.valorKm)}</td>
                    <td style={{ maxWidth: 420, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{r.paradas.map((p) => p.cliente).join(", ")}</td>
                    <td style={{ whiteSpace: "nowrap" }}>
                      <button className="vivo-btn vivo-btn-ghost" style={{ padding: "2px 8px", fontSize: 11 }} onClick={() => abrirSalva(r)}>Ver / imprimir</button>
                      <button className="vivo-btn vivo-btn-ghost" style={{ padding: "2px 8px", fontSize: 11, marginLeft: 4 }} onClick={() => reabrir(r)}>Reabrir</button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {todasEntregas.length > 0 && (
        <div className="vivo-no-print" style={{ marginTop: 20 }}>
          <div style={{ display: "flex", gap: 12, alignItems: "center", flexWrap: "wrap", marginBottom: 8 }}>
            <div className="vivo-capital-chart-label">Custo por entrega</div>
            <select className="vivo-select" value={mesRelatorio} onChange={(e) => setMesRelatorio(e.target.value)}>
              {meses.map((k) => <option key={k} value={k}>{mcMonthLabel(k, true)}</option>)}
            </select>
          </div>
          <div className="vivo-supplier-kpis" style={{ marginBottom: 12 }}>
            <div className="vivo-kpi-card"><span className="vivo-kpi-label">Entregas</span><span className="vivo-kpi-value">{entregasMes.length}</span><span className="vivo-kpi-sub">{rotasMes.length} rota{rotasMes.length === 1 ? "" : "s"} própria{rotasMes.length === 1 ? "" : "s"} · {fmtKm(kmMes)}</span></div>
            <div className="vivo-kpi-card"><span className="vivo-kpi-label">Custo de entrega (Natueu)</span><span className="vivo-kpi-value">{fmtCurrency(somaCusto)}</span><span className="vivo-kpi-sub">Rota própria {fmtCurrency(custoRota)} · Transportadora {fmtCurrency(custoTransp)}</span></div>
            <div className="vivo-kpi-card"><span className="vivo-kpi-label">Custo médio por entrega paga</span><span className="vivo-kpi-value">{fmtCurrency(pagas.length ? somaCusto / pagas.length : 0)}</span><span className="vivo-kpi-sub">{nSemCusto} sem custo (FOB ou retirada)</span></div>
            <div className="vivo-kpi-card"><span className="vivo-kpi-label">Frete / valor dos pedidos</span><span className="vivo-kpi-value">{pct(somaCusto, somaValor)}</span><span className="vivo-kpi-sub">só entregas pagas pela Natueu</span></div>
          </div>
          {nSemValor > 0 && <div className="vivo-mc-note" style={{ color: "#7a4a10", marginBottom: 8 }}>⚠️ {nSemValor} pedido{nSemValor > 1 ? "s" : ""} de transportadora CIF sem valor de frete: preencha na lista "fora da rota" para entrar no custo.</div>}
          {entregasMes.length === 0 ? <div className="vivo-mc-note">Nenhuma entrega registrada em {mcMonthLabel(mesRelatorio, true)}.</div> : (
            <div className="vivo-table-wrap vivo-card">
              <table className="vivo-table vivo-table-compact">
                <thead><tr><th className="num">Data</th><th className="mono">Pedido</th><th>Cliente</th><th>Bairro / cidade</th><th>Tipo</th><th className="num">Dist. da base</th><th className="num">Custo da entrega</th><th className="num">Valor do pedido</th><th className="num">Frete %</th></tr></thead>
                <tbody>
                  {entregasMes.map((p) => (
                    <tr key={p.chave}>
                      <td className="num">{fmtDataIso(p.data)}</td>
                      <td className="mono">{p.pedido}</td>
                      <td style={{ whiteSpace: "normal", minWidth: 140 }}>{p.cliente}</td>
                      <td style={{ whiteSpace: "normal" }}>{[p.bairro, p.cidade].filter(Boolean).join(" / ") || "—"}</td>
                      <td>{p.tipo}</td>
                      <td className="num">{p.distBase != null ? fmtKm(p.distBase) : "—"}</td>
                      <td className="num">{p.semValor ? <span className="vivo-badge vivo-badge-warn">sem valor</span> : fmtCurrency(p.custo || 0)}</td>
                      <td className="num">{p.valorPedido != null ? fmtCurrency(p.valorPedido) : "—"}</td>
                      <td className="num">{p.fob || p.grupo === "retira" || p.semValor ? "—" : pct(p.custo || 0, p.valorPedido || 0)}</td>
                    </tr>
                  ))}
                  <tr><td colSpan={6} style={{ textAlign: "right" }}><strong>Total pago pela Natueu</strong></td><td className="num"><strong>{fmtCurrency(somaCusto)}</strong></td><td className="num"><strong>{fmtCurrency(somaValor)}</strong></td><td className="num"><strong>{pct(somaCusto, somaValor)}</strong></td></tr>
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}
    </div>
  );
}

function ReembolsoLvTab() {
  const { loading, data, error, reload } = useApiData("/api/reembolsos");
  const nowKey = monthKeyOf(Date.now());
  const [month, setMonth] = useState(nowKey);
  const items = (data && data.items) || [];
  const concluidos = useMemo(() => items.filter((i) => i.closed && i.dateClosed), [items]);
  const pendentes = useMemo(() => items.filter((i) => !i.closed).sort((a, b) => (a.dateCreated || 0) - (b.dateCreated || 0)), [items]);

  // Meses do seletor: do primeiro reembolso até o mês atual
  const monthOptions = useMemo(() => {
    const keys = concluidos.map((i) => monthKeyOf(i.dateClosed)).sort();
    const first = keys[0] || nowKey;
    const out = [];
    let [y, m] = first.split("-").map(Number);
    for (;;) {
      const k = `${y}-${String(m).padStart(2, "0")}`;
      out.push(k);
      if (k >= nowKey) break;
      m++; if (m > 12) { m = 1; y++; }
    }
    return out.reverse();
  }, [concluidos, nowKey]);

  const doMes = useMemo(() => concluidos.filter((i) => monthKeyOf(i.dateClosed) === month).sort((a, b) => b.dateClosed - a.dateClosed), [concluidos, month]);
  const soma = (list, k) => list.reduce((acc, i) => acc + (i[k] || 0), 0);
  const valorMes = soma(doMes, "reembolso");
  const prejFrete = soma(doMes, "prejuizoFrete"), prejProduto = soma(doMes, "prejuizoProduto");

  // Últimos 6 meses terminando no mês escolhido
  const series = useMemo(() => {
    const [y, m] = month.split("-").map(Number);
    return Array.from({ length: 6 }, (_, k) => {
      const d = new Date(y, m - 1 - (5 - k), 1);
      const key = monthKeyOf(d.getTime());
      const list = concluidos.filter((i) => monthKeyOf(i.dateClosed) === key);
      return { key, label: mcMonthLabel(key, false), fullLabel: mcMonthLabel(key, true), selected: key === month,
        count: list.length, reembolso: soma(list, "reembolso"), prejuizo: soma(list, "prejuizo") };
    });
  }, [concluidos, month]);

  const group = (list, field, valueOf) => {
    const map = {};
    for (const i of list) {
      const opt = i[field];
      const label = opt ? opt.name : "Não informado";
      const g = map[label] || (map[label] = { label, value: 0, color: opt ? opt.color : "#c9c2b4" });
      g.value += valueOf(i);
    }
    return Object.values(map).filter((g) => g.value > 0).sort((a, b) => b.value - a.value);
  };
  const porResp = group(doMes, "responsabilidade", (i) => i.prejuizo);
  const porMotivo = group(doMes, "motivo", () => 1);
  const fmtDia = (ts) => new Date(ts).toLocaleDateString("pt-BR", { day: "2-digit", month: "2-digit" });

  return (
    <div className="vivo-page">
      <header className="vivo-page-head">
        <h1>Reembolso LV</h1>
        <p>Reembolsos da loja virtual (Natueu), da lista “Reembolso” do ClickUp. Data do reembolso = conclusão da tarefa.</p>
      </header>

      <div className="vivo-toolbar" style={{ marginBottom: 14, display: "flex", gap: 12, alignItems: "center", flexWrap: "wrap" }}>
        <label className="vivo-period-select">
          Mês:
          <select className="vivo-select" value={month} onChange={(e) => setMonth(e.target.value)}>
            {monthOptions.map((k) => <option key={k} value={k}>{mcMonthLabel(k, true)}{k === nowKey ? " (atual)" : ""}</option>)}
          </select>
        </label>
        {data && <span className="vivo-mc-note" style={{ margin: 0 }}>Atualizado às {new Date(data.generatedAt).toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" })} · <a href="#" onClick={(e) => { e.preventDefault(); reload(); }}>atualizar</a></span>}
      </div>

      {loading && !data && <div className="vivo-mc-note">Carregando reembolsos do ClickUp…</div>}
      {error && <div className="vivo-mc-note vivo-mc-error">Não foi possível carregar os reembolsos: {error} <button className="vivo-btn" style={{ marginLeft: 8, padding: "2px 8px", fontSize: 11 }} onClick={reload}>Tentar de novo</button></div>}

      {data && (<>
        <div className="vivo-supplier-kpis" style={{ marginBottom: 20 }}>
          <div className="vivo-kpi-card"><span className="vivo-kpi-label">Reembolsos no mês</span><span className="vivo-kpi-value">{doMes.length}</span></div>
          <div className="vivo-kpi-card"><span className="vivo-kpi-label">Valor reembolsado</span><span className="vivo-kpi-value">{fmtCurrency(valorMes)}</span></div>
          <div className="vivo-kpi-card" title={`Frete ${fmtCurrency(prejFrete)} · Produto ${fmtCurrency(prejProduto)}`}>
            <span className="vivo-kpi-label">Prejuízo (frete + produto)</span>
            <span className={"vivo-kpi-value" + (prejFrete + prejProduto > 0 ? " vivo-kpi-danger" : "")}>{fmtCurrency(prejFrete + prejProduto)}</span>
            <span className="vivo-kpi-sub">Frete {fmtCurrency(prejFrete)} · Produto {fmtCurrency(prejProduto)}</span>
          </div>
          <div className="vivo-kpi-card" title="Tarefas ainda abertas (aguardando ou divergência), de qualquer mês">
            <span className="vivo-kpi-label">Pendentes em aberto</span>
            <span className={"vivo-kpi-value" + (pendentes.length > 0 ? " vivo-kpi-warn" : "")}>{pendentes.length}</span>
          </div>
        </div>

        <div className="vivo-supplier-chart-block vivo-card" style={{ marginBottom: 16 }}>
          <div className="vivo-minichart-header"><span className="vivo-capital-chart-label">Valor reembolsado e prejuízo — últimos 6 meses</span></div>
          <ReembolsoMonthlyChart series={series} />
        </div>

        <div className="vivo-indicator-grid">
          <div className="vivo-card vivo-indicator-box">
            <div className="vivo-capital-chart-label" style={{ marginBottom: 10 }}>Prejuízo por responsabilidade — {mcMonthLabel(month, true)}</div>
            <BreakdownBars rows={porResp} format={fmtCurrency} />
          </div>
          <div className="vivo-card vivo-indicator-box">
            <div className="vivo-capital-chart-label" style={{ marginBottom: 10 }}>Reembolsos por motivo — {mcMonthLabel(month, true)}</div>
            <BreakdownBars rows={porMotivo} format={(v) => String(v)} />
          </div>
        </div>

        <div className="vivo-capital-chart-label" style={{ margin: "20px 0 8px" }}>Reembolsos de {mcMonthLabel(month, true)} ({doMes.length})</div>
        <div className="vivo-table-wrap vivo-card">
          <table className="vivo-table vivo-table-compact">
            <thead>
              <tr>
                <th className="num">Data</th>
                <th>Cliente</th>
                <th className="mono">Pedido</th>
                <th>Motivo</th>
                <th>Responsabilidade</th>
                <th className="num">Reembolso</th>
                <th className="num">Prejuízo</th>
                <th></th>
              </tr>
            </thead>
            <tbody>
              {doMes.map((i) => (
                <tr key={i.id}>
                  <td className="num mono">{fmtDia(i.dateClosed)}</td>
                  <td>{i.cliente}</td>
                  <td className="mono">{i.pedido || "—"}</td>
                  <td><ClickupTag opt={i.motivo} /></td>
                  <td><ClickupTag opt={i.responsabilidade} /></td>
                  <td className="num mono">{fmtCurrency(i.reembolso)}</td>
                  <td className={"num mono" + (i.prejuizo > 0 ? " vivo-below-min" : "")} title={i.prejuizo > 0 ? `Frete ${fmtCurrency(i.prejuizoFrete)} · Produto ${fmtCurrency(i.prejuizoProduto)}` : undefined}>{i.prejuizo > 0 ? fmtCurrency(i.prejuizo) : "—"}</td>
                  <td className="num"><a href={i.url} target="_blank" rel="noopener noreferrer" className="vivo-cu-link" title="Abrir tarefa no ClickUp">ClickUp <ExternalLink size={11} /></a></td>
                </tr>
              ))}
              {doMes.length === 0 && <tr><td colSpan={8} className="vivo-table-empty">Nenhum reembolso concluído em {mcMonthLabel(month, true)}.</td></tr>}
            </tbody>
          </table>
        </div>

        {pendentes.length > 0 && (
          <details className="vivo-cu-pendentes">
            <summary>Pendentes em aberto ({pendentes.length})</summary>
            <div className="vivo-table-wrap vivo-card" style={{ marginTop: 8 }}>
              <table className="vivo-table vivo-table-compact">
                <thead><tr><th className="num">Aberto em</th><th>Cliente</th><th className="mono">Pedido</th><th>Status</th><th>Motivo</th><th className="num">Reembolso</th><th></th></tr></thead>
                <tbody>
                  {pendentes.map((i) => (
                    <tr key={i.id}>
                      <td className="num mono">{i.dateCreated ? fmtDia(i.dateCreated) : "—"}</td>
                      <td>{i.cliente}</td>
                      <td className="mono">{i.pedido || "—"}</td>
                      <td><ClickupTag opt={{ name: i.status, color: i.statusColor && i.statusColor.startsWith("#") ? i.statusColor : "#87909e" }} /></td>
                      <td><ClickupTag opt={i.motivo} /></td>
                      <td className="num mono">{i.reembolso ? fmtCurrency(i.reembolso) : "—"}</td>
                      <td className="num"><a href={i.url} target="_blank" rel="noopener noreferrer" className="vivo-cu-link" title="Abrir tarefa no ClickUp">ClickUp <ExternalLink size={11} /></a></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </details>
        )}
      </>)}
    </div>
  );
}

// ====================== MARGEM DE CONTRIBUIÇÃO (MC) ======================
// Dados vêm de /api/mc (função no Vercel que lê as planilhas mensais no Drive, só leitura).
const MC_MONTH_NAMES = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"];

function mcNorm(s) {
  return String(s ?? "").normalize("NFD").replace(/[̀-ͯ]/g, "").toUpperCase().replace(/[\s_.\-]+/g, "");
}
function mcMonthLabel(key, withYear) {
  const [y, m] = key.split("-");
  return MC_MONTH_NAMES[Number(m) - 1] + (withYear ? "/" + y.slice(2) : "");
}
// Mês de referência da MC (último mês FECHADO) — vale para todos os relatórios:
//   - a partir do dia MC_REF_DIA_SEGURO → mês anterior (planilha considerada finalizada);
//     se a planilha dele ainda estiver vazia, volta ao retrasado
//   - antes disso → mês retrasado
// O status "em andamento" da planilha é ignorado (não é atualizado com confiança): meses até
// o de referência contam como fechados; os seguintes, como "em andamento".
const MC_REF_DIA_SEGURO = 10;
function mcMonthKeyBack(now, back) {
  const d = new Date(now.getFullYear(), now.getMonth() - back, 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
}
// Carteira comercial por fornecedor — aba "Carteira" da planilha de MC mais recente.
// "AB" (compartilhado, hoje só a Boni Natural) fica fora das duas carteiras. O vínculo
// manual de marca (settings.mcBrandMap) também vale aqui.
// Vínculo feito no app (settings.carteiraManual: fornecedor → "A" | "B" | "fora") tem
// prioridade sobre a planilha; "fora" deixa o fornecedor fora das duas, como a lista AB.
function mcCarteiraLookup(data, settings) {
  const c = data && data.carteiras;
  if (!c) return null;
  const map = {};
  for (const k of ["A", "B", "AB"]) for (const name of c[k] || []) map[mcNorm(name)] = k;
  const manual = settings?.carteiraManual || {};
  return (fornecedor) => manual[fornecedor] || map[settings?.mcBrandMap?.[fornecedor]] || map[mcNorm(fornecedor)] || null;
}

const CARTEIRA_OPCOES = [["A", "Carteira A"], ["B", "Carteira B"], ["fora", "Nenhuma"]];

// Aviso das telas de carteira: fornecedores sem carteira (com botões para relacionar)
// e os vínculos já feitos no app (clicar na opção marcada desfaz o vínculo).
function CarteiraNotice({ info, manual, onSet }) {
  const [saving, setSaving] = useState(null);
  const manuais = Object.entries(manual).sort((a, b) => a[0].localeCompare(b[0], "pt-BR"));
  async function set(f, v) {
    setSaving(f);
    try { await onSet(f, v); } finally { setSaving(null); }
  }
  const row = (f, value) => (
    <div className="vivo-carteira-row" key={f}>
      <span>{f}</span>
      <div className="vivo-mc-seg">
        {CARTEIRA_OPCOES.map(([v, label]) => (
          <button key={v} className={value === v ? "is-active" : ""} disabled={saving === f}
            title={value === v ? "Desfazer vínculo" : undefined}
            onClick={() => set(f, value === v ? null : v)}>{label}</button>
        ))}
      </div>
    </div>
  );
  return (
    <div className="vivo-mc-note" style={{ margin: "-6px 0 16px" }}>
      Carteira lida da aba “Carteira” da planilha {info.fonte.fileName}
      {manuais.length > 0 ? `, mais ${manuais.length} vínculo(s) feito(s) aqui no app.` : "."}
      {info.semCarteira.length > 0 && (
        <details style={{ marginTop: 6 }}>
          <summary style={{ cursor: "pointer", color: "var(--amber)" }}>{info.semCarteira.length} fornecedores ativos não estão em nenhuma carteira — clique para relacionar</summary>
          <div className="vivo-carteira-list">{info.semCarteira.map((f) => row(f, null))}</div>
        </details>
      )}
      {manuais.length > 0 && (
        <details style={{ marginTop: 6 }}>
          <summary style={{ cursor: "pointer" }}>Vínculos feitos no app ({manuais.length})</summary>
          <div className="vivo-carteira-list">{manuais.map(([f, v]) => row(f, v))}</div>
        </details>
      )}
    </div>
  );
}

// Visão Geral de uma carteira: carrega a lista da planilha de MC e filtra os produtos
function CarteiraOverviewTab({ carteira, products, persistProducts, settings, persistSettings }) {
  const { loading, data, error, reload } = useMcData();
  const lookup = useMemo(() => mcCarteiraLookup(data, settings), [data, settings]);
  const filter = useCallback((p) => { const c = lookup(p.fornecedor); return c === carteira; }, [lookup, carteira]);
  const info = useMemo(() => {
    if (!lookup) return null;
    const ativos = Object.values(products).filter((p) => !p.inactive && p.itemTag !== "inativo");
    const fornecedores = (pred) => [...new Set(ativos.filter((p) => pred(lookup(p.fornecedor))).map((p) => p.fornecedor))].sort((x, y) => x.localeCompare(y, "pt-BR"));
    return {
      fonte: data.carteiras,
      semCarteira: fornecedores((c) => !c),
    };
  }, [lookup, products, data]);

  // Série mensal da carteira: MC somada das marcas da carteira + estoque médio dos seus SKUs
  const retornoSeries = useMemo(() => {
    if (!data || !lookup) return [];
    const prods = Object.values(products).filter(filter);
    const keys = [...new Set(prods.map((p) => settings?.mcBrandMap?.[p.fornecedor] || mcNorm(p.fornecedor)))];
    const stock = buildMonthlyAvgStock(prods);
    return buildMcSeries(data, (m) => {
      let fat = 0, mc = 0, found = false;
      for (const k of keys) { const b = m.brands[k]; if (b) { found = true; fat += b.fat; mc += b.mc; } }
      return found ? { fat, mc } : null;
    }).map((s) => {
      const st = stock[s.key];
      return { ...s, avg: st ? st.avg : null, readings: st ? st.readings : 0, ret: s.has && st && st.avg > 0 ? s.mc / st.avg : null };
    });
  }, [data, lookup, products, filter, settings]);

  // Composição da MC da carteira: marcas que entram na soma (chave da aba "Dados" da
  // planilha de MC) e nomes da aba "Carteira" que ficaram de fora, com o motivo.
  const composicao = useMemo(() => {
    if (!data || !lookup) return null;
    const prods = Object.values(products).filter(filter);
    const byKey = {};
    for (const p of prods) {
      const k = settings?.mcBrandMap?.[p.fornecedor] || mcNorm(p.fornecedor);
      (byKey[k] || (byKey[k] = new Set())).add(p.fornecedor);
    }
    const entram = Object.entries(byKey).map(([key, set]) => ({ key, fornecedores: [...set].sort() }));
    const noVivora = new Set([...prods.map((p) => mcNorm(p.fornecedor)), ...entram.map((e) => e.key)]);
    const inativas = new Set([...inactiveBrandSet(settings)].map(mcNorm));
    const fora = ((data.carteiras && data.carteiras[carteira]) || [])
      .filter((name) => !noVivora.has(mcNorm(name)))
      .map((name) => ({ name, motivo: inativas.has(mcNorm(name)) ? "marca inativa no Vívora" : "sem SKU ativo no Vívora com esse nome (ou nome diferente do ERP)" }));
    const nomesPlanilha = new Set();
    for (const m of data.months || []) for (const k of Object.keys(m.brands || {})) nomesPlanilha.add(k);
    for (const k of ["A", "B", "AB"]) for (const name of (data.carteiras && data.carteiras[k]) || []) nomesPlanilha.add(mcNorm(name));
    return { entram, fora, nomesPlanilha };
  }, [data, lookup, products, filter, settings, carteira]);

  // De-para fornecedor do Vívora → marca da planilha de MC (settings.mcBrandMap, o mesmo
  // vínculo da seção de MC da tela do fornecedor). Vale para a MC e para a carteira.
  async function setBrandLink(fornecedores, key) {
    const next = { ...(settings.mcBrandMap || {}) };
    for (const f of [].concat(fornecedores)) { if (key) next[f] = key; else delete next[f]; }
    await persistSettings({ ...settings, mcBrandMap: next });
  }
  const linkOptions = useMemo(() => {
    if (!data) return null;
    const brands = {};
    for (const m of data.months || []) for (const [k, b] of Object.entries(m.brands || {})) brands[k] = b.name;
    const fornecedores = [...new Set(Object.values(products).filter((p) => !p.inactive && p.fornecedor).map((p) => p.fornecedor))].sort((a, b) => a.localeCompare(b, "pt-BR"));
    return { brands: Object.entries(brands).sort((a, b) => a[1].localeCompare(b[1], "pt-BR")), fornecedores };
  }, [data, products]);

  async function setManual(fornecedor, value) {
    const next = { ...(settings.carteiraManual || {}) };
    if (value) next[fornecedor] = value; else delete next[fornecedor];
    await persistSettings({ ...settings, carteiraManual: next });
  }

  if (!data || !lookup) {
    return (
      <div className="vivo-page">
        <header className="vivo-page-head"><h1>Visão Geral — Carteira {carteira}</h1></header>
        <McStatusLine loading={loading} error={error} data={data} reload={reload} />
        {data && !lookup && (
          <div className="vivo-alert vivo-alert-warning">
            <AlertTriangle size={16} />
            <span>Nenhuma das planilhas de MC mais recentes tem a aba “Carteira” preenchida (colunas “Carteira A”, “Carteira B” e “AB”).</span>
          </div>
        )}
      </div>
    );
  }
  return (
    <OverviewTab products={products} persistProducts={persistProducts} settings={settings} carteira={carteira} filter={filter}
      notice={<CarteiraNotice info={info} manual={settings.carteiraManual || {}} onSet={setManual} />}
      extraCharts={retornoSeries.some((s) => s.has) ? <CarteiraRetornoChart series={retornoSeries} carteira={carteira} mcMonths={data.months} composicao={composicao}
        links={{ map: settings.mcBrandMap || {}, onLink: setBrandLink, options: linkOptions }} /> : null} />
  );
}

// Carteira: MC R$ do mês (barras, eixo esquerdo) e retorno sobre estoque (linha, eixo
// direito) = MC R$ ÷ estoque médio do mês. Os rótulos de cada eixo usam a cor da série.
const RET_COLOR = "#2a78d6";
function CarteiraRetornoChart({ series, carteira, mcMonths = [], composicao = null, links = null }) {
  const [savingLink, setSavingLink] = useState(false);
  async function link(fornecedores, key) {
    if (!links) return;
    setSavingLink(true);
    try { await links.onLink(fornecedores, key); } finally { setSavingLink(false); }
  }
  const monthsWithData = series.filter((s) => s.has);
  // Mês padrão = mês de referência pela regra de data (até o dia 10, retrasado; depois, anterior),
  // o mesmo do card "Marca em <mês>" — o status "em andamento" da planilha não é confiável.
  const refKey = mcPickRefMonth({ months: mcMonths }).key;
  const defaultMonth = (monthsWithData.find((s) => s.key === refKey) || [...monthsWithData].reverse().find((s) => s.key <= refKey) || monthsWithData[monthsWithData.length - 1] || {}).key;
  const [compMonth, setCompMonth] = useState(defaultMonth);
  const [wrapRef, width] = useElementWidth();
  const [hover, setHover] = useState(null);
  const W = Math.max(width, 280);
  const PAD = { left: 70, right: 52 };
  const n = series.length;
  const band = n ? (W - PAD.left - PAD.right) / n : 1;
  const cx = (i) => PAD.left + i * band + band / 2;
  const H = 190, T = 14, B = 10;
  const mcVals = series.map((s) => (s.has ? s.mc : 0));
  let vMin = Math.min(0, ...mcVals), vMax = Math.max(1, ...mcVals);
  const rVals = series.map((s) => s.ret).filter((r) => r !== null && isFinite(r));
  let rMin = Math.min(0, ...rVals), rMax = Math.max(0.01, ...rVals);
  // Os dois eixos compartilham a posição do zero, para barras e linha partirem da mesma base
  const negFrac = Math.max(vMin < 0 ? -vMin / (vMax - vMin) : 0, rMin < 0 ? -rMin / (rMax - rMin) : 0);
  if (negFrac > 0) { vMin = -negFrac / (1 - negFrac) * vMax; rMin = -negFrac / (1 - negFrac) * rMax; }
  vMax *= 1.1; rMax *= 1.1; vMin *= 1.1; rMin *= 1.1;
  const yV = (v) => T + (H - T - B) * (1 - (v - vMin) / (vMax - vMin));
  const yR = (r) => T + (H - T - B) * (1 - (r - rMin) / (rMax - rMin));
  const bw = Math.max(6, Math.min(30, band * 0.5));
  const barPath = (i, v) => {
    const x0 = cx(i) - bw / 2, x1 = cx(i) + bw / 2, y0 = yV(0), y1 = yV(v);
    const r = Math.min(4, Math.abs(y1 - y0), bw / 2);
    if (Math.abs(y1 - y0) < 0.5) return "";
    if (v >= 0) return `M${x0},${y0} L${x0},${y1 + r} Q${x0},${y1} ${x0 + r},${y1} L${x1 - r},${y1} Q${x1},${y1} ${x1},${y1 + r} L${x1},${y0} Z`;
    return `M${x0},${y0} L${x0},${y1 - r} Q${x0},${y1} ${x0 + r},${y1} L${x1 - r},${y1} Q${x1},${y1} ${x1},${y1 - r} L${x1},${y0} Z`;
  };
  const ticks = [1, 0.5];
  function onMove(e) {
    const rect = e.currentTarget.getBoundingClientRect();
    const i = Math.floor((e.clientX - rect.left - PAD.left) / band);
    setHover(i >= 0 && i < n ? i : null);
  }
  const h = hover !== null ? series[hover] : null;
  const tipLeft = hover !== null && cx(hover) < W * 0.6;
  const last = [...series].reverse().find((s) => s.ret !== null && s.key <= refKey) || null;

  return (
    <div className="vivo-supplier-chart-block vivo-card" style={{ marginBottom: 20 }}>
      <div className="vivo-minichart-header">
        <span className="vivo-capital-chart-label" title="Retorno sobre estoque = MC R$ do mês ÷ estoque médio do mês (custo líquido). Também chamado de CMROI.">
          MC R$ e retorno sobre estoque — carteira {carteira}
        </span>
        {last && (
          <span className="vivo-minichart-current" style={{ display: "flex", gap: 14, alignItems: "baseline" }}>
            <span style={{ fontSize: 11, color: "var(--ink-soft)" }}>{last.fullLabel}</span>
            <span style={{ color: "var(--olive-dark)" }}><strong>{fmtCurrency(last.mc)}</strong></span>
            <span style={{ color: RET_COLOR }}><strong>{fmtPct(last.ret)}</strong> <span style={{ fontSize: 11 }}>s/ estoque</span></span>
          </span>
        )}
      </div>
      <div className="vivo-dual-legend">
        <span><i style={{ background: "var(--olive-dark)", height: 8, width: 10 }} />MC R$ (eixo esq.)</span>
        <span><i style={{ background: RET_COLOR }} />Retorno sobre estoque no mês (eixo dir.)</span>
      </div>
      <div ref={wrapRef} className="vivo-mc-panels" onMouseMove={onMove} onMouseLeave={() => setHover(null)}>
        {width > 0 && (<>
          <svg width={W} height={H} style={{ display: "block" }}>
            {hover !== null && <rect x={PAD.left + hover * band} y={0} width={band} height={H} fill="var(--ink)" opacity="0.045" />}
            {ticks.map((t) => (
              <g key={t}>
                <line x1={PAD.left} x2={W - PAD.right} y1={yV(t * vMax / 1.1)} y2={yV(t * vMax / 1.1)} stroke="var(--line)" strokeDasharray="3,3" />
                <text x={PAD.left - 8} y={yV(t * vMax / 1.1) + 3} fontSize="10" fill="var(--olive-dark)" textAnchor="end">{fmtCompactBRL(t * vMax / 1.1)}</text>
                <text x={W - PAD.right + 8} y={yR(t * rMax / 1.1) + 3} fontSize="10" fill={RET_COLOR} textAnchor="start">{fmtPct(t * rMax / 1.1)}</text>
              </g>
            ))}
            <line x1={PAD.left} x2={W - PAD.right} y1={yV(0)} y2={yV(0)} stroke="var(--ink-soft)" strokeWidth="1" opacity="0.5" />
            <text x={PAD.left - 8} y={yV(0) + 3} fontSize="10" fill="var(--olive-dark)" textAnchor="end">0</text>
            <text x={W - PAD.right + 8} y={yV(0) + 3} fontSize="10" fill={RET_COLOR} textAnchor="start">0%</text>
            {series.map((s, i) => {
              if (!s.has) return null;
              const col = s.mc < 0 ? "var(--rust)" : "var(--olive-dark)";
              return <path key={s.key} d={barPath(i, s.mc)} fill={col} fillOpacity={s.provisional ? 0.35 : 0.9} stroke={s.provisional ? col : "none"} strokeDasharray={s.provisional ? "3,2" : undefined} />;
            })}
            {series.map((s, i) => {
              if (i === 0 || s.ret === null || series[i - 1].ret === null) return null;
              return <line key={s.key} x1={cx(i - 1)} y1={yR(series[i - 1].ret)} x2={cx(i)} y2={yR(s.ret)} stroke={RET_COLOR} strokeWidth="2" strokeLinecap="round" strokeDasharray={s.provisional ? "4,3" : undefined} />;
            })}
            {series.map((s, i) => s.ret === null ? null : (
              <circle key={s.key} cx={cx(i)} cy={yR(s.ret)} r={hover === i ? 5 : 4} fill={s.provisional ? "var(--card)" : RET_COLOR} stroke={s.provisional ? RET_COLOR : "var(--card)"} strokeWidth="2" />
            ))}
          </svg>
          <svg width={W} height={20} style={{ display: "block" }}>
            {series.map((s, i) => (
              mcShowMonthLabel(i, n, band, hover) && <text key={s.key} x={cx(i)} y={13} fontSize="10" fill={hover === i ? "var(--ink)" : "var(--ink-soft)"} fontWeight={hover === i ? 600 : 400} textAnchor="middle">{s.label}</text>
            ))}
          </svg>
          {h && (
            <div className="vivo-chart-tooltip" style={{ top: 10, left: tipLeft ? cx(hover) + band / 2 + 6 : "auto", right: tipLeft ? "auto" : W - cx(hover) + band / 2 + 6 }}>
              <div className="vivo-chart-tooltip-date">{h.fullLabel}{h.provisional ? " · em andamento" : ""}</div>
              {!h.has ? <div className="vivo-chart-tooltip-delta">Sem MC no mês</div> : (<>
                <div className="vivo-mc-tip-row"><span>MC R$</span><b style={{ color: h.mc < 0 ? "#f0a08a" : undefined }}>{fmtCurrency(h.mc)}</b></div>
                <div className="vivo-mc-tip-row"><span>MC %</span><b>{fmtPct(h.pct)}</b></div>
                <div className="vivo-mc-tip-row"><span>Estoque médio</span><b>{h.avg !== null ? fmtCurrency(h.avg) : "sem leitura"}</b></div>
                <div className="vivo-mc-tip-row"><span>Retorno s/ estoque</span><b>{fmtPct(h.ret)}</b></div>
                {h.avg !== null && <div className="vivo-chart-tooltip-delta" style={{ color: "#a39c8a" }}>{h.readings === 0 ? "sem importação no mês (usa a última leitura)" : `${h.readings} leitura(s) de estoque no mês`}</div>}
              </>)}
            </div>
          )}
        </>)}
      </div>
      <div className="vivo-mc-note">
        Retorno sobre estoque = MC R$ do mês ÷ estoque médio do mês (custo líquido, ponderado pelo tempo entre as importações do relatório).
        Considera só os fornecedores da carteira que existem no Vívora; meses sem leitura de estoque ficam sem retorno.
      </div>
      {composicao && (() => {
        const m = mcMonths.find((x) => x.key === compMonth);
        const rows = composicao.entram.map((e) => {
          const b = m && m.brands[e.key];
          return { ...e, nome: b ? b.name : e.fornecedores.join(", "), fat: b ? b.fat : null, mc: b ? b.mc : null };
        });
        const comMc = rows.filter((r) => r.mc !== null).sort((a, b) => b.mc - a.mc);
        const conhecido = (r) => composicao.nomesPlanilha && composicao.nomesPlanilha.has(r.key);
        const semVenda = rows.filter((r) => r.mc === null && conhecido(r)).sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR"));
        const semMc = rows.filter((r) => r.mc === null && !conhecido(r)).sort((a, b) => a.nome.localeCompare(b.nome, "pt-BR"));
        const totFat = comMc.reduce((acc, r) => acc + r.fat, 0), totMc = comMc.reduce((acc, r) => acc + r.mc, 0);
        return (
          <details className="vivo-comp-details">
            <summary>Marcas que compõem a MC da carteira {carteira} ({comMc.length} com MC{semVenda.length ? ` · ${semVenda.length} sem venda no mês` : ""}{semMc.length ? ` · ${semMc.length} sem MC na planilha` : ""}{composicao.fora.length ? ` · ${composicao.fora.length} fora da conta` : ""})</summary>
            <div style={{ display: "flex", alignItems: "center", gap: 8, margin: "10px 0 8px", fontSize: 12 }}>
              Mês:
              <select className="vivo-select-tag" style={{ minWidth: 0 }} value={compMonth || ""} onChange={(e) => setCompMonth(e.target.value)}>
                {[...monthsWithData].reverse().map((sm) => <option key={sm.key} value={sm.key}>{sm.fullLabel}{sm.provisional ? " (em andamento)" : ""}</option>)}
              </select>
            </div>
            <div className="vivo-table-wrap">
              <table className="vivo-table vivo-table-compact">
                <thead><tr><th>Marca (planilha de MC)</th><th>Fornecedor no Vívora</th><th className="num">Faturamento</th><th className="num">MC R$</th><th className="num">MC %</th></tr></thead>
                <tbody>
                  {comMc.map((r) => (
                    <tr key={r.key}>
                      <td>{r.nome}</td>
                      <td style={{ color: "var(--ink-soft)" }}>
                        {r.fornecedores.join(", ")}
                        {links && r.fornecedores.some((f) => links.map[f]) && (
                          <span className="vivo-depara-tag" title="Vínculo feito no Vívora (de-para com a planilha de MC)">
                            vinculado · <a href="#" onClick={(e) => { e.preventDefault(); link(r.fornecedores.filter((f) => links.map[f]), null); }}>desfazer</a>
                          </span>
                        )}
                      </td>
                      <td className="num mono">{fmtCurrency(r.fat)}</td>
                      <td className={"num mono" + (r.mc < 0 ? " vivo-below-min" : "")}>{fmtCurrency(r.mc)}</td>
                      <td className={"num mono" + (r.mc < 0 ? " vivo-below-min" : "")}>{fmtPct(r.fat ? r.mc / r.fat : null)}</td>
                    </tr>
                  ))}
                  <tr className="vivo-order-sheet-total">
                    <td>Total na conta</td><td></td>
                    <td className="num mono">{fmtCurrency(totFat)}</td>
                    <td className="num mono">{fmtCurrency(totMc)}</td>
                    <td className="num mono">{fmtPct(totFat ? totMc / totFat : null)}</td>
                  </tr>
                  {semVenda.map((r) => (
                    <tr key={r.key} title="A marca existe na planilha, mas não teve venda neste mês (MC R$ 0,00)">
                      <td style={{ color: "var(--ink-soft)" }}>sem venda no mês</td>
                      <td style={{ color: "var(--ink-soft)" }}>{r.fornecedores.join(", ")}</td>
                      <td className="num mono" style={{ color: "#bbb" }}>R$ 0,00</td><td className="num mono" style={{ color: "#bbb" }}>R$ 0,00</td><td className="num mono" style={{ color: "#bbb" }}>—</td>
                    </tr>
                  ))}
                  {semMc.map((r) => (
                    <tr key={r.key} title="Esse nome não aparece em nenhum mês da planilha de MC nem na aba Carteira — provavelmente o nome é diferente: escolha a marca correspondente">
                      <td style={{ color: "var(--amber)" }}>sem MC na planilha</td>
                      <td>
                        {r.fornecedores.join(", ")}
                        {links && links.options && (
                          <select className="vivo-select-tag vivo-depara-select" value="" disabled={savingLink} onChange={(e) => e.target.value && link(r.fornecedores, e.target.value)} onClick={(e) => e.stopPropagation()}>
                            <option value="">É qual marca na planilha?</option>
                            {links.options.brands.map(([k, name]) => <option key={k} value={k}>{name}</option>)}
                          </select>
                        )}
                      </td>
                      <td className="num mono" style={{ color: "#bbb" }}>—</td><td className="num mono" style={{ color: "#bbb" }}>—</td><td className="num mono" style={{ color: "#bbb" }}>—</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            {composicao.fora.length > 0 && (
              <div className="vivo-mc-note" style={{ marginTop: 10 }}>
                <strong style={{ color: "var(--amber)" }}>Na aba Carteira, mas fora da conta:</strong>
                <ul style={{ margin: "4px 0 0", paddingLeft: 18 }}>
                  {composicao.fora.map((x) => (
                    <li key={x.name}>
                      {x.name} — {x.motivo}
                      {links && links.options && !x.motivo.startsWith("marca inativa") && (
                        <select className="vivo-select-tag vivo-depara-select" value="" disabled={savingLink} onChange={(e) => e.target.value && link(e.target.value, mcNorm(x.name))}>
                          <option value="">É qual fornecedor no Vívora?</option>
                          {links.options.fornecedores.map((f) => <option key={f} value={f}>{f}</option>)}
                        </select>
                      )}
                    </li>
                  ))}
                </ul>
              </div>
            )}
          </details>
        );
      })()}
    </div>
  );
}

// Capital excedente % atual da marca = capital em excesso ÷ estoque R$ (custo líquido),
// considerando os SKUs não inativados — mesma conta dos cards da tela da marca.
function brandExcessPct(products, fornecedor) {
  let estoque = 0, excesso = 0;
  for (const p of Object.values(products)) {
    if (p.inactive || p.fornecedor !== fornecedor) continue;
    estoque += (p.estoque || 0) * custoLiq(p);
    const q = getStockQuality(p);
    if (q.isExcess) excesso += q.capitalImobilizado;
  }
  return estoque > 0 ? (excesso / estoque) * 100 : null;
}

// Card "Marca em <mês>": faturamento, MC R$ e MC % da marca no mês de referência
// (mesma regra de mês do Pedido Gerado — ver mcPickRefMonth).
// Retorno sobre estoque da marca no último mês FECHADO com MC e estoque médio:
// MC R$ do mês ÷ estoque médio do mês. prods = todos os SKUs da marca (inclusive inativos).
function brandRetorno(data, brandKey, prods) {
  if (!data) return null;
  const stock = buildMonthlyAvgStock(prods);
  const series = buildMcSeries(data, (m) => m.brands[brandKey]);
  const refKey = mcPickRefMonth(data).key;
  for (let i = series.length - 1; i >= 0; i--) {
    const sm = series[i], st = stock[sm.key];
    if (sm.key > refKey) continue;
    if (sm.has && st && st.avg > 0) return { value: sm.mc / st.avg, label: sm.fullLabel, key: sm.key, mc: sm.mc, avg: st.avg };
  }
  return null;
}

// capitalExcPct (opcional): capital excedente % atual da marca, mostrado ao lado do MC %.
// retornoProducts (opcional): produtos para calcular o retorno sobre estoque do último mês
// FECHADO com MC e estoque médio (até o mês de referência do card).
function McBrandMonthCard({ fornecedor, settings, style, capitalExcPct, retornoProducts }) {
  const mc = useMcData();
  const brandKey = (settings && settings.mcBrandMap && settings.mcBrandMap[fornecedor]) || mcNorm(fornecedor);
  const retorno = useMemo(() => {
    if (!retornoProducts || !mc.data) return undefined;
    return brandRetorno(mc.data, brandKey, Object.values(retornoProducts).filter((p) => p.fornecedor === fornecedor));
  }, [retornoProducts, mc.data, fornecedor, brandKey]);
  const mcRef = mcPickRefMonth(mc.data);
  const mcMonth = mcRef.month;
  const mcBrand = mcMonth ? mcMonth.brands[(settings && settings.mcBrandMap && settings.mcBrandMap[fornecedor]) || mcNorm(fornecedor)] : null;
  return (
    <div className="vivo-mc-order-box vivo-card" style={style}>
      <div className="vivo-mc-order-title">Marca em {mcRef.label} <span>· planilha de margem de contribuição</span></div>
      {mc.loading && <div className="vivo-mc-note" style={{ marginTop: 0 }}>Carregando MC…</div>}
      {mc.error && <div className="vivo-mc-note vivo-mc-error" style={{ marginTop: 0 }}>Não foi possível carregar a MC: {mc.error}</div>}
      {mc.data && !mcMonth && <div className="vivo-mc-note" style={{ marginTop: 0 }}>A planilha de MC de {mcRef.label} ainda não tem dados.</div>}
      {mc.data && mcMonth && !mcBrand && <div className="vivo-mc-note" style={{ marginTop: 0 }}>Marca sem vendas em {mcRef.label} na planilha de MC (ou com nome diferente — vincule na seção de MC da tela do fornecedor).</div>}
      {(mcBrand || capitalExcPct !== undefined || retorno !== undefined) && (
        <div className="vivo-mc-order-kpis">
          {mcBrand && (<>
            <div><span>Faturamento</span><strong>{fmtCurrency(mcBrand.fat)}</strong></div>
            <div><span>MC R$</span><strong className={mcBrand.mc < 0 ? "vivo-below-min" : ""}>{fmtCurrency(mcBrand.mc)}</strong></div>
            <div><span>MC %</span><strong className={mcBrand.mc < 0 ? "vivo-below-min" : ""}>{fmtPct(mcBrand.fat ? mcBrand.mc / mcBrand.fat : null)}</strong></div>
          </>)}
          {capitalExcPct !== undefined && (
            <div className="vivo-mc-order-kpi-sep" title="Capital em excesso ÷ estoque R$ da marca, com os valores de hoje (não do mês da MC)">
              <span>Capital Excedente % (hoje)</span>
              <strong style={{ color: capitalExcPct === null ? undefined : capitalExcPct > 10 ? "var(--rust)" : capitalExcPct > 5 ? "var(--amber)" : "var(--olive-dark)" }}>
                {capitalExcPct === null ? "—" : `${capitalExcPct.toFixed(1)}%`}
              </strong>
            </div>
          )}
          {retorno !== undefined && (
            <div className={capitalExcPct === undefined ? "vivo-mc-order-kpi-sep" : undefined}
              title="MC R$ do mês ÷ estoque médio do mês (custo líquido) — última apuração, igual ao gráfico de MC abaixo">
              <span>Retorno s/ estoque</span>
              <strong className={retorno && retorno.value < 0 ? "vivo-below-min" : ""}>{retorno ? fmtPct(retorno.value) : "—"}</strong>
              {retorno && <em>{retorno.label}{retorno.provisional ? " · em andamento" : ""}</em>}
            </div>
          )}
        </div>
      )}
      {mc.data && mcRef.nota && (
        <div className="vivo-mc-order-warn">
          <AlertTriangle size={13} /> {mcRef.nota}
        </div>
      )}
    </div>
  );
}

function mcPickRefMonth(data, now = new Date()) {
  const anterior = mcMonthKeyBack(now, 1), retrasado = mcMonthKeyBack(now, 2);
  const find = (k) => ((data && data.months) || []).find((m) => m.key === k) || null;
  let key = anterior, nota = null;
  if (now.getDate() < MC_REF_DIA_SEGURO) {
    key = retrasado;
    nota = `Até o dia ${MC_REF_DIA_SEGURO - 1} usamos o mês retrasado; a planilha de MC de ${mcMonthLabel(anterior, true)} é considerada finalizada a partir do dia ${MC_REF_DIA_SEGURO}.`;
  } else if (data && !find(anterior)) {
    key = retrasado;
    nota = `A planilha de MC de ${mcMonthLabel(anterior, true)} ainda está vazia — mostrando ${mcMonthLabel(retrasado, true)}.`;
  }
  return { key, label: mcMonthLabel(key, true), month: find(key), nota };
}

function fmtPct(p) {
  if (p === null || p === undefined || !isFinite(p)) return "—";
  return (p * 100).toLocaleString("pt-BR", { minimumFractionDigits: 1, maximumFractionDigits: 1 }) + "%";
}
function fmtCompactBRL(n) {
  return new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL", notation: "compact", maximumFractionDigits: 1 }).format(n || 0);
}

let _mcPromise = null;
function fetchMcData(force) {
  if (!_mcPromise || force) {
    _mcPromise = apiFetch("/api/mc", force ? { cache: "no-store" } : undefined).then(async (r) => {
      const j = await r.json().catch(() => ({}));
      if (!r.ok) throw new Error(j.error || `Erro ${r.status} ao buscar a MC`);
      return j;
    });
    _mcPromise.catch(() => { _mcPromise = null; });
  }
  return _mcPromise;
}

function useMcData() {
  const [state, setState] = useState({ loading: true, data: null, error: null });
  const load = useCallback((force) => {
    setState((s) => ({ ...s, loading: true, error: null }));
    fetchMcData(force)
      .then((data) => setState({ loading: false, data, error: null }))
      .catch((e) => setState({ loading: false, data: null, error: String(e.message || e) }));
  }, []);
  useEffect(() => { load(false); }, [load]);
  return { ...state, reload: () => load(true) };
}

// Estoque médio (R$, custo líquido) por mês "AAAA-MM", ponderado pelo tempo entre
// leituras: cada importação do relatório gera uma leitura (salesHistory) e o valor dela
// vale até a próxima. Inclui SKUs hoje inativos — o estoque deles contou no passado.
// Devolve { "AAAA-MM": { avg, readings } } (readings = importações dentro do mês).
function buildMonthlyAvgStock(productList, now = Date.now()) {
  const byDay = {};
  for (const p of productList) {
    for (const snap of p.salesHistory || []) {
      const dk = dayKey(snap.ts);
      const d = byDay[dk] || (byDay[dk] = { ts: snap.ts, items: {} });
      const prev = d.items[p.codigo];
      if (!prev || snap.ts > prev.ts) {
        const custo = snap.custoLiquido || snap.precoCusto || custoLiq(p);
        d.items[p.codigo] = { ts: snap.ts, v: (snap.estoque ?? 0) * custo };
      }
      if (snap.ts > d.ts) d.ts = snap.ts;
    }
  }
  const pts = Object.values(byDay)
    .map((d) => ({ ts: d.ts, v: Object.values(d.items).reduce((acc, i) => acc + i.v, 0) }))
    .sort((a, b) => a.ts - b.ts);
  const out = {};
  if (!pts.length) return out;
  const first = new Date(pts[0].ts);
  for (let m = new Date(first.getFullYear(), first.getMonth(), 1); m.getTime() <= now; m = new Date(m.getFullYear(), m.getMonth() + 1, 1)) {
    const mStart = m.getTime(), mEnd = Math.min(new Date(m.getFullYear(), m.getMonth() + 1, 1).getTime(), now);
    const start = Math.max(mStart, pts[0].ts);
    if (mEnd <= start) continue;
    let i = 0;
    while (i + 1 < pts.length && pts[i + 1].ts <= start) i++;
    let t = start, area = 0, readings = 0;
    while (t < mEnd) {
      const nextTs = i + 1 < pts.length ? Math.min(pts[i + 1].ts, mEnd) : mEnd;
      area += pts[i].v * (nextTs - t);
      t = nextTs;
      if (i + 1 < pts.length && pts[i + 1].ts <= t && t < mEnd) i++;
    }
    for (const p of pts) if (p.ts >= mStart && p.ts < mEnd) readings++;
    const key = `${m.getFullYear()}-${String(m.getMonth() + 1).padStart(2, "0")}`;
    out[key] = { avg: area / (mEnd - start), readings };
  }
  return out;
}

// ---------- MC em risco (ruptura nos próximos dias) ----------
// Demanda/dia = maior "Vendas 30D" entre as importações dos últimos 30 dias ÷ 30 (evita
// usar um número já derrubado pela ruptura). Estoque abaixo de 5 dias de venda não conta
// (ruptura técnica: sobra que não vale enviar ao Full). Reposição leva sempre 10 dias.
//   dias em falta = 10 − max(0, cobertura − 5), entre 0 e 10  → sem risco só com ≥ 15 dias
//   MC em risco   = dias em falta × demanda/dia × MC por unidade
const RISCO_PRAZO_DIAS = 10;
const RUPTURA_TECNICA_DIAS = 5;
function demandaDiariaRisco(p, now = Date.now()) {
  let best = p.vendas30 || 0, bestTs = null;
  for (const snap of p.salesHistory || []) {
    if (snap.ts < now - 30 * MS_PER_DAY) continue;
    if ((snap.vendas30 || 0) > best) { best = snap.vendas30; bestTs = snap.ts; }
  }
  return { porDia: best / 30, vendas30: best, ts: bestTs };
}
// MC por unidade: planilha de MC (aba Dados Itens), mês FECHADO mais recente em que o SKU
// vendeu — o mês corrente já tem faturamento e unidades, mas a MC ainda não foi calculada.
// "Fechado" = até o mês de referência do card de MC (mcPickRefMonth).
// Sem venda na planilha: preço estimado = custo de nota × 2, com o MC % da marca (estimativa).
function buildMcUnitLookup(data, settings) {
  if (!data || !data.months) return null;
  const refKey = mcPickRefMonth(data).key;
  const months = data.months.filter((m) => m.key <= refKey).sort((a, b) => b.key.localeCompare(a.key));
  const itemUnit = {}, brandPct = {};
  for (const m of months) {
    for (const [sku, r] of Object.entries(m.items || {})) {
      if (itemUnit[sku] === undefined && r.un > 0) itemUnit[sku] = { value: r.mc / r.un, mes: m.key };
    }
    for (const [k, b] of Object.entries(m.brands || {})) {
      if (brandPct[k] === undefined && b.fat > 0) brandPct[k] = b.mc / b.fat;
    }
  }
  return (p) => {
    const u = itemUnit[String(p.codigo).toUpperCase()];
    if (u) return { value: u.value, estimado: false, mes: u.mes };
    const pct = brandPct[settings?.mcBrandMap?.[p.fornecedor] || mcNorm(p.fornecedor)];
    const preco = custoNota(p) * 2;
    if (pct !== undefined && preco > 0) return { value: preco * pct, estimado: true, mes: null };
    return null;
  };
}
function calcMcRisco(p, mcUnitOf, now = Date.now()) {
  const dem = demandaDiariaRisco(p, now);
  if (!(dem.porDia > 0)) return null;
  const cobertura = (p.estoque || 0) / dem.porDia;
  const diasFalta = Math.min(RISCO_PRAZO_DIAS, Math.max(0, RISCO_PRAZO_DIAS - Math.max(0, cobertura - RUPTURA_TECNICA_DIAS)));
  const unit = mcUnitOf ? mcUnitOf(p) : null;
  const risco = unit ? diasFalta * dem.porDia * Math.max(0, unit.value) : null;
  return { cobertura, diasFalta, demanda: dem, unit, risco };
}
function mcRiscoTitle(r) {
  if (!r) return "Sem venda nos últimos 30 dias";
  const linhas = [
    `Cobertura: ${r.cobertura.toLocaleString("pt-BR", { maximumFractionDigits: 1 })} dias (ruptura técnica abaixo de ${RUPTURA_TECNICA_DIAS})`,
    `Dias em falta nos próximos ${RISCO_PRAZO_DIAS}: ${r.diasFalta.toLocaleString("pt-BR", { maximumFractionDigits: 1 })}`,
    `Demanda: ${(r.demanda.porDia).toLocaleString("pt-BR", { maximumFractionDigits: 1 })} un/dia (maior Vendas 30D em 30 dias: ${r.demanda.vendas30}${r.demanda.ts ? `, de ${fmtDateShort(r.demanda.ts)}` : ", hoje"})`,
  ];
  if (r.unit) linhas.push(`MC por unidade: ${fmtCurrency(r.unit.value)}${r.unit.estimado ? " (estimativa: custo de nota × 2 com o MC % da marca)" : ` (planilha de MC, ${mcMonthLabel(r.unit.mes, true)})`}`);
  else linhas.push("Sem MC por unidade (SKU fora da planilha de MC e sem custo/MC da marca)");
  return linhas.join("\n");
}
// Card "MC em risco": soma dos SKUs visíveis (itens com etiqueta Inativo ficam de fora)
function McRiscoKpi({ skus, loading }) {
  const list = skus.filter((p) => p.itemTag !== "inativo" && p.mcRisco && p.mcRisco.risco > 0);
  const total = list.reduce((acc, p) => acc + p.mcRisco.risco, 0);
  const estimado = list.some((p) => p.mcRisco.unit && p.mcRisco.unit.estimado);
  return (
    <div className="vivo-kpi-card" title={`Soma da MC que deixa de entrar se os itens faltarem nos próximos ${RISCO_PRAZO_DIAS} dias (${list.length} SKUs)${estimado ? " — inclui estimativas para SKUs fora da planilha de MC" : ""}`}>
      <span className="vivo-kpi-label">MC em risco ({RISCO_PRAZO_DIAS}d)</span>
      <span className={"vivo-kpi-value" + (total > 0 ? " vivo-kpi-danger" : "")}>{loading && !total ? "…" : fmtCurrency(total)}</span>
      <span className="vivo-kpi-sub">{list.length} SKUs{estimado ? " · com estimativa" : ""}</span>
    </div>
  );
}

// Soma da MC em risco dos SKUs de uma marca (itens com etiqueta Inativo ficam de fora)
function sumMcRisco(prods, mcUnitOf) {
  if (!mcUnitOf) return null;
  let total = 0, count = 0, estimado = false;
  for (const p of prods) {
    if (p.itemTag === "inativo") continue;
    const r = calcMcRisco(p, mcUnitOf);
    if (!r || !(r.risco > 0)) continue;
    total += r.risco; count++;
    if (r.unit && r.unit.estimado) estimado = true;
  }
  return { total, count, estimado };
}
function McRiscoSumCell({ info, loading }) {
  if (!info) return <td className="num mono" style={{ color: "#bbb" }}>{loading ? "…" : "—"}</td>;
  if (!(info.total > 0)) return <td className="num mono" style={{ color: "#bbb" }}>—</td>;
  return (
    <td className="num mono vivo-below-min" title={`${info.count} SKU(s) em risco nos próximos ${RISCO_PRAZO_DIAS} dias${info.estimado ? " — inclui estimativa para SKUs fora da planilha de MC" : ""}`}>
      {info.estimado ? "≈ " : ""}{fmtCurrency(info.total)}
    </td>
  );
}
const MC_RISCO_TH_TITLE = `Soma da MC que deixa de entrar se os SKUs da marca faltarem nos próximos ${RISCO_PRAZO_DIAS} dias (reposição) — estoque abaixo de ${RUPTURA_TECNICA_DIAS} dias de venda não conta`;

function McRiscoCell({ r, loading }) {
  if (loading && !r) return <td className="num mono" style={{ color: "#bbb" }}>…</td>;
  if (!r || r.risco === null) return <td className="num mono" style={{ color: "#bbb" }} title={mcRiscoTitle(r)}>—</td>;
  if (r.risco <= 0) return <td className="num mono" style={{ color: "#bbb" }} title={mcRiscoTitle(r)}>—</td>;
  return <td className="num mono vivo-below-min" title={mcRiscoTitle(r)}>{r.unit.estimado ? "≈ " : ""}{fmtCurrency(r.risco)}</td>;
}

// Série mensal (últimos 12 meses disponíveis) a partir de um "pick" por mês
function buildMcSeries(data, pick) {
  if (!data || !data.months || !data.months.length) return [];
  const months = data.months.slice(-12);
  const multiYear = new Set(months.map((m) => m.key.slice(0, 4))).size > 1;
  const refKey = mcPickRefMonth(data).key; // meses depois dele = em andamento
  return months.map((m) => {
    const r = pick(m);
    const fat = (r && r.fat) || 0;
    const mc = (r && r.mc) || 0;
    return {
      key: m.key, label: mcMonthLabel(m.key, multiYear), fullLabel: mcMonthLabel(m.key, true),
      fat, mc, un: (r && r.un) || 0, pct: fat ? mc / fat : null,
      provisional: m.key > refKey, ch: (r && r.ch) || {}, has: !!r,
    };
  });
}

// Com pouco espaço, mostra só um mês a cada 2 ou 3 (sempre o mais recente e o do mouse)
function mcShowMonthLabel(i, n, band, hover) {
  const step = band < 18 ? 3 : band < 34 ? 2 : 1;
  return hover === i || (n - 1 - i) % step === 0;
}

function useElementWidth() {
  const ref = React.useRef(null);
  const [width, setWidth] = useState(0);
  useEffect(() => {
    const el = ref.current;
    if (!el) return;
    const update = () => setWidth(el.clientWidth);
    update();
    if (typeof ResizeObserver === "undefined") { window.addEventListener("resize", update); return () => window.removeEventListener("resize", update); }
    const ro = new ResizeObserver(update);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);
  return [ref, width];
}

// Dois painéis alinhados pelo mês: barras (R$) em cima, MC embaixo (R$ por padrão, opcional em %).
// Escalas separadas de propósito — nunca dois eixos no mesmo gráfico.
// stock (opcional): estoque médio por mês (buildMonthlyAvgStock) — habilita a opção
// "Retorno s/ estoque" = MC R$ do mês ÷ estoque médio do mês.
function McMonthlyPanels({ series, barKey, barTitle, showUnits, stock = null }) {
  const [wrapRef, width] = useElementWidth();
  const [hover, setHover] = useState(null);
  const [metric, setMetric] = useState("mc");
  const W = Math.max(width, 280);
  const PAD = { left: 64, right: 44 };
  const innerW = W - PAD.left - PAD.right;
  const n = series.length;
  const band = n ? innerW / n : innerW;
  const cx = (i) => PAD.left + i * band + band / 2;

  // Painel de barras
  const BH = 132, BT = 18, BB = 8;
  const bVals = series.map((s) => s[barKey] || 0);
  let bMin = Math.min(0, ...bVals), bMax = Math.max(0, ...bVals);
  if (bMax === bMin) bMax = bMin + 1;
  const by = (v) => BT + (BH - BT - BB) * (1 - (v - bMin) / (bMax - bMin));
  const bw = Math.max(6, Math.min(34, band * 0.56));
  const barPath = (i, v) => {
    const x0 = cx(i) - bw / 2, x1 = cx(i) + bw / 2;
    const y0 = by(0), y1 = by(v);
    const r = Math.min(4, Math.abs(y1 - y0), bw / 2);
    if (Math.abs(y1 - y0) < 0.5) return "";
    if (v >= 0) return `M${x0},${y0} L${x0},${y1 + r} Q${x0},${y1} ${x0 + r},${y1} L${x1 - r},${y1} Q${x1},${y1} ${x1},${y1 + r} L${x1},${y0} Z`;
    return `M${x0},${y0} L${x0},${y1 - r} Q${x0},${y1} ${x0 + r},${y1} L${x1 - r},${y1} Q${x1},${y1} ${x1},${y1 - r} L${x1},${y0} Z`;
  };

  // Painel de MC (R$ ou %)
  const LH = 96, LT = 14, LB = 8;
  const retOf = (s) => {
    const st = stock && stock[s.key];
    return s.has && st && st.avg > 0 ? s.mc / st.avg : null;
  };
  const mcv = (s) => metric === "pct"
    ? (s.pct !== null && isFinite(s.pct) ? s.pct : null)
    : metric === "ret" ? retOf(s)
    : (s.has && isFinite(s.mc) ? s.mc : null);
  const fmtLine = metric === "mc" ? fmtCompactBRL : fmtPct;
  const pVals = series.map(mcv).filter((p) => p !== null);
  let pMin = Math.min(0, ...(pVals.length ? pVals : [0]));
  let pMax = Math.max(metric === "mc" ? 1 : 0.05, ...(pVals.length ? pVals : [0]));
  const pPad = (pMax - pMin) * 0.12;
  pMax += pPad; if (pMin < 0) pMin -= pPad;
  const py = (p) => LT + (LH - LT - LB) * (1 - (p - pMin) / (pMax - pMin));
  const segs = [];
  let cur = [];
  series.forEach((s, i) => {
    if (mcv(s) === null) { if (cur.length) segs.push(cur); cur = []; return; }
    cur.push([cx(i), py(mcv(s)), s.provisional]);
  });
  if (cur.length) segs.push(cur);
  let lastIdx = -1;
  series.forEach((s, i) => { if (mcv(s) !== null) lastIdx = i; });
  // Rótulo do último mês fica do lado oposto ao da linha que chega nele
  const prevMc = lastIdx > 0 ? mcv(series[lastIdx - 1]) : null;
  const lastBelow = lastIdx >= 0 && prevMc !== null && prevMc > mcv(series[lastIdx]) && py(mcv(series[lastIdx])) < LH - 20;

  const h = hover !== null ? series[hover] : null;
  const tipLeft = hover !== null && cx(hover) < W * 0.6;

  function onMove(e) {
    const rect = e.currentTarget.getBoundingClientRect();
    const x = e.clientX - rect.left;
    const i = Math.floor((x - PAD.left) / band);
    setHover(i >= 0 && i < n ? i : null);
  }

  const bandHighlight = (H) => hover !== null && <rect x={PAD.left + hover * band} y={0} width={band} height={H} fill="var(--ink)" opacity="0.045" />;

  return (
    <div ref={wrapRef} className="vivo-mc-panels" onMouseMove={onMove} onMouseLeave={() => setHover(null)}>
      {width > 0 && (<>
        <div className="vivo-mc-panel-title">{barTitle}</div>
        <svg width={W} height={BH} style={{ display: "block" }}>
          {bandHighlight(BH)}
          {[bMax, bMin < 0 ? bMin : null].filter((v) => v !== null && v !== 0).map((v) => (
            <g key={v}>
              <line x1={PAD.left} x2={W - PAD.right} y1={by(v)} y2={by(v)} stroke="var(--line)" strokeDasharray="3,3" />
              <text x={PAD.left - 8} y={by(v) + 3} fontSize="10" fill="var(--ink-soft)" textAnchor="end">{fmtCompactBRL(v)}</text>
            </g>
          ))}
          {series.map((s, i) => {
            const v = s[barKey] || 0;
            const col = v < 0 ? "var(--rust)" : "var(--olive-dark)";
            return <path key={s.key} d={barPath(i, v)} fill={col} fillOpacity={s.provisional ? 0.35 : 1} stroke={s.provisional ? col : "none"} strokeDasharray={s.provisional ? "3,2" : undefined} />;
          })}
          <line x1={PAD.left} x2={W - PAD.right} y1={by(0)} y2={by(0)} stroke="var(--ink-soft)" strokeWidth="1" opacity="0.5" />
          <text x={PAD.left - 8} y={by(0) + 3} fontSize="10" fill="var(--ink-soft)" textAnchor="end">0</text>
        </svg>
        <div className="vivo-mc-line-head">
          <span className="vivo-mc-panel-title" style={{ margin: 0 }} title={metric === "ret" ? "MC R$ do mês ÷ estoque médio do mês (custo líquido) — CMROI mensal" : undefined}>
            {metric === "pct" ? "MC %" : metric === "ret" ? "Retorno s/ estoque (MC ÷ estoque médio)" : "MC R$"}
          </span>
          <div className="vivo-mc-seg">
            <button className={metric === "mc" ? "is-active" : ""} onClick={() => setMetric("mc")}>MC R$</button>
            <button className={metric === "pct" ? "is-active" : ""} onClick={() => setMetric("pct")}>MC %</button>
            {stock && <button className={metric === "ret" ? "is-active" : ""} onClick={() => setMetric("ret")}>Retorno s/ estoque</button>}
          </div>
        </div>
        <svg width={W} height={LH} style={{ display: "block" }}>
          {bandHighlight(LH)}
          {[pMax - pPad, pMin < 0 ? pMin + pPad : null].filter((v) => v !== null && v !== 0 && Math.abs(py(v) - py(0)) > 12).map((v, k) => (
            <g key={k}>
              <line x1={PAD.left} x2={W - PAD.right} y1={py(v)} y2={py(v)} stroke="var(--line)" strokeDasharray="3,3" />
              <text x={PAD.left - 8} y={py(v) + 3} fontSize="10" fill="var(--ink-soft)" textAnchor="end">{fmtLine(v)}</text>
            </g>
          ))}
          <line x1={PAD.left} x2={W - PAD.right} y1={py(0)} y2={py(0)} stroke="var(--ink-soft)" strokeWidth="1" opacity="0.5" />
          <text x={PAD.left - 8} y={py(0) + 3} fontSize="10" fill="var(--ink-soft)" textAnchor="end">{metric === "mc" ? "0" : "0%"}</text>
          {segs.map((seg, k) => seg.length > 1 && seg.slice(1).map((p, j) => (
            <line key={`${k}-${j}`} x1={seg[j][0]} y1={seg[j][1]} x2={p[0]} y2={p[1]} stroke="var(--amber)" strokeWidth="2" strokeLinecap="round" strokeDasharray={p[2] ? "4,3" : undefined} />
          )))}
          {series.map((s, i) => mcv(s) === null ? null : (
            <circle key={s.key} cx={cx(i)} cy={py(mcv(s))} r={hover === i ? 5 : 4} fill={s.provisional ? "var(--card)" : "var(--amber)"} stroke={s.provisional ? "var(--amber)" : "var(--card)"} strokeWidth="2" />
          ))}
          {lastIdx >= 0 && hover === null && (
            <text x={cx(lastIdx) + 6} y={py(mcv(series[lastIdx])) + (lastBelow ? 17 : -9)} fontSize="10.5" fontWeight="600" fill="var(--ink)" textAnchor="end">{fmtLine(mcv(series[lastIdx]))}</text>
          )}
        </svg>
        <svg width={W} height={20} style={{ display: "block" }}>
          {series.map((s, i) => (
            mcShowMonthLabel(i, n, band, hover) && <text key={s.key} x={cx(i)} y={13} fontSize="10" fill={hover === i ? "var(--ink)" : "var(--ink-soft)"} fontWeight={hover === i ? 600 : 400} textAnchor="middle">{s.label}</text>
          ))}
        </svg>
        {h && (
          <div className="vivo-chart-tooltip" style={{ top: 20, left: tipLeft ? cx(hover) + band / 2 + 6 : "auto", right: tipLeft ? "auto" : W - cx(hover) + band / 2 + 6 }}>
            <div className="vivo-chart-tooltip-date">{h.fullLabel}{h.provisional ? " · em andamento" : ""}</div>
            {!h.has ? <div className="vivo-chart-tooltip-delta">Sem vendas no mês</div> : (<>
              <div className="vivo-mc-tip-row"><span>Faturamento</span><b>{fmtCurrency(h.fat)}</b></div>
              <div className="vivo-mc-tip-row"><span>MC R$</span><b style={{ color: h.mc < 0 ? "#f0a08a" : undefined }}>{fmtCurrency(h.mc)}</b></div>
              <div className="vivo-mc-tip-row"><span>MC %</span><b>{fmtPct(h.pct)}</b></div>
              {showUnits && <div className="vivo-mc-tip-row"><span>Unidades</span><b>{fmtNumber(h.un)}</b></div>}
              {stock && (() => {
                const st = stock[h.key];
                if (!st) return <div className="vivo-mc-tip-row"><span>Estoque médio</span><b>sem leitura</b></div>;
                const ret = retOf(h);
                return (<>
                  <div className="vivo-mc-tip-row"><span>Estoque médio</span><b>{fmtCurrency(st.avg)}</b></div>
                  <div className="vivo-mc-tip-row"><span>Retorno s/ estoque</span><b>{fmtPct(ret)}</b></div>
                  <div className="vivo-chart-tooltip-delta" style={{ color: "#a39c8a" }}>{st.readings === 0 ? "sem importação no mês (usa a última leitura)" : `${st.readings} leitura(s) de estoque no mês`}</div>
                </>);
              })()}
            </>)}
          </div>
        )}
      </>)}
    </div>
  );
}

// Cor fixa por canal, na ordem de channelLabels (/api/mc) — a cor segue o canal, nunca a posição.
// A ordem foi validada para daltonismo; amarelo, verde-água e rosa têm pouco contraste com o
// fundo branco, por isso o gráfico sempre oferece a tabela.
const MC_CHANNEL_COLORS = ["#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#e87ba4", "#008300", "#4a3aa7", "#e34948"];
const MC_PCT_LIMIT = 1; // MC % além de ±100% (canal com venda mínima) fica no limite do gráfico

// Uma linha por canal, mês a mês (MC R$ ou MC %). Mesmo alinhamento de meses do McMonthlyPanels.
function McChannelChart({ series, labels }) {
  const [wrapRef, width] = useElementWidth();
  const [hover, setHover] = useState(null);
  const [metric, setMetric] = useState("mc");
  const [hidden, setHidden] = useState({});
  const [focus, setFocus] = useState(null);
  const [showTable, setShowTable] = useState(false);

  const order = Object.keys(labels || {});
  const rank = (ck) => { const i = order.indexOf(ck); return i < 0 ? 99 : i; };
  const colorOf = (ck) => MC_CHANNEL_COLORS[rank(ck)] || "var(--ink-soft)";
  const nameOf = (ck) => (labels && labels[ck]) || ck;
  const channels = useMemo(() => {
    const set = new Set();
    for (const s of series) for (const ck of Object.keys(s.ch)) set.add(ck);
    return [...set].sort((a, b) => rank(a) - rank(b));
  }, [series, labels]);
  const visible = channels.filter((ck) => !hidden[ck]);

  const valueOf = (s, ck, m = metric) => {
    const c = s.ch[ck];
    if (!c) return null;
    const [f, mc] = c;
    return m === "pct" ? (f ? mc / f : null) : mc;
  };
  const fmtVal = (v, m = metric) => (v === null ? "—" : m === "pct" ? fmtPct(v) : fmtCurrency(v));

  const W = Math.max(width, 280);
  const PAD = { left: 64, right: 44 };
  const n = series.length;
  const band = n ? (W - PAD.left - PAD.right) / n : 1;
  const cx = (i) => PAD.left + i * band + band / 2;

  const H = 170, T = 12, B = 8;
  const vals = [];
  for (const s of series) for (const ck of visible) { const v = valueOf(s, ck); if (v !== null && isFinite(v)) vals.push(v); }
  let lo = Math.min(0, ...vals), hi = Math.max(metric === "pct" ? 0.05 : 1, ...vals);
  if (metric === "pct") { lo = Math.max(lo, -MC_PCT_LIMIT); hi = Math.min(hi, MC_PCT_LIMIT); }
  const clipped = metric === "pct" && vals.some((v) => Math.abs(v) > MC_PCT_LIMIT);
  const top = hi, bottom = lo;
  const pad = (hi - lo) * 0.08;
  hi += pad; if (lo < 0) lo -= pad;
  const y = (v) => T + (H - T - B) * (1 - (Math.min(Math.max(v, bottom), top) - lo) / (hi - lo));
  const fmtAxis = (v) => (metric === "pct" ? fmtPct(v) : fmtCompactBRL(v));

  function onMove(e) {
    const rect = e.currentTarget.getBoundingClientRect();
    const i = Math.floor((e.clientX - rect.left - PAD.left) / band);
    setHover(i >= 0 && i < n ? i : null);
  }

  const h = hover !== null ? series[hover] : null;
  const tipLeft = hover !== null && cx(hover) < W * 0.6;
  const tipRows = h ? visible.filter((ck) => h.ch[ck]).sort((a, b) => (valueOf(h, b) ?? -Infinity) - (valueOf(h, a) ?? -Infinity)) : [];
  const fade = (ck) => (focus && focus !== ck ? 0.18 : 1);

  if (!channels.length) return null;

  return (
    <div className="vivo-mc-channels">
      <div className="vivo-mc-ch-toolbar">
        <span className="vivo-mc-panel-title" style={{ margin: 0 }}>MC por canal de venda</span>
        <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
          <div className="vivo-mc-seg">
            <button className={metric === "mc" ? "is-active" : ""} onClick={() => setMetric("mc")}>MC R$</button>
            <button className={metric === "pct" ? "is-active" : ""} onClick={() => setMetric("pct")}>MC %</button>
          </div>
          <div className="vivo-mc-seg">
            <button className={showTable ? "is-active" : ""} onClick={() => setShowTable(!showTable)}>Tabela</button>
          </div>
        </div>
      </div>
      <div className="vivo-mc-legend">
        {channels.map((ck) => (
          <button key={ck} className={hidden[ck] ? "is-off" : ""} title={hidden[ck] ? "Mostrar canal" : "Ocultar canal"}
            onClick={() => setHidden({ ...hidden, [ck]: !hidden[ck] })}
            onMouseEnter={() => !hidden[ck] && setFocus(ck)} onMouseLeave={() => setFocus(null)}>
            <span className="vivo-mc-swatch" style={{ background: colorOf(ck) }} />{nameOf(ck)}
          </button>
        ))}
      </div>
      <div ref={wrapRef} className="vivo-mc-panels" onMouseMove={onMove} onMouseLeave={() => setHover(null)}>
        {width > 0 && (<>
          <svg width={W} height={H} style={{ display: "block" }}>
            {hover !== null && <rect x={PAD.left + hover * band} y={0} width={band} height={H} fill="var(--ink)" opacity="0.045" />}
            {[top, bottom < 0 ? bottom : null].filter((v) => v !== null && v !== 0 && Math.abs(y(v) - y(0)) > 12).map((v, k) => (
              <g key={k}>
                <line x1={PAD.left} x2={W - PAD.right} y1={y(v)} y2={y(v)} stroke="var(--line)" strokeDasharray="3,3" />
                <text x={PAD.left - 8} y={y(v) + 3} fontSize="10" fill="var(--ink-soft)" textAnchor="end">{fmtAxis(v)}</text>
              </g>
            ))}
            <line x1={PAD.left} x2={W - PAD.right} y1={y(0)} y2={y(0)} stroke="var(--ink-soft)" strokeWidth="1" opacity="0.5" />
            <text x={PAD.left - 8} y={y(0) + 3} fontSize="10" fill="var(--ink-soft)" textAnchor="end">{metric === "pct" ? "0%" : "0"}</text>
            {visible.map((ck) => (
              <g key={ck} opacity={fade(ck)}>
                {series.map((s, i) => {
                  if (i === 0) return null;
                  const a = valueOf(series[i - 1], ck), b = valueOf(s, ck);
                  if (a === null || b === null) return null;
                  return <line key={s.key} x1={cx(i - 1)} y1={y(a)} x2={cx(i)} y2={y(b)} stroke={colorOf(ck)} strokeWidth="2" strokeLinecap="round" strokeDasharray={s.provisional ? "4,3" : undefined} />;
                })}
                {series.map((s, i) => {
                  const v = valueOf(s, ck);
                  if (v === null) return null;
                  return <circle key={s.key} cx={cx(i)} cy={y(v)} r={hover === i ? 4.5 : 3.5} fill={s.provisional ? "var(--card)" : colorOf(ck)} stroke={s.provisional ? colorOf(ck) : "var(--card)"} strokeWidth={s.provisional ? 2 : 1.5} />;
                })}
              </g>
            ))}
          </svg>
          <svg width={W} height={20} style={{ display: "block" }}>
            {series.map((s, i) => (
              mcShowMonthLabel(i, n, band, hover) && <text key={s.key} x={cx(i)} y={13} fontSize="10" fill={hover === i ? "var(--ink)" : "var(--ink-soft)"} fontWeight={hover === i ? 600 : 400} textAnchor="middle">{s.label}</text>
            ))}
          </svg>
          {h && (
            <div className="vivo-chart-tooltip" style={{ top: 10, left: tipLeft ? cx(hover) + band / 2 + 6 : "auto", right: tipLeft ? "auto" : W - cx(hover) + band / 2 + 6 }}>
              <div className="vivo-chart-tooltip-date">{h.fullLabel}{h.provisional ? " · em andamento" : ""}</div>
              {!tipRows.length ? <div className="vivo-chart-tooltip-delta">Sem vendas no mês</div> : (
                <div className="vivo-mc-tip-ch">
                  <span /><em>MC %</em><em>MC R$</em>
                  {tipRows.map((ck) => (
                    <React.Fragment key={ck}>
                      <span><i className="vivo-mc-swatch" style={{ background: colorOf(ck) }} />{nameOf(ck)}</span>
                      <b>{fmtVal(valueOf(h, ck, "pct"), "pct")}</b>
                      <b style={{ color: h.ch[ck][1] < 0 ? "#f0a08a" : undefined }}>{fmtVal(valueOf(h, ck, "mc"), "mc")}</b>
                    </React.Fragment>
                  ))}
                </div>
              )}
            </div>
          )}
        </>)}
      </div>
      {clipped && <div className="vivo-mc-note" style={{ marginTop: 2 }}>Meses com MC além de ±100% (canal com venda muito pequena) aparecem no limite do gráfico — passe o mouse para ver o valor real.</div>}
      {showTable && (
        <table className="vivo-table vivo-table-compact vivo-mc-table">
          <thead>
            <tr><th>Mês</th>{visible.map((ck) => <th key={ck} className="num">{nameOf(ck)}</th>)}</tr>
          </thead>
          <tbody>
            {[...series].reverse().filter((s) => visible.some((ck) => s.ch[ck])).map((s) => (
              <tr key={s.key} className={s.provisional ? "is-provisional" : ""}>
                <td>{s.fullLabel}</td>
                {visible.map((ck) => {
                  const v = valueOf(s, ck);
                  return <td key={ck} className={"num mono" + (v !== null && v < 0 ? " vivo-below-min" : "")}>{s.ch[ck] ? fmtVal(v) : ""}</td>;
                })}
              </tr>
            ))}
          </tbody>
        </table>
      )}
    </div>
  );
}

function McStatusLine({ loading, error, data, reload }) {
  if (loading) return <div className="vivo-mc-note">Carregando margem de contribuição…</div>;
  if (error) return (
    <div className="vivo-mc-note vivo-mc-error">
      Não foi possível carregar a MC: {error} <button className="vivo-btn" style={{ marginLeft: 8, padding: "2px 8px", fontSize: 11 }} onClick={reload}>Tentar de novo</button>
    </div>
  );
  return null;
}

// Seção da marca/fornecedor: gráfico + tabela mensal + quebra por canal
function McBrandSection({ fornecedor, settings, persistSettings, products = null }) {
  const { loading, data, error, reload } = useMcData();
  const [openMonth, setOpenMonth] = useState(null);
  const [linkChoice, setLinkChoice] = useState("");
  const manualKey = settings?.mcBrandMap?.[fornecedor] || null;
  const key = manualKey || mcNorm(fornecedor);

  const series = useMemo(() => buildMcSeries(data, (m) => m.brands[key]), [data, key]);
  const mcBrands = useMemo(() => {
    const map = {};
    for (const m of (data && data.months) || []) for (const [k, b] of Object.entries(m.brands)) map[k] = b.name;
    return Object.entries(map).sort((a, b) => a[1].localeCompare(b[1], "pt-BR"));
  }, [data]);
  const found = series.some((s) => s.has);
  const labels = (data && data.channelLabels) || {};
  const brandStock = useMemo(() => (products ? buildMonthlyAvgStock(Object.values(products).filter((p) => p.fornecedor === fornecedor)) : null), [products, fornecedor]);

  async function saveLink(value) {
    if (!persistSettings) return;
    const next = { ...(settings.mcBrandMap || {}) };
    if (value) next[fornecedor] = value; else delete next[fornecedor];
    await persistSettings({ ...settings, mcBrandMap: next });
  }

  return (
    <div className="vivo-supplier-chart-block vivo-card vivo-mc-section">
      <div className="vivo-mc-head">
        <span className="vivo-capital-chart-label">Margem de contribuição — mês a mês</span>
        {data && <span className="vivo-mc-note" style={{ margin: 0 }}>
          {manualKey && <>Vinculada a “{(mcBrands.find(([k]) => k === manualKey) || [])[1] || manualKey}” · <a href="#" onClick={(e) => { e.preventDefault(); saveLink(null); }}>desfazer vínculo</a> · </>}
          <a href="#" onClick={(e) => { e.preventDefault(); reload(); }}>atualizar</a>
        </span>}
      </div>
      <McStatusLine loading={loading} error={error} data={data} reload={reload} />
      {data && !found && (
        <div className="vivo-mc-link">
          <div style={{ marginBottom: 6 }}>Esta marca não foi encontrada nas planilhas de MC com o nome “{fornecedor}”. Se ela aparece lá com outro nome, escolha abaixo:</div>
          <select className="vivo-select-tag" style={{ minWidth: 220 }} value={linkChoice} onChange={(e) => setLinkChoice(e.target.value)}>
            <option value="">Selecione a marca na planilha…</option>
            {mcBrands.map(([k, name]) => <option key={k} value={k}>{name}</option>)}
          </select>
          <button className="vivo-btn vivo-btn-primary" style={{ marginLeft: 8 }} disabled={!linkChoice || !persistSettings} onClick={() => saveLink(linkChoice)}>Vincular</button>
        </div>
      )}
      {data && found && (<>
        <McMonthlyPanels series={series} barKey="fat" barTitle="Faturamento" stock={brandStock} />
        <McChannelChart series={series} labels={labels} />
        <table className="vivo-table vivo-table-compact vivo-mc-table">
          <thead>
            <tr><th>Mês</th><th className="num">Faturamento</th><th className="num">MC R$</th><th className="num">MC %</th><th></th></tr>
          </thead>
          <tbody>
            {[...series].reverse().filter((s) => s.has).map((s) => (
              <React.Fragment key={s.key}>
                <tr className={"vivo-mc-row" + (s.provisional ? " is-provisional" : "")} onClick={() => setOpenMonth(openMonth === s.key ? null : s.key)} style={{ cursor: "pointer" }}>
                  <td>{s.fullLabel}{s.provisional && <span className="vivo-mc-badge">em andamento</span>}</td>
                  <td className="num mono">{fmtCurrency(s.fat)}</td>
                  <td className={"num mono" + (s.mc < 0 ? " vivo-below-min" : "")}>{fmtCurrency(s.mc)}</td>
                  <td className={"num mono" + (s.pct !== null && s.pct < 0 ? " vivo-below-min" : "")}>{fmtPct(s.pct)}</td>
                  <td className="num" style={{ color: "var(--ink-soft)", fontSize: 11 }}>{openMonth === s.key ? "▲ canais" : "▼ canais"}</td>
                </tr>
                {openMonth === s.key && Object.entries(s.ch).sort((a, b) => b[1][0] - a[1][0]).map(([ck, [f, m]]) => (
                  <tr key={ck} className="vivo-mc-subrow">
                    <td style={{ paddingLeft: 22 }}>{labels[ck] || ck}</td>
                    <td className="num mono">{fmtCurrency(f)}</td>
                    <td className={"num mono" + (m < 0 ? " vivo-below-min" : "")}>{fmtCurrency(m)}</td>
                    <td className="num mono">{fmtPct(f ? m / f : null)}</td>
                    <td></td>
                  </tr>
                ))}
              </React.Fragment>
            ))}
          </tbody>
        </table>
        <div className="vivo-mc-note">
          Fonte: planilhas “MARGEM CONTRIBUIÇÃO”, aba Dados (MC já descontada de ADS e devoluções). Meses com algum canal em andamento aparecem tracejados. Clique num mês para ver por canal. A MC por canal vem das colunas de cada canal e pode não somar exatamente a MC total, que já desconta as devoluções.
          {data.errors && data.errors.length > 0 && <span className="vivo-mc-error"> Não foi possível ler: {data.errors.map((e) => e.month).join(", ")}.</span>}
        </div>
      </>)}
    </div>
  );
}

// Bloco do item (painel do produto): faturamento + MC % mês a mês
function McItemBlock({ codigo }) {
  const { loading, data, error, reload } = useMcData();
  const series = useMemo(() => buildMcSeries(data, (m) => m.items[String(codigo).toUpperCase()]), [data, codigo]);
  const found = series.some((s) => s.has);
  return (
    <div className="vivo-drawer-chart-block">
      <div className="vivo-mc-head">
        <span className="vivo-capital-chart-label">Faturamento e MC — mês a mês</span>
      </div>
      <McStatusLine loading={loading} error={error} data={data} reload={reload} />
      {data && !found && <div className="vivo-capital-chart-empty"><span>Sem vendas deste SKU nas planilhas de MC</span></div>}
      {data && found && (<>
        <McMonthlyPanels series={series} barKey="fat" barTitle="Faturamento" showUnits />
        <McChannelChart series={series} labels={data.channelLabels} />
      </>)}
    </div>
  );
}

function SkuDrawer({ product, products, persistProducts, onClose }) {
  const [obsText, setObsText] = useState("");
  const [saving, setSaving] = useState(false);

  const currentProduct = products[product.codigo] || product;
  const observations = currentProduct.observations || [];

  const windowStart = Date.now() - CHART_WINDOW_DAYS * MS_PER_DAY;
  const salesSeries = useMemo(() => (currentProduct.salesHistory || []).filter((s) => s.vendas30 !== undefined && s.ts >= windowStart).sort((a, b) => a.ts - b.ts).map((s) => ({ ts: s.ts, total: s.vendas30 ?? 0 })), [currentProduct.salesHistory]);
  const stockSeries = useMemo(() => (currentProduct.salesHistory || []).filter((s) => s.estoque !== undefined && s.ts >= windowStart).sort((a, b) => a.ts - b.ts).map((s) => ({ ts: s.ts, total: s.estoque ?? 0 })), [currentProduct.salesHistory]);

  // Capital excedente por importação: unidades acima de 90d de cobertura × custo líquido
  const excessSeries = useMemo(() => {
    const custo = custoLiq(currentProduct);
    return (currentProduct.salesHistory || [])
      .filter((s) => s.estoque !== undefined && s.ts >= windowStart)
      .sort((a, b) => a.ts - b.ts)
      .map((s) => {
        const avgDay  = (s.vendas30 || 0) / 30;
        const idealMax = avgDay * STOCK_QUALITY_THRESHOLD_DAYS;
        const excess  = Math.max(0, (s.estoque || 0) - idealMax);
        return { ts: s.ts, capital: excess * custo };
      });
  }, [currentProduct.salesHistory, currentProduct.custoLiquido, currentProduct.precoCusto]);

  async function saveObs() {
    const text = obsText.trim();
    if (!text) return;
    setSaving(true);
    const newObs = { ts: Date.now(), text };
    const next = { ...products, [product.codigo]: { ...products[product.codigo], observations: [newObs, ...observations] } };
    await persistProducts(next);
    setObsText("");
    setSaving(false);
  }

  return (
    <>
      <div className="vivo-drawer-overlay" onClick={onClose} />
      <div className="vivo-drawer">
        <div className="vivo-drawer-header">
          <div>
            <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
              <div className="vivo-drawer-title">{product.item}</div>
              {currentProduct.itemTag && <ItemTagBadge tag={currentProduct.itemTag} />}
            </div>
            <div className="vivo-drawer-sub">{product.codigo} · {product.fornecedor}</div>
          </div>
          <button className="vivo-drawer-close" onClick={onClose}>✕</button>
        </div>
        <div className="vivo-drawer-body">
          <div className="vivo-drawer-chart-block">
            {salesSeries.length >= 2
              ? <MiniLineChart series={salesSeries} valueKey="total" color="var(--olive-dark)" unit="un" title={`Vendas 30D — ${fmtDateShort(salesSeries[0].ts)} a ${fmtDateShort(salesSeries[salesSeries.length-1].ts)}`} />
              : <div className="vivo-capital-chart-empty"><span>Dados insuficientes para gráfico de vendas</span></div>
            }
          </div>
          <div className="vivo-drawer-chart-block">
            {stockSeries.length >= 2
              ? <MiniLineChart series={stockSeries} valueKey="total" color="var(--amber)" unit="un" title={`Estoque — ${fmtDateShort(stockSeries[0].ts)} a ${fmtDateShort(stockSeries[stockSeries.length-1].ts)}`} />
              : <div className="vivo-capital-chart-empty"><span>Dados insuficientes para gráfico de estoque</span></div>
            }
          </div>
          <div className="vivo-drawer-chart-block">
            {excessSeries.length >= 2
              ? <MiniCurrencyChart series={excessSeries} color="var(--rust)" title={`Capital excedente (>90d) — ${fmtDateShort(excessSeries[0].ts)} a ${fmtDateShort(excessSeries[excessSeries.length-1].ts)}`} />
              : <div className="vivo-capital-chart-empty"><span>Dados insuficientes para gráfico de capital excedente</span></div>
            }
          </div>
          <McItemBlock codigo={product.codigo} />
          <div className="vivo-drawer-obs-section">
            <div className="vivo-capital-chart-label" style={{ marginBottom: 8 }}>Observações</div>
            <div className="vivo-drawer-obs-input-row">
              <textarea className="vivo-drawer-obs-input" placeholder="Digite uma observação…" value={obsText} onChange={(e) => setObsText(e.target.value)} onKeyDown={(e) => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); saveObs(); } }} rows={2} />
              <button className="vivo-btn vivo-btn-primary" onClick={saveObs} disabled={saving || !obsText.trim()}>{saving ? "…" : "Salvar"}</button>
            </div>
            <div className="vivo-drawer-obs-hint">Enter para salvar · Shift+Enter para nova linha</div>
            {observations.length > 0 ? (
              <div className="vivo-drawer-obs-list">
                {observations.map((obs, i) => (
                  <div key={i} className="vivo-drawer-obs-item">
                    <span className="vivo-drawer-obs-date">{new Date(obs.ts).toLocaleDateString("pt-BR", { day: "2-digit", month: "short", year: "numeric" })} {new Date(obs.ts).toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" })}</span>
                    <span className="vivo-drawer-obs-text">{obs.text}</span>
                  </div>
                ))}
              </div>
            ) : <p className="vivo-drawer-obs-empty">Nenhuma observação ainda.</p>}
          </div>
        </div>
      </div>
    </>
  );
}

function SupplierDetail({ fornecedor, products, settings, persistProducts, persistSettings, onBack }) {
  const [sortCol, setSortCol] = useState(null);
  const [sortDir, setSortDir] = useState("desc");
  const [statusFilter, setStatusFilter] = useState("all");
  const [itemTagFilter, setItemTagFilter] = useState("all");
  const [itemColWidth, setItemColWidth] = useState(220);
  const [drawerProduct, setDrawerProduct] = useState(null);
  const [showValidade, setShowValidade] = useState(false);
  const [scrollWidth, setScrollWidth] = useState(0);
  const topScrollRef = React.useRef(null);
  const tableWrapRef = React.useRef(null);
  const measureScrollWidth = useCallback(() => { if (tableWrapRef.current) setScrollWidth(tableWrapRef.current.scrollWidth); }, []);
  useEffect(() => { measureScrollWidth(); window.addEventListener("resize", measureScrollWidth); return () => window.removeEventListener("resize", measureScrollWidth); }, [measureScrollWidth]);
  useEffect(() => { measureScrollWidth(); }, [showValidade]); // remede largura ao mostrar/ocultar colunas de validade
  function syncFromTop(e) { if (tableWrapRef.current) tableWrapRef.current.scrollLeft = e.target.scrollLeft; }
  function syncFromTable(e) { if (topScrollRef.current) topScrollRef.current.scrollLeft = e.target.scrollLeft; }

  const TAG_STYLES = {
    escalando: { background: "#e1ecd9", color: "#3c6b2a" },
    liquidacao: { background: "var(--rust-soft)", color: "var(--rust)" },
    inativo: { background: "#e8e8e8", color: "#333" },
  };
  const TAG_LABELS = { escalando: "Escalando", liquidacao: "Liquidação", inativo: "Inativo" };

  function toggleSort(col) {
    if (sortCol === col) setSortDir((d) => d === "asc" ? "desc" : "asc");
    else { setSortCol(col); setSortDir(col === "venceEm" || col === "codigo" ? "asc" : "desc"); }
  }

  function SortBtn({ col }) {
    const active = sortCol === col;
    return <button className="vivo-sort-btn" onClick={() => toggleSort(col)}>{active ? (sortDir === "desc" ? "▼" : "▲") : "⇅"}</button>;
  }

  const tag = settings.supplierTags?.[fornecedor] || null;
  const minOrder = settings.supplierMinOrders?.[fornecedor] || null;
  const excessCodes = useMemo(() => new Set(Object.values(products).filter((p) => !p.inactive && getStockQuality(p).isExcess).map((p) => p.codigo)), [products]);

  const mcData = useMcData();
  const mcUnitOf = useMemo(() => buildMcUnitLookup(mcData.data, settings), [mcData.data, settings]);
  const skus = useMemo(() =>
    Object.values(products)
      .filter((p) => !p.inactive && p.fornecedor === fornecedor)
      .map((p) => {
        const q = getStockQuality(p);
        const avgDay = (p.vendas30 || 0) / 30;
        const coverageDays = avgDay > 0 ? Math.floor((p.estoque || 0) / avgDay) : null;
        const status = q.isExcess ? "excesso" : avgDay > 0 && coverageDays !== null && coverageDays < 15 ? "critico" : "ok";
        const vs = getValidadeStatus(p);
        const mcRisco = calcMcRisco(p, mcUnitOf);
        return { ...p, quality: q, avgDay, coverageDays, status, estoqueR: (p.estoque || 0) * custoLiq(p), capitalExc: q.isExcess ? q.capitalImobilizado : 0, venceEm: vs.status === "semDados" ? null : vs.diasRestantes,
          mcRisco, mcRiscoValue: mcRisco && mcRisco.risco !== null ? mcRisco.risco : -1 };
      })
      .sort((a, b) => (b.vendas30 || 0) - (a.vendas30 || 0)),
    [products, fornecedor, mcUnitOf]);

  const skusSorted = useMemo(() => {
    let list = skus;
    // Inativos ocultos por padrão — só aparecem quando filtro "inativo" ativo
    if (itemTagFilter !== "inativo") list = list.filter((p) => p.itemTag !== "inativo");
    if (itemTagFilter !== "all") list = list.filter((p) => (p.itemTag || "") === itemTagFilter);
    if (statusFilter !== "all") list = list.filter((p) => p.status === statusFilter);
    if (sortCol) {
      list = [...list].sort((a, b) => {
        // "Vence em" / "Últ. Entrada": itens sem dado ficam sempre no fim
        if (sortCol === "venceEm" || sortCol === "ultimaEntrada") {
          const na = a[sortCol] === null || a[sortCol] === undefined;
          const nb = b[sortCol] === null || b[sortCol] === undefined;
          if (na && nb) return 0;
          if (na) return 1;
          if (nb) return -1;
        }
        const va = a[sortCol] ?? -Infinity;
        const vb = b[sortCol] ?? -Infinity;
        if (typeof va === "string" || typeof vb === "string") {
          const cmp = String(va).localeCompare(String(vb), "pt-BR", { numeric: true });
          return sortDir === "asc" ? cmp : -cmp;
        }
        return sortDir === "desc" ? vb - va : va - vb;
      });
    }
    return list;
  }, [skus, statusFilter, itemTagFilter, sortCol, sortDir]);

  const estoqueTotal = skus.reduce((acc, p) => acc + (p.estoque || 0) * custoLiq(p), 0);
  const capitalExcesso = skus.filter((p) => p.quality.isExcess).reduce((acc, p) => acc + p.quality.capitalImobilizado, 0);
  const criticos = skus.filter((p) => p.status === "critico").length;
  const excesso = skus.filter((p) => p.status === "excesso").length;

  const salesSeries = useMemo(() => {
    const byDay = {};
    const cutoff = Date.now() - CHART_WINDOW_DAYS * MS_PER_DAY;
    for (const p of skus) {
      for (const snap of (p.salesHistory || [])) {
        if (snap.ts < cutoff || snap.vendas30 === undefined) continue;
        const dk = dayKey(snap.ts);
        if (!byDay[dk]) byDay[dk] = { ts: snap.ts, items: {} };
        // Guarda só o snapshot mais recente de cada produto naquele dia
        if (!byDay[dk].items[p.codigo] || snap.ts > byDay[dk].items[p.codigo].ts) {
          byDay[dk].items[p.codigo] = { ts: snap.ts, vendas30: snap.vendas30 || 0 };
        }
        if (snap.ts > byDay[dk].ts) byDay[dk].ts = snap.ts;
      }
    }
    // Soma um valor por produto por dia
    return Object.values(byDay)
      .map((d) => ({ ts: d.ts, total: Object.values(d.items).reduce((acc, i) => acc + i.vendas30, 0) }))
      .sort((a, b) => a.ts - b.ts);
  }, [skus]);

  const totalStockSeries = useMemo(() => buildTotalStockSeries(products, fornecedor, CHART_WINDOW_DAYS), [products, fornecedor]);
  const excessStockSeries = useMemo(() => buildExcessStockSeries(products, fornecedor, 90, CHART_WINDOW_DAYS), [products, fornecedor]);

  return (
    <div className="vivo-page">
      <div className="vivo-detail-back" onClick={onBack}>← Voltar para Fornecedores</div>
      <header className="vivo-page-head" style={{ marginTop: 8 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
          <h1 style={{ margin: 0 }}>{fornecedor}</h1>
          {tag && <span className="vivo-tag-chip" style={{ ...TAG_STYLES[tag], padding: "3px 10px", borderRadius: 100, fontSize: 12, fontWeight: 600 }}>{TAG_LABELS[tag]}</span>}
        </div>
      </header>

      <div className="vivo-supplier-kpis">
        <div className="vivo-kpi-card"><span className="vivo-kpi-label">Estoque R$ (custo líq.)</span><span className="vivo-kpi-value">{fmtCurrency(estoqueTotal)}</span></div>
        <div className="vivo-kpi-card"><span className="vivo-kpi-label">Capital em Excesso</span><span className="vivo-kpi-value vivo-kpi-danger">{fmtCurrency(capitalExcesso)}</span></div>
        {(() => {
          const pct = estoqueTotal > 0 ? (capitalExcesso / estoqueTotal) * 100 : 0;
          return (
            <div className="vivo-kpi-card" title="Capital em excesso ÷ estoque R$ da marca (valores atuais)">
              <span className="vivo-kpi-label">Capital em Excesso %</span>
              <span className={"vivo-kpi-value" + (pct > 10 ? " vivo-kpi-danger" : pct > 5 ? " vivo-kpi-warn" : " vivo-above-min")}>{pct.toFixed(1)}%</span>
            </div>
          );
        })()}
        <div className="vivo-kpi-card"><span className="vivo-kpi-label">SKUs Críticos (&lt;15d)</span><span className={"vivo-kpi-value" + (criticos > 0 ? " vivo-kpi-danger" : "")}>{criticos}</span></div>
        <McRiscoKpi skus={skus} loading={mcData.loading} />
        <div className="vivo-kpi-card"><span className="vivo-kpi-label">SKUs em Excesso</span><span className={"vivo-kpi-value" + (excesso > 0 ? " vivo-kpi-warn" : "")}>{excesso}</span></div>
        <div className="vivo-kpi-card"><span className="vivo-kpi-label">Total de SKUs</span><span className="vivo-kpi-value">{skus.length}</span></div>
        {minOrder && <div className="vivo-kpi-card"><span className="vivo-kpi-label">Pedido Mínimo</span><span className="vivo-kpi-value">{fmtCurrency(minOrder)}</span></div>}
      </div>

      {tag !== "inativo" && <McBrandMonthCard fornecedor={fornecedor} settings={settings} style={{ marginTop: 14 }} capitalExcPct={brandExcessPct(products, fornecedor)} retornoProducts={products} />}

      <div className="vivo-supplier-charts">
        <div className="vivo-supplier-chart-block vivo-card">
          <MiniCurrencyChart series={totalStockSeries} color="var(--olive-dark)" title={totalStockSeries.length >= 2 ? `Estoque total (custo líq.) — ${fmtDateShort(totalStockSeries[0].ts)} a ${fmtDateShort(totalStockSeries[totalStockSeries.length-1].ts)}` : "Estoque total em R$"} />
        </div>
        <div className="vivo-supplier-chart-block vivo-card">
          <ExcessDualChart excessSeries={excessStockSeries} totalSeries={totalStockSeries} title={excessStockSeries.length >= 2 ? `Capital excedente (>90d, custo líq.) — ${fmtDateShort(excessStockSeries[0].ts)} a ${fmtDateShort(excessStockSeries[excessStockSeries.length-1].ts)}` : "Capital excedente"} />
        </div>
        <div className="vivo-supplier-chart-block vivo-card">
          <MiniLineChart series={salesSeries} valueKey="total" color="#4a7c6f" unit="un" title={salesSeries.length >= 2 ? `Vendas 30D — ${fmtDateShort(salesSeries[0].ts)} a ${fmtDateShort(salesSeries[salesSeries.length-1].ts)}` : "Vendas 30D totais"} />
        </div>
        {tag !== "inativo" && <McBrandSection fornecedor={fornecedor} settings={settings} persistSettings={persistSettings} products={products} />}
      </div>

      <div style={{ marginTop: 18 }}>
        <div className="vivo-toolbar" style={{ marginBottom: 8 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12 }}>
            <span style={{ color: "var(--ink-soft)" }}>Largura do item:</span>
            <input type="range" min={120} max={500} step={10} value={itemColWidth} onChange={(e) => setItemColWidth(Number(e.target.value))} style={{ width: 100 }} />
            <span style={{ color: "var(--ink-soft)", fontFamily: "monospace" }}>{itemColWidth}px</span>
          </div>
          <button
            className={"vivo-supplier-tag-chip" + (showValidade ? " is-active-neutral" : "")}
            onClick={() => setShowValidade((v) => !v)}
            title="Mostrar/ocultar colunas de validade"
            style={{ fontSize: 12 }}
          >
            🗓 Validade
          </button>
          <div className="vivo-supplier-tag-chips">
            <span className="vivo-supplier-tag-label">Tag item:</span>
            {["all","escalando","liquidacao","inativo"].map((t) => (
              <button key={t}
                className={"vivo-supplier-tag-chip" + (itemTagFilter === t ? (t === "escalando" ? " vivo-stag-escalando is-active" : t === "liquidacao" ? " vivo-stag-liquidacao is-active" : t === "inativo" ? " vivo-stag-inativo is-active" : " is-active-neutral") : "")}
                onClick={() => setItemTagFilter(t)}
              >
                {t === "all" ? "Todas" : ITEM_TAG_LABELS[t]}
              </button>
            ))}
          </div>
          <div className="vivo-supplier-tag-chips">
            <span className="vivo-supplier-tag-label">Situação:</span>
            {["all","ok","critico","excesso"].map((s) => (
              <button key={s} className={"vivo-supplier-tag-chip" + (statusFilter === s ? (s === "ok" ? " vivo-stag-escalando is-active" : s !== "all" ? " vivo-stag-liquidacao is-active" : " is-active-neutral") : "")} onClick={() => setStatusFilter(s)}>
                {s === "all" ? "Todas" : s === "ok" ? "OK" : s === "critico" ? "Crítico" : "Excesso"}
              </button>
            ))}
          </div>
        </div>

        <div className="vivo-top-scrollbar" ref={topScrollRef} onScroll={syncFromTop}><div style={{ width: scrollWidth, height: 1 }} /></div>
        <div className="vivo-table-wrap vivo-card" ref={tableWrapRef} onScroll={syncFromTable}>
          <table className="vivo-table vivo-table-compact">
            <thead>
              <tr>
                <th className="vivo-sticky" style={stickyCol(0, itemColWidth)}>Item</th>
                <th className="vivo-sticky" style={stickyCol(itemColWidth, 96)}>Tag</th>
                <th className="mono vivo-sticky vivo-sticky-last" style={stickyCol(itemColWidth + 96, 64)}>SKU <SortBtn col="codigo" /></th>
                {showValidade && <th className="num" style={{ minWidth: 70 }}>Validade</th>}
                {showValidade && <th className="num">Últ. Entrada <SortBtn col="ultimaEntrada" /></th>}
                {showValidade && <th className="num">Vence em <SortBtn col="venceEm" /></th>}
                <th className="num">Estoque <SortBtn col="estoque" /></th>
                <th className="num">Vendas 30D <SortBtn col="vendas30" /></th>
                <th className="num">Cobertura <SortBtn col="coverageDays" /></th>
                <th className="num" title="Custo líquido (ATON) — usado em relatórios">Custo Líq. <SortBtn col="custoLiquido" /></th>
                <th className="num">Estoque R$ <SortBtn col="estoqueR" /></th>
                <th className="num">Capital Exc. <SortBtn col="capitalExc" /></th>
                <th className="num" title={`MC que deixa de entrar se o item faltar nos próximos ${RISCO_PRAZO_DIAS} dias (reposição) — estoque abaixo de ${RUPTURA_TECNICA_DIAS} dias de venda não conta`}>MC em risco <SortBtn col="mcRiscoValue" /></th>
                <th>Situação</th>
              </tr>
            </thead>
            <tbody>
              {skusSorted.map((p) => (
                <tr key={p.codigo} className={drawerProduct?.codigo === p.codigo ? "is-selected" : ""} style={{ cursor: "pointer" }} onClick={() => setDrawerProduct(drawerProduct?.codigo === p.codigo ? null : p)}>
                  <td className="vivo-sticky" style={{ ...stickyCol(0, itemColWidth), fontWeight: 500 }} title={p.item}>{p.item}</td>
                  <td className="vivo-sticky vivo-sticky-tag" style={stickyCol(itemColWidth, 96)} onClick={(e) => e.stopPropagation()}>
                    <ItemTagSelect product={p} products={products} persistProducts={persistProducts} />
                  </td>
                  <td className="mono vivo-sticky vivo-sticky-last" style={stickyCol(itemColWidth + 96, 64)} title={p.codigo}>{p.codigo}</td>
                  {showValidade && (() => {
                    const vs = getValidadeStatus(p);
                    return (<>
                      <td className="num mono" onClick={(e) => e.stopPropagation()}>
                        <ValidadeMesesInput product={p} products={products} persistProducts={persistProducts} />
                      </td>
                      <td className="num mono" style={{ fontSize: 11 }}>{fmtBrDate(p.ultimaEntrada)}</td>
                      <td className="num" style={{ whiteSpace: "nowrap" }}>
                        {vs.status === "semDados" ? <span style={{ color: "#bbb", fontSize: 12 }}>—</span> : (
                          <span style={{ display: "inline-flex", alignItems: "center", gap: 4, fontSize: 12 }}>
                            <ValidadeIcon status={vs.status} />
                            <span style={{ fontFamily: "monospace", fontSize: 11 }}>{vs.diasRestantes}d</span>
                          </span>
                        )}
                      </td>
                    </>);
                  })()}
                  <td className="num mono">{fmtNumber(p.estoque || 0)}</td>
                  <td className="num mono">{p.vendas30 ?? "—"}</td>
                  <td className={"num mono" + (p.status === "critico" ? " vivo-below-min" : "")}>{p.coverageDays !== null ? `${p.coverageDays}d` : "—"}</td>
                  <td className="num mono" title={p.precoCusto ? `Custo de nota: ${fmtCurrency(p.precoCusto)}` : "Custo de nota não cadastrado"}>{custoLiq(p) ? fmtCurrency(custoLiq(p)) : "—"}</td>
                  <td className="num mono">{fmtCurrency((p.estoque || 0) * custoLiq(p))}</td>
                  <td className={"num mono" + (p.quality.isExcess ? " vivo-below-min" : "")}>{p.quality.isExcess ? fmtCurrency(p.quality.capitalImobilizado) : "—"}</td>
                  <McRiscoCell r={p.mcRisco} loading={mcData.loading} />
                  <td>
                    {p.status === "critico" && <span className="vivo-badge vivo-badge-danger">Crítico</span>}
                    {p.status === "excesso" && <span className="vivo-badge vivo-badge-warn">Excesso</span>}
                    {p.status === "ok" && <span className="vivo-badge vivo-badge-ok">OK</span>}
                  </td>
                </tr>
              ))}
              {skusSorted.length === 0 && <tr><td colSpan={showValidade ? 14 : 11} className="vivo-table-empty">Nenhum item com essa situação.</td></tr>}
            </tbody>
          </table>
        </div>
      </div>

      {/* Comentários do fornecedor */}
      <SupplierComments fornecedor={fornecedor} products={products} persistProducts={persistProducts} />

      {drawerProduct && <SkuDrawer product={drawerProduct} products={products} persistProducts={persistProducts} onClose={() => setDrawerProduct(null)} />}
    </div>
  );
}

// Comentários por fornecedor — salvos em um produto "virtual" de chave __comments__<fornecedor>
function SupplierComments({ fornecedor, products, persistProducts }) {
  const [obsText, setObsText] = useState("");
  const [saving, setSaving]   = useState(false);

  const key = `__supplier_comments__${fornecedor}`;
  const current = products[key] || {};
  const observations = current.observations || [];

  async function saveObs() {
    const text = obsText.trim();
    if (!text) return;
    setSaving(true);
    const newObs = { ts: Date.now(), text };
    const next = {
      ...products,
      [key]: { ...current, observations: [newObs, ...observations] },
    };
    await persistProducts(next);
    setObsText("");
    setSaving(false);
  }

  return (
    <div className="vivo-card" style={{ padding: "18px 20px", marginTop: 18 }}>
      <div className="vivo-capital-chart-label" style={{ marginBottom: 12 }}>Comentários do fornecedor</div>
      <div className="vivo-drawer-obs-input-row">
        <textarea
          className="vivo-drawer-obs-input"
          placeholder="Digite um comentário sobre este fornecedor…"
          value={obsText}
          onChange={(e) => setObsText(e.target.value)}
          onKeyDown={(e) => { if (e.key === "Enter" && !e.shiftKey) { e.preventDefault(); saveObs(); } }}
          rows={2}
        />
        <button className="vivo-btn vivo-btn-primary" onClick={saveObs} disabled={saving || !obsText.trim()}>
          {saving ? "…" : "Salvar"}
        </button>
      </div>
      <div className="vivo-drawer-obs-hint" style={{ marginTop: 4 }}>Enter para salvar · Shift+Enter para nova linha</div>
      {observations.length > 0 ? (
        <div className="vivo-drawer-obs-list" style={{ marginTop: 12 }}>
          {observations.map((obs, i) => (
            <div key={i} className="vivo-drawer-obs-item">
              <span className="vivo-drawer-obs-date">
                {new Date(obs.ts).toLocaleDateString("pt-BR", { day: "2-digit", month: "short", year: "numeric" })}
                {" "}
                {new Date(obs.ts).toLocaleTimeString("pt-BR", { hour: "2-digit", minute: "2-digit" })}
              </span>
              <span className="vivo-drawer-obs-text">{obs.text}</span>
            </div>
          ))}
        </div>
      ) : (
        <p className="vivo-drawer-obs-empty" style={{ marginTop: 10 }}>Nenhum comentário ainda.</p>
      )}
    </div>
  );
}

function MiniCurrencyChart({ series, color, title, metaSeries, metaLabel }) {
  const [hover, setHover] = useState(null);
  const svgRef = React.useRef(null);

  if (!series || series.length < 2) {
    return <div><div className="vivo-minichart-header"><span className="vivo-capital-chart-label">{title}</span></div><div className="vivo-capital-chart vivo-capital-chart-empty"><span>Dados insuficientes</span></div></div>;
  }

  const W = 800, H = 140, PAD = { top: 16, right: 20, bottom: 32, left: 80 };
  const innerW = W - PAD.left - PAD.right, innerH = H - PAD.top - PAD.bottom;
  const values = series.map((s) => s.capital);
  const allValues = [...values];
  const minV = Math.min(...allValues), maxV = Math.max(...allValues), range = maxV - minV || 1;
  const last = series[series.length - 1], first = series[0];
  const tsRange = last.ts - first.ts || 1;
  const toX = (ts) => PAD.left + ((ts - first.ts) / tsRange) * innerW;
  const toY = (v) => PAD.top + innerH - ((v - minV) / range) * innerH;
  const points = series.map((s) => `${toX(s.ts)},${toY(s.capital)}`).join(" ");
  const areaPoints = `${toX(first.ts)},${PAD.top + innerH} ${points} ${toX(last.ts)},${PAD.top + innerH}`;
  const delta = last.capital - first.capital;
  const deltaPct = first.capital > 0 ? ((delta / first.capital) * 100).toFixed(1) : null;
  const gridLines = [0, 0.5, 1].map((pct) => ({ y: PAD.top + innerH - pct * innerH, label: fmtCurrency(minV + pct * range) }));
  const xLabels = useMemo(() => {
    const result = [];
    const d = new Date(first.ts);
    d.setDate(1);
    d.setMonth(d.getMonth() + 1);
    while (d.getTime() <= last.ts) {
      result.push({ ts: d.getTime() });
      d.setMonth(d.getMonth() + 1);
    }
    return result;
  }, [series]);

  function handleMouseMove(e) {
    const svg = svgRef.current; if (!svg) return;
    const rect = svg.getBoundingClientRect();
    const vbX = (e.clientX - rect.left) * (W / rect.width);
    let closest = 0, minDist = Infinity;
    series.forEach((s, i) => { const dist = Math.abs(toX(s.ts) - vbX); if (dist < minDist) { minDist = dist; closest = i; } });
    const prev = closest > 0 ? series[closest - 1] : null;
    setHover({ i: closest, x: toX(series[closest].ts), y: toY(series[closest].capital), value: series[closest].capital, ts: series[closest].ts, diff: prev ? series[closest].capital - prev.capital : null });
  }

  const tooltipLeft = hover ? toX(hover.ts) < PAD.left + innerW * 0.65 : false;
  const gradId = `cgrad-${title.slice(0, 8).replace(/\s/g, "")}`;

  return (
    <div>
      <div className="vivo-minichart-header">
        <span className="vivo-capital-chart-label">{title}</span>
        <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 2 }}>
          <span className="vivo-minichart-current" style={{ color }}>
            {hover ? <><strong>{fmtCurrency(hover.value)}</strong>{hover.diff !== null && <span style={{ fontSize: 11, marginLeft: 8, color: hover.diff > 0 ? color : "var(--olive-dark)" }}>{hover.diff > 0 ? "+" : ""}{fmtCurrency(hover.diff)} vs anterior</span>}</> : <><strong>{fmtCurrency(last.capital)}</strong>{deltaPct && <span style={{ fontSize: 11, marginLeft: 8, color: delta >= 0 ? color : "var(--olive-dark)" }}>{delta >= 0 ? "+" : ""}{deltaPct}% no período</span>}</>}
          </span>
          {metaSeries && metaSeries.length > 0 && (() => {
            const currentMeta = metaSeries[metaSeries.length - 1].capital;
            const currentVal  = hover ? hover.value : last.capital;
            const diff        = currentVal - currentMeta;
            const acima       = diff > 0;
            return (
              <span style={{ fontSize: 11, color: acima ? "var(--rust)" : "var(--olive-dark)", fontFamily: "monospace" }}>
                {acima
                  ? `▲ ${fmtCurrency(diff)} acima da meta de 10%`
                  : `▼ ${fmtCurrency(Math.abs(diff))} abaixo da meta de 10%`}
              </span>
            );
          })()}
        </div>
      </div>
      <div style={{ position: "relative" }}>
        <svg ref={svgRef} viewBox={`0 0 ${W} ${H}`} className="vivo-supplier-chart-svg" preserveAspectRatio="none" onMouseMove={handleMouseMove} onMouseLeave={() => setHover(null)} style={{ cursor: "crosshair" }}>
          <defs><linearGradient id={gradId} x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor={color} stopOpacity="0.2" /><stop offset="100%" stopColor={color} stopOpacity="0.02" /></linearGradient></defs>
          {gridLines.map((g, gi) => (<g key={gi}><line x1={PAD.left} y1={g.y} x2={PAD.left + innerW} y2={g.y} stroke="var(--line)" strokeWidth="1" strokeDasharray="4,3" /><text x={PAD.left - 6} y={g.y + 4} fontSize="8.5" fill="var(--ink-soft)" textAnchor="end">{g.label}</text></g>))}
          <polygon points={areaPoints} fill={`url(#${gradId})`} />
          <polyline points={points} fill="none" stroke={color} strokeWidth="2" strokeLinejoin="round" strokeLinecap="round" />
          {hover && <line x1={hover.x} y1={PAD.top} x2={hover.x} y2={PAD.top + innerH} stroke="var(--ink-soft)" strokeWidth="1" strokeDasharray="3,2" />}
          <circle cx={hover ? hover.x : toX(last.ts)} cy={hover ? hover.y : toY(last.capital)} r={hover ? 5 : 4} fill={hover ? "var(--ink)" : color} stroke="var(--card)" strokeWidth="2" />
          {xLabels.map((lb) => (<g key={lb.ts}><line x1={toX(lb.ts)} y1={PAD.top + innerH} x2={toX(lb.ts)} y2={PAD.top + innerH + 4} stroke="var(--ink-soft)" strokeWidth="1" /><text x={toX(lb.ts)} y={H - 4} fontSize="9" fill="var(--ink-soft)" textAnchor="middle">{new Date(lb.ts).toLocaleDateString("pt-BR", { month: "short" })}</text></g>))}
          <line x1={PAD.left} y1={PAD.top + innerH} x2={PAD.left + innerW} y2={PAD.top + innerH} stroke="var(--line)" strokeWidth="1" />
        </svg>
        {hover && (
          <div className="vivo-chart-tooltip" style={{ left: tooltipLeft ? `calc(${(hover.x / W) * 100}% + 8px)` : "auto", right: tooltipLeft ? "auto" : `calc(${((W - hover.x) / W) * 100}% + 8px)`, top: "4px" }}>
            <div className="vivo-chart-tooltip-date">{new Date(hover.ts).toLocaleDateString("pt-BR", { day: "2-digit", month: "long", year: "numeric" })}</div>
            <div className="vivo-chart-tooltip-value">{fmtCurrency(hover.value)}</div>
            {hover.diff !== null && <div className="vivo-chart-tooltip-delta" style={{ color: hover.diff >= 0 ? color : "var(--olive-dark)" }}>{hover.diff >= 0 ? "+" : ""}{fmtCurrency(hover.diff)} vs importação anterior</div>}
          </div>
        )}
      </div>
    </div>
  );
}

// Capital excedente da marca: R$ (eixo esquerdo) e % do estoque total (eixo direito),
// com a meta de 10% no eixo da direita. Os rótulos de cada eixo usam a cor da sua linha.
const EXCESS_PCT_COLOR = "#2a78d6";
// showMetaGap: mostra quanto o capital excedente está acima/abaixo da meta de 10% em R$.
function ExcessDualChart({ excessSeries, totalSeries, title, showMetaGap = false }) {
  const [hover, setHover] = useState(null);
  const svgRef = React.useRef(null);
  const series = useMemo(() => {
    const totalByDay = Object.fromEntries((totalSeries || []).map((t) => [t.dk, t.capital]));
    return (excessSeries || []).map((e) => {
      const total = totalByDay[e.dk];
      return { ...e, total: total > 0 ? total : null, pct: total > 0 ? e.capital / total : null };
    });
  }, [excessSeries, totalSeries]);

  if (series.length < 2) {
    return <div><div className="vivo-minichart-header"><span className="vivo-capital-chart-label">{title}</span></div><div className="vivo-capital-chart vivo-capital-chart-empty"><span>Dados insuficientes</span></div></div>;
  }

  const W = 800, H = 150, PAD = { top: 16, right: 58, bottom: 32, left: 80 };
  const innerW = W - PAD.left - PAD.right, innerH = H - PAD.top - PAD.bottom;
  const first = series[0], last = series[series.length - 1];
  const tsRange = last.ts - first.ts || 1;
  const toX = (ts) => PAD.left + ((ts - first.ts) / tsRange) * innerW;
  // Eixo R$ começa em zero; eixo % também, e sempre mostra a meta de 10%
  const maxV = Math.max(...series.map((s) => s.capital), 1);
  const pcts = series.map((s) => s.pct).filter((p) => p !== null);
  const maxP = Math.max(0.1, ...pcts) * 1.1;
  const yV = (v) => PAD.top + innerH - (v / maxV) * innerH;
  const yP = (p) => PAD.top + innerH - (p / maxP) * innerH;
  const ptsV = series.map((s) => `${toX(s.ts)},${yV(s.capital)}`).join(" ");
  const ptsP = series.filter((s) => s.pct !== null).map((s) => `${toX(s.ts)},${yP(s.pct)}`).join(" ");
  const area = `${toX(first.ts)},${PAD.top + innerH} ${ptsV} ${toX(last.ts)},${PAD.top + innerH}`;
  const ticks = [0, 0.5, 1];
  const fmtP = (p) => (p * 100).toLocaleString("pt-BR", { maximumFractionDigits: 1 }) + "%";
  const xLabels = [];
  { const d = new Date(first.ts); d.setDate(1); d.setMonth(d.getMonth() + 1); while (d.getTime() <= last.ts) { xLabels.push(d.getTime()); d.setMonth(d.getMonth() + 1); } }

  function onMove(e) {
    const svg = svgRef.current; if (!svg) return;
    const rect = svg.getBoundingClientRect();
    const vbX = (e.clientX - rect.left) * (W / rect.width);
    let best = 0, dist = Infinity;
    series.forEach((s, i) => { const d = Math.abs(toX(s.ts) - vbX); if (d < dist) { dist = d; best = i; } });
    setHover(best);
  }
  const h = hover !== null ? series[hover] : last;
  const tipLeft = hover !== null && toX(h.ts) < PAD.left + innerW * 0.65;

  return (
    <div>
      <div className="vivo-minichart-header">
        <span className="vivo-capital-chart-label">{title}</span>
        <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 2 }}>
          <span className="vivo-minichart-current" style={{ display: "flex", gap: 14, alignItems: "baseline" }}>
            <span style={{ color: "var(--rust)" }}><strong>{fmtCurrency(h.capital)}</strong></span>
            <span style={{ color: EXCESS_PCT_COLOR }}><strong>{h.pct !== null ? fmtP(h.pct) : "—"}</strong> <span style={{ fontSize: 11 }}>do estoque</span></span>
          </span>
          {showMetaGap && h.total !== null && (() => {
            const gap = h.capital - h.total * 0.1;
            return (
              <span style={{ fontSize: 11, color: gap > 0 ? "var(--rust)" : "var(--olive-dark)", fontFamily: "monospace" }}>
                {gap > 0 ? `▲ ${fmtCurrency(gap)} acima da meta de 10%` : `▼ ${fmtCurrency(-gap)} abaixo da meta de 10%`}
              </span>
            );
          })()}
        </div>
      </div>
      <div className="vivo-dual-legend">
        <span><i style={{ background: "var(--rust)" }} />Capital excedente R$ (eixo esq.)</span>
        <span><i style={{ background: EXCESS_PCT_COLOR }} />% do estoque total (eixo dir.)</span>
        <span><i className="is-dashed" style={{ borderColor: EXCESS_PCT_COLOR }} />Meta 10%</span>
      </div>
      <div style={{ position: "relative" }}>
        <svg ref={svgRef} viewBox={`0 0 ${W} ${H}`} className="vivo-supplier-chart-svg" preserveAspectRatio="none" onMouseMove={onMove} onMouseLeave={() => setHover(null)} style={{ cursor: "crosshair" }}>
          <defs><linearGradient id="excess-dual-grad" x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor="var(--rust)" stopOpacity="0.18" /><stop offset="100%" stopColor="var(--rust)" stopOpacity="0.02" /></linearGradient></defs>
          {ticks.map((t) => {
            const y = PAD.top + innerH - t * innerH;
            return (
              <g key={t}>
                <line x1={PAD.left} y1={y} x2={PAD.left + innerW} y2={y} stroke="var(--line)" strokeWidth="1" strokeDasharray="4,3" />
                <text x={PAD.left - 6} y={y + 4} fontSize="8.5" fill="var(--rust)" textAnchor="end">{fmtCurrency(t * maxV)}</text>
                <text x={PAD.left + innerW + 6} y={y + 4} fontSize="8.5" fill={EXCESS_PCT_COLOR} textAnchor="start">{fmtP(t * maxP)}</text>
              </g>
            );
          })}
          <line x1={PAD.left} y1={yP(0.1)} x2={PAD.left + innerW} y2={yP(0.1)} stroke={EXCESS_PCT_COLOR} strokeWidth="1" strokeDasharray="5,4" opacity="0.7" />
          <polygon points={area} fill="url(#excess-dual-grad)" />
          <polyline points={ptsV} fill="none" stroke="var(--rust)" strokeWidth="2" strokeLinejoin="round" strokeLinecap="round" />
          <polyline points={ptsP} fill="none" stroke={EXCESS_PCT_COLOR} strokeWidth="2" strokeLinejoin="round" strokeLinecap="round" />
          {hover !== null && <line x1={toX(h.ts)} y1={PAD.top} x2={toX(h.ts)} y2={PAD.top + innerH} stroke="var(--ink-soft)" strokeWidth="1" strokeDasharray="3,2" />}
          <circle cx={toX(h.ts)} cy={yV(h.capital)} r={4} fill="var(--rust)" stroke="var(--card)" strokeWidth="2" />
          {h.pct !== null && <circle cx={toX(h.ts)} cy={yP(h.pct)} r={4} fill={EXCESS_PCT_COLOR} stroke="var(--card)" strokeWidth="2" />}
          {xLabels.map((ts) => (<g key={ts}><line x1={toX(ts)} y1={PAD.top + innerH} x2={toX(ts)} y2={PAD.top + innerH + 4} stroke="var(--ink-soft)" strokeWidth="1" /><text x={toX(ts)} y={H - 4} fontSize="9" fill="var(--ink-soft)" textAnchor="middle">{new Date(ts).toLocaleDateString("pt-BR", { month: "short" })}</text></g>))}
          <line x1={PAD.left} y1={PAD.top + innerH} x2={PAD.left + innerW} y2={PAD.top + innerH} stroke="var(--line)" strokeWidth="1" />
        </svg>
        {hover !== null && (
          <div className="vivo-chart-tooltip" style={{ left: tipLeft ? `calc(${(toX(h.ts) / W) * 100}% + 8px)` : "auto", right: tipLeft ? "auto" : `calc(${((W - toX(h.ts)) / W) * 100}% + 8px)`, top: "4px" }}>
            <div className="vivo-chart-tooltip-date">{new Date(h.ts).toLocaleDateString("pt-BR", { day: "2-digit", month: "long", year: "numeric" })}</div>
            <div className="vivo-mc-tip-row"><span>Capital excedente</span><b>{fmtCurrency(h.capital)}</b></div>
            <div className="vivo-mc-tip-row"><span>% do estoque</span><b>{h.pct !== null ? fmtP(h.pct) : "—"}</b></div>
          </div>
        )}
      </div>
    </div>
  );
}

function MiniLineChart({ series, valueKey, color, unit, title }) {
  const [hover, setHover] = useState(null);
  const svgRef = React.useRef(null);

  if (!series || series.length < 2) return <div className="vivo-capital-chart vivo-capital-chart-empty"><span>Dados insuficientes</span></div>;

  const W = 800, H = 140, PAD = { top: 16, right: 20, bottom: 32, left: 56 };
  const innerW = W - PAD.left - PAD.right, innerH = H - PAD.top - PAD.bottom;
  const values = series.map((s) => s[valueKey]);
  const minV = Math.min(...values), maxV = Math.max(...values), range = maxV - minV || 1;
  const last = series[series.length - 1], first = series[0];
  const tsRange = last.ts - first.ts || 1;
  const toX = (ts) => PAD.left + ((ts - first.ts) / tsRange) * innerW;
  const toY = (v) => PAD.top + innerH - ((v - minV) / range) * innerH;
  const points = series.map((s) => `${toX(s.ts)},${toY(s[valueKey])}`).join(" ");
  const areaPoints = `${toX(first.ts)},${PAD.top + innerH} ${points} ${toX(last.ts)},${PAD.top + innerH}`;
  const delta = last[valueKey] - first[valueKey];
  const deltaPct = first[valueKey] > 0 ? ((delta / first[valueKey]) * 100).toFixed(1) : null;
  const gridLines = [0, 0.5, 1].map((pct) => ({ y: PAD.top + innerH - pct * innerH, label: Math.round(minV + pct * range) }));
  const xLabels = useMemo(() => {
    const result = [];
    const d = new Date(first.ts);
    d.setDate(1);
    d.setMonth(d.getMonth() + 1);
    while (d.getTime() <= last.ts) {
      result.push({ ts: d.getTime() });
      d.setMonth(d.getMonth() + 1);
    }
    return result;
  }, [series]);

  function handleMouseMove(e) {
    const svg = svgRef.current; if (!svg) return;
    const rect = svg.getBoundingClientRect();
    const vbX = (e.clientX - rect.left) * (W / rect.width);
    let closest = 0, minDist = Infinity;
    series.forEach((s, i) => { const dist = Math.abs(toX(s.ts) - vbX); if (dist < minDist) { minDist = dist; closest = i; } });
    const prev = closest > 0 ? series[closest - 1] : null;
    setHover({ i: closest, x: toX(series[closest].ts), y: toY(series[closest][valueKey]), value: series[closest][valueKey], ts: series[closest].ts, diff: prev ? series[closest][valueKey] - prev[valueKey] : null });
  }

  const tooltipLeft = hover ? toX(hover.ts) < PAD.left + innerW * 0.65 : false;

  return (
    <div>
      <div className="vivo-minichart-header">
        <span className="vivo-capital-chart-label">{title}</span>
        <span className="vivo-minichart-current" style={{ color }}>
          {hover ? <><strong>{hover.value.toLocaleString("pt-BR")} {unit}</strong>{hover.diff !== null && <span style={{ fontSize: 11, marginLeft: 8, color: hover.diff > 0 ? color : "var(--rust)" }}>{hover.diff > 0 ? "+" : ""}{hover.diff.toLocaleString("pt-BR")} vs anterior</span>}</> : <><strong>{last[valueKey].toLocaleString("pt-BR")} {unit}</strong>{deltaPct && <span style={{ fontSize: 11, marginLeft: 8, color: delta >= 0 ? color : "var(--rust)" }}>{delta >= 0 ? "+" : ""}{deltaPct}% no período</span>}</>}
        </span>
      </div>
      <div style={{ position: "relative" }}>
        <svg ref={svgRef} viewBox={`0 0 ${W} ${H}`} className="vivo-supplier-chart-svg" preserveAspectRatio="none" onMouseMove={handleMouseMove} onMouseLeave={() => setHover(null)} style={{ cursor: "crosshair" }}>
          <defs><linearGradient id={`grad-${valueKey}`} x1="0" y1="0" x2="0" y2="1"><stop offset="0%" stopColor={color} stopOpacity="0.2" /><stop offset="100%" stopColor={color} stopOpacity="0.02" /></linearGradient></defs>
          {gridLines.map((g) => (<g key={g.y}><line x1={PAD.left} y1={g.y} x2={PAD.left + innerW} y2={g.y} stroke="var(--line)" strokeWidth="1" strokeDasharray="4,3" /><text x={PAD.left - 6} y={g.y + 4} fontSize="9" fill="var(--ink-soft)" textAnchor="end">{g.label.toLocaleString("pt-BR")}</text></g>))}
          <polygon points={areaPoints} fill={`url(#grad-${valueKey})`} />
          <polyline points={points} fill="none" stroke={color} strokeWidth="2" strokeLinejoin="round" strokeLinecap="round" />
          {hover && <line x1={hover.x} y1={PAD.top} x2={hover.x} y2={PAD.top + innerH} stroke="var(--ink-soft)" strokeWidth="1" strokeDasharray="3,2" />}
          <circle cx={hover ? hover.x : toX(last.ts)} cy={hover ? hover.y : toY(last[valueKey])} r={hover ? 5 : 4} fill={hover ? "var(--ink)" : color} stroke="var(--card)" strokeWidth="2" />
          {xLabels.map((lb) => (<g key={lb.ts}><line x1={toX(lb.ts)} y1={PAD.top + innerH} x2={toX(lb.ts)} y2={PAD.top + innerH + 4} stroke="var(--ink-soft)" strokeWidth="1" /><text x={toX(lb.ts)} y={H - 4} fontSize="9" fill="var(--ink-soft)" textAnchor="middle">{new Date(lb.ts).toLocaleDateString("pt-BR", { month: "short" })}</text></g>))}
          <line x1={PAD.left} y1={PAD.top + innerH} x2={PAD.left + innerW} y2={PAD.top + innerH} stroke="var(--line)" strokeWidth="1" />
        </svg>
        {hover && (
          <div className="vivo-chart-tooltip" style={{ left: tooltipLeft ? `calc(${(hover.x / W) * 100}% + 8px)` : "auto", right: tooltipLeft ? "auto" : `calc(${((W - hover.x) / W) * 100}% + 8px)`, top: "4px" }}>
            <div className="vivo-chart-tooltip-date">{new Date(hover.ts).toLocaleDateString("pt-BR", { day: "2-digit", month: "long", year: "numeric" })}</div>
            <div className="vivo-chart-tooltip-value">{hover.value.toLocaleString("pt-BR")} {unit}</div>
            {hover.diff !== null && <div className="vivo-chart-tooltip-delta" style={{ color: hover.diff >= 0 ? color : "var(--rust)" }}>{hover.diff >= 0 ? "+" : ""}{hover.diff.toLocaleString("pt-BR")} vs importação anterior</div>}
          </div>
        )}
      </div>
    </div>
  );
}

// ====================== OVERVIEW TAB ======================
function OverviewTab({ products: allProducts, persistProducts, settings, carteira = null, filter = null, notice = null, extraCharts = null }) {
  // Visão por carteira: mesma tela, calculada só com os produtos da carteira.
  // O painel do SKU continua recebendo todos os produtos (ele grava o objeto inteiro).
  const products = useMemo(() => (
    filter ? Object.fromEntries(Object.entries(allProducts).filter(([, p]) => filter(p))) : allProducts
  ), [allProducts, filter]);
  const [sortCol, setSortCol]   = useState("capitalExc");
  const [sortDir, setSortDir]   = useState("desc");
  const [drawerProduct, setDrawerProduct] = useState(null);
  const [validadeFilter, setValidadeFilter] = useState("all"); // "all"|"vermelho"|"amarelo"|"verde"
  const [scrollWidth, setScrollWidth] = useState(0);
  const topScrollRef = React.useRef(null);
  const tableWrapRef = React.useRef(null);
  const measureScrollWidth = useCallback(() => { if (tableWrapRef.current) setScrollWidth(tableWrapRef.current.scrollWidth); }, []);
  useEffect(() => { measureScrollWidth(); window.addEventListener("resize", measureScrollWidth); return () => window.removeEventListener("resize", measureScrollWidth); }, [measureScrollWidth]);
  function syncFromTop(e) { if (tableWrapRef.current) tableWrapRef.current.scrollLeft = e.target.scrollLeft; }
  function syncFromTable(e) { if (topScrollRef.current) topScrollRef.current.scrollLeft = e.target.scrollLeft; }

  function toggleSort(col) {
    if (sortCol === col) setSortDir((d) => d === "asc" ? "desc" : "asc");
    else { setSortCol(col); setSortDir(col === "venceEm" || col === "codigo" || col === "fornecedor" ? "asc" : "desc"); }
  }

  function SortBtn({ col }) {
    const active = sortCol === col;
    return (
      <button className="vivo-sort-btn" onClick={() => toggleSort(col)}>
        {active ? (sortDir === "desc" ? "▼" : "▲") : "⇅"}
      </button>
    );
  }

  const mcData = useMcData();
  const mcUnitOf = useMemo(() => buildMcUnitLookup(mcData.data, settings), [mcData.data, settings]);

  // Todos os produtos ativos com métricas calculadas
  const skus = useMemo(() => {
    return Object.values(products)
      .filter((p) => !p.inactive)
      .map((p) => {
        const q          = getStockQuality(p);
        const avgDay     = (p.vendas30 || 0) / 30;
        const coverageDays = avgDay > 0 ? Math.floor((p.estoque || 0) / avgDay) : null;
        const status     = q.isExcess
          ? "excesso"
          : avgDay > 0 && coverageDays !== null && coverageDays < 15
            ? "critico" : "ok";
        const validadeStatus = getValidadeStatus(p);
        const mcRisco = calcMcRisco(p, mcUnitOf);
        return {
          ...p, quality: q, avgDay, coverageDays, status, validadeStatus,
          venceEm:    validadeStatus.status === "semDados" ? null : validadeStatus.diasRestantes,
          estoqueR:   (p.estoque || 0) * custoLiq(p),
          capitalExc: q.capitalImobilizado,
          mcRisco, mcRiscoValue: mcRisco && mcRisco.risco !== null ? mcRisco.risco : -1,
        };
      });
  }, [products, mcUnitOf]);

  const skusSorted = useMemo(() => {
    return [...skus]
      .filter((p) => p.itemTag !== "inativo") // inativos ocultos por padrão na visão geral
      .filter((p) => validadeFilter === "all" || p.validadeStatus.status === validadeFilter)
      .sort((a, b) => {
        // "Vence em" / "Últ. Entrada": itens sem dado ficam sempre no fim
        if (sortCol === "venceEm" || sortCol === "ultimaEntrada") {
          const na = a[sortCol] === null || a[sortCol] === undefined;
          const nb = b[sortCol] === null || b[sortCol] === undefined;
          if (na && nb) return 0;
          if (na) return 1;
          if (nb) return -1;
        }
        const va = a[sortCol] ?? -Infinity;
        const vb = b[sortCol] ?? -Infinity;
        if (typeof va === "string") return sortDir === "asc" ? va.localeCompare(vb, "pt-BR", { numeric: true }) : vb.localeCompare(va, "pt-BR", { numeric: true });
        return sortDir === "desc" ? vb - va : va - vb;
      });
  }, [skus, sortCol, sortDir, validadeFilter]);

  const { page, setPage, totalPages, pageItems, totalCount } = usePagination(skusSorted);

  // Série de capital excedente global (todos os fornecedores)
  const excessCodes = useMemo(() => new Set(skus.filter((p) => p.quality.isExcess).map((p) => p.codigo)), [skus]);
  const excessSeries    = useMemo(() => buildExcessStockSeries(products, "all", 90, CHART_WINDOW_DAYS), [products]);
  const totalStockSeries = useMemo(() => buildTotalStockSeries(products, "all", CHART_WINDOW_DAYS), [products]);

  // KPIs calculados a partir dos dados atuais (mesma lógica da tabela)
  const totalCapital  = skus.reduce((acc, p) => acc + p.capitalExc, 0);
  const totalEstoque  = skus.reduce((acc, p) => acc + p.estoqueR, 0);
  const pctExcesso    = totalEstoque > 0 ? (totalCapital / totalEstoque) * 100 : 0;

  // Nota: o gráfico pode diferir levemente do KPI porque usa snapshots históricos
  // (custoLiq pode ter sido atualizado após a última importação).
  // A meta é calculada sobre o estoque total histórico para consistência com o gráfico.
  const criticos      = skus.filter((p) => p.status === "critico").length;
  const emExcesso     = skus.filter((p) => p.status === "excesso").length;

  return (
    <div className="vivo-page">
      <header className="vivo-page-head">
        <h1>{carteira ? `Visão Geral — Carteira ${carteira}` : "Visão Geral"}</h1>
        <p>{carteira
          ? `Produtos ativos da carteira ${carteira} (${new Set(Object.values(products).map((p) => p.fornecedor)).size} fornecedores) — capital excedente calculado pelo custo líquido.`
          : "Todos os produtos ativos — capital excedente calculado pelo custo líquido."}</p>
      </header>

      {notice}

      {/* KPIs */}
      <div className="vivo-supplier-kpis" style={{ marginBottom: 20 }}>
        <div className="vivo-kpi-card">
          <span className="vivo-kpi-label">Estoque Total R$</span>
          <span className="vivo-kpi-value">{fmtCurrency(totalEstoque)}</span>
        </div>
        <div className="vivo-kpi-card">
          <span className="vivo-kpi-label">Capital Excedente</span>
          <span className="vivo-kpi-value vivo-kpi-danger">{fmtCurrency(totalCapital)}</span>
        </div>
        <div className="vivo-kpi-card">
          <span className="vivo-kpi-label">% Excedente / Estoque</span>
          <span className={"vivo-kpi-value" + (pctExcesso > 10 ? " vivo-kpi-danger" : pctExcesso > 5 ? " vivo-kpi-warn" : " vivo-above-min")}>
            {pctExcesso.toFixed(1)}%
          </span>
        </div>
        <div className="vivo-kpi-card">
          <span className="vivo-kpi-label">SKUs Críticos</span>
          <span className={"vivo-kpi-value" + (criticos > 0 ? " vivo-kpi-danger" : "")}>{criticos}</span>
        </div>
        <McRiscoKpi skus={skus} loading={mcData.loading} />
        <div className="vivo-kpi-card">
          <span className="vivo-kpi-label">SKUs em Excesso</span>
          <span className={"vivo-kpi-value" + (emExcesso > 0 ? " vivo-kpi-warn" : "")}>{emExcesso}</span>
        </div>
        <div className="vivo-kpi-card">
          <span className="vivo-kpi-label">Total de SKUs</span>
          <span className="vivo-kpi-value">{skus.length}</span>
        </div>
      </div>

      {/* Gráfico de estoque total */}
      <div className="vivo-supplier-chart-block vivo-card" style={{ marginBottom: 16 }}>
        <MiniCurrencyChart
          series={totalStockSeries}
          color="var(--olive-dark)"
          title={totalStockSeries.length >= 2
            ? `Estoque total (custo líq.) — ${fmtDateShort(totalStockSeries[0].ts)} a ${fmtDateShort(totalStockSeries[totalStockSeries.length-1].ts)}`
            : "Estoque total em R$"}
        />
      </div>

      {/* Capital excedente: R$ (eixo esq.) e % do estoque total (eixo dir.), com a meta de 10% */}
      <div className="vivo-supplier-chart-block vivo-card" style={{ marginBottom: 20 }}>
        <ExcessDualChart
          excessSeries={excessSeries}
          totalSeries={totalStockSeries}
          showMetaGap
          title={excessSeries.length >= 2
            ? `Capital excedente total (>90d, custo líq.) — ${fmtDateShort(excessSeries[0].ts)} a ${fmtDateShort(excessSeries[excessSeries.length-1].ts)}`
            : "Capital excedente total (>90d de cobertura)"}
        />
      </div>

      {extraCharts}

      {/* Filtro de validade */}
      <div className="vivo-toolbar" style={{ marginBottom: 10 }}>
        <div className="vivo-supplier-tag-chips">
          <span className="vivo-supplier-tag-label">Validade:</span>
          {[
            { value: "all",      label: "Todas" },
            { value: "vermelho", label: "🔴 ≤60d" },
            { value: "amarelo",  label: "🟡 ≤90d" },
            { value: "verde",    label: "✅ >90d" },
          ].map((opt) => (
            <button
              key={opt.value}
              className={"vivo-supplier-tag-chip" + (validadeFilter === opt.value ? " is-active-neutral" : "")}
              onClick={() => setValidadeFilter(opt.value)}
            >
              {opt.label}
            </button>
          ))}
        </div>
      </div>

      {/* Tabela geral de SKUs */}
      <div className="vivo-top-scrollbar" ref={topScrollRef} onScroll={syncFromTop}><div style={{ width: scrollWidth, height: 1 }} /></div>
      <div className="vivo-table-wrap vivo-card" ref={tableWrapRef} onScroll={syncFromTable}>
        <table className="vivo-table vivo-table-compact">
          <thead>
            <tr>
              <th className="vivo-sticky" style={stickyCol(0, 200)}>Item</th>
              <th className="vivo-sticky" style={stickyCol(200, 80)}>Tag</th>
              <th className="vivo-sticky" style={stickyCol(280, 112)}>Fornecedor <SortBtn col="fornecedor" /></th>
              <th className="mono vivo-sticky vivo-sticky-last" style={stickyCol(392, 64)}>SKU <SortBtn col="codigo" /></th>
              <th className="num">Estoque <SortBtn col="estoque" /></th>
              <th className="num">Vendas 30D <SortBtn col="vendas30" /></th>
              <th className="num">Cobertura <SortBtn col="coverageDays" /></th>
              <th className="num">Custo Líq. <SortBtn col="custoLiquido" /></th>
              <th className="num">Estoque R$ <SortBtn col="estoqueR" /></th>
              <th className="num">Capital Exc. <SortBtn col="capitalExc" /></th>
              <th className="num" title={`MC que deixa de entrar se o item faltar nos próximos ${RISCO_PRAZO_DIAS} dias (reposição) — estoque abaixo de ${RUPTURA_TECNICA_DIAS} dias de venda não conta`}>MC em risco <SortBtn col="mcRiscoValue" /></th>
              <th>Situação</th>
              <th className="num">Últ. Entrada <SortBtn col="ultimaEntrada" /></th>
              <th className="num" title="Dias até o vencimento (última entrada + validade)">Vence em <SortBtn col="venceEm" /></th>
            </tr>
          </thead>
          <tbody>
            {pageItems.map((p) => (
              <tr
                key={p.codigo}
                style={{ cursor: "pointer" }}
                className={drawerProduct?.codigo === p.codigo ? "is-selected" : ""}
                onClick={() => setDrawerProduct(drawerProduct?.codigo === p.codigo ? null : p)}
              >
                <td className="vivo-item-cell vivo-sticky" style={stickyCol(0, 200)} title={p.item}>{p.item}</td>
                <td className="vivo-sticky" style={stickyCol(200, 80)}>
                  <ItemTagBadge tag={p.itemTag} />
                </td>
                <td className="vivo-sticky" style={stickyCol(280, 112)} title={p.fornecedor}>{p.fornecedor}</td>
                <td className="mono vivo-sticky vivo-sticky-last" style={stickyCol(392, 64)} title={p.codigo}>{p.codigo}</td>
                <td className="num mono">{fmtNumber(p.estoque || 0)}</td>
                <td className="num mono">{p.vendas30 ?? "—"}</td>
                <td className={"num mono" + (p.status === "critico" ? " vivo-below-min" : "")}>
                  {p.coverageDays !== null ? `${p.coverageDays}d` : "—"}
                </td>
                <td className="num mono" title={p.precoCusto ? `Custo de nota: ${fmtCurrency(p.precoCusto)}` : ""}>
                  {custoLiq(p) ? fmtCurrency(custoLiq(p)) : "—"}
                </td>
                <td className="num mono">{fmtCurrency(p.estoqueR)}</td>
                <td className={"num mono" + (p.quality.isExcess ? " vivo-below-min" : "")}>
                  {p.quality.isExcess ? fmtCurrency(p.capitalExc) : "—"}
                </td>
                <McRiscoCell r={p.mcRisco} loading={mcData.loading} />
                <td>
                  {p.status === "critico" && <span className="vivo-badge vivo-badge-danger">Crítico</span>}
                  {p.status === "excesso" && <span className="vivo-badge vivo-badge-warn">Excesso</span>}
                  {p.status === "ok"      && <span className="vivo-badge vivo-badge-ok">OK</span>}
                </td>
                <td className="num mono" style={{ fontSize: 11, whiteSpace: "nowrap" }}>{fmtBrDate(p.ultimaEntrada)}</td>
                <td className="num" style={{ whiteSpace: "nowrap" }}>
                  {p.validadeStatus.status === "semDados" ? <span style={{ color: "#bbb", fontSize: 12 }}>—</span> : (
                    <span style={{ display: "inline-flex", alignItems: "center", gap: 4, fontSize: 12 }}>
                      <ValidadeIcon status={p.validadeStatus.status} size={13} />
                      <span style={{ fontFamily: "monospace", fontSize: 11 }}>{p.validadeStatus.diasRestantes}d</span>
                    </span>
                  )}
                </td>
              </tr>
            ))}
            {pageItems.length === 0 && (
              <tr><td colSpan={12} className="vivo-table-empty">Nenhum produto importado.</td></tr>
            )}
          </tbody>
        </table>
      </div>

      <PaginationControls page={page} setPage={setPage} totalPages={totalPages} totalCount={totalCount} />

      {/* Drawer — mesmo componente usado dentro do fornecedor */}
      {drawerProduct && (
        <SkuDrawer
          product={drawerProduct}
          products={allProducts}
          persistProducts={persistProducts}
          onClose={() => setDrawerProduct(null)}
        />
      )}
    </div>
  );
}

// ====================== BRANDS TAB ======================
function BrandsTab({ products, settings, persistSettings, onSelectSupplier }) {
  const [sortCol, setSortCol] = useState("fornecedor");
  const [sortDir, setSortDir] = useState("asc");
  const [tagFilter, setTagFilter] = useState("all");

  const TAG_STYLES = {
    escalando:  { background: "#e1ecd9", color: "#3c6b2a", fontWeight: 600 },
    liquidacao: { background: "var(--rust-soft)", color: "var(--rust)", fontWeight: 600 },
    inativo:    { background: "#e8e8e8", color: "#333", fontWeight: 600 },
  };
  const TAG_LABELS = { escalando: "Escalando", liquidacao: "Liquidação", inativo: "Inativo" };
  const TAG_OPTIONS = [{ value: "", label: "—" }, { value: "escalando", label: "Escalando" }, { value: "liquidacao", label: "Liquidação" }, { value: "inativo", label: "Inativo" }];

  async function setTag(fornecedor, value) {
    const next = { ...settings.supplierTags, [fornecedor]: value || null };
    await persistSettings({ ...settings, supplierTags: next });
  }

  function toggleSort(col) {
    if (sortCol === col) setSortDir((d) => d === "asc" ? "desc" : "asc");
    else { setSortCol(col); setSortDir(col === "fornecedor" ? "asc" : "desc"); }
  }

  function SortBtn({ col }) {
    const active = sortCol === col;
    return (
      <button className="vivo-sort-btn" onClick={() => toggleSort(col)}>
        {active ? (sortDir === "desc" ? "▼" : "▲") : "⇅"}
      </button>
    );
  }

  const supplierTags = settings.supplierTags || {};
  const mcData = useMcData();
  const mcUnitOf = useMemo(() => buildMcUnitLookup(mcData.data, settings), [mcData.data, settings]);
  const carteiraOf = useMemo(() => mcCarteiraLookup(mcData.data, settings), [mcData.data, settings]);
  const [carteiraFilter, setCarteiraFilter] = useState("all"); // "all" | "A" | "B" | "none"

  const rows = useMemo(() => {
    const seen = new Set();
    const suppliers = Object.values(products)
      .filter((p) => !p.inactive && p.fornecedor)
      .map((p) => p.fornecedor)
      .filter((f) => { if (seen.has(f)) return false; seen.add(f); return true; });

    return suppliers.map((f) => {
      const prods = Object.values(products).filter((p) => !p.inactive && p.fornecedor === f);
      const estoqueR = prods.reduce((acc, p) => acc + (p.estoque || 0) * custoLiq(p), 0);
      const capitalExc = prods.reduce((acc, p) => acc + getStockQuality(p).capitalImobilizado, 0);
      const pct = estoqueR > 0 ? (capitalExc / estoqueR) * 100 : 0;
      const tag = supplierTags[f] || "";
      const mcRisco = sumMcRisco(prods, mcUnitOf);
      const retorno = brandRetorno(mcData.data, settings?.mcBrandMap?.[f] || mcNorm(f), Object.values(products).filter((p) => p.fornecedor === f));
      const carteira = carteiraOf ? carteiraOf(f) : null;
      return { fornecedor: f, estoqueR, capitalExc, pct, tag, mcRisco, mcRiscoValue: mcRisco ? mcRisco.total : -1,
        retorno, retornoValue: retorno ? retorno.value : -Infinity, carteira };
    });
  }, [products, supplierTags, mcUnitOf, mcData.data, settings, carteiraOf]);

  const filtered = useMemo(() => {
    let out = rows;
    // Inativos ocultos por padrão — só aparecem quando filtro "inativo" ativo
    if (tagFilter !== "inativo") out = out.filter((r) => r.tag !== "inativo");
    if (tagFilter !== "all") {
      if (tagFilter === "") out = out.filter((r) => !r.tag);
      else out = out.filter((r) => r.tag === tagFilter);
    }
    if (carteiraFilter === "A" || carteiraFilter === "B") out = out.filter((r) => r.carteira === carteiraFilter);
    else if (carteiraFilter === "none") out = out.filter((r) => r.carteira !== "A" && r.carteira !== "B");
    return [...out].sort((a, b) => {
      const va = a[sortCol], vb = b[sortCol];
      if (sortCol === "fornecedor" || sortCol === "tag") {
        return sortDir === "asc"
          ? String(va || "").localeCompare(String(vb || ""), "pt-BR")
          : String(vb || "").localeCompare(String(va || ""), "pt-BR");
      }
      return sortDir === "desc" ? (vb || 0) - (va || 0) : (va || 0) - (vb || 0);
    });
  }, [rows, tagFilter, sortCol, sortDir, carteiraFilter]);

  const totalEstoque  = filtered.reduce((acc, r) => acc + r.estoqueR, 0);
  const totalCapital  = filtered.reduce((acc, r) => acc + r.capitalExc, 0);
  const totalPct      = totalEstoque > 0 ? (totalCapital / totalEstoque) * 100 : 0;

  if (rows.length === 0) return <div className="vivo-page"><EmptyState icon={Package} title="Nenhum fornecedor" text="Importe relatórios para que os fornecedores apareçam aqui." /></div>;

  return (
    <div className="vivo-page">
      <header className="vivo-page-head">
        <h1>Visão Marcas</h1>
        <p>Resumo financeiro por fornecedor. Clique no nome para abrir o detalhe.</p>
      </header>

      {/* Filtro de tags */}
      <div className="vivo-toolbar">
        <div className="vivo-supplier-tag-chips">
          <span className="vivo-supplier-tag-label">Tag:</span>
          <button className={"vivo-supplier-tag-chip" + (tagFilter === "all" ? " is-active-neutral" : "")} onClick={() => setTagFilter("all")}>Todas</button>
          <button className={"vivo-supplier-tag-chip" + (tagFilter === "" ? " is-active-neutral" : "")} onClick={() => setTagFilter(tagFilter === "" ? "all" : "")}>Sem tag</button>
          <button className={"vivo-supplier-tag-chip vivo-stag-escalando" + (tagFilter === "escalando" ? " is-active" : "")} onClick={() => setTagFilter(tagFilter === "escalando" ? "all" : "escalando")}>Escalando</button>
          <button className={"vivo-supplier-tag-chip vivo-stag-liquidacao" + (tagFilter === "liquidacao" ? " is-active" : "")} onClick={() => setTagFilter(tagFilter === "liquidacao" ? "all" : "liquidacao")}>Liquidação</button>
          <button className={"vivo-supplier-tag-chip vivo-stag-inativo" + (tagFilter === "inativo" ? " is-active" : "")} onClick={() => setTagFilter(tagFilter === "inativo" ? "all" : "inativo")}>Inativo</button>
        </div>
        <div className="vivo-supplier-tag-chips">
          <span className="vivo-supplier-tag-label">Carteira:</span>
          {[["all", "Todas"], ["A", "Carteira A"], ["B", "Carteira B"], ["none", "Sem carteira"]].map(([v, label]) => (
            <button key={v} className={"vivo-supplier-tag-chip" + (carteiraFilter === v ? " is-active-neutral" : "")} onClick={() => setCarteiraFilter(v)} disabled={v !== "all" && !carteiraOf}
              title={v === "none" ? "Marcas que não estão na aba Carteira da planilha de MC nem vinculadas no app" : undefined}>{label}</button>
          ))}
        </div>
      </div>

      <div className="vivo-table-wrap vivo-card">
        <table className="vivo-table vivo-table-compact">
          <thead>
            <tr>
              <th style={{ width: 110, minWidth: 110, maxWidth: 110 }}>Fornecedor <SortBtn col="fornecedor" /></th>
              <th className="num">Estoque R$ <SortBtn col="estoqueR" /></th>
              <th className="num">Capital Exc. R$ <SortBtn col="capitalExc" /></th>
              <th className="num">% Cap. Exc. <SortBtn col="pct" /></th>
              <th className="num" title={MC_RISCO_TH_TITLE}>MC em risco <SortBtn col="mcRiscoValue" /></th>
              <th className="num" title="MC R$ do último mês fechado ÷ estoque médio da marca no mês (custo líquido)">Retorno s/ estoque <SortBtn col="retornoValue" /></th>
              <th>Tag <SortBtn col="tag" /></th>
            </tr>
          </thead>
          <tbody>
            {filtered.map((r) => (
              <tr key={r.fornecedor} style={{ cursor: "pointer" }} onClick={() => onSelectSupplier(r.fornecedor)}>
                <td className="vivo-supplier-name-link vivo-td-supplier" title={r.fornecedor}>{r.fornecedor}</td>
                <td className="num mono">{fmtCurrency(r.estoqueR)}</td>
                <td className={"num mono" + (r.capitalExc > 0 ? " vivo-below-min" : "")}>{fmtCurrency(r.capitalExc)}</td>
                <td className={"num mono" + (r.pct > 10 ? " vivo-below-min" : r.pct > 5 ? " vivo-kpi-warn" : r.pct > 0 ? " vivo-above-min" : "")}>
                  {r.pct.toFixed(1)}%
                </td>
                <McRiscoSumCell info={r.mcRisco} loading={mcData.loading} />
                <td className={"num mono" + (r.retorno && r.retorno.value < 0 ? " vivo-below-min" : "")}
                  title={r.retorno ? `${r.retorno.label}: MC ${fmtCurrency(r.retorno.mc)} ÷ estoque médio ${fmtCurrency(r.retorno.avg)}` : "Sem MC ou sem leitura de estoque no último mês fechado"}
                  style={!r.retorno ? { color: "#bbb" } : undefined}>
                  {mcData.loading && !mcData.data ? "…" : r.retorno ? fmtPct(r.retorno.value) : "—"}
                </td>
                <td onClick={(e) => e.stopPropagation()}>
                  <select
                    className="vivo-select-tag"
                    style={r.tag ? { ...TAG_STYLES[r.tag], border: "none", borderRadius: 6, padding: "3px 8px" } : {}}
                    value={r.tag}
                    onChange={(e) => setTag(r.fornecedor, e.target.value)}
                  >
                    {TAG_OPTIONS.map((t) => <option key={t.value} value={t.value}>{t.label}</option>)}
                  </select>
                </td>
              </tr>
            ))}
            {/* Linha de totais */}
            <tr style={{ borderTop: "2px solid var(--line)", fontWeight: 600 }}>
              <td>Total ({filtered.length} marcas)</td>
              <td className="num mono">{fmtCurrency(totalEstoque)}</td>
              <td className={"num mono" + (totalCapital > 0 ? " vivo-below-min" : "")}>{fmtCurrency(totalCapital)}</td>
              <td className={"num mono" + (totalPct > 10 ? " vivo-below-min" : totalPct > 5 ? " vivo-kpi-warn" : " vivo-above-min")}>
                {totalPct.toFixed(1)}%
              </td>
              {(() => {
                const list = filtered.filter((r) => r.mcRisco);
                const total = list.reduce((acc, r) => acc + r.mcRisco.total, 0);
                return <McRiscoSumCell info={list.length ? { total, count: list.reduce((acc, r) => acc + r.mcRisco.count, 0), estimado: list.some((r) => r.mcRisco.estimado) } : null} loading={mcData.loading} />;
              })()}
              <td></td>
              <td></td>
            </tr>
          </tbody>
        </table>
      </div>
    </div>
  );
}

function SuppliersTab({ products, settings, persistSettings, persistProducts, onGenerateOrder, initialSupplier }) {
  const [sortCol, setSortCol] = useState("fornecedor");
  const [sortDir, setSortDir] = useState("asc");
  const [tagFilter, setTagFilter] = useState("all");
  const [minEstoque, setMinEstoque] = useState("");
  const [maxEstoque, setMaxEstoque] = useState("");
  const [minC30, setMinC30] = useState("");
  const [maxC30, setMaxC30] = useState("");
  const [scrollWidth, setScrollWidth] = useState(0);
  const [selectedSupplier, setSelectedSupplier] = useState(initialSupplier || null);
  const [selected, setSelected] = useState({});
  const topScrollRef = React.useRef(null);
  const tableWrapRef = React.useRef(null);

  const measureScrollWidth = useCallback(() => { if (tableWrapRef.current) setScrollWidth(tableWrapRef.current.scrollWidth); }, []);
  useEffect(() => { measureScrollWidth(); window.addEventListener("resize", measureScrollWidth); return () => window.removeEventListener("resize", measureScrollWidth); }, [measureScrollWidth]);
  function syncFromTop(e) { if (tableWrapRef.current) tableWrapRef.current.scrollLeft = e.target.scrollLeft; }
  function syncFromTable(e) { if (topScrollRef.current) topScrollRef.current.scrollLeft = e.target.scrollLeft; }

  const minOrders = settings.supplierMinOrders || {};
  const supplierTags = settings.supplierTags || {};
  const customDaysMap = settings.supplierCustomDays || {};

  function toggleSort(col) {
    if (sortCol === col) setSortDir((d) => d === "asc" ? "desc" : "asc");
    else { setSortCol(col); setSortDir("asc"); }
  }

  function SortIcon({ col }) {
    if (sortCol !== col) return <span style={{ opacity: 0.3, fontSize: 9 }}>↕</span>;
    return <span style={{ fontSize: 9 }}>{sortDir === "asc" ? "▲" : "▼"}</span>;
  }

  async function setMinOrder(fornecedor, value) {
    const next = { ...minOrders };
    if (value === "" || value === null) delete next[fornecedor];
    else next[fornecedor] = Number(value);
    await persistSettings({ ...settings, supplierMinOrders: next });
  }

  async function setCustomDays(fornecedor, value) {
    const next = { ...customDaysMap };
    if (value === "" || value === null) delete next[fornecedor];
    else next[fornecedor] = Number(value);
    await persistSettings({ ...settings, supplierCustomDays: next });
  }

  async function setTag(fornecedor, value) {
    const next = { ...supplierTags, [fornecedor]: value || null };
    await persistSettings({ ...settings, supplierTags: next });
  }

  const TAG_OPTIONS = [{ value: "", label: "—" }, { value: "escalando", label: "Escalando" }, { value: "liquidacao", label: "Liquidação" }, { value: "inativo", label: "Inativo" }];
  const TAG_STYLES = {
    escalando: { background: "#e1ecd9", color: "#3c6b2a", fontWeight: 600 },
    liquidacao: { background: "var(--rust-soft)", color: "var(--rust)", fontWeight: 600 },
    inativo: { background: "#e8e8e8", color: "#333", fontWeight: 600 },
  };
  const TAG_LABELS = { escalando: "Escalando", liquidacao: "Liquidação", inativo: "Inativo" };

  const suppliers = useMemo(() => {
    const seen = new Set();
    return Object.values(products).filter((p) => !p.inactive && p.fornecedor).map((p) => p.fornecedor).filter((f) => { if (seen.has(f)) return false; seen.add(f); return true; });
  }, [products]);

  const mcData = useMcData();
  const mcUnitOf = useMemo(() => buildMcUnitLookup(mcData.data, settings), [mcData.data, settings]);

  const rows = useMemo(() => suppliers.map((f) => {
    const prods = Object.values(products).filter((p) => !p.inactive && p.fornecedor === f);
    const mcRisco = sumMcRisco(prods, mcUnitOf);
    const estoque = prods.reduce((acc, p) => acc + (p.estoque || 0) * custoLiq(p), 0);
    const customDays = customDaysMap[f] || null;
    return {
      fornecedor: f, minOrder: minOrders[f] ?? "", tag: supplierTags[f] || "",
      customDays: customDays ?? "", estoque,
      c30: calcSupplierPurchase(products, f, 30), c45: calcSupplierPurchase(products, f, 45),
      c60: calcSupplierPurchase(products, f, 60), c90: calcSupplierPurchase(products, f, 90),
      cCustom: customDays ? calcSupplierPurchase(products, f, customDays) : null,
      mcRisco, mcRiscoValue: mcRisco ? mcRisco.total : -1,
    };
  }), [suppliers, products, minOrders, supplierTags, customDaysMap, mcUnitOf]);

  const filtered = useMemo(() => {
    let out = rows;
    if (tagFilter !== "inativo") out = out.filter((r) => r.tag !== "inativo");
    if (tagFilter !== "all") out = out.filter((r) => r.tag === tagFilter);
    if (minEstoque !== "") out = out.filter((r) => r.estoque >= Number(minEstoque));
    if (maxEstoque !== "") out = out.filter((r) => r.estoque <= Number(maxEstoque));
    if (minC30 !== "") out = out.filter((r) => r.c30 >= Number(minC30));
    if (maxC30 !== "") out = out.filter((r) => r.c30 <= Number(maxC30));
    return [...out].sort((a, b) => {
      let va = a[sortCol], vb = b[sortCol];
      if (sortCol === "fornecedor" || sortCol === "tag") { va = String(va || ""); vb = String(vb || ""); return sortDir === "asc" ? va.localeCompare(vb, "pt-BR") : vb.localeCompare(va, "pt-BR"); }
      va = Number(va) || 0; vb = Number(vb) || 0;
      return sortDir === "asc" ? va - vb : vb - va;
    });
  }, [rows, tagFilter, minEstoque, maxEstoque, minC30, maxC30, sortCol, sortDir]);

  // Seleção em lote: só conta o que está visível com os filtros atuais
  const selectedList = filtered.filter((r) => selected[r.fornecedor]);
  const allVisibleSelected = filtered.length > 0 && selectedList.length === filtered.length;
  function toggleSelect(f) { setSelected((cur) => ({ ...cur, [f]: !cur[f] })); }
  function toggleSelectAll() { setSelected(allVisibleSelected ? {} : Object.fromEntries(filtered.map((r) => [r.fornecedor, true]))); }

  // Etiqueta "Inativo" nas marcas e inativa os SKUs delas no cadastro
  async function inactivateSelected() {
    const marcas = selectedList.map((r) => r.fornecedor);
    if (!marcas.length) return;
    const set = new Set(marcas);
    const prods = Object.values(products).filter((p) => !p.inactive && set.has(p.fornecedor));
    const unidades = prods.reduce((acc, p) => acc + (p.estoque || 0), 0);
    const aviso = unidades > 0 ? `\n\nAtenção: essas marcas ainda têm ${fmtNumber(unidades)} un. em estoque.` : "";
    if (!window.confirm(`Inativar ${marcas.length} marca(s) e ${prods.length} SKU(s)?\n\nElas saem das telas de análise e de Compras. Os SKUs podem ser reativados em Relatórios → Limpeza de itens.${aviso}`)) return;
    const now = Date.now();
    const nextProducts = { ...products };
    for (const p of prods) nextProducts[p.codigo] = { ...p, inactive: true, inactivatedAt: now };
    const nextTags = { ...supplierTags };
    for (const f of marcas) nextTags[f] = "inativo";
    await persistProducts(nextProducts);
    await persistSettings({ ...settings, supplierTags: nextTags });
    setSelected({});
  }

  if (suppliers.length === 0) return <div className="vivo-page"><EmptyState icon={Package} title="Nenhum fornecedor" text="Importe relatórios para que os fornecedores apareçam aqui." /></div>;

  if (selectedSupplier) {
    return <SupplierDetail fornecedor={selectedSupplier} products={products} settings={settings} persistProducts={persistProducts} persistSettings={persistSettings} onBack={() => setSelectedSupplier(null)} />;
  }

  return (
    <div className="vivo-page">
      <header className="vivo-page-head">
        <h1>Fornecedores</h1>
        <p>Valores de compra pelo <strong>custo de nota</strong>. Estoque R$ pelo <strong>custo líquido</strong>.</p>
      </header>

      <div className="vivo-toolbar">
        <div className="vivo-supplier-tag-chips">
          <span className="vivo-supplier-tag-label">Tag:</span>
          <button className={"vivo-supplier-tag-chip" + (tagFilter === "all" ? " is-active-neutral" : "")} onClick={() => setTagFilter("all")}>Todas</button>
          <button className={"vivo-supplier-tag-chip" + (tagFilter === "" ? " is-active-neutral" : "")} onClick={() => setTagFilter(tagFilter === "" ? "all" : "")}>Sem tag</button>
          <button className={"vivo-supplier-tag-chip vivo-stag-escalando" + (tagFilter === "escalando" ? " is-active" : "")} onClick={() => setTagFilter(tagFilter === "escalando" ? "all" : "escalando")}>Escalando</button>
          <button className={"vivo-supplier-tag-chip vivo-stag-liquidacao" + (tagFilter === "liquidacao" ? " is-active" : "")} onClick={() => setTagFilter(tagFilter === "liquidacao" ? "all" : "liquidacao")}>Liquidação</button>
          <button className={"vivo-supplier-tag-chip vivo-stag-inativo" + (tagFilter === "inativo" ? " is-active" : "")} onClick={() => setTagFilter(tagFilter === "inativo" ? "all" : "inativo")}>Inativo</button>
        </div>
        <div className="vivo-range-filter">
          <span>Estoque R$:</span>
          <input type="number" className="vivo-input-mini" placeholder="mín." value={minEstoque} onChange={(e) => setMinEstoque(e.target.value)} />
          <span>–</span>
          <input type="number" className="vivo-input-mini" placeholder="máx." value={maxEstoque} onChange={(e) => setMaxEstoque(e.target.value)} />
        </div>
        <div className="vivo-range-filter">
          <span>Compra 30D:</span>
          <input type="number" className="vivo-input-mini" placeholder="mín." value={minC30} onChange={(e) => setMinC30(e.target.value)} />
          <span>–</span>
          <input type="number" className="vivo-input-mini" placeholder="máx." value={maxC30} onChange={(e) => setMaxC30(e.target.value)} />
        </div>
        <button className="vivo-btn vivo-btn-ghost" onClick={() => { setTagFilter("all"); setMinEstoque(""); setMaxEstoque(""); setMinC30(""); setMaxC30(""); }}>Limpar filtros</button>
      </div>

      <div className="vivo-action-row">
        <span className="vivo-action-summary">{selectedList.length} marca(s) selecionada(s)</span>
        {selectedList.length > 0 && <button className="vivo-btn vivo-btn-ghost" onClick={() => setSelected({})}>Limpar seleção</button>}
        <div className="vivo-action-spacer" />
        <button className="vivo-btn vivo-btn-danger" onClick={inactivateSelected} disabled={selectedList.length === 0}>Inativar marcas e SKUs</button>
      </div>

      <div className="vivo-top-scrollbar" ref={topScrollRef} onScroll={syncFromTop}><div style={{ width: scrollWidth, height: 1 }} /></div>

      <div className="vivo-table-wrap vivo-table-wrap-sticky vivo-card" ref={tableWrapRef} onScroll={syncFromTable}>
        <table className="vivo-table vivo-table-suppliers">
          <thead>
            <tr>
              <th style={{ width: 32 }}><input type="checkbox" checked={allVisibleSelected} onChange={toggleSelectAll} title="Selecionar todas as marcas visíveis" /></th>
              <th onClick={() => toggleSort("fornecedor")} className="vivo-th-sortable" style={{ width: 140, minWidth: 140 }}>Fornecedor <SortIcon col="fornecedor" /></th>
              <th onClick={() => toggleSort("tag")} className="vivo-th-sortable">Tag <SortIcon col="tag" /></th>
              <th className="num vivo-th-custom" style={{ width: 80 }}>Cobertura</th>
              <th onClick={() => toggleSort("cCustom")} className="num vivo-th-sortable vivo-th-custom" style={{ width: 100 }}>Compra Pers. <SortIcon col="cCustom" /></th>
              <th className="vivo-th-custom"></th>
              <th className="num">Pedido Mínimo (R$)</th>
              <th onClick={() => toggleSort("estoque")} className="num vivo-th-sortable">Estoque R$ <SortIcon col="estoque" /></th>
              <th onClick={() => toggleSort("mcRiscoValue")} className="num vivo-th-sortable" title={MC_RISCO_TH_TITLE}>MC em risco <SortIcon col="mcRiscoValue" /></th>
              <th onClick={() => toggleSort("c30")} className="num vivo-th-sortable">Compra 30D <SortIcon col="c30" /></th>
              <th onClick={() => toggleSort("c45")} className="num vivo-th-sortable">Compra 45D <SortIcon col="c45" /></th>
              <th onClick={() => toggleSort("c60")} className="num vivo-th-sortable">Compra 60D <SortIcon col="c60" /></th>
              <th onClick={() => toggleSort("c90")} className="num vivo-th-sortable">Compra 90D <SortIcon col="c90" /></th>
            </tr>
          </thead>
          <tbody>
            {filtered.map((r, i) => (
              <tr key={r.fornecedor} className={(i % 2 === 0 ? "vivo-row-even" : "vivo-row-odd") + (selected[r.fornecedor] ? " is-selected" : "")}>
                <td><input type="checkbox" checked={!!selected[r.fornecedor]} onChange={() => toggleSelect(r.fornecedor)} /></td>
                <td className="vivo-supplier-name vivo-supplier-name-link" style={{ width: 140, minWidth: 140, maxWidth: 140, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} onClick={() => setSelectedSupplier(r.fornecedor)} title={r.fornecedor}>{r.fornecedor}</td>
                <td>
                  {r.tag
                    ? <span style={{ ...TAG_STYLES[r.tag], padding: "2px 10px", borderRadius: 100, fontSize: 11 }}>{TAG_LABELS[r.tag]}</span>
                    : <span style={{ color: "var(--ink-soft)", fontSize: 11 }}>—</span>
                  }
                </td>
                <td className="num vivo-td-custom">
                  <input type="number" min="1" className="vivo-input-mini" placeholder="—" value={r.customDays} onChange={(e) => setCustomDays(r.fornecedor, e.target.value)} />
                </td>
                <td className={"num mono vivo-td-custom" + (r.minOrder && r.cCustom !== null && r.cCustom < r.minOrder ? " vivo-below-min" : r.minOrder && r.cCustom !== null && r.cCustom >= r.minOrder ? " vivo-above-min" : "")}>
                  {r.cCustom !== null ? fmtCurrency(r.cCustom) : "—"}
                </td>
                <td className="vivo-td-custom">
                  <button className="vivo-btn vivo-btn-primary" disabled={!r.customDays} onClick={() => onGenerateOrder({ fornecedor: r.fornecedor, days: Number(r.customDays), ts: Date.now() })}>
                    Gerar Pedido
                  </button>
                </td>
                <td className="num">
                  <input type="number" min="0" className="vivo-input-mini vivo-input-min-order" placeholder="—" value={r.minOrder} onChange={(e) => setMinOrder(r.fornecedor, e.target.value)} />
                </td>
                <td className="num mono">{fmtCurrency(r.estoque)}</td>
                <McRiscoSumCell info={r.mcRisco} loading={mcData.loading} />
                <td className={"num mono" + (r.minOrder && r.c30 < r.minOrder ? " vivo-below-min" : r.minOrder && r.c30 >= r.minOrder ? " vivo-above-min" : "")}>{fmtCurrency(r.c30)}</td>
                <td className={"num mono" + (r.minOrder && r.c45 < r.minOrder ? " vivo-below-min" : r.minOrder && r.c45 >= r.minOrder ? " vivo-above-min" : "")}>{fmtCurrency(r.c45)}</td>
                <td className={"num mono" + (r.minOrder && r.c60 < r.minOrder ? " vivo-below-min" : r.minOrder && r.c60 >= r.minOrder ? " vivo-above-min" : "")}>{fmtCurrency(r.c60)}</td>
                <td className={"num mono" + (r.minOrder && r.c90 < r.minOrder ? " vivo-below-min" : r.minOrder && r.c90 >= r.minOrder ? " vivo-above-min" : "")}>{fmtCurrency(r.c90)}</td>
              </tr>
            ))}
            {filtered.length === 0 && <tr><td colSpan={13} className="vivo-table-empty">Nenhum fornecedor encontrado.</td></tr>}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function HistoryTab({ history, persistHistory }) {
  if (history.length === 0) return <div className="vivo-page"><EmptyState icon={History} title="Nenhuma importação" text="O histórico aparece aqui." /></div>;
  return (
    <div className="vivo-page">
      <header className="vivo-page-head"><h1>Histórico de importações</h1></header>
      <div className="vivo-table-wrap vivo-card">
        <table className="vivo-table">
          <thead><tr><th>Data</th><th>Arquivo</th><th className="num">Linhas</th><th className="num">Importadas</th><th className="num">Ignoradas</th><th className="num">Novos</th><th className="num">Atualizados</th></tr></thead>
          <tbody>
            {history.map((h) => (
              <tr key={h.id}>
                <td>{fmtDate(h.ts)}</td><td>{h.fileName}</td>
                <td className="num mono">{h.totalRows}</td><td className="num mono">{h.importedRows}</td>
                <td className="num mono">{h.skippedNoSupplier}</td><td className="num mono">{h.newCount}</td>
                <td className="num mono">{h.updatedCount}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

function StorageDiagnosticPanel({ diag, migrationState, onCheck, onMigrate, onExport, onImportFile, importState, onClearHistory }) {
  return (
    <div className="vivo-card vivo-diagnostic-panel">
      <div className="vivo-diagnostic-head">
        <span className="vivo-detail-label">Diagnóstico de armazenamento</span>
        <button className="vivo-btn vivo-btn-ghost" onClick={onCheck}>Verificar agora</button>
      </div>
      {diag.checked && (
        <div className="vivo-diagnostic-result">
          <span>Compartilhado: <strong>{diag.sharedCount}</strong> produtos</span>
          <span>Privado: <strong>{diag.privateCount}</strong> produtos</span>
        </div>
      )}
      {diag.checked && diag.privateCount > 0 && (
        <div className="vivo-diagnostic-action">
          <button className="vivo-btn vivo-btn-primary" onClick={onMigrate} disabled={migrationState.running}>
            {migrationState.running ? "Migrando…" : "Forçar migração"}
          </button>
        </div>
      )}
      {migrationState.done && <div className="vivo-diagnostic-success"><CheckCircle2 size={14} /> Migração concluída.</div>}
      {migrationState.error && <div className="vivo-diagnostic-error"><AlertTriangle size={14} /> {migrationState.error}</div>}
      <div className="vivo-diagnostic-divider" />
      <div className="vivo-diagnostic-backup">
        <span className="vivo-detail-label" style={{ display: "block", marginBottom: 6 }}>Backup e restauração</span>
        <div className="vivo-diagnostic-backup-actions">
          <button className="vivo-btn vivo-btn-secondary" onClick={() => onExport(false)}>Exportar resumido</button>
          <button className="vivo-btn vivo-btn-ghost" onClick={() => onExport(true)}>Exportar completo</button>
          <label className="vivo-btn vivo-btn-secondary">Importar backup<input type="file" accept=".json" style={{ display: "none" }} onChange={onImportFile} /></label>
        </div>
        {importState?.progress && !importState?.done && <div className="vivo-diagnostic-progress">{importState.progress}</div>}
        {importState?.done && <div className="vivo-diagnostic-success"><CheckCircle2 size={14} /> Backup importado.</div>}
        {importState?.error && <div className="vivo-diagnostic-error"><AlertTriangle size={14} /> {importState.error}</div>}
      </div>
      <div className="vivo-diagnostic-divider" />
      <div className="vivo-diagnostic-backup">
        <span className="vivo-detail-label" style={{ display: "block", marginBottom: 6 }}>Reduzir tamanho dos dados</span>
        <button className="vivo-btn vivo-btn-danger" onClick={onClearHistory}>Limpar histórico de vendas</button>
      </div>
    </div>
  );
}

function CleanupTab({ products, persistProducts, history, settings, orders, persistHistory, persistSettings, persistOrders }) {
  const [selected, setSelected] = useState({});
  const [showInactive, setShowInactive] = useState(false);
  const [diag, setDiag] = useState({ checked: false, sharedCount: 0, privateCount: 0 });
  const [migrationState, setMigrationState] = useState({ running: false, done: false, error: null });
  const [importState, setImportState] = useState({ done: false, error: null });

  async function checkStorage() {
    setDiag((d) => ({ ...d, checked: false }));
    const [sharedProducts, privateProducts] = await Promise.all([storageGet(K_PRODUCTS, {}), storageGetPrivate(K_PRODUCTS, {})]);
    setDiag({ checked: true, sharedCount: Object.keys(sharedProducts).length, privateCount: Object.keys(privateProducts).length });
  }

  async function forceMigration() {
    setMigrationState({ running: true, done: false, error: null });
    try {
      const [p, h, s, o] = await Promise.all([storageGetPrivate(K_PRODUCTS, {}), storageGetPrivate(K_HISTORY, []), storageGetPrivate(K_SETTINGS, {}), storageGetPrivate(K_ORDERS, [])]);
      await Promise.all([storageSet(K_PRODUCTS, p), storageSet(K_HISTORY, h), storageSet(K_SETTINGS, s), storageSet(K_ORDERS, o)]);
      await persistProducts(p);
      setMigrationState({ running: false, done: true, error: null });
      await checkStorage();
    } catch (e) {
      setMigrationState({ running: false, done: false, error: "Não foi possível migrar." });
    }
  }

  function exportBackup(full) {
    try {
      let exportProducts = products;
      if (!full) {
        exportProducts = {};
        for (const codigo of Object.keys(products)) { const { salesHistory, ...rest } = products[codigo]; exportProducts[codigo] = rest; }
      }
      const json = JSON.stringify({ exportedAt: Date.now(), version: APP_VERSION, full, products: exportProducts, history, settings, orders });
      const blob = new Blob([json], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a"); a.href = url; a.download = `vivo-backup-${full ? "completo" : "resumido"}-${new Date().toISOString().slice(0, 10)}.json`;
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (e) { alert("Não foi possível gerar o backup. Tente a opção resumida."); }
  }

  function importBackupFile(e) {
    const file = e.target.files?.[0]; if (!file) return;
    setImportState({ done: false, error: null, progress: "Lendo arquivo…" });
    const reader = new FileReader();
    reader.onload = async (ev) => {
      try {
        const backup = JSON.parse(ev.target.result);
        if (!backup.products) throw new Error("Inválido.");
        setImportState((s) => ({ ...s, progress: "Salvando produtos…" }));
        await persistProducts(backup.products || {});
        setImportState((s) => ({ ...s, progress: "Salvando histórico…" }));
        await persistHistory(backup.history || []);
        setImportState((s) => ({ ...s, progress: "Salvando configurações…" }));
        await persistSettings(backup.settings || {});
        setImportState((s) => ({ ...s, progress: "Salvando pedidos…" }));
        await persistOrders(backup.orders || []);
        setImportState({ done: true, error: null, progress: null });
        setTimeout(() => window.location.reload(), 1500);
      } catch (err) { setImportState({ done: false, error: "Arquivo inválido.", progress: null }); }
    };
    reader.onerror = () => setImportState({ done: false, error: "Não foi possível ler.", progress: null });
    reader.readAsText(file);
  }

  function clearAllSalesHistory() {
    if (!window.confirm("Remove o histórico de vendas de todos os produtos. Continuar?")) return;
    const next = {};
    for (const codigo of Object.keys(products)) { const { salesHistory, ...rest } = products[codigo]; next[codigo] = rest; }
    persistProducts(next);
  }

  const { lastImportTs, missing } = useMemo(() => getMissingFromLastImport(products, history), [products, history]);
  const { page, setPage, totalPages, pageItems, totalCount } = usePagination(missing);
  const inactiveList = useMemo(() => Object.values(products).filter((p) => p.inactive), [products]);

  function toggleSelect(codigo) { setSelected((s) => ({ ...s, [codigo]: !s[codigo] })); }
  function selectAll() { const next = {}; missing.forEach((p) => { next[p.codigo] = true; }); setSelected(next); }
  function clearSelection() { setSelected({}); }
  const selectedCount = missing.filter((p) => selected[p.codigo]).length;

  async function markSelectedInactive() {
    if (selectedCount === 0) return;
    const next = { ...products };
    for (const p of missing) { if (!selected[p.codigo]) continue; next[p.codigo] = { ...next[p.codigo], inactive: true, inactivatedAt: Date.now() }; }
    await persistProducts(next); setSelected({});
  }

  async function reactivate(codigo) {
    const next = { ...products }; next[codigo] = { ...next[codigo], inactive: false, inactivatedAt: null }; await persistProducts(next);
  }

  // SKUs ainda ativos no cadastro cuja marca está com a etiqueta "Inativo"
  const brandGroups = useMemo(() => {
    const inativas = inactiveBrandSet(settings);
    const groups = {};
    for (const p of Object.values(products)) {
      if (p.inactive || !inativas.has(p.fornecedor)) continue;
      const g = groups[p.fornecedor] || (groups[p.fornecedor] = { fornecedor: p.fornecedor, codigos: [], estoque: 0 });
      g.codigos.push(p.codigo);
      g.estoque += p.estoque || 0;
    }
    return Object.values(groups).sort((a, b) => a.fornecedor.localeCompare(b.fornecedor, "pt-BR"));
  }, [products, settings]);
  const brandSkuCount = brandGroups.reduce((acc, g) => acc + g.codigos.length, 0);

  async function inactivateBrandSkus(groups) {
    const codigos = groups.flatMap((g) => g.codigos);
    const label = groups.length === 1 ? `da marca ${groups[0].fornecedor}` : `de ${groups.length} marcas inativas`;
    if (!window.confirm(`Inativar ${codigos.length} SKU(s) ${label} no cadastro? Eles podem ser reativados na lista de produtos inativos.`)) return;
    const now = Date.now();
    const next = { ...products };
    for (const c of codigos) next[c] = { ...next[c], inactive: true, inactivatedAt: now };
    await persistProducts(next);
  }

  const brandSection = brandGroups.length > 0 && (
    <div className="vivo-card" style={{ padding: "14px 16px", marginBottom: 18 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 12, flexWrap: "wrap", marginBottom: 10 }}>
        <div>
          <strong style={{ fontSize: 13 }}>SKUs de marcas inativas</strong>
          <div className="vivo-settings-hint" style={{ margin: "2px 0 0" }}>
            {brandSkuCount} SKU(s) de {brandGroups.length} marca(s) com a etiqueta “Inativo” ainda estão ativos no cadastro.
            Eles já não aparecem nas telas de análise; inativar aqui os tira também do cadastro.
          </div>
        </div>
        <button className="vivo-btn vivo-btn-danger" onClick={() => inactivateBrandSkus(brandGroups)}>Inativar todos ({brandSkuCount})</button>
      </div>
      <div className="vivo-table-wrap">
        <table className="vivo-table vivo-table-compact">
          <thead><tr><th>Marca</th><th className="num">SKUs ativos</th><th className="num">Estoque (un.)</th><th></th></tr></thead>
          <tbody>
            {brandGroups.map((g) => (
              <tr key={g.fornecedor}>
                <td>{g.fornecedor}</td>
                <td className="num mono">{g.codigos.length}</td>
                <td className={"num mono" + (g.estoque > 0 ? " vivo-below-min" : "")} title={g.estoque > 0 ? "Ainda há estoque desta marca" : undefined}>{fmtNumber(g.estoque)}</td>
                <td className="num"><button className="vivo-toggle-btn" onClick={() => inactivateBrandSkus([g])}>Inativar SKUs</button></td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );

  if (!history || history.length === 0) {
    return (
      <div className="vivo-page">
        <header className="vivo-page-head"><h1>Limpeza de itens</h1></header>
        <StorageDiagnosticPanel diag={diag} migrationState={migrationState} onCheck={checkStorage} onMigrate={forceMigration} onExport={exportBackup} onImportFile={importBackupFile} importState={importState} onClearHistory={clearAllSalesHistory} />
        {brandSection}
        <EmptyState icon={Trash2} title="Nenhuma importação ainda" text="Importe ao menos um relatório." />
      </div>
    );
  }

  return (
    <div className="vivo-page">
      <header className="vivo-page-head">
        <h1>Limpeza de itens</h1>
        <p>Última importação: <strong>{fmtDate(lastImportTs)}</strong>. Itens que não apareceram no último envio.</p>
      </header>
      <StorageDiagnosticPanel diag={diag} migrationState={migrationState} onCheck={checkStorage} onMigrate={forceMigration} onExport={exportBackup} onImportFile={importBackupFile} importState={importState} onClearHistory={clearAllSalesHistory} />

      {brandSection}

      {missing.length === 0 ? (
        <EmptyState icon={CheckCircle2} title="Nenhum item para limpar" text="Todos os produtos aparecem na última importação." />
      ) : (
        <>
          <div className="vivo-action-row">
            <button className="vivo-btn vivo-btn-ghost" onClick={selectAll}>Selecionar todos ({missing.length})</button>
            <button className="vivo-btn vivo-btn-ghost" onClick={clearSelection}>Limpar</button>
            <div className="vivo-action-spacer" />
            <span className="vivo-action-summary">{selectedCount} selecionado(s)</span>
            <button className="vivo-btn vivo-btn-danger" onClick={markSelectedInactive} disabled={selectedCount === 0}>Marcar como inativo</button>
          </div>
          <div className="vivo-table-wrap vivo-card">
            <table className="vivo-table vivo-table-compact">
              <thead><tr><th></th><th>Item</th><th style={{ width: 110, minWidth: 110, maxWidth: 110 }}>Fornecedor</th><th className="mono">Código</th><th className="num">Estoque</th><th>Última atualização</th></tr></thead>
              <tbody>
                {pageItems.map((p) => (
                  <tr key={p.codigo} className={selected[p.codigo] ? "is-selected" : ""}>
                    <td><input type="checkbox" checked={!!selected[p.codigo]} onChange={() => toggleSelect(p.codigo)} /></td>
                    <ItemCell name={p.item} />
                    <td className="vivo-td-supplier" title={p.fornecedor}>{p.fornecedor}</td><td className="mono">{p.codigo}</td>
                    <td className="num mono">{fmtNumber(p.estoque)}</td><td className="mono">{fmtDate(p.lastUpdated)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <PaginationControls page={page} setPage={setPage} totalPages={totalPages} totalCount={totalCount} />
        </>
      )}

      <div className="vivo-cleanup-inactive-section">
        <button className="vivo-btn vivo-btn-ghost" onClick={() => setShowInactive((s) => !s)}>
          {showInactive ? "Ocultar" : "Ver"} produtos inativos ({inactiveList.length})
        </button>
        {showInactive && inactiveList.length > 0 && (
          <div className="vivo-table-wrap vivo-card" style={{ marginTop: 12 }}>
            <table className="vivo-table vivo-table-compact">
              <thead><tr><th>Item</th><th style={{ width: 110, minWidth: 110, maxWidth: 110 }}>Fornecedor</th><th className="mono">Código</th><th>Inativado em</th><th></th></tr></thead>
              <tbody>
                {inactiveList.map((p) => (
                  <tr key={p.codigo}>
                    <ItemCell name={p.item} /><td className="vivo-td-supplier" title={p.fornecedor}>{p.fornecedor}</td><td className="mono">{p.codigo}</td>
                    <td className="mono">{p.inactivatedAt ? fmtDate(p.inactivatedAt) : "—"}</td>
                    <td><button className="vivo-toggle-btn" onClick={() => reactivate(p.codigo)}>Reativar</button></td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}

function ItemCell({ name, className = "" }) {
  const [expanded, setExpanded] = useState(false);
  return (
    <td className={"vivo-item-cell" + (expanded ? " is-expanded" : "") + (className ? " " + className : "")} onClick={() => setExpanded((e) => !e)} title={expanded ? "Clique para recolher" : name} style={{ cursor: "pointer" }}>
      {name}
    </td>
  );
}

const PAGE_SIZE = 50;

function usePagination(items, pageSize = PAGE_SIZE) {
  const [page, setPage] = useState(1);
  const totalPages = Math.max(1, Math.ceil(items.length / pageSize));
  useEffect(() => { setPage(1); }, [items.length]);
  const safePage = Math.min(page, totalPages);
  const start = (safePage - 1) * pageSize;
  const pageItems = useMemo(() => items.slice(start, start + pageSize), [items, start, pageSize]);
  return { page: safePage, setPage, totalPages, pageItems, totalCount: items.length };
}

function PaginationControls({ page, setPage, totalPages, totalCount, pageSize = PAGE_SIZE }) {
  if (totalCount === 0) return null;
  const start = (page - 1) * pageSize + 1;
  const end = Math.min(page * pageSize, totalCount);
  return (
    <div className="vivo-pagination">
      <span className="vivo-pagination-info">{start}–{end} de {totalCount}</span>
      <div className="vivo-pagination-buttons">
        <button className="vivo-btn vivo-btn-ghost" onClick={() => setPage(1)} disabled={page === 1}>«</button>
        <button className="vivo-btn vivo-btn-ghost" onClick={() => setPage((p) => Math.max(1, p - 1))} disabled={page === 1}>‹ Anterior</button>
        <span className="vivo-pagination-page">Página {page} de {totalPages}</span>
        <button className="vivo-btn vivo-btn-ghost" onClick={() => setPage((p) => Math.min(totalPages, p + 1))} disabled={page === totalPages}>Próxima ›</button>
        <button className="vivo-btn vivo-btn-ghost" onClick={() => setPage(totalPages)} disabled={page === totalPages}>»</button>
      </div>
    </div>
  );
}

function EmptyState({ icon: Icon, title, text }) {
  return (
    <div className="vivo-empty">
      <Icon size={32} strokeWidth={1.5} />
      <h3>{title}</h3>
      <p>{text}</p>
    </div>
  );
}

const VIVO_CSS = `
@import url('https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,400;9..144,500;9..144,600&family=Inter:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500&display=swap');

.vivo-root {
  --ink: #2b2620; --ink-soft: #6b6358; --paper: #faf7f0; --card: #ffffff;
  --line: #e6ddc9; --olive: #5b6b4f; --olive-dark: #41503a;
  --amber: #c1762f; --amber-soft: #f3e3cf; --rust: #a8472f; --rust-soft: #f7e4dd;
  --sidebar-bg: #232017; --sidebar-line: #38332a; --sidebar-w: 200px;
  display: flex; flex-direction: row; min-height: 100%; width: 100%;
  background: var(--paper); color: var(--ink);
  font-family: 'Inter', -apple-system, sans-serif; font-size: 13px; line-height: 1.4;
}
.vivo-root * { box-sizing: border-box; }

/* Sidebar */
.vivo-sidebar {
  width: var(--sidebar-w); min-width: var(--sidebar-w);
  background: var(--sidebar-bg); color: #e9e3d6;
  display: flex; flex-direction: column;
  position: fixed; top: 0; left: 0; bottom: 0;
  z-index: 50; overflow-y: auto;
}
.vivo-sidebar-brand {
  display: flex; align-items: center; gap: 9px;
  padding: 20px 16px 16px;
  border-bottom: 1px solid var(--sidebar-line);
}
.vivo-sidebar-nav { flex: 1; padding: 10px 0; }
.vivo-sidebar-group { display: flex; flex-direction: column; }
.vivo-sidebar-main-btn {
  display: flex; align-items: center; gap: 9px;
  background: transparent; border: none; color: #b3ab97;
  padding: 10px 16px; width: 100%; text-align: left;
  font-size: 13px; font-weight: 500; font-family: inherit;
  cursor: pointer; transition: background 0.15s, color 0.15s;
}
.vivo-sidebar-main-btn:hover { background: #2e2a20; color: #fbf8f0; }
.vivo-sidebar-main-btn.is-active { color: #fff; background: #2e2a20; }
.vivo-sidebar-sub { display: flex; flex-direction: column; padding: 2px 0 6px; }
.vivo-sidebar-sub-btn {
  display: flex; align-items: center; gap: 7px;
  background: transparent; border: none; color: #8a8272;
  padding: 7px 16px 7px 36px; width: 100%; text-align: left;
  font-size: 12.5px; font-family: inherit; cursor: pointer;
  transition: background 0.12s, color 0.12s; border-left: 2px solid transparent;
}
.vivo-sidebar-section { padding: 8px 16px 2px 36px; font-size: 10.5px; letter-spacing: 0.06em; text-transform: uppercase; color: #6b6456; }
.vivo-sidebar-sub-btn:hover { color: #e9e3d6; background: #2a2720; }
.vivo-sidebar-sub-btn.is-nested { padding-left: 50px; font-size: 12px; }
.vivo-sidebar-sub-btn.is-active { color: #fff; border-left-color: var(--amber); background: #2a2720; }
.vivo-auth { min-height: 100vh; display: flex; align-items: center; justify-content: center; padding: 16px; box-sizing: border-box; }
.vivo-auth-card { width: 100%; max-width: 340px; padding: 24px; box-sizing: border-box; }
.vivo-auth-brand { font-size: 22px; font-weight: 700; color: var(--ink); margin-bottom: 16px; }
.vivo-auth-form { display: flex; flex-direction: column; gap: 12px; }
.vivo-auth-form label { display: flex; flex-direction: column; gap: 4px; font-size: 12px; color: var(--ink-soft); }
.vivo-auth-form input { border: 1px solid var(--line); border-radius: 7px; padding: 8px 10px; font-size: 14px; font-family: inherit; color: var(--ink); background: var(--card); }
.vivo-auth-error { font-size: 12px; color: var(--rust); }
.vivo-auth-text { font-size: 13px; color: var(--ink); margin: 0 0 14px; line-height: 1.45; }
.vivo-aton-pill { position: fixed; right: 16px; bottom: 16px; z-index: 50; max-width: calc(100vw - 32px); background: var(--card); border: 1px solid var(--line); border-radius: 8px; padding: 8px 12px; font-size: 12px; color: var(--ink-soft); box-shadow: 0 4px 14px rgba(0,0,0,0.08); }
.vivo-aton-pill.is-error { color: var(--rust); border-color: var(--rust); }
.vivo-aton-pill button { margin-left: 8px; border: none; background: none; color: inherit; font-size: 14px; cursor: pointer; }
.vivo-save-error { position: sticky; top: 0; z-index: 60; display: flex; align-items: center; gap: 10px; flex-wrap: wrap; padding: 10px 16px; background: var(--rust-soft); color: var(--rust); font-size: 13px; }
.vivo-sidebar-user { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; margin-bottom: 4px; }
.vivo-sidebar-logout { background: none; border: 0; padding: 0; margin-bottom: 6px; color: inherit; font: inherit; text-decoration: underline; cursor: pointer; display: block; }
.vivo-sidebar-footer {
  padding: 12px 16px; font-size: 11px; color: #4a4540;
  border-top: 1px solid var(--sidebar-line);
}

/* Conteúdo principal — margem esquerda igual à largura da sidebar */
.vivo-main { flex: 1; min-width: 0; overflow-x: auto; margin-left: var(--sidebar-w); }
.vivo-loading { align-items: center; justify-content: center; flex-direction: column; gap: 10px; width: 100%; min-height: 480px; }
.vivo-loading-mark { font-family: 'Fraunces', serif; font-size: 28px; letter-spacing: 0.08em; color: var(--olive-dark); }
.vivo-loading-text { color: var(--ink-soft); font-size: 13px; }
.vivo-brand-mark { color: var(--amber); font-size: 16px; }
.vivo-brand-name { font-family: 'Fraunces', serif; font-size: 16px; font-weight: 600; letter-spacing: 0.01em; color: #fbf8f0; line-height: 1.1; }
.vivo-brand-sub { font-size: 10.5px; color: #a39c8a; margin-top: 1px; }
.vivo-sub-tab-count { background: rgba(255,255,255,0.14); border-radius: 100px; font-size: 10.5px; padding: 1px 6px; font-family: 'JetBrains Mono', monospace; }
.vivo-page { padding: 30px 36px 50px; max-width: 1200px; }
.vivo-page-head { margin-bottom: 22px; }
.vivo-page-head h1 { font-family: 'Fraunces', serif; font-size: 26px; font-weight: 600; margin: 0 0 5px; color: var(--ink); }
.vivo-page-head p { color: var(--ink-soft); margin: 0; font-size: 13.5px; max-width: 640px; }
.vivo-dropzone { border: 1.5px dashed var(--line); border-radius: 12px; background: var(--card); padding: 40px 24px; text-align: center; display: flex; flex-direction: column; align-items: center; gap: 6px; color: var(--olive-dark); transition: border-color 0.15s; max-width: 560px; }
.vivo-dropzone.is-drag { border-color: var(--amber); background: var(--amber-soft); }
.vivo-dropzone-title { font-weight: 600; font-size: 15px; margin-top: 6px; color: var(--ink); }
.vivo-dropzone-sub { color: var(--ink-soft); font-size: 12px; margin: 0; }
.vivo-dropzone-hint { color: var(--ink-soft); font-size: 12px; margin-top: 10px; max-width: 380px; }
.vivo-btn { display: inline-flex; align-items: center; gap: 7px; border-radius: 7px; padding: 8px 14px; font-size: 13px; font-weight: 500; font-family: inherit; cursor: pointer; border: 1px solid transparent; white-space: nowrap; transition: opacity 0.15s, background 0.15s; }
.vivo-btn:disabled { opacity: 0.4; cursor: not-allowed; }
.vivo-btn-primary { background: var(--olive-dark); color: #fff; }
.vivo-btn-primary:hover:not(:disabled) { background: var(--olive); }
.vivo-btn-secondary { background: var(--amber-soft); color: #6b4419; border-color: #e6cda4; }
.vivo-btn-secondary:hover:not(:disabled) { background: #ecd6b4; }
.vivo-btn-ghost { background: transparent; color: var(--ink-soft); border-color: var(--line); }
.vivo-btn-ghost:hover:not(:disabled) { background: #f1ece0; color: var(--ink); }
.vivo-btn-danger { background: var(--rust-soft); color: var(--rust); border-color: #e3b4a3; }
.vivo-btn-danger:hover:not(:disabled) { background: #f3c4b3; }
.vivo-btn-loading { opacity: 0.7; cursor: not-allowed; }
.vivo-alert { display: flex; align-items: center; gap: 8px; padding: 10px 14px; border-radius: 8px; font-size: 13px; margin-top: 16px; max-width: 560px; }
.vivo-alert-error { background: var(--rust-soft); color: #7a2c19; }
.vivo-alert-warning { background: var(--amber-soft); color: #6b4419; max-width: 720px; }
.vivo-migration-banner { display: flex; align-items: center; gap: 12px; padding: 12px 24px; background: var(--amber-soft); color: #6b4419; font-size: 13px; border-bottom: 1px solid #e6cda4; }
.vivo-migration-banner span { flex: 1; }
.vivo-migration-success { background: #e7ede2; color: var(--olive-dark); }
.vivo-migration-error { color: var(--rust); font-size: 12px; }
.vivo-diagnostic-panel { padding: 16px 20px; margin-bottom: 18px; max-width: 640px; }
.vivo-diagnostic-head { display: flex; align-items: center; justify-content: space-between; margin-bottom: 4px; }
.vivo-diagnostic-result { display: flex; flex-direction: column; gap: 4px; margin-top: 10px; font-size: 13px; }
.vivo-diagnostic-action { margin-top: 6px; }
.vivo-diagnostic-success { display: flex; align-items: center; gap: 6px; margin-top: 10px; font-size: 12.5px; color: var(--olive-dark); }
.vivo-diagnostic-error { display: flex; align-items: center; gap: 6px; margin-top: 10px; font-size: 12.5px; color: var(--rust); }
.vivo-diagnostic-progress { margin-top: 10px; font-size: 12.5px; color: var(--ink-soft); font-family: 'JetBrains Mono', monospace; }
.vivo-diagnostic-divider { height: 1px; background: var(--line); margin: 16px 0; }
.vivo-diagnostic-backup-actions { display: flex; gap: 10px; flex-wrap: wrap; }
.vivo-cleanup-inactive-section { margin-top: 28px; }
.vivo-table-suppliers .vivo-supplier-name { font-weight: 600; color: var(--ink); font-size: 12.5px; }
.vivo-row-even { background: var(--card); }
.vivo-row-odd { background: #f7f3ec; }
.vivo-row-even:hover, .vivo-row-odd:hover { background: #f1ece0; }
.vivo-input-min-order { width: 100px; text-align: right; }
.vivo-below-min { color: var(--rust); font-weight: 600; }
.vivo-above-min { color: var(--olive-dark); font-weight: 600; }
.vivo-th-sortable { cursor: pointer; user-select: none; white-space: nowrap; }
.vivo-th-sortable:hover { background: #f0ebdd; }
.vivo-th-custom { background: #f0f4ee !important; color: var(--olive-dark); border-left: 2px solid #c7d4b8; }
.vivo-td-custom { background: #f5f8f3; border-left: 2px solid #c7d4b8; }
.vivo-detail-back { display: inline-flex; align-items: center; gap: 6px; font-size: 12.5px; color: var(--ink-soft); cursor: pointer; padding: 4px 0; margin-bottom: 4px; }
.vivo-detail-back:hover { color: var(--olive-dark); }
.vivo-supplier-name-link { cursor: pointer; color: var(--olive-dark) !important; text-decoration: underline; text-underline-offset: 3px; }
.vivo-supplier-name-link:hover { color: var(--amber) !important; }
.vivo-td-supplier { width: 110px; min-width: 110px; max-width: 110px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.vivo-supplier-kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 12px; margin-bottom: 18px; }
.vivo-kpi-card { background: var(--card); border: 1px solid var(--line); border-radius: 10px; padding: 12px 18px; display: flex; flex-direction: column; gap: 4px; min-width: 0; container-type: inline-size; }
.vivo-kpi-label { font-size: 10px; text-transform: uppercase; letter-spacing: 0.05em; color: var(--ink-soft); font-weight: 600; }
/* O número acompanha a largura do card (cqi = % da largura): sempre numa linha só */
.vivo-kpi-value { font-size: clamp(13px, 11cqi, 18px); white-space: nowrap; font-weight: 700; color: var(--ink); font-family: 'JetBrains Mono', monospace; }
.vivo-kpi-danger { color: var(--rust) !important; }
.vivo-kpi-warn { color: var(--amber) !important; }
.vivo-price-status-cards { display: grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap: 12px; margin-bottom: 18px; }
.vivo-price-upload-card { padding: 20px 24px; margin-bottom: 16px; }
.vivo-price-result { padding: 16px 20px; display: flex; flex-direction: column; gap: 10px; }
.vivo-price-result-item { display: flex; align-items: center; gap: 8px; font-size: 13px; }
.vivo-supplier-charts { display: flex; flex-direction: column; gap: 16px; margin-bottom: 4px; }
.vivo-supplier-chart-block { padding: 18px 20px; }
.vivo-supplier-chart-svg { width: 100%; height: 140px; display: block; }
.vivo-minichart-header { display: flex; justify-content: space-between; align-items: baseline; flex-wrap: wrap; gap: 8px; margin-bottom: 10px; }
.vivo-minichart-current { font-size: 15px; font-family: 'JetBrains Mono', monospace; }
.vivo-badge { display: inline-block; padding: 2px 8px; border-radius: 100px; font-size: 11px; font-weight: 600; }
.vivo-badge-danger { background: var(--rust-soft); color: var(--rust); }
.vivo-badge-warn { background: var(--amber-soft); color: #7a4a10; }
.vivo-badge-ok { background: #e1ecd9; color: #3c6b2a; }
.vivo-sort-btn { display: inline-flex; align-items: center; justify-content: center; background: none; border: none; cursor: pointer; font-size: 10px; color: var(--ink-soft); padding: 1px 3px; border-radius: 3px; line-height: 1; margin-left: 2px; }
.vivo-sort-btn:hover { background: var(--line); color: var(--ink); }
.vivo-drawer-overlay { position: fixed; inset: 0; background: rgba(0,0,0,0.15); z-index: 100; }
.vivo-drawer { position: fixed; top: 0; right: 0; bottom: 0; width: min(520px, 95vw); background: var(--paper); box-shadow: -4px 0 24px rgba(0,0,0,0.12); z-index: 101; display: flex; flex-direction: column; overflow: hidden; }
.vivo-drawer-header { display: flex; align-items: flex-start; justify-content: space-between; gap: 12px; padding: 18px 20px 14px; border-bottom: 1px solid var(--line); background: var(--card); }
.vivo-drawer-title { font-size: 14px; font-weight: 600; color: var(--ink); line-height: 1.3; }
.vivo-drawer-sub { font-size: 11.5px; color: var(--ink-soft); margin-top: 3px; font-family: monospace; }
.vivo-drawer-close { flex-shrink: 0; background: none; border: none; cursor: pointer; font-size: 16px; color: var(--ink-soft); padding: 2px 6px; border-radius: 4px; }
.vivo-drawer-close:hover { background: var(--line); color: var(--ink); }
.vivo-drawer-body { flex: 1; overflow-y: auto; padding: 18px 20px; display: flex; flex-direction: column; gap: 20px; }
.vivo-drawer-chart-block { background: var(--card); border: 1px solid var(--line); border-radius: 10px; padding: 14px 16px; }
.vivo-drawer-obs-section { display: flex; flex-direction: column; gap: 10px; }
.vivo-drawer-obs-input-row { display: flex; gap: 8px; align-items: flex-end; }
.vivo-drawer-obs-input { flex: 1; font-family: inherit; font-size: 13px; padding: 8px 12px; border: 1px solid var(--line); border-radius: 8px; background: var(--card); color: var(--ink); resize: none; line-height: 1.4; }
.vivo-drawer-obs-input:focus { outline: none; border-color: var(--olive-dark); }
.vivo-drawer-obs-hint { font-size: 11px; color: var(--ink-soft); }
.vivo-drawer-obs-list { display: flex; flex-direction: column; gap: 8px; }
.vivo-drawer-obs-item { display: flex; flex-direction: column; gap: 2px; padding: 10px 12px; background: var(--card); border: 1px solid var(--line); border-radius: 8px; }
.vivo-drawer-obs-date { font-size: 10.5px; color: var(--ink-soft); font-family: monospace; }
.vivo-drawer-obs-text { font-size: 13px; color: var(--ink); line-height: 1.4; white-space: pre-wrap; }
.vivo-drawer-obs-empty { font-size: 12.5px; color: var(--ink-soft); font-style: italic; margin: 0; }
.vivo-supplier-tag-chips { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }
.vivo-generated-order-summary { display: flex; align-items: center; gap: 24px; padding: 16px 20px; background: var(--card); border: 1px solid var(--line); border-radius: 10px; margin-bottom: 16px; flex-wrap: wrap; }
.vivo-generated-order-total { display: flex; flex-direction: column; gap: 2px; }
.vivo-generated-order-total span { font-size: 11px; text-transform: uppercase; letter-spacing: 0.05em; color: var(--ink-soft); }
.vivo-generated-order-total strong { font-size: 22px; font-weight: 700; color: var(--olive-dark); font-family: 'JetBrains Mono', monospace; }
.vivo-generated-order-meta { font-size: 12.5px; color: var(--ink-soft); flex: 1; }
.vivo-row-zero { opacity: 0.45; }
.vivo-value-positive { color: var(--olive-dark); font-weight: 600; }
.vivo-sku-days-custom { border-color: var(--amber); background: var(--amber-soft); font-weight: 600; }
.vivo-supplier-tag-label { font-size: 12px; color: var(--ink-soft); white-space: nowrap; }
.vivo-supplier-tag-chip { font-family: inherit; font-size: 12px; font-weight: 500; padding: 5px 12px; border-radius: 100px; border: 1px solid var(--line); background: var(--card); color: var(--ink-soft); cursor: pointer; transition: background 0.12s; }
.vivo-supplier-tag-chip:hover { background: #f1ece0; }
.vivo-supplier-tag-chip.is-active-neutral { background: var(--ink-soft); color: #fff; border-color: var(--ink-soft); }
.vivo-stag-escalando { border-color: #aed4c4; color: #2c6650; }
.vivo-stag-escalando.is-active { background: #3c6b2a; color: #fff; border-color: #3c6b2a; }
.vivo-stag-liquidacao { border-color: #e3b4a3; color: var(--rust); }
.vivo-stag-liquidacao.is-active { background: var(--rust); color: #fff; border-color: var(--rust); }
.vivo-stag-inativo { border-color: #ccc; color: #444; }
.vivo-stag-inativo.is-active { background: #333; color: #fff; border-color: #333; }
.vivo-pagination { display: flex; align-items: center; justify-content: space-between; gap: 12px; margin-top: 12px; flex-wrap: wrap; }
.vivo-pagination-info { font-size: 12.5px; color: var(--ink-soft); font-family: 'JetBrains Mono', monospace; }
.vivo-pagination-buttons { display: flex; align-items: center; gap: 6px; }
.vivo-pagination-page { font-size: 12.5px; color: var(--ink-soft); padding: 0 4px; white-space: nowrap; }
.vivo-card { background: var(--card); border: 1px solid var(--line); border-radius: 12px; }
.vivo-preview { margin-top: 22px; padding: 18px 20px; max-width: 920px; }
.vivo-preview-head { display: flex; justify-content: space-between; align-items: flex-start; gap: 16px; margin-bottom: 14px; }
.vivo-preview-head h3 { font-size: 14px; font-weight: 600; margin: 0 0 5px; }
.vivo-pending-files { display: flex; flex-direction: column; gap: 8px; }
.vivo-pending-file { display: flex; align-items: center; gap: 16px; flex-wrap: wrap; background: #fbf8f0; border: 1px solid var(--line); border-radius: 8px; padding: 10px 14px; }
.vivo-pending-file-name { display: flex; align-items: center; gap: 7px; font-size: 13px; font-weight: 500; color: var(--ink); min-width: 180px; }
.vivo-pending-file-stats { display: flex; gap: 12px; font-size: 12px; color: var(--ink-soft); flex-wrap: wrap; }
.vivo-pending-file-stats .ok { color: var(--olive-dark); display: inline-flex; align-items: center; gap: 4px; }
.vivo-pending-file-stats .warn { color: var(--rust); display: inline-flex; align-items: center; gap: 4px; }
.vivo-pending-file-error { color: var(--rust); font-size: 12.5px; display: inline-flex; align-items: center; gap: 5px; }
.vivo-period-select { display: flex; align-items: center; gap: 7px; font-size: 12.5px; color: var(--ink-soft); margin-left: auto; }
.vivo-table-wrap { overflow-x: auto; }
.vivo-table { width: 100%; border-collapse: collapse; font-size: 13px; }
.vivo-table thead th { text-align: left; font-size: 10px; text-transform: uppercase; letter-spacing: 0.04em; color: var(--ink-soft); font-weight: 600; padding: 7px 8px; border-bottom: 1px solid var(--line); white-space: nowrap; }
.vivo-table th.num, .vivo-table td.num { text-align: right; }
.vivo-table tbody td { padding: 5px 8px; border-bottom: 1px solid #f0ebdd; vertical-align: middle; font-size: 12px; white-space: nowrap; }
.vivo-table tbody tr:hover { background: #fbf8f0; }
.vivo-table tbody tr.is-low { background: var(--rust-soft); }
.vivo-table tbody tr.is-selected { background: var(--amber-soft); }
.vivo-table .mono { font-family: 'JetBrains Mono', monospace; font-size: 11px; color: var(--ink-soft); }
.vivo-item-cell { font-weight: 500; color: var(--ink); max-width: 220px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.vivo-item-cell.is-expanded { white-space: normal; overflow: visible; max-width: 320px; word-break: break-word; }
.vivo-suggested { color: var(--amber); font-weight: 600; }
.vivo-trend-up { color: var(--olive-dark); font-weight: 600; }
.vivo-trend-down { color: var(--rust); font-weight: 600; }
.vivo-trend-summary { display: flex; align-items: center; gap: 8px; margin-bottom: 16px; flex-wrap: wrap; }
.vivo-trend-chip { display: inline-flex; align-items: center; gap: 6px; border: 1px solid var(--line); background: var(--card); border-radius: 100px; padding: 6px 13px; font-size: 12.5px; font-family: inherit; cursor: pointer; color: var(--ink-soft); transition: background 0.15s; }
.vivo-trend-chip:hover { background: #f1ece0; }
.vivo-trend-chip-up.is-active { background: var(--olive-dark); color: #fff; border-color: var(--olive-dark); }
.vivo-trend-chip-down.is-active { background: var(--rust); color: #fff; border-color: var(--rust); }
.vivo-trend-chip-flat.is-active { background: var(--ink-soft); color: #fff; border-color: var(--ink-soft); }
.vivo-badge { display: inline-flex; align-items: center; gap: 5px; font-size: 12px; font-weight: 500; padding: 3px 9px; border-radius: 100px; }
.vivo-badge-up { background: #e7ede2; color: var(--olive-dark); }
.vivo-badge-down { background: var(--rust-soft); color: var(--rust); }
.vivo-badge-flat { background: #f0ebdd; color: var(--ink-soft); }
.vivo-badge-muted { background: #f0ebdd; color: var(--ink-soft); font-style: italic; }
.vivo-range-filter { display: flex; align-items: center; gap: 6px; font-size: 12.5px; color: var(--ink-soft); background: var(--card); border: 1px solid var(--line); border-radius: 7px; padding: 6px 10px; }
.vivo-range-filter .vivo-input-mini { width: 56px; }
.vivo-quality-summary { display: flex; align-items: center; gap: 10px; font-size: 13px; color: var(--ink-soft); margin-bottom: 14px; }
.vivo-quality-summary strong { color: var(--ink); }
.vivo-capital-chart { background: var(--card); border: 1px solid var(--line); border-radius: 10px; padding: 12px 16px 8px; margin-bottom: 14px; }
.vivo-capital-chart-empty { display: flex; align-items: center; font-size: 12px; color: var(--ink-soft); padding: 14px 16px; min-height: 56px; }
.vivo-capital-chart-header { display: flex; justify-content: space-between; align-items: flex-start; gap: 12px; margin-bottom: 6px; flex-wrap: wrap; }
.vivo-capital-chart-label { font-size: 11px; text-transform: uppercase; letter-spacing: 0.04em; color: var(--ink-soft); font-weight: 600; }
.vivo-capital-chart-supplier { color: var(--amber); }
.vivo-capital-chart-summary { display: flex; align-items: baseline; gap: 10px; }
.vivo-capital-chart-delta { font-size: 12px; font-family: 'JetBrains Mono', monospace; }
.vivo-capital-chart-svg { width: 100%; height: 72px; display: block; }
.vivo-chart-tooltip { position: absolute; background: var(--sidebar-bg); color: #fbf8f0; border-radius: 7px; padding: 7px 10px; font-size: 12px; pointer-events: none; white-space: nowrap; z-index: 10; box-shadow: 0 2px 8px rgba(0,0,0,0.18); }
/* Margem de contribuição */
.vivo-mc-panels { position: relative; width: 100%; }
.vivo-mc-panel-title { font-size: 10px; text-transform: uppercase; letter-spacing: 0.04em; color: var(--ink-soft); font-weight: 600; margin: 4px 0 2px; }
.vivo-mc-head { display: flex; justify-content: space-between; align-items: baseline; gap: 12px; flex-wrap: wrap; margin-bottom: 6px; }
.vivo-mc-note { font-size: 11px; color: var(--ink-soft); margin-top: 8px; }
.vivo-mc-note a { color: var(--olive-dark); }
.vivo-mc-error { color: var(--rust); }
.vivo-rota-titulo { font-size: 18px; margin: 0; color: var(--ink); }
.vivo-rota-resumo { display: flex; flex-wrap: wrap; gap: 10px 28px; margin-bottom: 12px; }
.vivo-rota-resumo > div { display: flex; flex-direction: column; gap: 2px; }
.vivo-rota-resumo span { font-size: 11px; color: var(--ink-soft); text-transform: uppercase; letter-spacing: .04em; }
.vivo-rota-resumo strong { font-size: 18px; color: var(--ink); font-weight: 600; }
.vivo-rota-resumo em { font-size: 11px; color: var(--ink-soft); font-style: normal; }
.vivo-rota-mapa { width: 100%; max-width: 900px; border-radius: 8px; border: 1px solid var(--line); display: block; }
@media print {
  body * { visibility: hidden !important; }
  .vivo-rota-print, .vivo-rota-print * { visibility: visible !important; }
  .vivo-rota-print { position: absolute; left: 0; top: 0; width: 100%; border: none !important; box-shadow: none !important; }
  .vivo-rota-print .vivo-no-print { display: none !important; }
  .vivo-rota-mapa { max-width: 100%; }
}
.vivo-boleto-dados { display: flex; flex-wrap: wrap; gap: 10px 28px; }
.vivo-boleto-dados > div { display: flex; flex-direction: column; gap: 2px; min-width: 120px; }
.vivo-boleto-dados span { font-size: 11px; color: var(--ink-soft); text-transform: uppercase; letter-spacing: .04em; }
.vivo-boleto-dados strong { font-size: 14px; color: var(--ink); font-weight: 600; }
.vivo-boleto-dados em { font-size: 12px; color: var(--ink-soft); font-style: normal; }
.vivo-mc-link { font-size: 12px; color: var(--ink); background: var(--paper); border: 1px dashed var(--line); border-radius: 8px; padding: 10px 12px; margin-top: 6px; }
.vivo-mc-table { margin-top: 12px; }
.vivo-mc-table tr.is-provisional td { color: var(--ink-soft); }
.vivo-mc-table tr.vivo-mc-subrow td { background: var(--paper); font-size: 11px; }
.vivo-mc-badge { margin-left: 6px; font-size: 9.5px; padding: 1px 6px; border-radius: 100px; background: var(--amber-soft); color: var(--amber); font-weight: 600; }
.vivo-mc-order-box { padding: 12px 16px; margin-bottom: 14px; }
.vivo-mc-order-title { font-size: 11px; text-transform: uppercase; letter-spacing: 0.04em; font-weight: 600; color: var(--ink); margin-bottom: 8px; }
.vivo-mc-order-title span { text-transform: none; letter-spacing: 0; font-weight: 400; color: var(--ink-soft); }
.vivo-mc-order-kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(140px, 1fr)); gap: 12px 24px; align-items: start; }
.vivo-mc-order-kpis div { display: flex; flex-direction: column; gap: 2px; min-width: 0; container-type: inline-size; }
.vivo-mc-order-kpis em { font-style: normal; font-size: 10.5px; color: var(--ink-soft); }
.vivo-mc-order-kpis span { font-size: 11px; color: var(--ink-soft); }
.vivo-mc-order-kpis strong { font-family: 'JetBrains Mono', monospace; font-size: clamp(13px, 11cqi, 17px); white-space: nowrap; font-weight: 500; color: var(--ink); }
.vivo-mc-order-kpis strong.vivo-below-min { color: var(--rust); }
.vivo-mc-order-kpi-sep { padding-left: 24px; border-left: 1px solid var(--line); }
.vivo-mc-order-warn { display: flex; align-items: center; gap: 6px; margin-top: 10px; font-size: 11.5px; color: var(--amber); background: var(--amber-soft); border-radius: 6px; padding: 6px 10px; }
.vivo-mc-line-head { display: flex; justify-content: space-between; align-items: center; gap: 10px; margin: 8px 0 2px; }
.vivo-carteira-list { display: flex; flex-direction: column; gap: 4px; margin-top: 6px; max-height: 320px; overflow-y: auto; }
.vivo-carteira-row { display: flex; justify-content: space-between; align-items: center; gap: 12px; padding: 4px 4px 4px 10px; background: var(--card); border: 1px solid var(--line); border-radius: 6px; color: var(--ink); font-size: 12px; }
.vivo-dual-legend { display: flex; flex-wrap: wrap; gap: 4px 16px; font-size: 11px; color: var(--ink-soft); margin: 2px 0 4px; }
.vivo-dual-legend span { display: inline-flex; align-items: center; gap: 6px; }
.vivo-dual-legend i { display: inline-block; width: 14px; height: 3px; border-radius: 2px; }
.vivo-dual-legend i.is-dashed { height: 0; border-top: 2px dashed; background: none !important; }
.vivo-order-sheet-backdrop { position: fixed; inset: 0; background: rgba(35, 32, 23, 0.45); z-index: 50; display: flex; align-items: flex-start; justify-content: center; padding: 32px 16px; overflow-y: auto; }
.vivo-order-sheet { width: 100%; max-width: 1000px; padding: 20px 22px; box-sizing: border-box; }
.vivo-order-sheet .vivo-table td:nth-child(2) { white-space: normal; min-width: 200px; }
.vivo-order-sheet-head { display: flex; justify-content: space-between; align-items: flex-start; gap: 16px; flex-wrap: wrap; margin-bottom: 14px; }
.vivo-order-sheet-head h2 { margin: 0 0 4px; font-size: 18px; color: var(--ink); }
.vivo-order-sheet-head p { margin: 0; font-size: 12.5px; color: var(--ink-soft); }
.vivo-order-sheet-actions { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
.vivo-order-sheet-msg { font-size: 11.5px; color: var(--olive-dark); }
.vivo-order-sheet-total td { font-weight: 700; background: var(--paper); }
.vivo-cu-tag { display: inline-flex; align-items: center; gap: 5px; padding: 1px 8px; border: 1px solid; border-radius: 100px; font-size: 11px; color: var(--ink); white-space: nowrap; }
.vivo-cu-tag i { width: 6px; height: 6px; border-radius: 50%; display: inline-block; }
.vivo-cu-link { display: inline-flex; align-items: center; gap: 3px; font-size: 11px; color: var(--olive-dark); white-space: nowrap; }
.vivo-cu-pendentes { margin-top: 16px; }
.vivo-cu-pendentes summary { cursor: pointer; font-size: 12px; font-weight: 600; color: var(--amber); }
.vivo-kpi-sub { font-size: 10.5px; color: var(--ink-soft); margin-top: 2px; }
.vivo-indicator-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); gap: 16px; }
.vivo-indicator-box { padding: 14px 16px; }
.vivo-breakdown { display: flex; flex-direction: column; gap: 7px; }
.vivo-breakdown-row { display: grid; grid-template-columns: minmax(90px, 160px) 1fr auto; gap: 10px; align-items: center; font-size: 12px; }
.vivo-breakdown-label { color: var(--ink); overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.vivo-breakdown-track { height: 8px; background: var(--paper); border-radius: 4px; overflow: hidden; }
.vivo-breakdown-track i { display: block; height: 100%; border-radius: 4px; }
.vivo-breakdown-value { font-family: 'JetBrains Mono', monospace; font-size: 11.5px; color: var(--ink); text-align: right; min-width: 70px; }
.vivo-depara-select { margin-left: 8px; min-width: 0; max-width: 240px; font-size: 11px; padding: 2px 4px; }
.vivo-depara-tag { margin-left: 8px; font-size: 10.5px; color: var(--olive-dark); }
.vivo-depara-tag a { color: var(--olive-dark); }
.vivo-comp-details { margin-top: 12px; padding-top: 10px; border-top: 1px solid var(--line); }
.vivo-comp-details summary { cursor: pointer; font-size: 12px; font-weight: 600; color: var(--ink); }
.vivo-mc-channels { margin-top: 14px; padding-top: 12px; border-top: 1px solid var(--line); }
.vivo-mc-ch-toolbar { display: flex; justify-content: space-between; align-items: center; gap: 10px; flex-wrap: wrap; margin-bottom: 6px; }
.vivo-mc-seg { display: inline-flex; border: 1px solid var(--line); border-radius: 6px; overflow: hidden; }
.vivo-mc-seg button { font: inherit; font-size: 11px; padding: 3px 9px; background: var(--card); color: var(--ink-soft); border: 0; cursor: pointer; }
.vivo-mc-seg button + button { border-left: 1px solid var(--line); }
.vivo-mc-seg button.is-active { background: var(--ink); color: var(--paper); }
.vivo-mc-legend { display: flex; flex-wrap: wrap; gap: 4px 14px; margin-bottom: 4px; }
.vivo-mc-legend button { display: inline-flex; align-items: center; gap: 6px; font: inherit; font-size: 11.5px; color: var(--ink); background: none; border: 0; padding: 2px 0; cursor: pointer; }
.vivo-mc-legend button.is-off { opacity: 0.4; text-decoration: line-through; }
.vivo-mc-swatch { display: inline-block; width: 14px; height: 3px; border-radius: 2px; margin-right: 6px; vertical-align: middle; }
.vivo-mc-legend .vivo-mc-swatch { margin-right: 0; }
.vivo-mc-tip-ch { display: grid; grid-template-columns: auto auto auto; gap: 1px 14px; font-size: 11.5px; line-height: 1.55; align-items: center; }
.vivo-mc-tip-ch em { font-style: normal; font-size: 10px; color: #a39c8a; text-align: right; }
.vivo-mc-tip-ch span { color: #e6e0d0; }
.vivo-mc-tip-ch b { font-family: 'JetBrains Mono', monospace; font-weight: 500; text-align: right; }
.vivo-mc-tip-row { display: flex; justify-content: space-between; gap: 14px; font-size: 11.5px; line-height: 1.55; }
.vivo-mc-tip-row span { color: #a39c8a; }
.vivo-mc-tip-row b { font-family: 'JetBrains Mono', monospace; font-weight: 500; }
.vivo-chart-tooltip-date { font-size: 10.5px; color: #a39c8a; margin-bottom: 2px; }
.vivo-chart-tooltip-value { font-weight: 600; font-size: 13px; font-family: 'JetBrains Mono', monospace; }
.vivo-chart-tooltip-delta { font-size: 11px; margin-top: 2px; font-family: 'JetBrains Mono', monospace; }
.vivo-stockdays { color: var(--rust); font-weight: 600; }
.vivo-select-tag { font-size: 12px; padding: 5px 7px; min-width: 132px; border: 1px solid var(--line); border-radius: 6px; background: var(--card); color: var(--ink); font-family: inherit; cursor: pointer; }
.vivo-table-quality td { vertical-align: middle; }
.vivo-table-compact th { padding: 5px 7px; font-size: 9.5px; }
.vivo-table-compact td { padding: 4px 7px; font-size: 11.5px; }
.vivo-table-compact .vivo-select-tag { min-width: 100px; padding: 3px 5px; font-size: 11px; }
.vivo-table-compact .vivo-item-cell { max-width: 180px; font-size: 11.5px; }
/* Colunas congeladas à esquerda */
.vivo-table .vivo-sticky { position: sticky; z-index: 1; background: var(--card); box-sizing: border-box; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.vivo-table thead th.vivo-sticky { z-index: 3; }
.vivo-table tbody tr:hover td.vivo-sticky { background: #fbf8f0; }
.vivo-table tbody tr.is-low td.vivo-sticky { background: var(--rust-soft); }
.vivo-table tbody tr.is-selected td.vivo-sticky { background: var(--amber-soft); }
.vivo-table .vivo-sticky-last { box-shadow: inset -1px 0 0 var(--line), 6px 0 6px -6px rgba(0,0,0,0.18); }
.vivo-table .vivo-sticky-tag .vivo-select-tag { min-width: 0; width: 100%; }
.vivo-table-wrap-sticky { max-height: 70vh; overflow: auto; position: relative; }
.vivo-table-wrap-sticky table thead th { position: sticky; top: 0; background: var(--card); z-index: 2; box-shadow: 0 1px 0 var(--line); }
.vivo-capital-danger { color: var(--rust); font-weight: 600; }
.vivo-top-scrollbar { overflow-x: auto; overflow-y: hidden; height: 14px; margin-bottom: 2px; }
.vivo-top-scrollbar::-webkit-scrollbar { height: 10px; }
.vivo-top-scrollbar::-webkit-scrollbar-thumb { background: #d8cdb0; border-radius: 100px; }
.vivo-top-scrollbar::-webkit-scrollbar-track { background: #f0ebdd; border-radius: 100px; }
.vivo-tag-blue { background: #e7eef6; border-color: #b9cee4; color: #2f5277; }
.vivo-tag-teal { background: #e3eee9; border-color: #aed4c4; color: #2c6650; }
.vivo-tag-amber { background: var(--amber-soft); border-color: #e6cda4; color: #6b4419; }
.vivo-tag-rust { background: var(--rust-soft); border-color: #e3b4a3; color: #7a2c19; }
.vivo-tag-olive { background: #eef1e9; border-color: #c7d4b8; color: var(--olive-dark); }
.vivo-tag-neutral { background: #f0ebdd; border-color: var(--line); color: var(--ink-soft); }
.vivo-toggle-btn { font-family: inherit; font-size: 11.5px; font-weight: 600; padding: 5px 14px; border-radius: 100px; border: 1px solid var(--line); background: var(--card); color: var(--ink-soft); cursor: pointer; transition: background 0.15s; white-space: nowrap; }
.vivo-toggle-btn:hover { background: #f1ece0; }
.vivo-toggle-btn.is-on { background: var(--olive-dark); border-color: var(--olive-dark); color: #fff; }
.vivo-toggle-btn.is-on:hover { background: var(--olive); }
.vivo-toggle-btn-off { color: var(--rust); border-color: #e3b4a3; }
.vivo-toggle-btn-off:hover { background: var(--rust-soft); }
.vivo-notes-input { width: 180px; font-family: inherit; font-size: 12px; padding: 5px 8px; border: 1px solid var(--line); border-radius: 6px; background: var(--card); color: var(--ink); }
.vivo-notes-input:focus { outline: none; border-color: var(--amber); }
.vivo-notes-input::placeholder { color: #b5ad9a; }
.vivo-monitor-badge { display: inline-flex; align-items: center; gap: 5px; font-size: 12px; font-weight: 600; padding: 4px 10px; border-radius: 100px; white-space: nowrap; }
.vivo-monitor-up { background: #e1ecd9; color: #3c6b2a; }
.vivo-monitor-down { background: var(--rust-soft); color: var(--rust); }
.vivo-monitor-flat { background: #f0ebdd; color: var(--ink-soft); }
.vivo-monitor-muted { background: #f0ebdd; color: var(--ink-soft); font-style: italic; font-size: 11.5px; font-weight: 400; padding: 4px 10px; border-radius: 100px; }
.vivo-table-more { padding: 10px 12px; font-size: 12px; color: var(--ink-soft); }
.vivo-table-empty { text-align: center; color: var(--ink-soft); padding: 30px; }
.vivo-icon-btn { background: transparent; border: none; color: var(--ink-soft); cursor: pointer; display: flex; align-items: center; padding: 2px; border-radius: 4px; }
.vivo-icon-btn:hover { color: var(--ink); background: #f0ebdd; }
.vivo-icon-danger:hover { color: var(--rust); background: var(--rust-soft); }
.vivo-detail-label { display: block; font-size: 11px; text-transform: uppercase; letter-spacing: 0.04em; color: var(--ink-soft); margin-bottom: 3px; }
.vivo-detail-value { font-size: 14px; font-weight: 500; color: var(--ink); }
.vivo-mini-table { width: 100%; border-collapse: collapse; font-size: 12px; margin-top: 8px; }
.vivo-mini-table th { text-align: left; color: var(--ink-soft); font-weight: 500; padding: 5px 8px; border-bottom: 1px solid var(--line); }
.vivo-mini-table th.num, .vivo-mini-table td.num { text-align: right; }
.vivo-mini-table td { padding: 5px 8px; font-family: 'JetBrains Mono', monospace; border-bottom: 1px solid #f0ebdd; }
.vivo-toolbar { display: flex; align-items: center; gap: 10px; margin-bottom: 16px; flex-wrap: wrap; }
.vivo-search { display: flex; align-items: center; gap: 7px; background: var(--card); border: 1px solid var(--line); border-radius: 7px; padding: 7px 11px; color: var(--ink-soft); min-width: 220px; }
.vivo-search input { border: none; outline: none; background: transparent; font-size: 13px; flex: 1; color: var(--ink); font-family: inherit; }
.vivo-select { border: 1px solid var(--line); background: var(--card); border-radius: 7px; padding: 7px 10px; font-size: 13px; color: var(--ink); font-family: inherit; }
.vivo-checkbox { display: inline-flex; align-items: center; gap: 6px; font-size: 13px; color: var(--ink-soft); cursor: pointer; }
.vivo-input, .vivo-input-mini { border: 1px solid var(--line); border-radius: 6px; padding: 6px 9px; font-size: 13px; font-family: 'JetBrains Mono', monospace; color: var(--ink); background: var(--card); }
.vivo-input { display: block; margin-top: 6px; width: 140px; }
.vivo-input-mini { width: 68px; padding: 5px 7px; }
.vivo-settings-hint { color: var(--ink-soft); font-size: 12px; margin: 10px 0 0; }
.vivo-source-tag { font-size: 9px; color: var(--olive-dark); margin-left: 3px; font-weight: 600; text-transform: uppercase; }
.vivo-action-row { display: flex; align-items: center; gap: 10px; margin-bottom: 14px; flex-wrap: wrap; }
.vivo-action-spacer { flex: 1; }
.vivo-action-summary { font-size: 12.5px; color: var(--ink-soft); font-family: 'JetBrains Mono', monospace; }
.vivo-action-warning { color: var(--rust); }
.vivo-no-price { color: var(--rust); font-family: inherit; }
.vivo-empty { display: flex; flex-direction: column; align-items: center; gap: 8px; text-align: center; padding: 70px 20px; color: var(--ink-soft); max-width: 360px; margin: 0 auto; }
.vivo-empty h3 { font-family: 'Fraunces', serif; font-size: 18px; color: var(--ink); margin: 6px 0 0; font-weight: 600; }
.vivo-empty p { font-size: 13px; margin: 0; }
@media (max-width: 760px) {
  .vivo-topnav-row { padding: 0 14px; overflow-x: auto; }
  .vivo-topnav-hint { display: none; }
  .vivo-page { padding: 20px 16px 40px; }
}
`;
