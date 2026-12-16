// Vívora — roteirizador de entregas próprias (pedidos do Mercos) com a API do Google Maps.
//
// Rota /api/rotas (POST {acao, ...}), só para usuários logados e autorizados. A chave do Google
// fica na variável GOOGLE_MAPS_KEY (restrita a Geocoding, Routes e Maps Static) e nunca vai ao navegador.
//   montar {base, pedidos:[nº Aton]} → busca os endereços nas notas, calcula a ordem de MENOS KM
//                                       (saindo da base e voltando), o trajeto e o mapa
//   mapa   {polyline, base, paradas}  → só a imagem do mapa (para reimprimir uma rota salva)
//
// Como a ordem é escolhida: matriz de distâncias de carro entre todos os pontos (sem trânsito) e
// busca da sequência de menor distância total — exata até 17 paradas; acima disso, heurística
// com várias melhorias locais (fica na melhor rota ou muito perto dela). O km final é o do trajeto
// calculado pelo Google para essa sequência.

const { allowOrigin, sendJson } = require("./_google");
const { requireUser } = require("./_auth");
const { _interno: boletos } = require("./boletos");
const { enderecoCurto } = require("./_aton");

const MAX_PARADAS = 24; // matriz de até 25 x 25 pontos (limite do Google para uma chamada)
const PRECISOS = new Set(["ROOFTOP", "RANGE_INTERPOLATED"]);

const chave = () => {
  const k = process.env.GOOGLE_MAPS_KEY;
  if (!k) throw new Error("Variável GOOGLE_MAPS_KEY não configurada no servidor.");
  return k;
};
const mascara = (s) => {
  const k = process.env.GOOGLE_MAPS_KEY;
  return k ? String(s).split(k).join("***") : String(s);
};

// ---------- Google ----------
async function geocodificar(texto, cep) {
  const q = new URLSearchParams({ address: texto, region: "br", language: "pt-BR", components: "country:BR", key: chave() });
  const r = await fetch(`https://maps.googleapis.com/maps/api/geocode/json?${q}`);
  const j = await r.json();
  if (j.status === "ZERO_RESULTS") return null;
  if (j.status !== "OK") throw new Error(mascara(`Google (endereço): ${j.status} ${j.error_message || ""}`.trim()));
  const g = j.results[0];
  const cepAchado = ((g.address_components || []).find((c) => (c.types || []).includes("postal_code")) || {}).long_name || "";
  const avisos = [];
  if (!PRECISOS.has(g.geometry.location_type)) avisos.push("localização aproximada");
  if (cep && cepAchado && cepAchado.replace(/\D/g, "").slice(0, 5) !== String(cep).slice(0, 5)) avisos.push(`CEP encontrado ${cepAchado} difere do CEP da nota`);
  return { lat: g.geometry.location.lat, lng: g.geometry.location.lng, formatado: g.formatted_address, avisos };
}

const wp = (p) => ({ location: { latLng: { latitude: p.lat, longitude: p.lng } } });

async function google(url, campos, corpo) {
  const r = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/json", "X-Goog-Api-Key": chave(), "X-Goog-FieldMask": campos },
    body: JSON.stringify(corpo),
  });
  const t = await r.text();
  if (!r.ok) {
    let msg = t.slice(0, 300);
    try { msg = JSON.parse(t).error.message; } catch (e) { /* texto */ }
    throw new Error(mascara(`Google (rotas) HTTP ${r.status}: ${msg}`));
  }
  return JSON.parse(t);
}

// Distância de carro (metros) entre todos os pontos; ponto 0 = base
async function matriz(pontos) {
  const lista = await google(
    "https://routes.googleapis.com/distanceMatrix/v2:computeRouteMatrix",
    "originIndex,destinationIndex,distanceMeters,condition",
    { origins: pontos.map((p) => ({ waypoint: wp(p) })), destinations: pontos.map((p) => ({ waypoint: wp(p) })), travelMode: "DRIVE", routingPreference: "TRAFFIC_UNAWARE" }
  );
  const n = pontos.length;
  const d = Array.from({ length: n }, () => new Array(n).fill(Infinity));
  for (const e of lista) {
    const i = e.originIndex || 0, k = e.destinationIndex || 0;
    if (i === k) d[i][k] = 0;
    else if (e.condition === "ROUTE_EXISTS" && e.distanceMeters != null) d[i][k] = e.distanceMeters;
  }
  for (let i = 0; i < n; i++) d[i][i] = 0;
  return d;
}

const segs = (x) => Number(String(x || "0").replace("s", "")) || 0;

// Um trecho de carro A → B pelo MENOR GASTO: km × R$/km + pedágio.
// O Google devolve primeiro a rota mais rápida; pedimos as alternativas com o preço do pedágio e,
// se alguma tiver pedágio, também as alternativas evitando pedágio — e fica a mais barata.
const reais = (m) => (m ? Number(m.units || 0) + Number(m.nanos || 0) / 1e9 : 0);
function precoPedagio(r) {
  const p = r.travelAdvisory && r.travelAdvisory.tollInfo && r.travelAdvisory.tollInfo.estimatedPrice;
  return Array.isArray(p) ? Math.round(p.filter((x) => !x.currencyCode || x.currencyCode === "BRL").reduce((a, x) => a + reais(x), 0) * 100) / 100 : 0;
}
async function alternativas(a, b, evitarPedagio) {
  const j = await google(
    "https://routes.googleapis.com/directions/v2:computeRoutes",
    "routes.distanceMeters,routes.duration,routes.polyline.encodedPolyline" + (evitarPedagio ? "" : ",routes.travelAdvisory.tollInfo"),
    {
      origin: wp(a), destination: wp(b), travelMode: "DRIVE", routingPreference: "TRAFFIC_UNAWARE", computeAlternativeRoutes: true,
      ...(evitarPedagio ? { routeModifiers: { avoidTolls: true } } : { extraComputations: ["TOLLS"] }),
    }
  );
  return (j.routes || []).filter((r) => r.distanceMeters != null && r.polyline)
    .map((r) => ({ metros: r.distanceMeters, segundos: segs(r.duration), polyline: r.polyline.encodedPolyline, pedagio: evitarPedagio ? 0 : precoPedagio(r) }));
}
const gasto = (t, valorKm) => (t.metros / 1000) * valorKm + t.pedagio;
async function trechoCurto(a, b, valorKm) {
  let rs = await alternativas(a, b, false);
  if (rs.some((r) => r.pedagio > 0)) rs = rs.concat(await alternativas(a, b, true));
  if (!rs.length) return null;
  return rs.reduce((m, x) => {
    const gx = gasto(x, valorKm), gm = gasto(m, valorKm);
    return gx < gm - 0.005 || (Math.abs(gx - gm) <= 0.005 && x.metros < m.metros) ? x : m;
  });
}

// Até este número de paradas, a ordem é calculada com o trecho mais curto de cada par (n·(n+1) consultas);
// acima disso usa a matriz do Google (rota mais rápida) só para escolher a ordem.
const PARES_ATE = 6;

async function matrizCurta(pontos, valorKm) {
  const n = pontos.length, cache = {};
  const d = Array.from({ length: n }, () => new Array(n).fill(Infinity)); // gasto em centavos
  const m = Array.from({ length: n }, () => new Array(n).fill(Infinity)); // metros
  const pares = [];
  for (let i = 0; i < n; i++) for (let k = 0; k < n; k++) if (i !== k) pares.push([i, k]);
  await emLotes(pares, 8, async ([i, k]) => {
    const t = await trechoCurto(pontos[i], pontos[k], valorKm);
    if (t) { d[i][k] = Math.round(gasto(t, valorKm) * 100); m[i][k] = t.metros; cache[i + ">" + k] = t; }
  });
  for (let i = 0; i < n; i++) d[i][i] = m[i][i] = 0;
  return { d, m, cache };
}

// Trajeto completo (base → paradas → base) montado trecho a trecho, cada um o mais curto
async function trajeto(pontos, idx, cache, valorKm) {
  const seq = [0, ...idx, 0];
  const trechos = await emLotes(seq.slice(0, -1), 5, async (i, k) => {
    const j = seq[k + 1];
    const t = cache[i + ">" + j] || (cache[i + ">" + j] = await trechoCurto(pontos[i], pontos[j], valorKm));
    if (!t) throw new Error("O Google não encontrou um trajeto para essas paradas.");
    return t;
  });
  const pts = [];
  trechos.forEach((t, k) => { const p = decodificar(t.polyline); pts.push(...(k ? p.slice(1) : p)); });
  return {
    metros: trechos.reduce((a, t) => a + t.metros, 0),
    segundos: trechos.reduce((a, t) => a + t.segundos, 0),
    pedagio: Math.round(trechos.reduce((a, t) => a + t.pedagio, 0) * 100) / 100,
    gasto: trechos.reduce((a, t) => a + gasto(t, valorKm), 0),
    polyline: codificar(pts),
    trechos: trechos.map((t) => ({ metros: t.metros, segundos: t.segundos, pedagio: t.pedagio })),
  };
}

// Rótulo da parada no mapa: 1–9, depois A, B, C…
const rotulo = (i) => (i < 9 ? String(i + 1) : String.fromCharCode(65 + i - 9));

// Linha do trajeto (formato "encoded polyline" do Google): decodificar, simplificar e codificar
function decodificar(s) {
  const pts = [];
  let i = 0, lat = 0, lng = 0;
  while (i < s.length) {
    for (const eixo of [0, 1]) {
      let res = 0, sh = 0, b;
      do { b = s.charCodeAt(i++) - 63; res |= (b & 31) << sh; sh += 5; } while (b >= 32);
      const v = res & 1 ? ~(res >> 1) : res >> 1;
      if (eixo === 0) lat += v; else lng += v;
    }
    pts.push([lat, lng]);
  }
  return pts;
}
function codificar(pts) {
  let out = "", pLat = 0, pLng = 0;
  const um = (v) => { v = v < 0 ? ~(v << 1) : v << 1; let s = ""; while (v >= 32) { s += String.fromCharCode((32 | (v & 31)) + 63); v >>= 5; } return s + String.fromCharCode(v + 63); };
  for (const [lat, lng] of pts) { out += um(lat - pLat) + um(lng - pLng); pLat = lat; pLng = lng; }
  return out;
}
// Douglas-Peucker: tira pontos que se desviam menos que "tol" (em 1e-5 graus, ~1 m) da linha
function simplificar(pts, tol) {
  if (pts.length < 3) return pts;
  const manter = new Uint8Array(pts.length); manter[0] = manter[pts.length - 1] = 1;
  const pilha = [[0, pts.length - 1]];
  while (pilha.length) {
    const [a, b] = pilha.pop();
    const [ax, ay] = pts[a], [bx, by] = pts[b], dx = bx - ax, dy = by - ay, L = dx * dx + dy * dy;
    let max = -1, idx = -1;
    for (let i = a + 1; i < b; i++) {
      const [px, py] = pts[i];
      let t = L ? ((px - ax) * dx + (py - ay) * dy) / L : 0; t = Math.max(0, Math.min(1, t));
      const dd = Math.hypot(px - (ax + t * dx), py - (ay + t * dy));
      if (dd > max) { max = dd; idx = i; }
    }
    if (max > tol) { manter[idx] = 1; pilha.push([a, idx], [idx, b]); }
  }
  return pts.filter((_, i) => manter[i]);
}

async function imagemMapa(base, paradas, polyline) {
  const montarUrl = (linha) => {
    const q = new URLSearchParams({ size: "640x420", scale: "2", language: "pt-BR", key: chave() });
    q.append("path", `weight:4|color:0x3c5a2aff|enc:${linha}`);
    q.append("markers", `color:black|label:B|${base.lat},${base.lng}`);
    paradas.forEach((p, i) => q.append("markers", `color:red|label:${rotulo(i)}|${p.lat},${p.lng}`));
    return `https://maps.googleapis.com/maps/api/staticmap?${q}`;
  };
  // o Google aceita URLs de até 16.384 caracteres: simplifica a linha até caber
  let url = montarUrl(polyline);
  const pts = decodificar(polyline);
  for (let tol = 2; url.length > 15500 && tol < 5000; tol *= 2) url = montarUrl(codificar(simplificar(pts, tol)));
  const r = await fetch(url);
  if (!r.ok) throw new Error(mascara(`Google (mapa) HTTP ${r.status}`));
  return Buffer.from(await r.arrayBuffer()).toString("base64");
}

// ---------- menor distância (base = 0, fixa no começo e no fim) ----------
function custo(d, ordem) {
  let s = d[0][ordem[0]];
  for (let i = 1; i < ordem.length; i++) s += d[ordem[i - 1]][ordem[i]];
  return s + d[ordem[ordem.length - 1]][0];
}

// Exata (programação dinâmica) — até 17 paradas
function exata(d, n) {
  const N = 1 << n;
  const dp = new Float64Array(N * n).fill(Infinity);
  const pai = new Int8Array(N * n).fill(-1);
  for (let j = 0; j < n; j++) dp[(1 << j) * n + j] = d[0][j + 1];
  for (let m = 1; m < N; m++) {
    for (let j = 0; j < n; j++) {
      const v = dp[m * n + j];
      if (!(m & (1 << j)) || v === Infinity) continue;
      for (let k = 0; k < n; k++) {
        if (m & (1 << k)) continue;
        const m2 = m | (1 << k), c = v + d[j + 1][k + 1];
        if (c < dp[m2 * n + k]) { dp[m2 * n + k] = c; pai[m2 * n + k] = j; }
      }
    }
  }
  let melhor = Infinity, fim = -1;
  for (let j = 0; j < n; j++) { const c = dp[(N - 1) * n + j] + d[j + 1][0]; if (c < melhor) { melhor = c; fim = j; } }
  const ordem = [];
  for (let m = N - 1, j = fim; j !== -1; ) { ordem.push(j + 1); const p = pai[m * n + j]; m &= ~(1 << j); j = p; }
  return ordem.reverse();
}

// Heurística — acima de 17 paradas: vizinho mais próximo a partir de cada ponto + melhorias
// (inverter trechos e mover blocos de 1 a 3 paradas) até não melhorar mais
function heuristica(d, n) {
  let melhor = null, melhorC = Infinity;
  for (let ini = 1; ini <= n; ini++) {
    const livre = new Set(Array.from({ length: n }, (_, i) => i + 1));
    const o = [ini]; livre.delete(ini);
    while (livre.size) {
      const u = o[o.length - 1];
      let best = null;
      for (const v of livre) if (best === null || d[u][v] < d[u][best]) best = v;
      o.push(best); livre.delete(best);
    }
    let atual = o, c = custo(d, o), melhorou = true;
    while (melhorou) {
      melhorou = false;
      for (let i = 0; i < n - 1; i++) for (let k = i + 1; k < n; k++) {
        const t = atual.slice(0, i).concat(atual.slice(i, k + 1).reverse(), atual.slice(k + 1));
        const ct = custo(d, t);
        if (ct < c - 0.5) { atual = t; c = ct; melhorou = true; }
      }
      for (let tam = 1; tam <= 3; tam++) for (let i = 0; i + tam <= n; i++) {
        const bloco = atual.slice(i, i + tam), resto = atual.slice(0, i).concat(atual.slice(i + tam));
        for (let p = 0; p <= resto.length; p++) {
          if (p === i) continue;
          const t = resto.slice(0, p).concat(bloco, resto.slice(p));
          const ct = custo(d, t);
          if (ct < c - 0.5) { atual = t; c = ct; melhorou = true; }
        }
      }
    }
    if (c < melhorC) { melhorC = c; melhor = atual; }
  }
  return melhor;
}

function melhorOrdem(d) {
  const n = d.length - 1;
  if (n === 1) return [1];
  return n <= 17 ? exata(d, n) : heuristica(d, n);
}

// ---------- endereço do pedido ----------
function enderecoTexto(pg) {
  return [`${pg.endereco}${pg.numero ? ", " + pg.numero : ""}`, pg.bairro, `${pg.cidade} - ${pg.uf}`, pg.cep ? pg.cep.replace(/^(\d{5})(\d{3})$/, "$1-$2") : "", "Brasil"]
    .filter(Boolean).join(", ");
}

async function emLotes(lista, tam, fn) {
  const out = new Array(lista.length);
  let i = 0;
  await Promise.all(Array.from({ length: Math.min(tam, lista.length) }, async () => {
    while (i < lista.length) { const k = i++; out[k] = await fn(lista[k], k); }
  }));
  return out;
}

// ---------- ações ----------
async function montar(req, body) {
  const nums = [...new Set((Array.isArray(body.pedidos) ? body.pedidos : []).map(Number).filter((n) => Number.isInteger(n) && n > 0))];
  if (!nums.length) throw new Error("Selecione ao menos um pedido.");
  if (nums.length > MAX_PARADAS) throw new Error(`No máximo ${MAX_PARADAS} paradas por rota.`);
  const baseTexto = String(body.base || "").trim();
  const vk = Number(body.valorKm);
  const valorKm = Number.isFinite(vk) && vk >= 0 && vk <= 100 ? vk : 2;
  if (!baseTexto) throw new Error("Informe o endereço da base.");

  const [base, pedidos] = await Promise.all([
    geocodificar(baseTexto),
    emLotes(nums, 5, async (n) => {
      try {
        const r = boletos.resumoPedido(await boletos.buscarPedido(n));
        return { pedido: n, cliente: r.pagador.nome, nota: r.nota && r.nota.numero, total: r.total, pg: r.pagador };
      } catch (e) {
        return { pedido: n, erro: e.message };
      }
    }),
  ]);
  if (!base) throw new Error("O Google não encontrou o endereço da base.");

  const problemas = [];
  const paradas = [];
  await emLotes(pedidos, 5, async (p) => {
    if (p.erro) { problemas.push({ pedido: p.pedido, erro: p.erro }); return; }
    if (!p.pg.endereco || !p.pg.cidade) { problemas.push({ pedido: p.pedido, cliente: p.cliente, erro: "Pedido sem endereço na nota nem no Aton." }); return; }
    const texto = enderecoTexto(p.pg);
    const g = await geocodificar(texto, p.pg.cep);
    if (!g) { problemas.push({ pedido: p.pedido, cliente: p.cliente, erro: `O Google não encontrou o endereço: ${texto}` }); return; }
    paradas.push({ pedido: p.pedido, cliente: p.cliente, nota: p.nota, total: p.total, endereco: texto, bairro: p.pg.bairro, cidade: p.pg.cidade, lat: g.lat, lng: g.lng, formatado: g.formatado, avisos: g.avisos });
  });
  if (!paradas.length) return { base: { texto: baseTexto, lat: base.lat, lng: base.lng }, paradas: [], problemas };

  const pontos = [base, ...paradas];
  // até PARES_ATE paradas: ordem pelo menor gasto real de cada par (km + pedágio);
  // acima disso: ordem pela matriz de km do Google (sem pedágio) e trechos finais pelo menor gasto
  let d, m, cache = {};
  if (paradas.length <= PARES_ATE) ({ d, m, cache } = await matrizCurta(pontos, valorKm));
  else d = m = await matriz(pontos);
  const semCaminho = paradas.filter((_, i) => d[0][i + 1] === Infinity || d[i + 1][0] === Infinity);
  if (semCaminho.length) throw new Error(`Sem caminho de carro até: ${semCaminho.map((p) => p.pedido).join(", ")}.`);
  // distância de carro base ↔ cliente (média de ida e volta), usada para ratear o custo da rota
  paradas.forEach((p, i) => { p.distBase = Math.round((m[0][i + 1] + m[i + 1][0]) / 2); });
  // As distâncias reais de cada trecho podem diferir da matriz: confere também o sentido inverso
  const idx = melhorOrdem(d);
  let t = await trajeto(pontos, idx, cache, valorKm), melhor = idx;
  if (idx.length > 1) {
    const inv = [...idx].reverse(), ti = await trajeto(pontos, inv, cache, valorKm);
    if (ti.gasto < t.gasto - 0.005) { t = ti; melhor = inv; }
  }
  const ordem = melhor.map((i) => paradas[i - 1]);
  const mapa = await imagemMapa(base, ordem, t.polyline);
  return {
    base: { texto: baseTexto, lat: base.lat, lng: base.lng, formatado: base.formatado },
    paradas: ordem.map((p, i) => ({ ...p, rotulo: rotulo(i), metros: t.trechos[i].metros, segundos: t.trechos[i].segundos, pedagio: t.trechos[i].pedagio })),
    volta: t.trechos[t.trechos.length - 1],
    metros: t.metros,
    segundos: t.segundos,
    pedagio: t.pedagio,
    valorKm,
    polyline: t.polyline,
    mapa,
    problemas,
  };
}

async function mapa(req, body) {
  const b = body.base || {};
  const ps = Array.isArray(body.paradas) ? body.paradas.slice(0, MAX_PARADAS) : [];
  if (!Number.isFinite(b.lat) || !ps.every((p) => Number.isFinite(p.lat) && Number.isFinite(p.lng)) || typeof body.polyline !== "string") throw new Error("Dados da rota inválidos.");
  return { mapa: await imagemMapa(b, ps, body.polyline.slice(0, 12000)) };
}

// Bairro, cidade e CEP de pedidos lidos antes desses campos existirem na lista
async function enderecos(req, body) {
  const nums = [...new Set((Array.isArray(body.pedidos) ? body.pedidos : []).map(Number).filter((n) => Number.isInteger(n) && n > 0))].slice(0, 20);
  const lista = await emLotes(nums, 5, async (n) => {
    try {
      const pg = boletos.resumoPedido(await boletos.buscarPedido(n)).pagador;
      return { pedido: n, endereco: enderecoCurto(pg), bairro: pg.bairro, cidade: pg.cidade, uf: pg.uf, cep: pg.cep };
    } catch (e) { return null; }
  });
  return { enderecos: lista.filter(Boolean) };
}

const ACOES = { montar, mapa, enderecos };

async function handler(req, res) {
  if (!allowOrigin(req, res)) return;
  if (!(await requireUser(req, res))) return;
  if (req.method !== "POST") return sendJson(res, 405, { error: "Use POST." });
  try {
    let body = req.body;
    if (typeof body === "string") { try { body = JSON.parse(body); } catch (e) { body = {}; } }
    body = body || {};
    const acao = ACOES[body.acao];
    if (!acao) return sendJson(res, 400, { error: "Ação desconhecida." });
    sendJson(res, 200, await acao(req, body), "no-store");
  } catch (e) {
    let msg = mascara(String(e.message || e));
    if (process.env.ATON_TOKEN) msg = msg.split(process.env.ATON_TOKEN).join("***");
    sendJson(res, 502, { error: msg });
  }
}

module.exports = handler;
module.exports.config = { maxDuration: 60 };
module.exports._interno = { melhorOrdem, custo, exata, heuristica, enderecoTexto, decodificar, codificar, simplificar }; // usado em testes
