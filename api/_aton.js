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

module.exports = { aton, textoLimpo, espera };
