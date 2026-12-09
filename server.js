// Zero-dependency server: serves the UI and proxies requests to the LLM provider you configure.
// The API key stays on the server and is never sent to the browser.
const http = require("http"), https = require("https"), fs = require("fs"), path = require("path"), dns = require("dns"), net = require("net"), crypto = require("crypto");
try { for (const l of fs.readFileSync(path.join(__dirname, ".env"), "utf8").split("\n")) { const m = l.match(/^\s*([A-Z_0-9]+)\s*=\s*(.*?)\s*$/); if (m && !process.env[m[1]]) process.env[m[1]] = m[2].replace(/^["']|["']$/g, ""); } } catch {}

const E = process.env;
const PROVIDER = (E.LLM_PROVIDER || (E.ANTHROPIC_API_KEY && !E.LLM_API_KEY ? "anthropic" : "openai")).toLowerCase(); // anthropic | openai | gemini
const KEY = E.LLM_API_KEY || E.ANTHROPIC_API_KEY || E.OPENAI_API_KEY || E.GEMINI_API_KEY || "";
const MODEL = E.LLM_MODEL || E.ANTHROPIC_MODEL || (PROVIDER === "anthropic" ? "claude-sonnet-5-5" : "");
const BASE = (E.LLM_BASE_URL || { anthropic: "https://api.anthropic.com/v1", openai: "https://api.openai.com/v1", gemini: "https://generativelanguage.googleapis.com/v1beta" }[PROVIDER] || "").replace(/\/+$/, "");
const MAXTOK = parseInt(E.LLM_MAX_TOKENS || "12000", 10);
const PORT = E.PORT || 3000;
const send = (res, code, obj) => { res.writeHead(code, { "Content-Type": "application/json" }); res.end(JSON.stringify(obj)); };

// ---------------- hosting protections ----------------
const AUTH_USER = E.APP_USER || "admin", AUTH_PASS = E.APP_PASSWORD || "";
const ALLOW_PRIVATE = E.ALLOW_PRIVATE_FETCH === "1";
const HOSTED = E.NODE_ENV === "production" || E.PUBLIC_MODE === "1" || !!(E.RENDER || E.RAILWAY_ENVIRONMENT || E.FLY_APP_NAME || E.K_SERVICE || E.WEBSITE_SITE_NAME);
if (HOSTED && !AUTH_PASS && E.ALLOW_NO_AUTH !== "1") { console.error("Refusing to start: hosted mode needs APP_PASSWORD, otherwise anyone can spend your LLM credits. Set APP_PASSWORD (or ALLOW_NO_AUTH=1 if an upstream proxy already enforces login)."); process.exit(1); }
const RL_GEN = parseInt(E.RATE_LIMIT_AI_PER_MIN || "10", 10), RL_FETCH = parseInt(E.RATE_LIMIT_FETCH_PER_MIN || "20", 10), DAILY_CAP = parseInt(E.MAX_AI_CALLS_PER_DAY || "300", 10);
const clientIp = req => { const xf = (req.headers["x-forwarded-for"] || "").split(",").map(x => x.trim()).filter(Boolean); return (E.TRUST_PROXY === "0" ? "" : xf[xf.length - 1]) || req.socket.remoteAddress || "?"; }; // last hop = added by the platform proxy
const hits = new Map();
function limited(key, max, winMs) { const now = Date.now(), a = (hits.get(key) || []).filter(t => now - t < winMs); if (a.length >= max) { hits.set(key, a); return true; } a.push(now); hits.set(key, a); return false; }
setInterval(() => { const now = Date.now(); for (const [k, a] of hits) if (!a.some(t => now - t < 3600e3)) hits.delete(k); }, 600e3).unref();
let capDay = "", capN = 0; const capHit = () => { const d = new Date().toISOString().slice(0, 10); if (d !== capDay) { capDay = d; capN = 0; } return ++capN > DAILY_CAP; };
function authed(req) {
  if (!AUTH_PASS) return true;
  const h = req.headers.authorization || ""; if (!h.startsWith("Basic ")) return false;
  const dec = Buffer.from(h.slice(6), "base64").toString(), i = dec.indexOf(":"); if (i < 0) return false;
  const hash = x => crypto.createHash("sha256").update(x).digest();
  return crypto.timingSafeEqual(hash(dec.slice(0, i) + "\0" + dec.slice(i + 1)), hash(AUTH_USER + "\0" + AUTH_PASS));
}
// SSRF protection for /api/fetch: block private, loopback, link-local (cloud metadata) and multicast ranges, checked at connection time and on every redirect.
function privateIP(ip) {
  if (net.isIPv4(ip)) { const [a, b] = ip.split(".").map(Number); return a === 0 || a === 10 || a === 127 || a >= 224 || (a === 169 && b === 254) || (a === 172 && b >= 16 && b <= 31) || (a === 192 && b === 168) || (a === 100 && b >= 64 && b <= 127); }
  const s = ip.toLowerCase(); if (s === "::1" || s === "::") return true;
  if (s.startsWith("::ffff:")) { const t = s.slice(7); return net.isIPv4(t) ? privateIP(t) : true; }
  return /^f[cd]/.test(s) || /^fe[89ab]/.test(s);
}
const BLOCKED = "That address is on a private or internal network and is blocked.";
const safeLookup = (host, o, cb) => dns.lookup(host, { ...o, all: true }, (err, list) => {
  if (err) return cb(err);
  if (!ALLOW_PRIVATE && list.some(a => privateIP(a.address))) return cb(new Error(BLOCKED));
  o.all ? cb(null, list) : cb(null, list[0].address, list[0].family);
});
function safeGet(url, headers, hops = 0, origin0) {
  const u = new URL(url); if (!/^https?:$/.test(u.protocol)) throw new Error("Only http(s) links are supported");
  const host = u.hostname.replace(/^\[|\]$/g, ""); if (net.isIP(host) && !ALLOW_PRIVATE && privateIP(host)) throw new Error(BLOCKED);
  origin0 = origin0 || u.origin; const h = { ...headers, "accept-encoding": "identity" }; if (u.origin !== origin0) delete h.authorization;
  return new Promise((ok, no) => {
    const rq = (u.protocol === "https:" ? https : http).request(u, { method: "GET", headers: h, lookup: safeLookup, timeout: 20000 }, res => {
      if ([301, 302, 303, 307, 308].includes(res.statusCode) && res.headers.location) {
        res.resume(); if (hops >= 5) return no(new Error("Too many redirects"));
        try { return ok(safeGet(new URL(res.headers.location, u).href, headers, hops + 1, origin0)); } catch (e) { return no(e); }
      }
      const ch = []; let n = 0;
      res.on("data", c => { n += c.length; if (n > 5e6) rq.destroy(new Error("Page too large (5 MB limit)")); else ch.push(c); });
      res.on("end", () => ok({ status: res.statusCode, ct: res.headers["content-type"] || "", body: Buffer.concat(ch).toString("utf8") }));
      res.on("error", no);
    });
    rq.on("timeout", () => rq.destroy(new Error("Timed out fetching the link"))); rq.on("error", no); rq.end();
  });
}


async function post(url, headers, body) {
  const r = await fetch(url, { method: "POST", headers: { "content-type": "application/json", ...headers }, body: JSON.stringify(body) });
  const t = await r.text(); let j; try { j = JSON.parse(t); } catch { j = { raw: t }; }
  if (!r.ok) throw new Error((j.error && (j.error.message || j.error)) || j.message || t.slice(0, 300) || "Provider error " + r.status);
  return j;
}

async function complete(prompt, images = []) {
  if (!MODEL) throw new Error("LLM_MODEL is not set. Add the model name for your provider to .env.");
  if (PROVIDER === "anthropic") {
    if (!KEY) throw new Error("API key missing. Set LLM_API_KEY in .env.");
    const j = await post(BASE + "/messages", { "x-api-key": KEY, "anthropic-version": "2023-06-01" }, { model: MODEL, max_tokens: MAXTOK, messages: [{ role: "user", content: [...images.map(i => ({ type: "image", source: { type: "base64", media_type: i.mime, data: i.data } })), { type: "text", text: prompt }] }] });
    return { text: j.content.filter(b => b.type === "text").map(b => b.text).join(""), truncated: j.stop_reason === "max_tokens" };
  }
  if (PROVIDER === "gemini") {
    if (!KEY) throw new Error("API key missing. Set LLM_API_KEY in .env.");
    const j = await post(`${BASE}/models/${encodeURIComponent(MODEL)}:generateContent`, { "x-goog-api-key": KEY },
      { contents: [{ role: "user", parts: [{ text: prompt }, ...images.map(i => ({ inline_data: { mime_type: i.mime, data: i.data } }))] }], generationConfig: { maxOutputTokens: MAXTOK, responseMimeType: "application/json" } });
    const cand = (j.candidates || [])[0];
    return { text: (cand?.content?.parts || []).map(p => p.text || "").join(""), truncated: cand?.finishReason === "MAX_TOKENS" };
  }
  // "openai" = any OpenAI-compatible Chat Completions API (OpenAI, OpenRouter, Groq, Together, Mistral, DeepSeek, Ollama, LM Studio, vLLM, LiteLLM...)
  const headers = KEY ? { authorization: "Bearer " + KEY } : {};
  const body = { model: MODEL, messages: [{ role: "user", content: images.length ? [{ type: "text", text: prompt }, ...images.map(i => ({ type: "image_url", image_url: { url: `data:${i.mime};base64,${i.data}` } }))] : prompt }] };
  if (E.LLM_MAX_TOKENS) body.max_tokens = MAXTOK;
  const j = await post(BASE + "/chat/completions", headers, body);
  const ch = j.choices?.[0];
  return { text: ch?.message?.content || "", truncated: ch?.finish_reason === "length" };
}


const clip = (t, n = 60000) => t.length > n ? t.slice(0, n) + "\n[...truncated]" : t;
function htmlToText(h) {
  const title = (h.match(/<title[^>]*>([\s\S]*?)<\/title>/i) || [])[1] || "";
  h = h.replace(/<(script|style|noscript|svg|nav|footer|header|form)[\s\S]*?<\/\1>/gi, " ")
       .replace(/<\/(p|div|li|tr|h[1-6]|br|pre|table|section|article)>|<br\s*\/?>/gi, "\n").replace(/<[^>]+>/g, " ");
  const ent = { amp: "&", lt: "<", gt: ">", quot: '"', nbsp: " ", "#39": "'" };
  h = h.replace(/&(#?\w+);/g, (m, e) => ent[e] ?? (/^#\d+$/.test(e) ? String.fromCharCode(+e.slice(1)) : m));
  return { title: title.trim(), text: h.split("\n").map(l => l.replace(/[ \t]+/g, " ").trim()).filter(Boolean).join("\n") };
}
async function fetchSource(url) {
  const u = new URL(url);
  if (!/^https?:$/.test(u.protocol)) throw new Error("Only http(s) links are supported");
  const headers = { "user-agent": "Odysseus/0.1", accept: "text/html,application/json,text/plain,*/*" };
  let target = url, atl = false;
  if (u.hostname.endsWith(".atlassian.net") && E.CONFLUENCE_EMAIL && E.CONFLUENCE_API_TOKEN) {
    headers.authorization = "Basic " + Buffer.from(E.CONFLUENCE_EMAIL + ":" + E.CONFLUENCE_API_TOKEN).toString("base64");
    const id = (u.pathname.match(/\/pages\/(\d+)/) || [])[1] || u.searchParams.get("pageId");
    if (id) { target = `${u.origin}/wiki/rest/api/content/${id}?expand=body.storage`; atl = true; headers.accept = "application/json"; }
  } else if (E.LINK_AUTH_HOST && u.hostname === E.LINK_AUTH_HOST && E.LINK_AUTH_HEADER) headers.authorization = E.LINK_AUTH_HEADER;
  const r = await safeGet(target, headers);
  if (r.status < 200 || r.status >= 300) throw new Error(`Fetch failed (${r.status}). ${r.status === 401 || r.status === 403 ? "The page needs authentication; see README for Confluence/private links, or paste its text into a file." : ""}`);
  const ct = r.ct;
  if (/pdf|octet-stream|image\//.test(ct)) throw new Error("That link is a binary file. Download it and use the file upload instead.");
  const body = r.body;
  if (atl) { const j = JSON.parse(body); const t = htmlToText(j.body?.storage?.value || ""); return { title: j.title || u.pathname, text: clip(t.text) }; }
  if (/json|text\/plain|markdown|yaml/.test(ct)) return { title: u.href, text: clip(body) };
  const t = htmlToText(body);
  if (t.text.length < 200) throw new Error("Very little text found. The page may require login or be JavaScript-rendered; paste its content into a file instead.");
  return { title: t.title || u.href, text: clip(t.text) };
}

http.createServer(async (req, res) => {
  res.setHeader("X-Content-Type-Options", "nosniff"); res.setHeader("X-Frame-Options", "DENY"); res.setHeader("Referrer-Policy", "no-referrer"); res.setHeader("Cache-Control", "no-store");
  if (req.url === "/healthz") return send(res, 200, { ok: true });
  if (E.FORCE_HTTPS === "1" && (req.headers["x-forwarded-proto"] || "https") === "http") { res.writeHead(301, { Location: "https://" + req.headers.host + req.url }); return res.end(); }
  if (!authed(req)) {
    if (req.headers.authorization && limited("authfail:" + clientIp(req), 10, 60e3)) return send(res, 429, { error: "Too many failed attempts. Wait a minute." });
    res.writeHead(401, { "WWW-Authenticate": 'Basic realm="Odysseus", charset="UTF-8"' }); return res.end("Authentication required");
  }
  if (req.url === "/api/config") return send(res, 200, { provider: PROVIDER, model: MODEL || null, configured: !!MODEL && (!!KEY || /localhost|127\.0\.0\.1/.test(BASE)) });
  if (req.method === "POST" && req.url === "/api/fetch") {
    if (limited("fetch:" + clientIp(req), RL_FETCH, 60e3)) return send(res, 429, { error: "Too many link fetches. Try again in a minute." });
    let b = ""; for await (const c of req) { b += c; if (b.length > 20000) return send(res, 413, { error: "Request too large" }); }
    try { send(res, 200, await fetchSource(JSON.parse(b).url)); } catch (e) { send(res, 400, { error: e.message }); }
    return;
  }
  if (req.method === "POST" && req.url === "/api/generate") {
    if (limited("gen:" + clientIp(req), RL_GEN, 60e3)) return send(res, 429, { error: "Too many AI requests. Try again in a minute." });
    if (capHit()) return send(res, 429, { error: "Daily AI request limit reached for this deployment (MAX_AI_CALLS_PER_DAY)." });
    let body = ""; for await (const c of req) { body += c; if (body.length > 3e7) return send(res, 413, { error: "Input too large" }); }
    let n = 0;
    try { const { prompt, images } = JSON.parse(body); const im = (Array.isArray(images) ? images : []).slice(0, 10).filter(i => i && /^image\/(png|jpeg|webp|gif)$/.test(i.mime) && typeof i.data === "string"); n = im.length; const out = await complete(String(prompt), im); send(res, 200, { text: out.text, truncated: out.truncated }); }
    catch (e) { send(res, 500, { error: e.message + (n ? " (Images were attached: if this model cannot read images, remove them or switch to a vision-capable model.)" : "") }); }
    return;
  }
  const root = path.join(__dirname, "public");
  const f = path.join(root, req.url === "/" ? "index.html" : path.normalize(req.url.split("?")[0]).replace(/^(\.\.[\/\\])+/, ""));
  if (!f.startsWith(root)) { res.writeHead(403); return res.end(); }
  fs.readFile(f, (e, d) => { if (e) { res.writeHead(404); return res.end("Not found"); } res.writeHead(200, { "Content-Type": ({ ".html": "text/html; charset=utf-8", ".js": "text/javascript; charset=utf-8", ".json": "application/json", ".css": "text/css" })[path.extname(f)] || "application/octet-stream" }); res.end(d); });
}).listen(PORT, () => console.log(`Odysseus on port ${PORT} (auth ${AUTH_PASS ? "ON" : "OFF"}, hosted=${HOSTED})  http://localhost:${PORT}  [provider=${PROVIDER} model=${MODEL || "NOT SET"}]`));
