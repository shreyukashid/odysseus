// Word (.docx) report for Odysseus.
// No DOM access in here, so it runs in the browser (index.html) and in Node (tests).
//   DocxExport.visuals(d)  -> SVG pictures the report needs (diagram, bar charts). The caller turns them into PNG.
//   DocxExport.build(docx, d) -> a docx-js Document. `docx` is the docx-js library (vendor/docx.min.js in the browser).
// `d` is described at exportData() in index.html.
(function (root) {
"use strict";

// ---------- look & feel ----------
const PAGE = { w: 11906, h: 16838, m: 1134 };            // A4, 2 cm margins (DXA: 1440 = 1 inch)
const CWP = PAGE.w - 2 * PAGE.m, CWL = PAGE.h - 2 * PAGE.m; // content width, portrait / landscape
const FONT = "Calibri";
const C = { ink: "1D1A10", mute: "6B6450", line: "E3D8B4", paper: "FFFAF0", amber: "F5B800", amberDark: "6B4B00", amberTint: "FFF1B8", grey: "F1EEE4", white: "FFFFFF", good: "E8F5E9", bad: "FDECEA", warn: "FFF3D6" };
// m = strong colour (bars, text), t = light tint, f/tx = fill and text colour for pills and heat-map cells
const SEVC = {
  Critical: { m: "C62828", t: "FDECEA", f: "C62828", tx: "FFFFFF" },
  High:     { m: "E65100", t: "FFF0E5", f: "E65100", tx: "FFFFFF" },
  Medium:   { m: "B28704", t: "FFF7DB", f: "F2C94C", tx: "1D1A10" },
  Low:      { m: "2E7D32", t: "E8F5E9", f: "81C784", tx: "1D1A10" } };
const SEV = ["Critical", "High", "Medium", "Low"];
const LK = ["Rare", "Unlikely", "Possible", "Likely", "Very likely"], IM = ["Negligible", "Minor", "Moderate", "Major", "Severe"];
const ZL = { internet: "Internet (untrusted)", "third-party": "Third party", dmz: "DMZ", internal: "Internal network", restricted: "Restricted" };
const ZC = { internet: ["#c62828", "#fdecea"], "third-party": ["#e65100", "#fff1e3"], dmz: ["#b28704", "#fff8dc"], internal: ["#1565c0", "#e8f1fb"], restricted: ["#2e7d32", "#e8f5e9"] };
const CLS = { public: "Public", internal: "Internal (staff only)", confidential: "Confidential (personal data)", restricted: "Restricted (cards, secrets)" };
const RET = { unknown: "Not sure", defined: "A period is set", none: "Kept indefinitely" };
const STATUS = { open: "Open", accepted: "Risk accepted", mitigated: "Fixed", "false-positive": "False alarm" };
const ATTR = [["authn", "Login / identity check"], ["authz", "Permission checks"], ["encryptedAtRest", "Data encrypted on disk"], ["logging", "Security logging"], ["inputHandling", "Input checking"], ["rateLimited", "Request limits"], ["patched", "Kept up to date"], ["backup", "Backups"], ["secrets", "Where secrets are kept"]];
// Mirrors KS in index.html: tile colour, name and a 24x24 line icon per kind of component.
const KINDS = {
  actor: { c: "#475569", n: "Person / user", g: '<circle cx="12" cy="8" r="3.6"/><path d="M5 20c0-4.2 3-6.6 7-6.6s7 2.4 7 6.6"/>' },
  external: { c: "#2563eb", n: "External service", g: '<path d="M7 18.5a4.2 4.2 0 0 1-.9-8.3A5.6 5.6 0 0 1 16.8 9a4.8 4.8 0 0 1 .7 9.5z"/>' },
  process: { c: "#db2777", n: "Application / service", g: '<path d="M12 3l8 4.5v9L12 21l-8-4.5v-9z"/><path d="M12 12l8-4.5M12 12v9M12 12L4 7.5"/>' },
  gateway: { c: "#dc2626", n: "Gateway / firewall", g: '<path d="M12 3l7 3v5.5c0 4.6-3 8-7 9.5-4-1.5-7-4.9-7-9.5V6z"/><path d="M8.8 12l2.3 2.3 4.2-4.4"/>' },
  datastore: { c: "#16a34a", n: "Database / storage", g: '<ellipse cx="12" cy="6" rx="7" ry="3"/><path d="M5 6v12c0 1.7 3.1 3 7 3s7-1.3 7-3V6"/><path d="M5 12c0 1.7 3.1 3 7 3s7-1.3 7-3"/>' },
  queue: { c: "#ea580c", n: "Queue / messaging", g: '<path d="M4 7h9M4 12h13M4 17h9"/><path d="M16 5.5l4 3-4 3"/>' },
  ai_model: { c: "#7c3aed", n: "AI model", g: '<path d="M11 3l1.9 5.6 5.6 1.9-5.6 1.9L11 18l-1.9-5.6-5.6-1.9 5.6-1.9z"/><path d="M19 15.5l.7 1.8 1.8.7-1.8.7-.7 1.8-.7-1.8-1.8-.7 1.8-.7z"/>' } };
const SVCK = ["process", "gateway", "datastore", "queue", "ai_model"];

// ---------- small helpers ----------
// Word files are XML: control characters and lone surrogates (they can appear in AI replies) would make the file unreadable.
function clean(s) {
  s = String(s == null ? "" : s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "");
  let o = "";
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c >= 0xD800 && c <= 0xDBFF) { const n = s.charCodeAt(i + 1); if (n >= 0xDC00 && n <= 0xDFFF) { o += s[i] + s[i + 1]; i++; } else o += "\uFFFD"; }
    else if (c >= 0xDC00 && c <= 0xDFFF) o += "\uFFFD"; else o += s[i];
  }
  return o;
}
const esc = s => clean(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const list = a => a.length < 2 ? (a[0] || "") : a.slice(0, -1).join(", ") + " and " + a[a.length - 1];
const plural = (n, w, p) => n + " " + (n === 1 ? w : (p || w + "s"));
const cut = (s, n) => { s = clean(s); return s.length > n ? s.slice(0, n - 1) + "…" : s; };
function slug(s) { return String(s || "").toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "").slice(0, 50) || "system"; }
function fileName(system, date) { return "threat-model-report-" + slug(system) + "-" + date + ".docx"; }
function wrapWords(s, n, maxLines) {
  const w = clean(s).split(/\s+/).filter(Boolean), L = []; let cur = "";
  for (const x of w) { if ((cur + " " + x).trim().length > n && cur) { L.push(cur); cur = x; } else cur = (cur + " " + x).trim(); }
  if (cur) L.push(cur);
  if (L.length > maxLines) { L.length = maxLines; L[maxLines - 1] = cut(L[maxLines - 1] + "…", n); }
  return L.map(l => l.length > n ? cut(l, n) : l);
}
const openF = (d, f) => !["mitigated", "false-positive"].includes((d.dec || {})[f.key]); // same rule as the app (accepted risks stay in the counts)

// ---------- pictures (SVG, standalone: explicit colours only so any browser can draw it onto a canvas) ----------
function layoutFallback(m, E) {
  const Z = E.ZONES, CW = 240, RH = 160, GAP = 90, n = m.comps.length, depth = {};
  m.comps.forEach(c => depth[c.id] = 0);
  for (let it = 0; it < n; it++) { let ch = false; m.flows.forEach(f => { if (f.from !== f.to && depth[f.from] < n && depth[f.to] < depth[f.from] + 1) { depth[f.to] = depth[f.from] + 1; ch = true; } }); if (!ch) break; }
  let x = 60; const pos = {};
  Z.forEach(z => {
    const l = m.comps.filter(c => c.zone === z).sort((a, b) => depth[a.id] - depth[b.id]); if (!l.length) return;
    const R = Math.min(5, Math.max(1, Math.ceil(Math.sqrt(l.length * 1.4)))), cols = Math.ceil(l.length / R);
    l.forEach((c, i) => { pos[c.id] = { x: x + Math.floor(i / R) * CW, y: 60 + (i % R) * RH }; }); x += cols * CW + GAP;
  });
  return pos;
}
function diagramVisual(d) {
  const m = d.model, E = d.E; if (!m.comps.length) return null;
  const TS = 68, PADX = 34, PADT = 40, PADB = 62;
  const have = m.comps.every(c => Number.isFinite(c.x) && Number.isFinite(c.y)), fb = have ? null : layoutFallback(m, E), pos = {};
  m.comps.forEach(c => pos[c.id] = have ? { x: c.x, y: c.y } : fb[c.id]);
  // counts of open issues per component, worst score
  const cnt = {}, wst = {};
  d.A.findings.filter(f => openF(d, f) && f.on === "c").forEach(f => { cnt[f.tid] = (cnt[f.tid] || 0) + 1; wst[f.tid] = Math.max(wst[f.tid] || 0, f.score); });
  const zones = E.ZONES.filter(z => m.comps.some(c => c.zone === z));
  const zb = {}; zones.forEach(z => {
    const l = m.comps.filter(c => c.zone === z);
    zb[z] = { x0: Math.min(...l.map(c => pos[c.id].x)) - PADX, y0: Math.min(...l.map(c => pos[c.id].y)) - PADT, x1: Math.max(...l.map(c => pos[c.id].x)) + TS + PADX, y1: Math.max(...l.map(c => pos[c.id].y)) + TS + PADB };
  });
  const bx0 = Math.min(...zones.map(z => zb[z].x0)), by0 = Math.min(...zones.map(z => zb[z].y0)), bx1 = Math.max(...zones.map(z => zb[z].x1)), by1 = Math.max(...zones.map(z => zb[z].y1));
  const M = 24, W0 = bx1 - bx0 + 2 * M;
  const dispMaxW = 960, dispMaxH = 430;
  // text size: aim for about 8 pt on the printed page, whatever the diagram size
  let scale = Math.min(dispMaxW / W0, dispMaxH / (by1 - by0 + 2 * M + 70), 1);
  const fs = Math.min(21, Math.max(12, 10.5 / scale));
  // legend
  const used = [...new Set(m.comps.map(c => c.kind))].filter(k => KINDS[k]);
  const lgItems = used.map(k => ({ t: "tile", k, w: 30 + KINDS[k].n.length * fs * 0.55 + 22 }))
    .concat([{ t: "line", c: "#6b6450", dash: "", s: "Encrypted", w: 50 + 9 * fs * .55 + 22 }, { t: "line", c: "#6b6450", dash: "6 4", s: "Not confirmed", w: 50 + 13 * fs * .55 + 22 }, { t: "line", c: "#c62828", dash: "6 4", s: "Crosses a trust boundary unencrypted", w: 50 + 36 * fs * .55 + 22 }, { t: "ring", s: "Ring and number: most serious open issue, and how many", w: 40 + 54 * fs * .55 + 22 }]);
  const rows = []; let cur = [], cw = 0, maxRow = Math.max(W0 - 2 * M, 600);
  lgItems.forEach(it => { if (cw + it.w > maxRow && cur.length) { rows.push(cur); cur = []; cw = 0; } cur.push(it); cw += it.w; }); if (cur.length) rows.push(cur);
  const LH = fs * 1.9, legendH = rows.length * LH - 6;
  const W = Math.round(W0), H = Math.round(by1 - by0 + 2 * M + legendH);
  const ox = M - bx0, oy = M - by0;
  let s = "";
  // zones
  zones.forEach(z => { const b = zb[z], [sc, bg] = ZC[z] || ZC.internal;
    s += `<rect x="${b.x0 + ox}" y="${b.y0 + oy}" width="${b.x1 - b.x0}" height="${b.y1 - b.y0}" rx="14" fill="${bg}" stroke="${sc}" stroke-width="1.6" stroke-dasharray="7 5"/>`
      + `<text x="${b.x0 + ox + 14}" y="${b.y0 + oy + fs + 6}" font-size="${fs}" font-weight="700" fill="${sc}" letter-spacing=".4">${esc((ZL[z] || z).toUpperCase())}</text>`; });
  // arrows (drawn under tiles; labels on top)
  const byId = {}; m.comps.forEach(c => byId[c.id] = c);
  const mk = (id, col) => `<marker id="${id}" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0 0L10 5L0 10z" fill="${col}"/></marker>`;
  let defs = mk("ar1", "#6b6450") + mk("ar2", "#c62828"), edges = "", labels = "";
  const half = TS / 2 + 5;
  m.flows.forEach(f => {
    const a = byId[f.from], b = byId[f.to]; if (!a || !b || a === b) return;
    let ax = pos[a.id].x + TS / 2 + ox, ay = pos[a.id].y + TS / 2 + oy, bx = pos[b.id].x + TS / 2 + ox, by = pos[b.id].y + TS / 2 + oy;
    const dx = bx - ax, dy = by - ay, len = Math.hypot(dx, dy) || 1, ux = dx / len, uy = dy / len, nx = -uy, ny = ux;
    const both = m.flows.some(g => g.from === f.to && g.to === f.from), off = both ? 7 : 0;
    const clip = (ux, uy) => half / Math.max(Math.abs(ux) || 1e-6, Math.abs(uy) || 1e-6);
    const t0 = clip(ux, uy), x1 = ax + ux * t0 + nx * off, y1 = ay + uy * t0 + ny * off, x2 = bx - ux * t0 + nx * off, y2 = by - uy * t0 + ny * off;
    const risky = a.zone !== b.zone && f.encrypted !== "yes", col = risky ? "#c62828" : "#6b6450", dash = f.encrypted === "yes" ? "" : ' stroke-dasharray="7 5"';
    if (Math.hypot(x2 - x1, y2 - y1) < 8) return;
    edges += `<line x1="${x1.toFixed(1)}" y1="${y1.toFixed(1)}" x2="${x2.toFixed(1)}" y2="${y2.toFixed(1)}" stroke="${col}" stroke-width="2"${dash} marker-end="url(#${risky ? "ar2" : "ar1"})"/>`;
    const lab = cut(f.label || (f.protocol && f.protocol !== "unknown" ? String(f.protocol).toUpperCase() : ""), 22);
    if (lab) { const lx = (x1 + x2) / 2, ly = (y1 + y2) / 2, tw = lab.length * fs * 0.52 + 12;
      labels += `<rect x="${(lx - tw / 2).toFixed(1)}" y="${(ly - fs * .75).toFixed(1)}" width="${tw.toFixed(1)}" height="${(fs * 1.4).toFixed(1)}" rx="5" fill="#ffffff" fill-opacity=".92" stroke="#e3d8b4" stroke-width="1"/>`
        + `<text x="${lx.toFixed(1)}" y="${(ly + fs * .32).toFixed(1)}" font-size="${(fs * .85).toFixed(1)}" text-anchor="middle" fill="#3d3826">${esc(lab)}</text>`; }
  });
  s += edges + labels;
  // tiles
  m.comps.forEach(c => {
    const k = KINDS[c.kind] || KINDS.process, x = pos[c.id].x + ox, y = pos[c.id].y + oy, n = cnt[c.id] || 0;
    const ring = n ? SEVC[E.rate(wst[c.id])].m : null;
    s += `<g><rect x="${x}" y="${y}" width="${TS}" height="${TS}" rx="14" fill="${k.c}"${ring ? ` stroke="#${ring}" stroke-width="4"` : ""}/>`
      + `<g transform="translate(${x + (TS - 46) / 2} ${y + (TS - 46) / 2}) scale(1.92)" fill="none" stroke="#fff" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round">${k.g}</g>`;
    if (n) s += `<circle cx="${x + TS - 4}" cy="${y + 4}" r="${Math.max(11, fs * .62)}" fill="#${ring}" stroke="#fff" stroke-width="2"/><text x="${x + TS - 4}" y="${y + 4 + fs * .34}" font-size="${fs * .95}" font-weight="700" text-anchor="middle" fill="#fff">${n}</text>`;
    const halo = (ZC[c.zone] || ZC.internal)[1];
    wrapWords(c.name, 17, 2).forEach((ln, i) => { s += `<text x="${x + TS / 2}" y="${y + TS + fs + 6 + i * fs * 1.15}" font-size="${fs}" font-weight="600" text-anchor="middle" fill="#1d1a10" stroke="${halo}" stroke-width="5" stroke-linejoin="round" paint-order="stroke">${esc(ln)}</text>`; });
    s += `</g>`;
  });
  // legend
  let ly = by1 + oy + M * .6 + 12;
  rows.forEach(r => { let lx = M; r.forEach(it => {
    if (it.t === "tile") { const k = KINDS[it.k]; s += `<rect x="${lx}" y="${ly - 12}" width="22" height="22" rx="6" fill="${k.c}"/><g transform="translate(${lx + 3.4} ${ly - 8.6}) scale(.65)" fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${k.g}</g><text x="${lx + 30}" y="${ly + 4}" font-size="${fs * .9}" fill="#3d3826">${esc(k.n)}</text>`; }
    else if (it.t === "line") s += `<line x1="${lx}" y1="${ly - 1}" x2="${lx + 36}" y2="${ly - 1}" stroke="${it.c}" stroke-width="2"${it.dash ? ` stroke-dasharray="${it.dash}"` : ""}/><text x="${lx + 44}" y="${ly + 4}" font-size="${fs * .9}" fill="#3d3826">${esc(it.s)}</text>`;
    else s += `<circle cx="${lx + 11}" cy="${ly - 1}" r="10" fill="#c62828" stroke="#fff" stroke-width="2"/><text x="${lx + 11}" y="${ly + 3}" font-size="11" font-weight="700" text-anchor="middle" fill="#fff">n</text><text x="${lx + 30}" y="${ly + 4}" font-size="${fs * .9}" fill="#3d3826">${esc(it.s)}</text>`;
    lx += it.w; }); ly += LH; });
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Calibri, 'Segoe UI', Helvetica, Arial, sans-serif"><defs>${defs}</defs><rect width="${W}" height="${H}" fill="#ffffff"/>${s}</svg>`;
  const k = Math.min(dispMaxW / W, dispMaxH / H, 1);
  const rw = Math.min(2800, Math.max(1400, Math.round(W * 2))), rh = Math.round(rw * H / W);
  return { key: "diagram", svg, w: W, h: H, raster: { w: rw, h: rh }, display: { w: Math.round(W * k), h: Math.round(H * k) } };
}
function barsVisual(key, rows, color) {
  if (!rows.length) return null;
  const W = 640, LW = 230, RH = 30, H = rows.length * RH + 8, mx = Math.max(1, ...rows.map(r => r.v)), BW = W - LW - 50;
  let s = "";
  rows.forEach((r, i) => { const y = 4 + i * RH, bw = Math.max(5, Math.round(r.v / mx * BW));
    s += `<text x="${LW - 10}" y="${y + 19}" font-size="13" text-anchor="end" fill="#1d1a10">${esc(cut(r.l, 34))}</text><rect x="${LW}" y="${y + 6}" width="${BW}" height="14" rx="7" fill="#f1eee4"/><rect x="${LW}" y="${y + 6}" width="${bw}" height="14" rx="7" fill="#${color}"/><text x="${LW + bw + 8}" y="${y + 19}" font-size="13" font-weight="700" fill="#1d1a10">${r.v}</text>`; });
  return { key, svg: `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Calibri, 'Segoe UI', Helvetica, Arial, sans-serif"><rect width="${W}" height="${H}" fill="#ffffff"/>${s}</svg>`, w: W, h: H, raster: { w: W * 3, h: H * 3 }, display: { w: W, h: H } };
}
function riskRows(d) {
  const op = d.A.findings.filter(f => openF(d, f)), cat = {}, comp = {};
  op.forEach(f => cat[f.catPlain] = (cat[f.catPlain] || 0) + 1);
  op.filter(f => f.on === "c").forEach(f => comp[f.target] = (comp[f.target] || 0) + f.score);
  const top = o => Object.entries(o).sort((a, b) => b[1] - a[1]).slice(0, 8).map(([l, v]) => ({ l, v }));
  return { types: top(cat), comps: top(comp) };
}
function visuals(d) {
  const r = riskRows(d);
  return [diagramVisual(d), barsVisual("types", r.types, "F5B800"), barsVisual("comps", r.comps, "E65100")].filter(Boolean);
}

// ---------- the document ----------
function build(D, d) {
  const { Document, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle, AlignmentType, HeadingLevel, LevelFormat, ImageRun, Header, Footer, PageNumber, TabStopType, VerticalAlign, TextDirection, PageOrientation, HeightRule, TableLayoutType } = D;
  const E = d.E, m = d.model, A = d.A, dec = d.dec || {}, ai = d.ai, img = d.images || {};
  const op = A.findings.filter(f => openF(d, f)), closed = A.findings.filter(f => !openF(d, f));
  const aiOk = ai ? ai.threats.filter(t => dec["ai:" + t.i] === "accepted") : [];
  const byId = {}; m.comps.forEach(c => byId[c.id] = c);
  const assetName = {}; m.assets.forEach(a => assetName[a.id] = a.name);
  const dataNames = ids => (ids || []).map(i => assetName[i] || i).filter(Boolean);
  const on = d.packIds || [];
  const stat = f => STATUS[dec[f.key] || "open"] || "Open";
  const sevOf = f => SEVC[f.rating];

  // ----- text and paragraph helpers
  function runs(text, o) {
    o = o || {}; const parts = clean(text).split("\n");
    return parts.map((p, i) => new TextRun({ text: p, break: i ? 1 : undefined, bold: o.bold, italics: o.italics, size: o.size, color: o.color, font: o.font, allCaps: o.caps, characterSpacing: o.spacing }));
  }
  function P(text, o) {
    o = o || {};
    return new Paragraph({ children: Array.isArray(text) ? text : runs(text, o), alignment: o.align, heading: o.heading, keepNext: o.keepNext, keepLines: o.keepLines, pageBreakBefore: o.pb,
      spacing: { before: o.before, after: o.after, line: o.line, lineRule: o.line ? D.LineRuleType.AUTO : undefined }, indent: o.indent, border: o.border, numbering: o.numbering, shading: o.shading, tabStops: o.tabs, style: o.style });
  }
  const LP = (label, text, o) => P([...runs(label + " ", Object.assign({}, o, { bold: true })), ...runs(text, o)], o);
  const H1 = (t, pb) => P(t, { heading: HeadingLevel.HEADING_1, pb: !!pb });
  const H2 = (t, pb) => P(t, { heading: HeadingLevel.HEADING_2, pb: !!pb });
  const H3 = t => P(t, { heading: HeadingLevel.HEADING_3 });
  const note = (t, o) => P(t, Object.assign({ size: 19, color: C.mute, after: 120 }, o));
  const spacer = (n) => P("", { size: 8, after: n == null ? 80 : n });
  const bullet = (t, o) => P(t, Object.assign({ numbering: { reference: "bul", level: 0 }, after: 50 }, o));
  let inst = 0;
  const numbered = (items, o) => { const i = ++inst; return items.map(t => P(t, Object.assign({ numbering: { reference: "num", level: 0, instance: i }, after: 50 }, o))); };

  // ----- table helpers
  const NB = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" }, HB = (c, s) => ({ style: BorderStyle.SINGLE, size: s || 4, color: c || C.line });
  const gridBorders = { top: HB(), bottom: HB(), left: HB(), right: HB(), insideHorizontal: HB(), insideVertical: HB() };
  const noBorders = { top: NB, bottom: NB, left: NB, right: NB, insideHorizontal: NB, insideVertical: NB };
  const sum = a => a.reduce((x, y) => x + y, 0);
  function cell(children, o) {
    o = o || {}; const ch = (Array.isArray(children) ? children : [children]).filter(Boolean);
    return new TableCell({ children: ch.length ? ch : [P("")], width: { size: o.w, type: WidthType.DXA }, columnSpan: o.span, verticalAlign: o.va, textDirection: o.dir, borders: o.borders,
      shading: o.fill ? { type: ShadingType.CLEAR, fill: o.fill, color: "auto" } : undefined, margins: o.margins || { top: 60, bottom: 60, left: 110, right: 110 } });
  }
  const row = (cells, o) => { o = o || {}; return new TableRow({ children: cells, cantSplit: o.split ? false : true, tableHeader: !!o.header, height: o.h ? { value: o.h, rule: HeightRule.ATLEAST } : undefined }); };
  const table = (rows, widths, borders) => new Table({ width: { size: sum(widths), type: WidthType.DXA }, columnWidths: widths, layout: TableLayoutType.FIXED, rows, borders: borders || gridBorders });
  const tx = (t, o) => P(t, Object.assign({ size: 19, after: 0 }, o));
  // a plain data table with a shaded header row that repeats on every page
  function dataTable(heads, rows, widths, o) {
    o = o || {};
    const hr = row(heads.map((h, i) => cell(tx(h, { bold: true, color: C.amberDark, size: 18 }), { w: widths[i], fill: C.amberTint, va: VerticalAlign.CENTER })), { header: true });
    const body = rows.map((r, ri) => row(r.map((v, i) => {
      const spec = v && typeof v === "object" && !Array.isArray(v) && ("t" in v || "p" in v) ? v : { t: v };
      const kids = spec.p ? spec.p : [tx(spec.t == null ? "" : spec.t, { bold: spec.bold, color: spec.color, size: o.size || 19 })];
      return cell(kids, { w: widths[i], fill: spec.fill || (ri % 2 ? "FFFDF6" : undefined), va: VerticalAlign.CENTER });
    }), { split: o.split }));
    return table([hr, ...body], widths);
  }
  const pill = (text, f, tcol, w) => cell(tx(text, { bold: true, color: tcol, size: 18, align: AlignmentType.CENTER, caps: true, spacing: 10 }), { w, fill: f, va: VerticalAlign.CENTER });

  // ----- pictures
  function figure(key, alt, maxW) {
    const v = img[key]; if (!v || !v.png) return null;
    let w = v.display.w, h = v.display.h; if (maxW && w > maxW) { h = Math.round(h * maxW / w); w = maxW; }
    return P([new ImageRun({ type: "png", data: v.png, transformation: { width: w, height: h }, altText: { title: alt, description: alt, name: key } })], { align: AlignmentType.CENTER, after: 60 });
  }

  // ----- cards (issues, attack paths, AI ideas): coloured title bar with a priority pill, then label / value rows
  // content: a string, or {list:[...]} for bullets, or {steps:[...]} for a numbered list
  function body(content, kn) {
    const o = { size: 20, after: 40, keepNext: kn };
    if (content && content.list) return content.list.map(t => bullet(t, o));
    if (content && content.steps) return numbered(content.steps, o);
    return [P(content, { size: 20, after: 0, keepNext: kn })];
  }
  function card(width, rating, title, pillText, rows) {
    const sc = SEVC[rating] || SEVC.Low, lw = 1850;
    const head = row([cell(P([...runs(title, { bold: true, size: 24 }), new TextRun({ children: [new D.Tab()] }),
      new TextRun({ text: " " + pillText.toUpperCase() + " ", bold: true, size: 17, color: sc.tx, shading: { type: ShadingType.CLEAR, fill: sc.f, color: "auto" } })],
      { after: 0, keepNext: true, tabs: [{ type: TabStopType.RIGHT, position: width - 260 }] }),
      { w: width, span: 2, fill: sc.t, va: VerticalAlign.CENTER, margins: { top: 100, bottom: 100, left: 140, right: 140 }, borders: { top: HB(sc.m, 6), bottom: HB(), left: HB(sc.m, 24), right: HB(sc.m, 4) } })]);
    const rs = rows.filter(r => r && r[1] && !(r[1].list && !r[1].list.length) && !(r[1].steps && !r[1].steps.length)).map(([label, content], i, a) => {
      const last = i === a.length - 1, kn = !last, bot = last ? HB(sc.m, 4) : HB();
      return row([
        cell(P(label, { bold: true, size: 18, color: C.mute, after: 0, keepNext: kn }), { w: lw, fill: C.paper, borders: { top: HB(), bottom: bot, left: HB(sc.m, 24), right: NB } }),
        cell(body(content, kn), { w: width - lw, borders: { top: HB(), bottom: bot, left: NB, right: HB(sc.m, 4) } })]);
    });
    return new Table({ width: { size: width, type: WidthType.DXA }, columnWidths: [lw, width - lw], layout: TableLayoutType.FIXED, rows: [head, ...rs], borders: noBorders });
  }
  const issueCard = f => card(CWP, f.rating, f.title, f.rating, [
    ["Where", f.target], ["Status", stat(f) + " · " + (f.conf === "confirmed" ? "Confirmed" : "Needs checking")],
    ["What is wrong", f.what], ["What could happen", f.risk], ["In more detail", f.more], ["Why this rating", f.rated], ["How to fix", f.fixS]]);
  const compName = id => (byId[id] || {}).name || id || "n/a";
  const aiCard = t => { const r = E.rate(t.likelihood * t.impact); return card(CWP, r, t.title || "Untitled", r, [
    ["Where", compName(t.component)], ["Source", "AI second opinion · accepted by you"],
    ["What is wrong", t.description || ""], ["How an attacker could do it", t.attackPath || ""],
    ["How to fix", { list: (t.mitigations || []).map(String) }], ["Score", "Likelihood " + t.likelihood + " × impact " + t.impact + " = " + t.likelihood * t.impact]]); };

  // ----- KPI tiles
  function tiles(items, big) {
    const w = Math.floor(CWP / items.length), ws = items.map((_, i) => i < items.length - 1 ? w : CWP - w * (items.length - 1));
    return table([row(items.map((it, i) => cell([P(String(it.v), { bold: true, size: big ? 56 : 40, color: it.c || C.ink, align: AlignmentType.CENTER, after: 0 }), P(it.l, { size: 18, color: C.mute, align: AlignmentType.CENTER, after: 0 })],
      { w: ws[i], fill: it.t || C.paper, va: VerticalAlign.CENTER, margins: { top: 140, bottom: 140, left: 60, right: 60 }, borders: { top: HB(it.c || C.amber, 24), bottom: HB(), left: HB(C.white, 12), right: HB(C.white, 12) } })))], ws, noBorders);
  }
  const cnt = r => op.filter(f => f.rating === r).length;
  const zonesUsed = [...new Set(m.comps.map(c => c.zone))].length;

  // ===== section 1: cover and summary =====
  const first = [];
  first.push(P("ODYSSEUS  ·  THREAT MODEL REPORT", { bold: true, size: 20, color: C.amberDark, spacing: 40, before: 900, after: 140 }));
  first.push(P(d.system || "Untitled system", { style: "Title" }));
  first.push(P("How this system could be attacked, and what to fix first", { size: 28, color: C.amberDark, after: 160 }));
  first.push(P("", { border: { bottom: { style: BorderStyle.SINGLE, size: 18, color: C.amber, space: 1 } }, after: 200, size: 8 }));
  first.push(P([...runs("Prepared ", { size: 21, color: C.mute }), ...runs(d.date, { size: 21, bold: true }), ...runs("   ·   System type ", { size: 21, color: C.mute }), ...runs(d.type || "n/a", { size: 21, bold: true }), ...runs("   ·   Compliance mapping ", { size: 21, color: C.mute }), ...runs(d.fwName, { size: 21, bold: true })], { after: 360 }));
  first.push(P("Risk at a glance", { bold: true, size: 24, after: 100, keepNext: true }));
  first.push(tiles([{ v: op.length, l: "Open issues" }, ...SEV.map(r => ({ v: cnt(r), l: r, c: SEVC[r].m, t: SEVC[r].t }))], true));
  first.push(spacer(120));
  first.push(tiles([{ v: op.filter(f => f.conf === "needs-info").length, l: "Need checking", c: C.amberDark }, { v: A.paths.length, l: "Attack paths", c: C.amberDark }, { v: m.comps.length, l: "Components", c: C.amberDark }, { v: m.flows.length, l: "Connections", c: C.amberDark }, { v: m.assets.length, l: "Types of data", c: C.amberDark }]));
  first.push(spacer(240));
  const urgent = op.slice(0, 3);
  first.push(table([row([cell([P("Start here: the most urgent issues", { bold: true, size: 24, after: 80, keepNext: true }),
    ...(urgent.length ? urgent.map((f, i) => P([...runs((i + 1) + ".  ", { bold: true, size: 21 }), ...runs(f.title, { bold: true, size: 21 }), ...runs("  (" + f.target + ", " + f.rating + ")", { size: 21, color: C.mute })], { after: 50, indent: { left: 360, hanging: 360 } })) : [P("No open issues. Nothing needs fixing right now.", { size: 21, after: 0 })])],
    { w: CWP, fill: C.amberTint, margins: { top: 160, bottom: 140, left: 200, right: 200 }, borders: { top: NB, bottom: NB, right: NB, left: HB(C.amber, 36) } })])], [CWP], noBorders));
  first.push(spacer(240));
  first.push(P("About this report", { bold: true, size: 22, after: 60, keepNext: true }));
  first.push(P("This report shows how the system could be attacked, how serious each issue is, and what to do about it. Fix the highest priorities first: Critical, then High, Medium and Low. The plain-language sections come first; the technical appendix at the end is for engineers and auditors.", { size: 20, color: C.mute, after: 80 }));
  first.push(P("It contains security-sensitive details about your architecture. Share it only with people who need it.", { size: 20, color: C.mute, after: 0, italics: true }));

  // summary page
  first.push(H1("Summary", true));
  const counts = SEV.map(r => [r, cnt(r)]).filter(x => x[1]), ni = op.filter(f => f.conf === "needs-info").length;
  first.push(P(`Odysseus looked at ${plural(m.comps.length, "component")} and ${plural(m.flows.length, "connection")} in ${clean(d.system)}, using ${plural(d.rulesRun || 0, "built-in check")}. ` + (op.length ? `It found ${plural(op.length, "open issue")}: ${list(counts.map(([r, n]) => n + " " + r.toLowerCase()))}.` : "It found no open issues.")));
  if (ni) first.push(P(`${plural(ni, "issue")} ${ni === 1 ? "is" : "are"} marked “needs checking”. The model does not say whether the protection exists, so ${ni === 1 ? "it is" : "they are"} rated a little lower until you confirm it.`));
  if (A.paths.length) first.push(P(`${plural(A.paths.length, "attack path")} lead${A.paths.length === 1 ? "s" : ""} from places an attacker can already reach to your most valuable data. The most serious runs ${A.paths[0].names.join(" → ")} (${A.paths[0].rating}).`));
  if (closed.length) first.push(P(`${plural(closed.length, "issue")} ${closed.length === 1 ? "has" : "have"} been marked as fixed or a false alarm and ${closed.length === 1 ? "is" : "are"} left out of the counts.`));
  if (aiOk.length) first.push(P(`${plural(aiOk.length, "extra risk")} from the AI second opinion ${aiOk.length === 1 ? "was" : "were"} accepted and ${aiOk.length === 1 ? "is" : "are"} listed separately.`));
  if (ai && ai.summary) { first.push(H3("The AI reviewer’s view")); first.push(P(ai.summary, { italics: true })); }
  if (op.length) {
    first.push(H2("What to do first"));
    const w = [480, 4300, 1250, 3608];
    first.push(dataTable(["#", "Issue and where", "Priority", "First step"], op.slice(0, 5).map((f, i) => [{ t: i + 1, bold: true },
      { p: [tx(f.title, { bold: true }), tx(f.target, { color: C.mute, size: 18 })] }, { t: f.rating, bold: true, color: SEVC[f.rating].tx, fill: SEVC[f.rating].f }, f.fixS]), w));
  }
  first.push(H2("How to read the priorities"));
  const lg = [["Critical", "Score 20 or more"], ["High", "Score 12 to 19"], ["Medium", "Score 6 to 11"], ["Low", "Score under 6"]], lw4 = [2409, 2409, 2410, 2410];
  first.push(table([row(lg.map(([r, t], i) => cell([tx(r, { bold: true, color: SEVC[r].tx, align: AlignmentType.CENTER, size: 21 }), tx(t, { color: SEVC[r].tx, align: AlignmentType.CENTER, size: 18 })], { w: lw4[i], fill: SEVC[r].f, margins: { top: 80, bottom: 80, left: 60, right: 60 }, borders: { top: HB(C.white, 12), bottom: HB(C.white, 12), left: HB(C.white, 12), right: HB(C.white, 12) } })))], lw4, noBorders));
  first.push(spacer(100));
  first.push(bullet([...runs("Confirmed: ", { bold: true }), ...runs("the model says the protection is missing.")]));
  first.push(bullet([...runs("Needs checking: ", { bold: true }), ...runs("the model does not say either way. Answer it in the model and the result gets sharper.")]));
  first.push(bullet([...runs("Status: ", { bold: true }), ...runs("Open issues need action. “Risk accepted” issues stay in the counts. “Fixed” and “False alarm” issues drop out of them.")]));

  // ===== section 2 (landscape): the system =====
  const sys = [];
  sys.push(H1("Your system"));
  sys.push(note(`${plural(m.comps.length, "component")} in ${plural(zonesUsed, "trust zone")}, ${plural(m.flows.length, "connection")} and ${m.assets.length} ${m.assets.length === 1 ? "type" : "types"} of data. Everything below comes from the model you checked, not from the AI’s opinion.`));
  const fig = figure("diagram", "Diagram of the system: components grouped by trust zone with the connections between them", 960);
  if (fig) { sys.push(fig); sys.push(note("Figure 1. The system by trust zone. A coloured ring and number on a component shows its most serious open issue and how many there are.", { align: AlignmentType.CENTER })); }
  else sys.push(note(m.comps.length ? "The diagram could not be drawn for this report. The tables below describe the same system." : "No components in the model yet."));

  sys.push(H2("Components", true));
  const wc = [2800, 2000, 1900, 1300, 2500, 4070];
  sys.push(dataTable(["Component", "What it is", "Trust zone", "Reachable from internet", "Technology", "Data it handles"],
    m.comps.map(c => [{ p: [tx(c.name, { bold: true }), ...(c.thirdParty || c.privileged || c.isAI ? [tx([c.thirdParty && "Third party", c.privileged && "Privileged", c.isAI && "AI"].filter(Boolean).join(" · "), { color: C.mute, size: 16 })] : [])] },
      (KINDS[c.kind] || KINDS.process).n, ZL[c.zone] || c.zone, c.internetFacing ? { t: "Yes", bold: true, color: "B71C1C" } : "No", c.tech || "—", dataNames(c.data).join(", ") || "—"]), wc));

  const svc = m.comps.filter(c => SVCK.includes(c.kind));
  if (svc.length) {
    sys.push(H2("Security checks recorded for each service", true));
    sys.push(note("What the model says about each application, gateway, database and queue. Grey means the model does not say, and that is where the “needs checking” issues come from."));
    const wa = [3176, ...ATTR.map(() => 1266)];
    const AC = (k, v) => {
      const U = ["Unknown", C.grey, C.mute], G = t => [t, C.good, "1B5E20"], B = t => [t, C.bad, "B71C1C"], W = t => [t, C.warn, "7A5200"];
      if (v == null || v === "" || v === "unknown") return U;
      if (k === "authn") return v === "none" ? B("None") : v === "password" ? W("Password only") : G({ mfa: "MFA", token: "Token", mtls: "mTLS" }[v] || String(v));
      if (k === "authz") return v === "none" ? B("None") : G(String(v).toUpperCase());
      if (k === "secrets") return v === "hardcoded" ? B("In code") : v === "env" ? W("Env variables") : v === "vault" ? G("Vault") : U;
      return v === "yes" ? G("Yes") : v === "no" ? B("No") : U;
    };
    const hr = row([cell(tx("Component", { bold: true, size: 18, color: C.amberDark }), { w: wa[0], fill: C.amberTint, va: VerticalAlign.CENTER }), ...ATTR.map(([k, l], i) => cell(tx(l, { bold: true, size: 16, color: C.amberDark, align: AlignmentType.CENTER }), { w: wa[i + 1], fill: C.amberTint, va: VerticalAlign.CENTER, margins: { top: 60, bottom: 60, left: 40, right: 40 } }))], { header: true });
    const rs = svc.map(c => row([cell(tx(c.name, { bold: true }), { w: wa[0], va: VerticalAlign.CENTER }), ...ATTR.map(([k], i) => { const [t, f, col] = AC(k, c[k]); return cell(tx(t, { align: AlignmentType.CENTER, size: 18, bold: true, color: col }), { w: wa[i + 1], fill: f, va: VerticalAlign.CENTER, margins: { top: 60, bottom: 60, left: 40, right: 40 } }); })]));
    sys.push(table([hr, ...rs], wa));
    sys.push(spacer(60));
    sys.push(note("Green: protection in place. Amber: weaker option (for example a password with no second factor). Red: missing. Grey: not stated."));
  }

  if (m.flows.length) {
    sys.push(H2("Connections", true));
    const wf = [2300, 2300, 2300, 1100, 1300, 1300, 3970];
    const yn = (v, bad) => v === "yes" ? { t: "Yes", color: "1B5E20", bold: true, fill: C.good } : v === "no" ? { t: "No", color: "B71C1C", bold: true, fill: C.bad } : { t: "Unknown", color: C.mute, fill: C.grey };
    sys.push(dataTable(["From", "To", "What it carries", "Protocol", "Encrypted", "Checks who is calling", "Data carried"],
      m.flows.map(f => { const a = byId[f.from], b = byId[f.to], risky = a && b && a.zone !== b.zone && f.encrypted !== "yes", e = yn(f.encrypted);
        return [{ t: compName(f.from), bold: true }, { t: compName(f.to), bold: true }, f.label || "—", f.protocol && f.protocol !== "unknown" ? String(f.protocol).toUpperCase() : "—",
          risky ? { p: [tx(e.t, { bold: true, color: e.color }), tx("Crosses a trust boundary", { size: 16, color: "B71C1C", bold: true })], fill: e.fill } : e, yn(f.authn), dataNames(f.data).join(", ") || "—"]; }), wf));
  }

  if (m.assets.length) {
    sys.push(H2("Data", true));
    sys.push(note(d.skipData ? "The data section was skipped, so data in databases and storage is treated as confidential." : "What data the system handles, how sensitive it is, and where it lives. Entries marked “AI-suggested” have not been confirmed."));
    const wd = [3200, 2400, 1400, 2200, 5370];
    sys.push(dataTable(["Data", "Sensitivity", "Personal data", "Kept for a set period", "Where it lives and moves"],
      m.assets.map(a => { const lives = m.comps.filter(c => (c.data || []).includes(a.id)).map(c => c.name), moves = m.flows.filter(f => (f.data || []).includes(a.id)).map(f => compName(f.from) + " → " + compName(f.to));
        return [{ p: [tx(a.name, { bold: true }), ...(a.src === "ai" ? [tx("AI-suggested" + (a.note ? ": " + a.note : ""), { size: 16, color: C.mute, italics: true })] : [])] }, CLS[a.class] || a.class, a.pii ? { t: "Yes", bold: true } : "No", RET[a.retention] || a.retention,
          { p: [tx(lives.length ? "Stored in: " + lives.join(", ") : "Not linked to a component", { size: 18 }), ...(moves.length ? [tx("Moves: " + moves.join("; "), { size: 18, color: C.mute })] : [])] }]; }), wd));
  }

  // ===== section 3 (portrait): risk, paths, issues, exploits, AI, assumptions, appendix =====
  const rest = [];
  rest.push(H1("Risk overview"));
  rest.push(P("Each square groups open issues by how likely an attack is (left to right) and how much damage it would do (bottom to top). The number is how many open issues sit in that square."));
  const gw = [1738, 1580, 1580, 1580, 1580, 1580], sq = {};
  op.forEach(f => (sq[f.L + "," + f.I] = sq[f.L + "," + f.I] || []).push(f));
  const hrows = [];
  for (let i = 5; i >= 1; i--) hrows.push(row([cell(tx(i + " · " + IM[i - 1], { align: AlignmentType.RIGHT, size: 17, color: C.mute }), { w: gw[0], va: VerticalAlign.CENTER, borders: { top: NB, bottom: NB, left: NB, right: NB } }),
    ...[1, 2, 3, 4, 5].map(l => { const n = (sq[l + "," + i] || []).length, sc = SEVC[E.rate(l * i)]; return cell(P(n ? String(n) : "", { bold: true, size: 30, align: AlignmentType.CENTER, color: sc.tx, after: 0 }), { w: gw[l], fill: n ? sc.f : sc.t, va: VerticalAlign.CENTER, borders: { top: HB(C.white, 16), bottom: HB(C.white, 16), left: HB(C.white, 16), right: HB(C.white, 16) } }); })], { h: 640 }));
  hrows.push(row([cell(tx("", {}), { w: gw[0], borders: { top: NB, bottom: NB, left: NB, right: NB } }), ...[1, 2, 3, 4, 5].map(l => cell(tx(l + " · " + LK[l - 1], { align: AlignmentType.CENTER, size: 17, color: C.mute }), { w: gw[l], borders: { top: NB, bottom: NB, left: NB, right: NB } }))]));
  rest.push(tx("IMPACT (damage if it happens)", { size: 16, bold: true, color: C.mute, after: 40, spacing: 20 }));
  rest.push(table(hrows, gw, noBorders));
  rest.push(tx("LIKELIHOOD (how probable an attack is)", { size: 16, bold: true, color: C.mute, align: AlignmentType.CENTER, before: 60, after: 160, spacing: 20 }));
  const sqKeys = Object.keys(sq).sort((a, b) => { const [al, ai_] = a.split(",").map(Number), [bl, bi] = b.split(",").map(Number); return bl * bi - al * ai_ || bi - ai_; });
  if (sqKeys.length) {
    rest.push(H2("Which issues are in each square"));
    rest.push(dataTable(["Square", "Open issues"], sqKeys.map(k => { const [l, i] = k.split(",").map(Number), r = E.rate(l * i);
      return [{ p: [tx(r + " · score " + l * i, { bold: true, color: SEVC[r].m }), tx("Likelihood " + l + " (" + LK[l - 1] + ") × impact " + i + " (" + IM[i - 1] + ")", { size: 16, color: C.mute })] },
        { p: sq[k].map(f => tx(f.title + " — " + f.target + (f.conf === "confirmed" ? "" : " (needs checking)"), { size: 19, after: 20 })) }]; }), [2900, 6738], { split: true }));
  }
  rest.push(H2("How these numbers are worked out"));
  [["Likelihood (1 to 5): ", "starts from how often this kind of weakness is attacked in practice. It goes up by 1 if the component or connection can be reached from the internet or a third party, and down by 1 if the model only says “unknown” (we are not sure the gap exists)."],
   ["Impact (1 to 5): ", "based on the most sensitive data the component handles or carries: restricted = 5, confidential = 4, internal = 2, public = 1. Some issue types have a floor: outages, missing logs and over-privilege are never below 3, and missing backups never below 4."],
   ["Score = likelihood × impact. ", "Critical is 20 or more, High 12 to 19, Medium 6 to 11, Low under 6."]].forEach(([a, b]) => rest.push(bullet([...runs(a, { bold: true }), ...runs(b)])));
  if (op[0]) rest.push(LP("Example:", "“" + op[0].title + "” on " + op[0].target + " is likelihood " + op[0].L + " × impact " + op[0].I + " = " + op[0].score + " (" + op[0].rating + "). " + op[0].rated, { size: 20, color: C.mute, before: 60 }));
  const rr = riskRows(d);
  rest.push(H2("Types of problem"));
  rest.push(note("How many open issues fall into each kind."));
  rest.push(figure("types", "Bar chart: open issues by type of problem", CWP) || P(rr.types.length ? rr.types.map(x => x.l + ": " + x.v).join("; ") : "No open issues."));
  rest.push(H2("Components with the most risk"));
  rest.push(note("Adds up the scores of all open issues on each component, so a longer bar means more, or more serious, problems there."));
  rest.push(figure("comps", "Bar chart: risk score by component", CWP) || P(rr.comps.length ? rr.comps.map(x => x.l + ": " + x.v).join("; ") : "No open issues."));

  rest.push(H1("Attack paths", true));
  if (!A.paths.length) rest.push(P("No attack paths found. A path needs an entry point an attacker can reach (like the internet) and a component holding confidential data, joined by data flows."));
  else {
    rest.push(P("An attack path is a route an attacker could follow from somewhere they can already reach (the internet or a third party) to your most valuable data. Shorter routes with more weak spots are more dangerous."));
    A.paths.forEach(p => { const n = p.ids.length - 1;
      rest.push(card(CWP, p.rating, p.names.join("  →  "), p.rating + " priority", [["How it happens", p.story], ["Why it is easy", { list: p.why }], ["How to stop it", p.stop], ["Length", plural(n, "connection") + " to the data"]]));
      rest.push(spacer(140)); });
    if (A.choke.length) { rest.push(H2("Best places to defend")); rest.push(note("Many of the routes above pass through these. Securing them blocks the most attacks at once.")); A.choke.forEach(c => rest.push(bullet(c.name + " (on " + plural(c.n, "route") + ")"))); }
  }

  rest.push(H1("Issues found", true));
  rest.push(P("Fix the highest priorities first. Each issue says what is wrong, what could happen and how to fix it. The technical references for every issue are in the appendix."));
  if (!op.length) rest.push(P("No open issues."));
  SEV.forEach(r => { const L = op.filter(f => f.rating === r); if (!L.length) return;
    rest.push(H2(r + " priority (" + L.length + ")"));
    L.forEach(f => { rest.push(issueCard(f)); rest.push(spacer(140)); }); });
  if (closed.length) {
    rest.push(H2("Fixed or false alarm"));
    rest.push(dataTable(["Issue", "Where", "Priority", "Status"], closed.map(f => [{ t: f.title, bold: true }, f.target, f.rating, stat(f)]), [3800, 2600, 1400, 1838]));
  }

  rest.push(H1("How the issues could be exploited and tested", true));
  rest.push(P("For each open issue: how an attacker could take advantage of it, and how a penetration tester would check for it. This is general, test-guide-level guidance. Only test systems you are authorised to test."));
  if (!op.length) rest.push(P("No open issues."));
  op.forEach(f => {
    rest.push(P(f.title, { bold: true, size: 24, before: 200, after: 20, keepNext: true, border: { left: { style: BorderStyle.SINGLE, size: 24, color: sevOf(f).m, space: 8 } }, indent: { left: 140 } }));
    rest.push(P(f.target + " · " + f.rating + " priority", { size: 18, color: C.mute, after: 80, keepNext: true, indent: { left: 140 } }));
    rest.push(LP("What the attacker gains:", f.risk || f.what, { size: 20, keepNext: true }));
    if (f.steps.length) { rest.push(P("How an attacker could exploit it", { bold: true, size: 20, after: 30, keepNext: true })); rest.push(...numbered(f.steps, { size: 20 })); }
    if (f.checks.length) { rest.push(P("How a pentester would test it", { bold: true, size: 20, before: 60, after: 30, keepNext: true })); f.checks.forEach(x => rest.push(bullet(x, { size: 20 }))); }
  });

  rest.push(H1("AI second opinion", true));
  if (!ai) rest.push(P("No AI second opinion was run for this model, so this report is based on the built-in checks only."));
  else {
    rest.push(P("The built-in checks only know what the model tells them. The AI looks for trickier problems such as misuse of business features, multi-step attacks and risks specific to your technology. Its ideas count only once you accept them."));
    if (ai.summary) { rest.push(H2("Summary")); rest.push(P(ai.summary)); }
    if ((ai.notes || []).length) { rest.push(H2("Your guidance and the AI’s replies")); ai.notes.forEach(n => { if (n.ask) rest.push(LP("You:", n.ask)); if (n.answer) rest.push(LP("AI:", n.answer)); }); }
    rest.push(H2("Extra risks you accepted"));
    if (!aiOk.length) rest.push(P("None accepted yet."));
    aiOk.forEach(t => { rest.push(aiCard(t)); rest.push(spacer(140)); });
    const left = ai.threats.length - aiOk.length;
    if (left > 0) rest.push(note(plural(left, "other AI idea") + " " + (left === 1 ? "is" : "are") + " not included here because " + (left === 1 ? "it was" : "they were") + " rejected or not yet reviewed."));
  }
  const qs = [...new Set([...(d.extra && d.extra.questions || []), ...(ai ? ai.questions : [])].map(String))];
  if (qs.length) { rest.push(H2("Questions for the team")); qs.forEach(q => rest.push(bullet(q))); }
  if (ai && ai.doubts.length) { rest.push(H2("Details in the model the AI is not sure about")); rest.push(dataTable(["Where", "What", "Why"], ai.doubts.map(x => [{ t: x.target || "", bold: true }, x.attribute || "", x.reason || ""]), [2600, 2200, 4838])); }

  rest.push(H1("Assumptions and limits", true));
  rest.push(H2("Assumptions"));
  const asm = [...(d.extra ? d.extra.assumptions || [] : []).map(String), ...(d.skipData ? ["Data classification was skipped, so data in databases and storage is assumed to be confidential."] : m.assets.some(a => a.src === "ai") ? ["Some data types and their sensitivity were suggested by AI and may not have been confirmed."] : [])];
  if (asm.length) asm.forEach(x => rest.push(bullet(x))); else rest.push(P("None recorded."));
  rest.push(H2("Keep in mind"));
  ["The checks cover common patterns, not every possible threat. Scores help you decide what to look at first; they are not a calibrated measure of risk.",
   "The reference data (CWE, CAPEC, ATT&CK, ATLAS, OWASP) is a curated subset. “Not in bundled list” means check the source, not that it is wrong.",
   "Control mappings are at family level. Check them against the exact version of the framework you are audited against.",
   "The result is only as good as the model. Check the AI’s assumptions and questions."].forEach(x => rest.push(bullet(x)));

  rest.push(H1("Technical appendix", true));
  rest.push(note("For engineers and auditors."));
  rest.push(LP("Checks run:", (d.packNames || []).join(", ") + " · " + plural(d.rulesRun || 0, "rule"), { size: 20 }));
  rest.push(LP("Compliance mapping:", d.fwName, { size: 20 }));
  const typeLabel = c => E.CAT[c] ? E.CAT[c] + " (" + c + ")" : c, refTxt = r => (typeof r === "string" ? E.refInfo(r) : r);
  const wt = [2150, 1500, 1600, 900, 1788, 1700], seen = {};
  const rows = A.findings.map(f => { f.refs.forEach(r => { const i = refTxt(r); seen[i.id] = i; });
    return [{ t: f.title, bold: true }, f.target, typeLabel(f.cat), { t: f.score + " (" + f.L + "×" + f.I + ")" }, f.refs.join(", "),
      { p: [...(((E.CONTROLS[f.tag] || {})[d.fwKey] || []).length ? [tx(((E.CONTROLS[f.tag] || {})[d.fwKey] || []).join(", "), { size: 17 })] : []), ...(f.d3.length ? [tx("D3FEND: " + f.d3.join(", "), { size: 16, color: C.mute })] : [])] }]; });
  aiOk.forEach(t => { (t.refs || []).forEach(i => { seen[i.id] = i; });
    rows.push([{ t: (t.title || "Untitled") + " (AI)", bold: true }, compName(t.component), t.category || "", { t: t.likelihood * t.impact + " (" + t.likelihood + "×" + t.impact + ")" }, (t.refs || []).map(r => r.id + (r.name ? "" : " (unverified)")).join(", "), ""]); });
  rest.push(H2("All issues"));
  rest.push(dataTable(["Issue", "Where", "Type", "Score", "References", d.fwName], rows.length ? rows : [["No issues", "", "", "", "", ""]], wt, { size: 17, split: true }));
  const ids = Object.keys(seen).sort();
  if (ids.length) { rest.push(H2("Reference glossary")); rest.push(dataTable(["ID", "Name", "Source"], ids.map(id => { const i = seen[id], src = { cwe: "MITRE CWE", capec: "MITRE CAPEC", attack: "MITRE ATT&CK", atlas: "MITRE ATLAS", owasp: "OWASP" }[i.kind] || "Unknown";
    return [{ t: id, bold: true }, i.name || { t: "Not in the bundled list. Check it at the source.", color: "B71C1C" }, src]; }), [1800, 5638, 2200], { size: 18 })); }

  // ===== assemble =====
  const hdr = () => new Header({ children: [P([new TextRun({ text: "Threat model report · " + clean(d.system), size: 17, color: C.mute })], { align: AlignmentType.RIGHT, after: 0, border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: C.line, space: 4 } } })] });
  const ftr = w => new Footer({ children: [P([new TextRun({ text: "Generated by Odysseus · " + d.date, size: 17, color: C.mute }), new TextRun({ children: [new D.Tab(), "Page "], size: 17, color: C.mute }), new TextRun({ children: [PageNumber.CURRENT], size: 17, color: C.mute }), new TextRun({ text: " of ", size: 17, color: C.mute }), new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 17, color: C.mute })], { after: 0, tabs: [{ type: TabStopType.RIGHT, position: w }] })] });
  const empty = () => new Header({ children: [P("", { after: 0 })] }), emptyF = () => new Footer({ children: [P("", { after: 0 })] });
  const mar = { top: PAGE.m, right: PAGE.m, bottom: PAGE.m, left: PAGE.m, header: 560, footer: 560 };
  const sec = (children, landscape, titlePage) => ({
    properties: { titlePage: !!titlePage, page: { size: { width: PAGE.w, height: PAGE.h, orientation: landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT }, margin: mar } },
    headers: titlePage ? { default: hdr(), first: empty() } : { default: hdr() }, footers: titlePage ? { default: ftr(CWP), first: emptyF() } : { default: ftr(landscape ? CWL : CWP) }, children });
  const hd = (id, name, size, color, before, after, lvl, border) => ({ id, name, basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size, bold: true, color }, paragraph: { spacing: { before, after }, keepNext: true, keepLines: true, outlineLevel: lvl, border } });
  return new Document({
    creator: "Odysseus", title: "Threat model report: " + clean(d.system), description: "Threat model report generated by Odysseus on " + d.date,
    styles: {
      default: { document: { run: { font: FONT, size: 22, color: C.ink }, paragraph: { spacing: { after: 100, line: 276, lineRule: D.LineRuleType.AUTO } } } },
      paragraphStyles: [
        { id: "Title", name: "Title", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 64, bold: true, color: C.ink }, paragraph: { spacing: { before: 0, after: 100, line: 240, lineRule: D.LineRuleType.AUTO } } },
        hd("Heading1", "Heading 1", 36, C.ink, 0, 160, 0, { bottom: { style: BorderStyle.SINGLE, size: 12, color: C.amber, space: 4 } }),
        hd("Heading2", "Heading 2", 28, C.amberDark, 300, 100, 1), hd("Heading3", "Heading 3", 24, C.ink, 200, 60, 2)] },
    numbering: { config: [
      { reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 420, hanging: 240 } } } }] },
      { reference: "num", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 460, hanging: 300 } } } }] }] },
    sections: [sec(first, false, true), sec(sys, true, false), sec(rest, false, false)] });
}

const api = { build, visuals, fileName, clean };
if (typeof module !== "undefined" && module.exports) module.exports = api; else root.DocxExport = api;
})(typeof window !== "undefined" ? window : globalThis);
