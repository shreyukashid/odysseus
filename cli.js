#!/usr/bin/env node
// Headless assessment for CI: node cli.js model.json [--packs core,privacy,cloud,ai] [--framework nist53] [--fail-on high] [--confirmed-only] [--skip-data] [--verbose] [--json]
const fs = require("fs"), E = require("./public/engine.js");
const a = process.argv.slice(2), opt = n => { const i = a.indexOf("--" + n); return i >= 0 ? a[i + 1] : null; };
const file = a.find(x => !x.startsWith("--") && fs.existsSync(x));
if (!file) { console.error("Usage: node cli.js model.json [--packs core,privacy,cloud,ai] [--framework nist53|csf|iso|pci|soc2] [--fail-on critical|high|medium|low] [--confirmed-only] [--skip-data] [--verbose] [--json]"); process.exit(2); }
const raw = JSON.parse(fs.readFileSync(file, "utf8")), model = raw.model || raw;
const packs = ["core", ...(opt("packs") || "privacy,cloud,ai").split(",")].filter((v, i, s) => s.indexOf(v) === i);
const fw = opt("framework") || "nist53", order = ["Low", "Medium", "High", "Critical"], failOn = opt("fail-on");
const skipData = a.includes("--skip-data") || !!(raw.settings && raw.settings.skipData);
let R = E.assess(model, { packs, skipData }), F = R.findings; if (a.includes("--confirmed-only")) F = F.filter(f => f.conf === "confirmed");
if (a.includes("--json")) console.log(JSON.stringify({ findings: F, paths: R.paths }, null, 2));
else {
  console.log(`Odysseus assessed ${R.model.comps.length} components, ${R.model.flows.length} flows with ${E.RULES.filter(r => packs.includes(r.pack)).length} rules\n`);
  const verbose = a.includes("--verbose");
  for (const f of F) console.log(`[${f.rating.padEnd(8)}] ${f.conf === "confirmed" ? "" : "(needs checking) "}${f.title} — ${f.target}\n           ${f.what}\n           Fix: ${f.fixS}` + (verbose ? `\n           ${f.rule} | ${f.refs.join(", ")} | ${fw}: ${((E.CONTROLS[f.tag] || {})[fw] || []).join(", ")}` : "") + "\n");
  console.log(`${R.paths.length} attack paths found. Most serious [${R.paths[0] ? R.paths[0].rating : "none"}]:`);
  if (R.paths[0]) console.log(`  ${R.paths[0].names.join(" → ")}\n  ${R.paths[0].story}\n  How to stop it: ${R.paths[0].stop}`);
}
if (failOn && F.some(f => order.indexOf(f.rating) >= order.indexOf(failOn[0].toUpperCase() + failOn.slice(1).toLowerCase()))) { console.error(`\nFAIL: findings at or above ${failOn}`); process.exit(1); }
