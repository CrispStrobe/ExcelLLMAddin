#!/usr/bin/env node
// Generate the per-edition provider tables from the single source of truth
// (shared/providers.json), so the TS catalog, the proxy worker and the VBA add-in
// (DefaultBaseURL in modConfig.bas) can't silently drift apart.
//
//   node tools/gen-providers.cjs         # rewrite generated files
//   node tools/gen-providers.cjs --check # exit 1 if they are out of date (CI)
//
// The pure builders are exported so providers.gen.test.ts can assert the
// committed files match without shelling out.

const fs = require("fs");
const path = require("path");

const ROOT = path.resolve(__dirname, "..", "..");
const PATHS = {
  source: path.join(ROOT, "shared", "providers.json"),
  ts: path.join(ROOT, "officejs", "src", "core", "providers.generated.ts"),
  worker: path.join(ROOT, "officejs", "proxy", "worker.js"),
  vba: path.join(ROOT, "modConfig.bas"),
};

const WORKER_BEGIN = "  // <providers:generated>";
const WORKER_END = "  // </providers:generated>";
const VBA_BEGIN = "' <providers:generated>";
const VBA_END = "' </providers:generated>";

function loadProviders(file = PATHS.source) {
  return JSON.parse(fs.readFileSync(file, "utf8")).providers;
}

/** The TS catalog consumed by providers.ts (types/functions stay hand-written there). */
function buildProvidersTs(providers) {
  const entries = providers
    .map(
      (p) =>
        `  ${p.id}: {\n` +
        `    id: ${q(p.id)}, label: ${q(p.label)},\n` +
        `    defaultBaseUrl: ${q(p.defaultBaseUrl)},\n` +
        `    requiresKey: ${p.requiresKey}, style: ${q(p.style)}, browserFriendly: ${p.browserFriendly},\n` +
        `  },`
    )
    .join("\n");
  return (
    "// AUTO-GENERATED from shared/providers.json by tools/gen-providers.cjs.\n" +
    "// Do not edit by hand — run `npm run gen:providers` to regenerate.\n" +
    'import type { ProviderSpec } from "./providers";\n' +
    "\n" +
    "export const PROVIDERS: Record<string, ProviderSpec> = {\n" +
    entries +
    "\n};\n"
  );
}

/** The lines that live between the markers in worker.js's PROVIDERS object. */
function buildWorkerBlock(providers) {
  return providers
    .map(
      (p) =>
        `  ${p.id}: { baseUrl: ${q(p.defaultBaseUrl)}, style: ${q(p.style)}, keyEnv: ${
          p.keyEnv == null ? "null" : q(p.keyEnv)
        } },`
    )
    .join("\n");
}

/** VBA string literal: double quotes are escaped by doubling. */
function vq(s) {
  if (/[\r\n]/.test(s)) throw new Error(`newline in VBA literal: ${s}`);
  return `"${s.replace(/"/g, '""')}"`;
}

/** The VBA DefaultBaseURL function that lives between the markers in modConfig.bas. */
function buildVbaBlock(providers) {
  const cases = providers
    .map((p) => `        Case ${vq(p.id)}: DefaultBaseURL = ${vq(p.defaultBaseUrl)}`)
    .join("\n");
  return (
    "' AUTO-GENERATED from shared/providers.json by officejs/tools/gen-providers.cjs.\n" +
    "' Do not edit by hand: run `npm run gen:providers` in officejs/ to regenerate.\n" +
    "' Canonical default base URL per provider id (\"\" if unknown).\n" +
    "Public Function DefaultBaseURL(ByVal provider As String) As String\n" +
    "    Select Case LCase$(Trim$(provider))\n" +
    cases +
    "\n        Case Else: DefaultBaseURL = \"\"\n" +
    "    End Select\n" +
    "End Function"
  );
}

/** Splice a freshly-built block between two marker lines of a source file. */
function applyBlock(src, block, beginMarker, endMarker, label) {
  const begin = src.indexOf(beginMarker);
  const end = src.indexOf(endMarker);
  if (begin === -1 || end === -1 || end < begin) {
    throw new Error(`${label} is missing the <providers:generated> markers`);
  }
  const before = src.slice(0, begin + beginMarker.length);
  const after = src.slice(end);
  return `${before}\n${block}\n${after}`;
}

/** Splice a freshly-built block between the markers in the worker source. */
function applyWorkerBlock(workerSrc, block) {
  return applyBlock(workerSrc, block, WORKER_BEGIN, WORKER_END, "worker.js");
}

/** Splice the VBA block into modConfig.bas, keeping that file's line endings. */
function applyVbaBlock(vbaSrc, block) {
  const eol = vbaSrc.includes("\r\n") ? "\r\n" : "\n";
  const lf = vbaSrc.replace(/\r\n/g, "\n");
  return applyBlock(lf, block, VBA_BEGIN, VBA_END, "modConfig.bas").replace(/\n/g, eol);
}

function q(s) {
  return JSON.stringify(s);
}

function computeOutputs() {
  const providers = loadProviders();
  const ts = buildProvidersTs(providers);
  const workerSrc = fs.readFileSync(PATHS.worker, "utf8");
  const worker = applyWorkerBlock(workerSrc, buildWorkerBlock(providers));
  const vba = applyVbaBlock(fs.readFileSync(PATHS.vba, "utf8"), buildVbaBlock(providers));
  return { ts, worker, vba };
}

function main() {
  const check = process.argv.includes("--check");
  const { ts, worker, vba } = computeOutputs();
  const targets = [
    { file: PATHS.ts, next: ts },
    { file: PATHS.worker, next: worker },
    { file: PATHS.vba, next: vba },
  ];
  let stale = false;
  for (const t of targets) {
    const current = fs.existsSync(t.file) ? fs.readFileSync(t.file, "utf8") : "";
    if (current === t.next) continue;
    stale = true;
    if (check) {
      console.error(`Out of date: ${path.relative(ROOT, t.file)} — run \`npm run gen:providers\``);
    } else {
      fs.writeFileSync(t.file, t.next);
      console.log(`Wrote ${path.relative(ROOT, t.file)}`);
    }
  }
  if (check && stale) process.exit(1);
  if (!check && !stale) console.log("Provider tables already up to date.");
}

module.exports = {
  loadProviders, buildProvidersTs, buildWorkerBlock, applyWorkerBlock,
  buildVbaBlock, applyVbaBlock, computeOutputs, PATHS,
};

if (require.main === module) main();
