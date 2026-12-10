// Runs the built checker over a directory of real DOCX/PPTX/XLSX files and prints aggregate numbers.
// Usage: node scripts/realworld.mjs <dir> [--json]
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { checkOffice } from '../dist/index.js';

const root = process.argv[2];
if (!root) {
  console.error('usage: node scripts/realworld.mjs <dir> [--json]');
  process.exit(2);
}
const files = [];
(function walk(d) {
  for (const e of readdirSync(d).sort()) {
    const p = join(d, e);
    if (statSync(p).isDirectory()) walk(p);
    else if (/\.(docx|pptx|xlsx|xlsm)$/i.test(e) && !e.startsWith('~$')) files.push(p);
  }
})(root);

const perRule = new Map();
const unsupported = new Map();
const perFormat = {
  docx: { files: 0, withError: 0, clean: 0 },
  pptx: { files: 0, withError: 0, clean: 0 },
  xlsx: { files: 0, withError: 0, clean: 0 },
};
let analysed = 0;
let totalFindings = 0;
const crashes = [];
const t0 = performance.now();
for (const f of files) {
  try {
    const rep = checkOffice(new Uint8Array(readFileSync(f)), { fileName: f });
    analysed++;
    const fmt = perFormat[rep.format];
    fmt.files++;
    if (rep.summary.error > 0) fmt.withError++;
    if (rep.summary.total === 0) fmt.clean++;
    totalFindings += rep.summary.total;
    const seen = new Set();
    for (const x of rep.findings) {
      const e = perRule.get(x.ruleId) ?? { findings: 0, files: 0, severity: x.severity };
      e.findings++;
      if (!seen.has(x.ruleId)) {
        e.files++;
        seen.add(x.ruleId);
      }
      perRule.set(x.ruleId, e);
    }
  } catch (e) {
    if (e && e.name === 'OfficeA11yError') {
      unsupported.set(e.code, (unsupported.get(e.code) ?? 0) + 1);
    } else {
      crashes.push(`${f}: ${e && e.message}`);
    }
  }
}
const ms = Math.round(performance.now() - t0);
const out = {
  files: files.length,
  analysed,
  unsupported: Object.fromEntries(unsupported),
  crashes,
  totalFindings,
  perFormat,
  perRule: Object.fromEntries([...perRule].sort((a, b) => b[1].files - a[1].files)),
  totalMs: ms,
};
if (process.argv.includes('--json')) console.log(JSON.stringify(out, null, 2));
else {
  console.log(
    `files ${out.files}, analysed ${analysed}, unsupported ${JSON.stringify(out.unsupported)}, crashes ${crashes.length}, ${ms} ms`,
  );
  console.log(JSON.stringify(perFormat));
  for (const [id, v] of Object.entries(out.perRule))
    console.log(
      `${id.padEnd(22)} ${v.severity.padEnd(8)} files ${String(v.files).padStart(4)} findings ${String(v.findings).padStart(5)}`,
    );
  for (const c of crashes) console.log('CRASH', c);
}
