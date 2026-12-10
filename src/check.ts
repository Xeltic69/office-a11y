import { RULES } from './catalog.js';
import { detectFormat, openPackage } from './package.js';
import { runDocxRules } from './rules/docx.js';
import { runPptxRules } from './rules/pptx.js';
import { runXlsxRules } from './rules/xlsx.js';
import type { CheckOptions, Finding, Report, RuleInfo, Severity, Summary } from './types.js';
import { OfficeA11yError } from './types.js';

const SEVERITY_ORDER: Record<Severity, number> = { error: 0, warning: 1, review: 2 };

/** All rules the checker knows, with their WCAG 2.2 and EN 301 549 mapping. */
export function listRules(): RuleInfo[] {
  return RULES.map((r) => ({ ...r, wcag: [...r.wcag], en301549: [...r.en301549] }));
}

export function summarize(findings: Finding[]): Summary {
  const s: Summary = { error: 0, warning: 0, review: 0, total: findings.length };
  for (const f of findings) s[f.severity]++;
  return s;
}

/**
 * Check a DOCX, PPTX or XLSX file given as bytes. Works in Node and in the browser.
 * Throws OfficeA11yError when the input is not a supported, unencrypted Office Open XML file.
 */
export function checkOffice(input: Uint8Array | ArrayBuffer, options: CheckOptions = {}): Report {
  const known = new Set(RULES.map((r) => r.id));
  for (const id of [...(options.disable ?? []), ...(options.only ?? [])]) {
    if (!known.has(id)) throw new Error(`Unknown rule id: ${id}`);
  }
  const disabled = new Set(options.disable ?? []);
  const only = options.only && options.only.length > 0 ? new Set(options.only) : undefined;
  const enabled = (id: string): boolean => !disabled.has(id) && (!only || only.has(id));

  const pkg = openPackage(input);
  const info = detectFormat(pkg);
  let result: { findings: Finding[]; stats: Record<string, number> };
  try {
    const run =
      info.format === 'docx' ? runDocxRules : info.format === 'pptx' ? runPptxRules : runXlsxRules;
    result = run(pkg, info, enabled);
  } catch (e) {
    if (e instanceof OfficeA11yError) throw e;
    throw new OfficeA11yError(
      'corrupt',
      `The document could not be analysed: ${(e as Error).message}`,
    );
  }
  const findings = result.findings
    .map((f, i) => ({ f, i }))
    .sort(
      (a, b) =>
        SEVERITY_ORDER[a.f.severity] - SEVERITY_ORDER[b.f.severity] ||
        (a.f.location.slide ?? 0) - (b.f.location.slide ?? 0) ||
        a.i - b.i,
    )
    .map((x) => x.f);
  const report: Report = {
    format: info.format,
    findings,
    summary: summarize(findings),
    rulesRun: RULES.filter((r) => r.appliesTo.includes(info.format) && enabled(r.id)).map(
      (r) => r.id,
    ),
    stats: result.stats,
  };
  if (options.fileName !== undefined) report.file = options.fileName;
  return report;
}
