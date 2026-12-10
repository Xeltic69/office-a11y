import type { Report } from './types.js';

/** Human readable text report for the terminal. */
export function formatText(reports: Array<Report | { file: string; error: string }>): string {
  const lines: string[] = [];
  let errors = 0;
  let warnings = 0;
  let reviews = 0;
  for (const r of reports) {
    if ('error' in r) {
      lines.push(`${r.file}: cannot be checked: ${r.error}`, '');
      continue;
    }
    lines.push(`${r.file ?? `(${r.format})`}  [${r.format}]`);
    if (r.findings.length === 0) lines.push('  no findings');
    for (const f of r.findings) {
      const where = [
        f.location.slide ? `slide ${f.location.slide}` : '',
        f.location.description ?? '',
      ]
        .filter(Boolean)
        .join(', ');
      lines.push(
        `  ${f.severity.padEnd(7)} ${f.ruleId}  ${where ? `(${where}) ` : ''}${f.message}` +
          (f.excerpt ? `  "${f.excerpt}"` : '') +
          `  [WCAG ${f.wcag.join(', ')}; EN 301 549 ${f.en301549.join(', ')}]`,
      );
    }
    lines.push('');
    errors += r.summary.error;
    warnings += r.summary.warning;
    reviews += r.summary.review;
  }
  lines.push(
    `${reports.length} file(s): ${errors} error(s), ${warnings} warning(s), ${reviews} item(s) to review.`,
    'Automated checks find only part of the accessibility issues and do not certify conformance.',
  );
  return lines.join('\n');
}
