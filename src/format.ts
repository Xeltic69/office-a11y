import type { Report } from './types.js';

/**
 * Replace C0/C1 control characters and bidirectional override characters with visible escapes,
 * so that strings taken from a document cannot inject terminal escape sequences or reorder the
 * displayed text.
 */
export function sanitizeForTerminal(s: string): string {
  return s.replace(
    // eslint-disable-next-line no-control-regex -- matching control characters is the purpose here
    /[\u0000-\u0008\u000b-\u001f\u007f-\u009f\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069]/g,
    (c) => '\\u{' + (c.codePointAt(0) ?? 0).toString(16) + '}',
  );
}

/** Human readable text report for the terminal. */
export function formatText(reports: Array<Report | { file: string; error: string }>): string {
  const lines: string[] = [];
  let errors = 0;
  let warnings = 0;
  let reviews = 0;
  for (const r of reports) {
    if ('error' in r) {
      lines.push(sanitizeForTerminal(`${r.file}: cannot be checked: ${r.error}`), '');
      continue;
    }
    lines.push(sanitizeForTerminal(`${r.file ?? `(${r.format})`}  [${r.format}]`));
    if (r.findings.length === 0) lines.push('  no findings');
    for (const f of r.findings) {
      const where = [
        f.location.slide ? `slide ${f.location.slide}` : '',
        f.location.description ?? '',
      ]
        .filter(Boolean)
        .join(', ');
      lines.push(
        sanitizeForTerminal(
          `  ${f.severity.padEnd(7)} ${f.ruleId}  ${where ? `(${where}) ` : ''}${f.message}` +
            (f.excerpt ? `  "${f.excerpt}"` : '') +
            `  [WCAG ${f.wcag.join(', ')}; EN 301 549 ${f.en301549.join(', ')}]`,
        ),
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
