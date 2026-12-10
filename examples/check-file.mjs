// Library usage in Node: node examples/check-file.mjs examples/report-bad.docx
// After "npm install github:Xeltic69/office-a11y" the import below works in your own project too.
import { readFile } from 'node:fs/promises';
import { checkOffice, OfficeA11yError } from 'office-a11y';

const file = process.argv[2];
if (!file) {
  console.error('usage: node examples/check-file.mjs <file.docx|file.pptx>');
  process.exit(2);
}

try {
  const report = checkOffice(await readFile(file), { fileName: file });
  console.log(
    `${report.format}: ${report.summary.error} errors, ${report.summary.warning} warnings, ${report.summary.review} to review`,
  );
  for (const f of report.findings) {
    const where = f.location.slide ? `slide ${f.location.slide}` : (f.location.description ?? '');
    console.log(`- [${f.severity}] ${f.ruleId} (${where}): ${f.message} WCAG ${f.wcag.join(', ')}`);
  }
  process.exitCode = report.summary.error > 0 ? 1 : 0;
} catch (e) {
  if (e instanceof OfficeA11yError) {
    console.error(`cannot check ${file}: ${e.message} (${e.code})`);
    process.exitCode = 2;
  } else {
    throw e;
  }
}
