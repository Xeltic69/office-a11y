// Sketch of an upload hook for an LMS or repository (Moodle plugin backend, UDOIT-style
// scanner, Nextcloud or DSpace workflow, ...): decide what to do with an uploaded Office file.
// The checker is synchronous, runs in-process and never makes network calls.
import { checkOffice, OfficeA11yError } from 'office-a11y';

/**
 * @param {Uint8Array} bytes uploaded file content
 * @param {string} fileName original file name
 * @returns {{ status: 'ok' | 'needs-work' | 'not-checkable', errors: number, report?: object, reason?: string }}
 */
export function checkUpload(bytes, fileName) {
  try {
    const report = checkOffice(bytes, { fileName });
    return {
      status: report.summary.error === 0 ? 'ok' : 'needs-work',
      errors: report.summary.error,
      report,
    };
  } catch (e) {
    if (e instanceof OfficeA11yError) {
      // Legacy .doc/.ppt, encrypted or corrupt files: tell the user, do not block silently.
      return { status: 'not-checkable', errors: 0, reason: e.message };
    }
    throw e;
  }
}

// Demo: node examples/upload-hook.mjs examples/report-bad.docx
if (process.argv[2]) {
  const { readFile } = await import('node:fs/promises');
  const result = checkUpload(await readFile(process.argv[2]), process.argv[2]);
  console.log(result.status, `(${result.errors} errors)`);
}
