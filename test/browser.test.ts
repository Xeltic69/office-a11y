import { VERSION } from '../src/index.js';
import { existsSync, readFileSync } from 'node:fs';
import vm from 'node:vm';
import { describe, expect, it } from 'vitest';
import { buildDocx } from './build.js';

const bundle = new URL('../dist/office-a11y.browser.js', import.meta.url);

describe.skipIf(!existsSync(bundle))('browser bundle', () => {
  it('runs in a sandbox without Node APIs and finds the same issues', () => {
    // A bare context has no require/process/fs: this proves the bundle is browser-safe.
    const sandbox: Record<string, unknown> = { TextDecoder, TextEncoder, Uint8Array, ArrayBuffer };
    vm.createContext(sandbox);
    vm.runInContext(readFileSync(bundle, 'utf8'), sandbox);
    const api = sandbox['OfficeA11y'] as {
      checkOffice: (b: Uint8Array) => { findings: Array<{ ruleId: string }> };
      VERSION: string;
    };
    const bytes = buildDocx({
      description: '',
      format: 'docx',
      title: null,
      body: '<w:p><w:r><w:t>x</w:t></w:r></w:p>',
      expect: { counts: {} },
    });
    const report = api.checkOffice(new Uint8Array(bytes));
    expect(report.findings.map((f) => f.ruleId)).toEqual(['document-title']);
    expect(api.VERSION).toBe(VERSION);
  });
});
