import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import AjvDraft04 from 'ajv-draft-04';
import { describe, expect, it } from 'vitest';
import { main, parseArgs, type CliIo } from '../src/cli.js';
import { checkOffice, toSarif, VERSION } from '../src/index.js';
import { buildDocx, buildPptx } from './build.js';

// ajv-draft-04 is CommonJS: depending on the loader the class is the default export or its .default.
type ValidateFn = ((data: unknown) => boolean) & { errors?: unknown };
type AjvCtor = new (opts: object) => { compile: (schema: object) => ValidateFn };
const Ajv04 = ((AjvDraft04 as unknown as { default?: AjvCtor }).default ??
  AjvDraft04) as unknown as AjvCtor;

const schema = JSON.parse(
  readFileSync(new URL('../test-vectors/schema/sarif-schema-2.1.0.json', import.meta.url), 'utf8'),
) as object;

const badDocx = buildDocx({
  description: '',
  format: 'docx',
  title: null,
  body:
    '<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>H</w:t></w:r></w:p>' +
    '<w:p><w:r><w:rPr><w:color w:val="CCCCCC"/></w:rPr><w:t>pale</w:t></w:r></w:p>',
  expect: { counts: {} },
});
const goodPptx = buildPptx({
  description: '',
  format: 'pptx',
  slides: [
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Hello</a:t></a:r></a:p></p:txBody></p:sp>',
  ],
  expect: { counts: {} },
});

describe('SARIF output', () => {
  it('validates against the OASIS SARIF 2.1.0 JSON schema', () => {
    const reports = [
      checkOffice(badDocx, { fileName: 'dir with space/bad file.docx' }),
      checkOffice(goodPptx, { fileName: 'C:\\docs\\ok.pptx' }),
    ];
    const log = toSarif(reports, VERSION);
    const ajv = new Ajv04({ strict: false, validateFormats: false, allErrors: true });
    const validate = ajv.compile(schema);
    const ok = validate(log);
    expect(validate.errors ?? []).toEqual([]);
    expect(ok).toBe(true);
    const run = log.runs[0] as {
      results: Array<Record<string, unknown>>;
      tool: { driver: { rules: unknown[] } };
    };
    expect(run.results.length).toBe(reports[0]!.findings.length);
    // ruleIndex must point at the rule with the same id.
    for (const r of run.results) {
      const rule = run.tool.driver.rules[r['ruleIndex'] as number] as { id: string };
      expect(rule.id).toBe(r['ruleId']);
    }
  });

  it('maps severities to SARIF levels and encodes file URIs', () => {
    const log = toSarif([checkOffice(badDocx, { fileName: 'a b\\c.docx' })], VERSION);
    const results = (
      log.runs[0] as {
        results: Array<{
          level: string;
          locations: Array<{ physicalLocation: { artifactLocation: { uri: string } } }>;
        }>;
      }
    ).results;
    expect(results.some((r) => r.level === 'error')).toBe(true);
    expect(results.some((r) => r.level === 'note')).toBe(true);
    expect(results[0]!.locations[0]!.physicalLocation.artifactLocation.uri).toBe('a%20b/c.docx');
  });
});

function makeIo(): { io: CliIo; out: string[]; err: string[] } {
  const out: string[] = [];
  const err: string[] = [];
  return {
    out,
    err,
    io: { out: (s) => out.push(s), err: (s) => err.push(s), readStdin: async () => badDocx },
  };
}

describe('CLI', () => {
  const dir = mkdtempSync(join(tmpdir(), 'office-a11y-'));
  writeFileSync(join(dir, 'bad.docx'), badDocx);
  writeFileSync(join(dir, 'good.pptx'), goodPptx);
  writeFileSync(join(dir, 'broken.docx'), 'not a zip');
  writeFileSync(join(dir, '~$lock.docx'), 'ignored');

  it('parses options', () => {
    const o = parseArgs(['-f', 'sarif', '--fail-on=warning', '--disable', 'a,b', 'x.docx']);
    expect(o).toMatchObject({
      format: 'sarif',
      failOn: 'warning',
      disable: ['a', 'b'],
      inputs: ['x.docx'],
    });
    expect(() => parseArgs(['--format', 'xml'])).toThrow();
    expect(() => parseArgs(['--nope'])).toThrow();
  });

  it('prints help and version with exit code 0', async () => {
    const a = makeIo();
    expect(await main(['--help'], a.io)).toBe(0);
    expect(a.out.join('')).toContain('Usage:');
    const b = makeIo();
    expect(await main(['--version'], b.io)).toBe(0);
    expect(b.out.join('').trim()).toBe(VERSION);
  });

  it('lists rules as JSON', async () => {
    const a = makeIo();
    expect(await main(['--list-rules', '-f', 'json'], a.io)).toBe(0);
    const rules = JSON.parse(a.out.join('')) as Array<{ id: string }>;
    expect(rules.some((r) => r.id === 'image-alt-missing')).toBe(true);
  });

  it('exits 1 when errors are found and 0 for a clean file', async () => {
    const bad = makeIo();
    expect(await main([join(dir, 'bad.docx')], bad.io)).toBe(1);
    expect(bad.out.join('')).toContain('document-title');
    const good = makeIo();
    expect(await main([join(dir, 'good.pptx')], good.io)).toBe(0);
    expect(good.out.join('')).toContain('no findings');
  });

  it('--fail-on controls the exit code', async () => {
    const a = makeIo();
    expect(await main(['--fail-on', 'none', join(dir, 'bad.docx')], a.io)).toBe(0);
    const b = makeIo();
    expect(
      await main(['--only', 'heading-order', '--fail-on', 'error', join(dir, 'bad.docx')], b.io),
    ).toBe(0); // heading-order is a review item here
    const c = makeIo();
    expect(
      await main(['--only', 'heading-order', '--fail-on', 'review', join(dir, 'bad.docx')], c.io),
    ).toBe(1);
  });

  it('walks directories, skips Office lock files and reports unreadable files with exit code 2', async () => {
    const a = makeIo();
    const code = await main(['-f', 'json', dir], a.io);
    expect(code).toBe(2);
    const json = JSON.parse(a.out.join('')) as {
      reports: Array<{ file: string }>;
      errors: Array<{ file: string; code: string }>;
    };
    expect(json.reports.map((r) => r.file.replace(/\\/g, '/').split('/').pop()).sort()).toEqual([
      'bad.docx',
      'good.pptx',
    ]);
    expect(json.errors.length).toBe(1);
    expect(json.errors[0]!.code).toBe('not-a-zip');
  });

  it('writes SARIF to a file and reads stdin', async () => {
    const out = join(dir, 'out.sarif');
    const a = makeIo();
    expect(await main(['-f', 'sarif', '-o', out, '-'], a.io)).toBe(1);
    const log = JSON.parse(readFileSync(out, 'utf8')) as { version: string };
    expect(log.version).toBe('2.1.0');
  });

  it('exits 2 on usage errors and unknown rules', async () => {
    const a = makeIo();
    expect(await main(['--bogus'], a.io)).toBe(2);
    expect(await main([], a.io)).toBe(2);
    expect(await main(['--only', 'nope', join(dir, 'bad.docx')], a.io)).toBe(2);
    expect(await main([join(dir, 'missing.docx')], a.io)).toBe(2);
  });
});
