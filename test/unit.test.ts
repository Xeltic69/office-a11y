import { readFileSync } from 'node:fs';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { applyLuminance, contrastRatio, parseHex, requiredRatio } from '../src/color.js';
import { checkOffice, listRules, OfficeA11yError, VERSION } from '../src/index.js';
import { parseXml, relAttr } from '../src/xml.js';
import { buildDocx, buildPptx, type Vector } from './build.js';

it('identifies the source layout and master for inherited pictures', () => {
  const fixture = new URL('../test-vectors/pptx-template-pictures-no-alt.json', import.meta.url);
  const vector = JSON.parse(readFileSync(fixture, 'utf8')) as Vector;
  const report = checkOffice(buildPptx(vector), { fileName: 'templates.pptx' });
  const locations = report.findings.map((finding) => finding.location);
  expect(locations).toHaveLength(2);
  expect(locations).toEqual(
    expect.arrayContaining([
      {
        part: 'ppt/slideLayouts/slideLayout1.xml',
        description: 'Slide layout "Overview layout", picture "Logo"',
      },
      {
        part: 'ppt/slideMasters/slideMaster1.xml',
        description: 'Slide master "Company theme", picture "Logo"',
      },
    ]),
  );
});

describe('xml parser', () => {
  it('reduces names to local names and keeps prefixed attributes', () => {
    const root = parseXml(
      '<?xml version="1.0"?><p:sld xmlns:p="x" xmlns:r="y"><p:sldId id="256" r:id="rId2"/></p:sld>',
    );
    const id = root.children[0]!;
    expect(root.name).toBe('sld');
    expect(id.attrs['id']).toBe('256');
    expect(id.attrs['r:id']).toBe('rId2');
    expect(relAttr(id)).toBe('rId2');
  });

  it('decodes entities, CDATA and skips comments, PIs and DOCTYPE without expanding entities', () => {
    const root = parseXml(
      '<!DOCTYPE a [<!ENTITY x "boom">]><a><!-- c --><?pi x?><b t="&lt;&amp;&#65;&#x42;">a&amp;b<![CDATA[<c>]]>&x;</b></a>',
    );
    const b = root.children[0]!;
    expect(b.attrs['t']).toBe('<&AB');
    expect(b.text).toBe('a&b<c>&x;');
  });

  it('rejects malformed input', () => {
    expect(() => parseXml('<a><b></a>')).toThrow();
    expect(() => parseXml('<a>')).toThrow();
    expect(() => parseXml('')).toThrow();
    expect(() => parseXml('<a/><b/>')).toThrow();
  });

  it('rejects absurd nesting depth', () => {
    expect(() => parseXml('<a>'.repeat(600) + '</a>'.repeat(600))).toThrow(/nesting/);
  });
});

describe('contrast maths (WCAG 2.2 definitions)', () => {
  it('black on white is 21:1 and identical colours are 1:1', () => {
    expect(contrastRatio([0, 0, 0], [255, 255, 255])).toBeCloseTo(21, 5);
    expect(contrastRatio([10, 20, 30], [10, 20, 30])).toBeCloseTo(1, 5);
  });

  it('#767676 on white is the well-known 4.54:1, #777777 is 4.48:1', () => {
    const white = parseHex('FFFFFF')!;
    expect(contrastRatio(parseHex('767676')!, white)).toBeCloseTo(4.54, 2);
    expect(contrastRatio(parseHex('777777')!, white)).toBeCloseTo(4.48, 2);
  });

  it('large text thresholds: 18 pt, or 14 pt bold', () => {
    expect(requiredRatio(18, false)).toBe(3);
    expect(requiredRatio(17.5, false)).toBe(4.5);
    expect(requiredRatio(14, true)).toBe(3);
    expect(requiredRatio(14, false)).toBe(4.5);
    expect(requiredRatio(undefined, true)).toBe(4.5);
  });

  it('lumMod/lumOff follow DrawingML (white at 85% luminance is D9D9D9)', () => {
    expect(applyLuminance([255, 255, 255], 85000, undefined)).toEqual([217, 217, 217]);
  });

  it('parseHex only accepts 6 hex digits', () => {
    expect(parseHex('auto')).toBeUndefined();
    expect(parseHex('#00FF00')).toEqual([0, 255, 0]);
  });
});

describe('input handling', () => {
  it('rejects non-zip input', () => {
    expect(() => checkOffice(strToU8('hello world, not a zip'))).toThrowError(OfficeA11yError);
    try {
      checkOffice(strToU8('hello world, not a zip'));
    } catch (e) {
      expect((e as OfficeA11yError).code).toBe('not-a-zip');
    }
  });

  it('reports OLE2 files (legacy .doc or encrypted OOXML) distinctly', () => {
    const ole = new Uint8Array(512);
    ole.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
    try {
      checkOffice(ole);
      expect.unreachable();
    } catch (e) {
      expect((e as OfficeA11yError).code).toBe('legacy-binary');
    }
  });

  it('rejects zips that are not Office packages', () => {
    const zip = zipSync({ 'hello.txt': strToU8('hi') });
    expect(() => checkOffice(zip)).toThrowError(/Content_Types/);
  });

  it('rejects binary XLSB workbooks with a clear message', () => {
    const base = buildDocx({
      description: '',
      format: 'docx',
      body: '',
      expect: { counts: {} },
      parts: {
        '[Content_Types].xml':
          '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/></Types>',
      },
    });
    expect(() => checkOffice(base)).toThrowError(/xlsb/);
  });

  it('fails loudly instead of silently skipping a malformed slide', () => {
    const bytes = buildPptx({
      description: '',
      format: 'pptx',
      slides: ['<p:sp>'],
      parts: { 'ppt/slides/slide1.xml': '<p:sld><broken></p:sld>' },
      expect: { counts: {} },
    });
    expect(() => checkOffice(bytes)).toThrowError(/slide1\.xml is not well-formed/);
  });

  it('accepts ArrayBuffer input', () => {
    const bytes = buildPptx({
      description: '',
      format: 'pptx',
      slides: [],
      expect: { counts: {} },
    });
    const copy = bytes.slice().buffer as ArrayBuffer;
    expect(checkOffice(copy).format).toBe('pptx');
  });

  it('detects the format from the content type, not from the file name', () => {
    const bytes = buildDocx({ description: '', format: 'docx', body: '', expect: { counts: {} } });
    expect(checkOffice(bytes, { fileName: 'wrong.pptx' }).format).toBe('docx');
  });

  it('honours only/disable and rejects unknown rule ids', () => {
    const bytes = buildDocx({
      description: '',
      format: 'docx',
      title: null,
      body: '<w:p><w:r><w:t>x</w:t></w:r></w:p>',
      expect: { counts: {} },
    });
    expect(checkOffice(bytes).findings.length).toBe(1);
    expect(checkOffice(bytes, { disable: ['document-title'] }).findings.length).toBe(0);
    expect(checkOffice(bytes, { only: ['document-language'] }).findings.length).toBe(0);
    expect(() => checkOffice(bytes, { only: ['nope'] })).toThrow(/Unknown rule/);
  });

  it('summary counts match findings and findings are sorted by severity', () => {
    const bytes = buildDocx({
      description: '',
      format: 'docx',
      title: 'Document1',
      body:
        '<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>H</w:t></w:r></w:p>' +
        '<w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="Picture 1"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>',
      expect: { counts: {} },
    });
    const r = checkOffice(bytes);
    expect(r.summary.total).toBe(r.findings.length);
    expect(r.summary.error + r.summary.warning + r.summary.review).toBe(r.summary.total);
    const order = { error: 0, warning: 1, review: 2 };
    for (let i = 1; i < r.findings.length; i++) {
      expect(order[r.findings[i]!.severity]).toBeGreaterThanOrEqual(
        order[r.findings[i - 1]!.severity],
      );
    }
  });
});

describe('rule catalogue', () => {
  it('maps every rule to WCAG success criteria and the EN 301 549 clause 10 numbers', () => {
    const rules = listRules();
    expect(rules.length).toBeGreaterThanOrEqual(20);
    for (const r of rules) {
      expect(r.wcag.length).toBeGreaterThan(0);
      expect(r.en301549).toEqual(r.wcag.map((s) => `10.${s}`));
      expect(r.helpUri).toMatch(/^https:\/\/www\.w3\.org\/WAI\/WCAG22\/Understanding\//);
    }
    expect(new Set(rules.map((r) => r.id)).size).toBe(rules.length);
  });

  it('keeps VERSION in sync with package.json', () => {
    const pkg = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8')) as {
      version: string;
    };
    expect(VERSION).toBe(pkg.version);
  });
});
