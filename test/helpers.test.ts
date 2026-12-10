import { describe, expect, it } from 'vitest';
import { strToU8, zipSync } from 'fflate';
import { formatText, sanitizeForTerminal } from '../src/format.js';
import { checkOffice } from '../src/index.js';
import { hyperlinkFieldTarget } from '../src/rules/common.js';
import { formatSections, isRedOnlyNegative } from '../src/rules/xlsx.js';

describe('terminal output sanitising', () => {
  it('escapes ESC, other C0/C1 controls and bidi overrides, keeps tab and newline', () => {
    expect(sanitizeForTerminal('a\u001b[31mb')).toBe('a\\u{1b}[31mb');
    expect(sanitizeForTerminal('x\u202ey\u2066z')).toBe('x\\u{202e}y\\u{2066}z');
    expect(sanitizeForTerminal('c\u0085d\re')).toBe('c\\u{85}d\\u{d}e');
    expect(sanitizeForTerminal('tab\there\nnext')).toBe('tab\there\nnext');
  });

  it('is applied to file names in the text report', () => {
    const out = formatText([{ file: 'evil\u001b]0;title\u0007.docx', error: 'boom' }]);
    expect(out).not.toContain('\u001b');
    expect(out).toContain('\\u{1b}');
  });
});

describe('Word HYPERLINK field instructions (ECMA-376 Part 1, 17.16)', () => {
  it('reads the URL and ignores switches with arguments', () => {
    expect(hyperlinkFieldTarget(' HYPERLINK "https://example.org/a" \\o "Tip" ')).toBe(
      'https://example.org/a',
    );
    expect(hyperlinkFieldTarget('HYPERLINK \\t "_blank" "https://example.org"')).toBe(
      'https://example.org',
    );
  });

  it('combines bookmark (\\l) targets and handles unquoted URLs', () => {
    expect(hyperlinkFieldTarget('HYPERLINK \\l "_Toc123"')).toBe('#_Toc123');
    expect(hyperlinkFieldTarget('HYPERLINK "doc.docx" \\l "part2"')).toBe('doc.docx#part2');
    expect(hyperlinkFieldTarget('HYPERLINK https://example.org')).toBe('https://example.org');
  });

  it('returns undefined for other fields and "" for an empty HYPERLINK', () => {
    expect(hyperlinkFieldTarget(' PAGEREF _Toc1 \\h ')).toBeUndefined();
    expect(hyperlinkFieldTarget('HYPERLINKS "x"')).toBeUndefined();
    expect(hyperlinkFieldTarget('HYPERLINK')).toBe('');
  });
});

describe('number format sections (ECMA-376 Part 1, clause 18.8)', () => {
  it('splits at ";" outside quotes and escapes', () => {
    expect(formatSections('0;[Red]0')).toEqual(['0', '[Red]0']);
    expect(formatSections('0" ; "0;\\;0')).toEqual(['0" ; "0', '\\;0']);
  });

  it('flags red-only negative sections', () => {
    expect(isRedOnlyNegative('#,##0.00;[Red]#,##0.00')).toBe(true);
    expect(isRedOnlyNegative('0_);[Red]0_)')).toBe(true);
    expect(isRedOnlyNegative('0;[RED]0;0')).toBe(true);
  });

  it('accepts sign, parentheses, literal text and single-section formats', () => {
    expect(isRedOnlyNegative('#,##0.00')).toBe(false);
    expect(isRedOnlyNegative('[Red]0')).toBe(false);
    expect(isRedOnlyNegative('0;[Red]-0')).toBe(false);
    expect(isRedOnlyNegative('0;[Red]\\-0')).toBe(false);
    expect(isRedOnlyNegative('#,##0_);[Red](#,##0)')).toBe(false);
    expect(isRedOnlyNegative('0;[Red]0" CR"')).toBe(false);
    expect(isRedOnlyNegative('0;[Blue]0')).toBe(false);
  });
});

describe('package structure errors', () => {
  it('reports a missing main part as corrupt', () => {
    const zip = zipSync({
      '[Content_Types].xml': strToU8(
        '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>',
      ),
      '_rels/.rels': strToU8(
        '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
      ),
    });
    expect(() => checkOffice(zip)).toThrowError(/main part .*missing/);
  });
});
