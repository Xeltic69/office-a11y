import type { Finding, Location, OfficeFormat, RuleInfo, Severity } from './types.js';

const WCAG_UNDERSTANDING: Record<string, string> = {
  '1.1.1': 'non-text-content',
  '1.2.1': 'audio-only-and-video-only-prerecorded',
  '1.2.2': 'captions-prerecorded',
  '1.2.3': 'audio-description-or-media-alternative-prerecorded',
  '1.3.1': 'info-and-relationships',
  '1.3.2': 'meaningful-sequence',
  '1.4.1': 'use-of-color',
  '1.4.3': 'contrast-minimum',
  '2.2.1': 'timing-adjustable',
  '2.4.2': 'page-titled',
  '2.4.4': 'link-purpose-in-context',
  '2.4.6': 'headings-and-labels',
  '3.1.1': 'language-of-page',
  '3.1.2': 'language-of-parts',
};

export function wcagHelpUri(sc: string): string {
  const slug = WCAG_UNDERSTANDING[sc];
  return slug
    ? `https://www.w3.org/WAI/WCAG22/Understanding/${slug}.html`
    : 'https://www.w3.org/TR/WCAG22/';
}

/** EN 301 549 V3.2.1 clause 10 mirrors WCAG 2.1 A/AA as clause 10.<principle>.<guideline>.<sc>. */
export function enClause(sc: string): string {
  return `10.${sc}`;
}

const BOTH: OfficeFormat[] = ['docx', 'pptx'];
const ALL: OfficeFormat[] = ['docx', 'pptx', 'xlsx'];
const XLSX: OfficeFormat[] = ['xlsx'];
const DOCX: OfficeFormat[] = ['docx'];
const PPTX: OfficeFormat[] = ['pptx'];

function rule(
  id: string,
  severity: Severity,
  appliesTo: OfficeFormat[],
  wcag: string[],
  title: string,
  description: string,
): RuleInfo {
  return {
    id,
    title,
    description,
    severity,
    appliesTo,
    wcag,
    en301549: wcag.map(enClause),
    helpUri: wcagHelpUri(wcag[0] as string),
  };
}

export const RULES: readonly RuleInfo[] = [
  rule(
    'document-title',
    'error',
    ALL,
    ['2.4.2'],
    'Document has a descriptive title',
    'The core property "title" (docProps/core.xml) is missing, empty or a generic placeholder such as "Document1".',
  ),
  rule(
    'document-language',
    'error',
    BOTH,
    ['3.1.1'],
    'Default language is set',
    'No default proofing language can be determined (DOCX: document defaults or Normal style; PPTX: no run carries a lang attribute).',
  ),
  rule(
    'language-of-parts',
    'review',
    BOTH,
    ['3.1.2'],
    'Review marked language changes',
    'A run declares a language different from the document default. Confirm that the declared tag matches the passage.',
  ),
  rule(
    'image-alt-missing',
    'error',
    ALL,
    ['1.1.1'],
    'Images and charts have alternative text',
    'A picture, chart, diagram or embedded object has no description and is not marked as decorative.',
  ),
  rule(
    'image-alt-quality',
    'warning',
    ALL,
    ['1.1.1'],
    'Alternative text is meaningful',
    'The alternative text looks like a file name, the default object name, a bare word such as "image", or auto-generated text that was never reviewed.',
  ),
  rule(
    'heading-order',
    'warning',
    DOCX,
    ['1.3.1', '2.4.6'],
    'Heading levels do not skip',
    'A heading level is skipped (for example Heading 1 followed directly by Heading 3), or the first heading is deeper than level 2.',
  ),
  rule(
    'heading-none',
    'warning',
    DOCX,
    ['1.3.1', '2.4.6'],
    'Long documents use headings',
    'The document has at least 500 words but no paragraph with a heading style or outline level.',
  ),
  rule(
    'heading-empty',
    'warning',
    DOCX,
    ['1.3.1', '2.4.6'],
    'Headings are not empty',
    'A paragraph with a heading style contains no text.',
  ),
  rule(
    'heading-fake',
    'review',
    DOCX,
    ['1.3.1'],
    'Bold text is not used as a heading',
    'A short, entirely bold and enlarged paragraph with a normal style may be a heading that is not marked up as one.',
  ),
  rule(
    'table-header',
    'error',
    ALL,
    ['1.3.1'],
    'Data tables have a header row',
    'A table with at least two rows does not mark its first row as a header row (DOCX: w:tblHeader, PPTX: tblPr firstRow); an Excel table has no header row or only generated column names.',
  ),
  rule(
    'table-merged-cells',
    'warning',
    ALL,
    ['1.3.1'],
    'Tables avoid merged or split cells',
    'Merged cells make table navigation with assistive technology harder.',
  ),
  rule(
    'link-text',
    'warning',
    ALL,
    ['2.4.4'],
    'Link text describes the target',
    'A hyperlink has no text, a non-descriptive text such as "click here", or only a raw URL.',
  ),
  rule(
    'link-text-duplicate',
    'warning',
    ALL,
    ['2.4.4'],
    'Identical link text points to one target',
    'Two links share the same text but point to different destinations.',
  ),
  rule(
    'color-contrast',
    'error',
    ALL,
    ['1.4.3'],
    'Text has sufficient contrast',
    'Explicit text and background colours give less than 4.5:1 (3:1 for large text). Only explicit solid colours are evaluated.',
  ),
  rule(
    'list-manual',
    'warning',
    DOCX,
    ['1.3.1'],
    'Lists use list formatting',
    'Consecutive paragraphs start with a typed bullet or number instead of using a real list.',
  ),
  rule(
    'blank-paragraphs',
    'review',
    DOCX,
    ['1.3.1'],
    'Empty paragraphs are not used for spacing',
    'Three or more consecutive empty paragraphs are announced as blank lines by screen readers.',
  ),
  rule(
    'floating-content',
    'review',
    DOCX,
    ['1.3.2'],
    'Floating objects and text boxes keep a meaningful order',
    'Anchored (floating) objects and text boxes are read at their anchor position, which may not match their visual position.',
  ),
  rule(
    'slide-title-missing',
    'warning',
    PPTX,
    ['2.4.2', '2.4.6'],
    'Every slide has a title',
    'A slide has no title placeholder, or its title placeholder is empty.',
  ),
  rule(
    'slide-title-duplicate',
    'review',
    PPTX,
    ['2.4.2', '2.4.6'],
    'Slide titles are unique',
    'Two or more slides share the same title.',
  ),
  rule(
    'reading-order',
    'review',
    PPTX,
    ['1.3.2'],
    'Reading order matches the visual order',
    'The stored shape order (which is the reading order) differs strongly from the top-to-bottom, left-to-right position, or the title is not the first shape.',
  ),
  rule(
    'media-alternatives',
    'review',
    PPTX,
    ['1.2.1', '1.2.2', '1.2.3'],
    'Audio and video need alternatives',
    'The slide contains audio or video. Captions, transcripts and audio description cannot be verified automatically.',
  ),
  rule(
    'auto-advance',
    'warning',
    PPTX,
    ['2.2.1'],
    'Slides do not advance on a timer',
    'A slide transition advances automatically after a time (p:transition advTm), which can be too fast to read.',
  ),
  rule(
    'sheet-name',
    'warning',
    XLSX,
    ['2.4.6'],
    'Sheet tabs have descriptive names',
    'A visible worksheet or chart sheet keeps a default name such as "Sheet1"; descriptive tab names help users navigate the workbook.',
  ),
  rule(
    'color-negative-numbers',
    'error',
    XLSX,
    ['1.4.1'],
    'Negative numbers are not shown by colour alone',
    'A number format shows negative values only in red, without a minus sign or parentheses, and at least one cell holds a negative value.',
  ),
];

const BY_ID = new Map(RULES.map((r) => [r.id, r]));

export function ruleInfo(id: string): RuleInfo {
  const r = BY_ID.get(id);
  if (!r) throw new Error(`Unknown rule: ${id}`);
  return r;
}

export function makeFinding(
  ruleId: string,
  message: string,
  location: Location,
  opts: { severity?: Severity; excerpt?: string } = {},
): Finding {
  const info = ruleInfo(ruleId);
  const f: Finding = {
    ruleId,
    severity: opts.severity ?? info.severity,
    message,
    wcag: [...info.wcag],
    en301549: [...info.en301549],
    location,
  };
  if (opts.excerpt) f.excerpt = truncate(opts.excerpt, 80);
  return f;
}

export function truncate(s: string, n: number): string {
  const t = s.replace(/\s+/g, ' ').trim();
  return t.length > n ? t.slice(0, n - 1) + '…' : t;
}
