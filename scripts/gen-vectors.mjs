// Authoring helper: writes the JSON test vectors in test-vectors/ (the JSON files are the
// source of truth for ports; this script only makes them easier to write and review).
// Usage: node scripts/gen-vectors.mjs
import { mkdirSync, writeFileSync } from 'node:fs';

const out = new URL('../test-vectors/', import.meta.url);
mkdirSync(out, { recursive: true });
const vectors = {};
const add = (name, v) => {
  vectors[name] = v;
};

// ------------------------------------------------------------------ DOCX helpers
const p = (text, style) =>
  `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const h = (n, text) => p(text, `Heading${n}`);
const run = (text, rPr = '') =>
  `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (inner, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`;
const image = (name, descr, extra = '', holder = 'inline') =>
  `<w:r><w:drawing><wp:${holder}${holder === 'anchor' ? ' behindDoc="0" simplePos="0" relativeHeight="1" locked="0" layoutInCell="1" allowOverlap="1"' : ''}><wp:docPr id="1" name="${name}"${descr === null ? '' : ` descr="${descr}"`}>${extra}</wp:docPr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:${holder}></w:drawing></w:r>`;
const cell = (text, extra = '') => `<w:tc><w:tcPr>${extra}</w:tcPr>${p(text)}</w:tc>`;
const row = (cells, header = false) =>
  `<w:tr>${header ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${cells.join('')}</w:tr>`;
const table = (rows) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>${rows.join('')}</w:tbl>`;
const link = (rid, text) =>
  `<w:hyperlink r:id="${rid}"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>${text}</w:t></w:r></w:hyperlink>`;
const words = (n) => Array.from({ length: n }, (_, i) => `word${i}`).join(' ');

const expect = (counts, extra = {}) => ({ counts, ...extra });

add('docx-clean', {
  description: 'A well-formed accessible document produces no findings.',
  format: 'docx',
  body:
    h(1, 'Annual report') +
    p('Introduction text.') +
    h(2, 'Results') +
    para(image('Picture 1', 'Bar chart: sales doubled between 2023 and 2024')) +
    table([
      row([cell('Year'), cell('Sales')], true),
      row([cell('2023'), cell('10')]),
      row([cell('2024'), cell('20')]),
    ]) +
    para(link('rId9', 'Read the sales methodology')),
  hyperlinks: { rId9: 'https://example.org/method' },
  expect: expect({}),
});

add('docx-title-missing', {
  description: 'No dc:title in docProps/core.xml (WCAG 2.4.2, EN 301 549 10.2.4.2).',
  format: 'docx',
  title: null,
  body: h(1, 'Heading') + p('Text.'),
  expect: expect({ 'document-title': 1 }, { severity: { 'document-title': 'error' } }),
});

add('docx-title-generic', {
  description: 'Placeholder titles such as "Document1" are reported as warnings.',
  format: 'docx',
  title: 'Document1',
  body: h(1, 'Heading') + p('Text.'),
  expect: expect({ 'document-title': 1 }, { severity: { 'document-title': 'warning' } }),
});

add('docx-title-filename', {
  description: 'A file name used as title is reported.',
  format: 'docx',
  title: 'report_final_v3.docx',
  body: h(1, 'Heading'),
  expect: expect({ 'document-title': 1 }, { messageContains: { 'document-title': 'file name' } }),
});

add('docx-language-missing', {
  description: 'Neither docDefaults nor the Normal style carries a w:lang (WCAG 3.1.1).',
  format: 'docx',
  body: h(1, 'Heading') + p('Text.'),
  parts: {
    'word/styles.xml':
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>',
  },
  expect: expect({ 'document-language': 1 }),
});

add('docx-language-on-normal-style', {
  description: 'A language on the default paragraph style is accepted.',
  format: 'docx',
  body: h(1, 'Titel') + p('Text.'),
  parts: {
    'word/styles.xml':
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:lang w:val="de-DE"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>',
  },
  expect: expect({}),
});

add('docx-language-of-parts', {
  description:
    'Report a French run against the document default and ignore case-only differences and empty runs.',
  format: 'docx',
  body: '<w:p><w:r><w:rPr><w:lang w:val="EN-us"/></w:rPr><w:t>Same language</w:t></w:r><w:r><w:rPr><w:lang w:val="fr-FR"/></w:rPr><w:t>Bonjour tout le monde</w:t></w:r><w:r><w:rPr><w:lang w:val="fr-FR"/></w:rPr><w:t/></w:r></w:p>',
  expect: expect(
    { 'language-of-parts': 1 },
    {
      severity: { 'language-of-parts': 'review' },
      messageContains: { 'language-of-parts': 'fr-FR' },
    },
  ),
});

add('docx-language-of-parts-same', {
  description: 'A direct language matching the document default needs no review.',
  format: 'docx',
  body: '<w:p><w:r><w:rPr><w:lang w:val="EN-us"/></w:rPr><w:t>Same language</w:t></w:r></w:p>',
  expect: expect({}),
});

add('docx-image-no-alt', {
  description: 'Inline picture without descr (WCAG 1.1.1).',
  format: 'docx',
  body: h(1, 'T') + para(image('Picture 1', null)),
  expect: expect({ 'image-alt-missing': 1 }, { severity: { 'image-alt-missing': 'error' } }),
});

add('docx-image-empty-alt', {
  description: 'Empty descr without the decorative flag is still a failure.',
  format: 'docx',
  body: h(1, 'T') + para(image('Picture 1', '')),
  expect: expect({ 'image-alt-missing': 1 }),
});

add('docx-image-decorative', {
  description: 'Office "Mark as decorative" (adec:decorative) is accepted without alt text.',
  format: 'docx',
  body:
    h(1, 'T') +
    para(
      image(
        'Picture 1',
        '',
        '<a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative val="1"/></a:ext></a:extLst>',
      ),
    ),
  expect: expect({}),
});

add('docx-image-alt-filename', {
  description: 'Alt text that is a file name.',
  format: 'docx',
  body: h(1, 'T') + para(image('Picture 1', 'IMG_2041.jpg')),
  expect: expect({ 'image-alt-quality': 1 }),
});

add('docx-image-alt-default-name', {
  description: 'Alt text equal to the default object name.',
  format: 'docx',
  body: h(1, 'T') + para(image('Picture 3', 'Picture 3')),
  expect: expect({ 'image-alt-quality': 1 }),
});

add('docx-image-alt-autogenerated', {
  description: 'Office auto alt text that was never reviewed.',
  format: 'docx',
  body:
    h(1, 'T') +
    para(
      image(
        'Picture 1',
        'A picture containing text, screenshot Description automatically generated',
      ),
    ),
  expect: expect({ 'image-alt-quality': 1 }),
});

add('docx-image-fallback-counted-once', {
  description:
    'Content in mc:Fallback is the same object as in mc:Choice and must not be counted twice.',
  format: 'docx',
  body:
    h(1, 'T') +
    '<w:p><mc:AlternateContent><mc:Choice Requires="wps">' +
    image('Picture 1', null) +
    '</mc:Choice><mc:Fallback><w:pict><v:shape id="s1"><v:imagedata r:id="rIdImg"/></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:p>',
  expect: expect({ 'image-alt-missing': 1 }),
});

add('docx-image-legacy-vml', {
  description: 'Legacy VML picture without alt attribute.',
  format: 'docx',
  body:
    h(1, 'T') +
    '<w:p><w:r><w:pict><v:shape id="s1" type="#_x0000_t75"><v:imagedata r:id="rIdImg"/></v:shape></w:pict></w:r></w:p>',
  expect: expect({ 'image-alt-missing': 1 }),
});

add('docx-image-in-header', {
  description: 'Pictures in headers are checked too.',
  format: 'docx',
  body: h(1, 'T') + p('Text.'),
  parts: {
    'word/header1.xml':
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      para(image('Logo', null)) +
      '</w:hdr>',
    'word/_rels/document.xml.rels':
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>',
  },
  expect: expect({ 'image-alt-missing': 1 }),
});

add('docx-heading-skip', {
  description: 'Heading 1 followed directly by Heading 3.',
  format: 'docx',
  body: h(1, 'One') + p('x') + h(3, 'Three') + p('y'),
  expect: expect({ 'heading-order': 1 }, { severity: { 'heading-order': 'warning' } }),
});

add('docx-heading-first-deep', {
  description: 'First heading is level 3: reported for review only.',
  format: 'docx',
  body: h(3, 'Deep start') + p('x'),
  expect: expect({ 'heading-order': 1 }, { severity: { 'heading-order': 'review' } }),
});

add('docx-heading-going-up-is-fine', {
  description: 'Going from level 3 back to level 1 or 2 is allowed.',
  format: 'docx',
  body: h(1, 'A') + h(2, 'B') + h(3, 'C') + h(1, 'D') + h(2, 'E'),
  expect: expect({}),
});

add('docx-heading-outline-level', {
  description: 'A direct w:outlineLvl makes a paragraph a heading even with the Normal style.',
  format: 'docx',
  body: h(1, 'One') + para(run('Jump'), '<w:outlineLvl w:val="3"/>') + p('Body'),
  expect: expect({ 'heading-order': 1 }),
});

add('docx-heading-none-long', {
  description: 'About 600 words and no heading.',
  format: 'docx',
  body: p(words(600)),
  expect: expect({ 'heading-none': 1 }),
});

add('docx-heading-none-short-ok', {
  description: 'Short documents do not need headings.',
  format: 'docx',
  body: p(words(120)),
  expect: expect({}),
});

add('docx-heading-empty', {
  description: 'Heading paragraph without text.',
  format: 'docx',
  body: h(1, 'Title') + '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr></w:p>' + p('x'),
  expect: expect({ 'heading-empty': 1 }),
});

add('docx-heading-fake', {
  description: 'Short, bold, 16 pt paragraph with the Normal style.',
  format: 'docx',
  body: h(1, 'Real') + para(run('Fake heading', '<w:b/><w:sz w:val="32"/>')) + p('Body text.'),
  expect: expect({ 'heading-fake': 1 }, { severity: { 'heading-fake': 'review' } }),
});

add('docx-table-no-header', {
  description: 'Two-row, two-column table without a header row.',
  format: 'docx',
  body: h(1, 'T') + table([row([cell('A'), cell('B')]), row([cell('1'), cell('2')])]),
  expect: expect({ 'table-header': 1 }, { severity: { 'table-header': 'error' } }),
});

add('docx-table-layout-single-row-ok', {
  description: 'Single-row tables are treated as layout tables.',
  format: 'docx',
  body: h(1, 'T') + table([row([cell('A'), cell('B')])]),
  expect: expect({}),
});

add('docx-table-merged', {
  description: 'Merged cells (gridSpan and vMerge).',
  format: 'docx',
  body:
    h(1, 'T') +
    table([
      row([cell('Head'), cell('Head2')], true),
      row([cell('A', '<w:gridSpan w:val="2"/>')]),
      row([cell('B', '<w:vMerge w:val="restart"/>'), cell('C')]),
    ]),
  expect: expect({ 'table-merged-cells': 1 }),
});

add('docx-link-generic', {
  description: '"click here" link text.',
  format: 'docx',
  body: h(1, 'T') + para(link('rId9', 'click here')),
  hyperlinks: { rId9: 'https://example.org/a' },
  expect: expect({ 'link-text': 1 }),
});

add('docx-link-url-text', {
  description: 'Raw URL as link text is a review item.',
  format: 'docx',
  body: h(1, 'T') + para(link('rId9', 'https://example.org/a')),
  hyperlinks: { rId9: 'https://example.org/a' },
  expect: expect({ 'link-text': 1 }, { severity: { 'link-text': 'review' } }),
});

add('docx-link-empty', {
  description: 'Hyperlink without any text.',
  format: 'docx',
  body: h(1, 'T') + '<w:p><w:hyperlink r:id="rId9"/></w:p>',
  hyperlinks: { rId9: 'https://example.org/a' },
  expect: expect({ 'link-text': 1 }, { severity: { 'link-text': 'error' } }),
});

add('docx-link-duplicate-text', {
  description: 'Same text, different targets.',
  format: 'docx',
  body:
    h(1, 'T') + para(link('rId9', 'Annual report') + run(' and ') + link('rId10', 'Annual report')),
  hyperlinks: { rId9: 'https://example.org/2023', rId10: 'https://example.org/2024' },
  expect: expect({ 'link-text-duplicate': 1 }),
});

add('docx-link-same-text-same-target-ok', {
  description: 'Same text and same target is fine.',
  format: 'docx',
  body:
    h(1, 'T') + para(link('rId9', 'Annual report') + run(' and ') + link('rId10', 'Annual report')),
  hyperlinks: { rId9: 'https://example.org/2023', rId10: 'https://example.org/2023/' },
  expect: expect({}),
});

add('docx-contrast-low', {
  description: 'Light grey text (AAAAAA, 2.32:1) on the default white page.',
  format: 'docx',
  body: h(1, 'T') + para(run('Pale text', '<w:color w:val="AAAAAA"/>')),
  expect: expect({ 'color-contrast': 1 }, { messageContains: { 'color-contrast': '2.32:1' } }),
});

add('docx-contrast-large-text-ok', {
  description: '20 pt text at 3.03:1 passes the large-text threshold of 3:1.',
  format: 'docx',
  body: h(1, 'T') + para(run('Big', '<w:color w:val="949494"/><w:sz w:val="40"/>')),
  expect: expect({}),
});

add('docx-contrast-highlight', {
  description: 'White text on yellow highlight.',
  format: 'docx',
  body:
    h(1, 'T') + para(run('Hard to read', '<w:color w:val="FFFFFF"/><w:highlight w:val="yellow"/>')),
  expect: expect({ 'color-contrast': 1 }),
});

add('docx-contrast-cell-shading-ok', {
  description: 'White text on a dark table cell shading passes.',
  format: 'docx',
  body:
    h(1, 'T') +
    table([
      row(
        [
          `<w:tc><w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="1F3864"/></w:tcPr>${para(run('Head', '<w:color w:val="FFFFFF"/>'))}</w:tc>`,
          cell('B'),
        ],
        true,
      ),
      row([cell('1'), cell('2')]),
    ]),
  expect: expect({}),
});

add('docx-list-manual', {
  description: 'Typed bullets instead of a list.',
  format: 'docx',
  body: h(1, 'T') + p('• first') + p('• second') + p('• third') + p('Normal'),
  expect: expect({ 'list-manual': 1 }),
});

add('docx-list-real-ok', {
  description: 'Paragraphs with a list style are real lists.',
  format: 'docx',
  body: h(1, 'T') + p('first', 'ListBullet') + p('second', 'ListBullet'),
  expect: expect({}),
});

add('docx-blank-paragraphs', {
  description: 'Four empty paragraphs in a row.',
  format: 'docx',
  body: h(1, 'T') + p('a') + '<w:p/><w:p/><w:p/><w:p/>' + p('b'),
  expect: expect({ 'blank-paragraphs': 1 }),
});

add('docx-floating-picture', {
  description: 'Anchored picture with alt text: only the reading-order review item.',
  format: 'docx',
  body: h(1, 'T') + para(image('Picture 1', 'A diagram of the process', '', 'anchor')),
  expect: expect({ 'floating-content': 1 }, { severity: { 'floating-content': 'review' } }),
});

// ------------------------------------------------------------------ PPTX helpers
const sp = (id, name, text, opts = {}) => {
  const ph = opts.ph ? `<p:nvPr><p:ph type="${opts.ph}"/></p:nvPr>` : '<p:nvPr/>';
  const xfrm =
    opts.x === undefined
      ? ''
      : `<a:xfrm><a:off x="${opts.x}" y="${opts.y}"/><a:ext cx="${opts.w}" cy="${opts.h}"/></a:xfrm>`;
  const fill = opts.fill ? `<a:solidFill><a:srgbClr val="${opts.fill}"/></a:solidFill>` : '';
  const rpr = `<a:rPr lang="en-US"${opts.sz ? ` sz="${opts.sz}"` : ''}${opts.b ? ' b="1"' : ''}>${opts.color ? `<a:solidFill>${opts.color.includes('<') ? opts.color : `<a:srgbClr val="${opts.color}"/>`}</a:solidFill>` : ''}${opts.hlink ? `<a:hlinkClick r:id="${opts.hlink}"/>` : ''}</a:rPr>`;
  const runs = opts.runs ?? (text === '' ? '' : `<a:r>${rpr}<a:t>${text}</a:t></a:r>`);
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/>${ph}</p:nvSpPr><p:spPr>${xfrm}${fill}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p>${runs}</a:p></p:txBody></p:sp>`;
};
const title = (text, id = 2) => sp(id, `Title ${id - 1}`, text, { ph: 'title' });
const pic = (id, name, descr, extra = '', geom = {}) =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${name}"${descr === null ? '' : ` descr="${descr}"`}>${extra}</p:cNvPr><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdImg"/></p:blipFill><p:spPr><a:xfrm><a:off x="${geom.x ?? 0}" y="${geom.y ?? 0}"/><a:ext cx="${geom.w ?? 914400}" cy="${geom.h ?? 914400}"/></a:xfrm></p:spPr></p:pic>`;
const frame = (id, name, uri, inner, descr) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${name}"${descr === undefined ? '' : ` descr="${descr}"`}/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="1500000"/><a:ext cx="4000000" cy="2000000"/></p:xfrm><a:graphic><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic></p:graphicFrame>`;
const tc = (text, attrs = '') =>
  `<a:tc${attrs}><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`;
const tbl = (firstRow, rows) =>
  frame(
    5,
    'Table 4',
    'http://schemas.openxmlformats.org/drawingml/2006/table',
    `<a:tbl><a:tblPr${firstRow ? ' firstRow="1"' : ''}/><a:tblGrid><a:gridCol w="2000000"/><a:gridCol w="2000000"/></a:tblGrid>${rows.map((r) => `<a:tr h="370840">${r.join('')}</a:tr>`).join('')}</a:tbl>`,
  );
const okSlide =
  title('Overview') +
  sp(3, 'Content', 'Body text', { x: 457200, y: 1600200, w: 8229600, h: 1000000 });

add('pptx-clean', {
  description: 'Accessible presentation: titles, alt text, header row, descriptive links.',
  format: 'pptx',
  slides: [
    title('Welcome') + sp(3, 'Body', 'Hello', { x: 457200, y: 1600200, w: 8229600, h: 800000 }),
    title('Results') +
      pic(4, 'Picture 3', 'Line chart: users grew 30 percent in 2024', '', {
        x: 457200,
        y: 1600200,
      }) +
      tbl(true, [
        [tc('Year'), tc('Users')],
        [tc('2024'), tc('130')],
      ]) +
      sp(6, 'Link', 'Read the methodology', {
        x: 457200,
        y: 5000000,
        w: 4000000,
        h: 400000,
        hlink: 'rId9',
      }),
  ],
  slideHyperlinks: [{}, { rId9: 'https://example.org/method' }],
  expect: expect({}),
});

add('pptx-title-missing', {
  description: 'Presentation without document title.',
  format: 'pptx',
  title: null,
  slides: [okSlide],
  expect: expect({ 'document-title': 1 }),
});

add('pptx-language-missing', {
  description: 'No run carries a lang attribute.',
  format: 'pptx',
  slides: [
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr/><a:t>Hello</a:t></a:r></a:p></p:txBody></p:sp>',
  ],
  expect: expect({ 'document-language': 1 }),
});

add('pptx-slide-title-missing', {
  description: 'Second slide has no title placeholder.',
  format: 'pptx',
  slides: [
    okSlide,
    sp(3, 'Content', 'Only text', { x: 457200, y: 1600200, w: 8229600, h: 1000000 }),
  ],
  expect: expect({ 'slide-title-missing': 1 }),
});

add('pptx-slide-title-empty', {
  description: 'Title placeholder without text.',
  format: 'pptx',
  slides: [
    okSlide,
    title('') + sp(3, 'Content', 'Text', { x: 457200, y: 1600200, w: 8229600, h: 1000000 }),
  ],
  expect: expect({ 'slide-title-missing': 1 }),
});

add('pptx-slide-title-duplicate', {
  description: 'Two slides share a title (review).',
  format: 'pptx',
  slides: [okSlide, okSlide],
  expect: expect(
    { 'slide-title-duplicate': 1 },
    { severity: { 'slide-title-duplicate': 'review' } },
  ),
});

add('pptx-language-of-parts', {
  description: 'A slide run differs from the explicit presentation language.',
  format: 'pptx',
  presentationLanguage: 'en-US',
  slides: [
    okSlide +
      sp(4, 'Example', 'Bonjour tout le monde', { x: 457200, y: 3800000 }).replace(
        'lang="en-US"',
        'lang="fr-FR"',
      ),
  ],
  expect: expect(
    { 'language-of-parts': 1 },
    {
      severity: { 'language-of-parts': 'review' },
      messageContains: { 'language-of-parts': 'fr-FR' },
    },
  ),
});

add('pptx-language-of-parts-same', {
  description: 'Slide runs use the presentation language with different capitalization.',
  format: 'pptx',
  presentationLanguage: 'EN-us',
  slides: [okSlide],
  expect: expect({}),
});

add('pptx-picture-no-alt', {
  description: 'Picture without descr.',
  format: 'pptx',
  slides: [okSlide + pic(4, 'Picture 3', null, '', { x: 457200, y: 3000000 })],
  expect: expect({ 'image-alt-missing': 1 }),
});

add('pptx-picture-decorative', {
  description: 'Picture marked as decorative needs no alt text.',
  format: 'pptx',
  slides: [
    okSlide +
      pic(
        4,
        'Picture 3',
        '',
        '<a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}"><adec:decorative val="1"/></a:ext></a:extLst>',
        { x: 457200, y: 3000000 },
      ),
  ],
  expect: expect({}),
});

add('pptx-picture-alt-default-name', {
  description: 'Alt text identical to the default shape name.',
  format: 'pptx',
  slides: [okSlide + pic(4, 'Picture 3', 'Picture 3', '', { x: 457200, y: 3000000 })],
  expect: expect({ 'image-alt-quality': 1 }),
});

add('pptx-chart-no-alt', {
  description: 'Chart graphic frame without alt text.',
  format: 'pptx',
  slides: [
    okSlide +
      frame(
        7,
        'Chart 6',
        'http://schemas.openxmlformats.org/drawingml/2006/chart',
        '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdC"/>',
      ),
  ],
  expect: expect({ 'image-alt-missing': 1 }),
});

add('pptx-table-no-header', {
  description: 'Table without Header Row flag.',
  format: 'pptx',
  slides: [
    okSlide +
      tbl(false, [
        [tc('A'), tc('B')],
        [tc('1'), tc('2')],
      ]),
  ],
  expect: expect({ 'table-header': 1 }),
});

add('pptx-table-merged', {
  description: 'Table with a merged cell.',
  format: 'pptx',
  slides: [
    okSlide +
      tbl(true, [
        [tc('A'), tc('B')],
        [tc('wide', ' gridSpan="2"'), tc('', ' hMerge="1"')],
      ]),
  ],
  expect: expect({ 'table-merged-cells': 1 }),
});

add('pptx-link-generic', {
  description: '"here" link text.',
  format: 'pptx',
  slides: [
    okSlide +
      sp(6, 'Link', 'here', { x: 457200, y: 5000000, w: 2000000, h: 400000, hlink: 'rId9' }),
  ],
  slideHyperlinks: [{ rId9: 'https://example.org/a' }],
  expect: expect({ 'link-text': 1 }),
});

add('pptx-link-duplicate-text', {
  description: 'Same text, different targets on two slides.',
  format: 'pptx',
  slides: [
    okSlide +
      sp(6, 'Link', 'Annual report', {
        x: 457200,
        y: 5000000,
        w: 2000000,
        h: 400000,
        hlink: 'rId9',
      }),
    title('Other') +
      sp(6, 'Link', 'Annual report', {
        x: 457200,
        y: 5000000,
        w: 2000000,
        h: 400000,
        hlink: 'rId9',
      }),
  ],
  slideHyperlinks: [{ rId9: 'https://example.org/a.pdf' }, { rId9: 'https://example.org/b.pdf' }],
  expect: expect({ 'link-text-duplicate': 1 }),
});

add('pptx-reading-order-title-last', {
  description: 'The title is the last shape in the stored order.',
  format: 'pptx',
  slides: [
    sp(3, 'Content', 'Body', { x: 457200, y: 1600200, w: 8229600, h: 1000000 }) +
      title('Late title'),
  ],
  expect: expect({ 'reading-order': 1 }),
});

add('pptx-reading-order-visual-mismatch', {
  description: 'Stored bottom-to-top although the visual order is top-to-bottom.',
  format: 'pptx',
  slides: [
    title('Order') +
      sp(3, 'Bottom', 'third', { x: 457200, y: 5000000, w: 4000000, h: 600000 }) +
      sp(4, 'Middle', 'second', { x: 457200, y: 3500000, w: 4000000, h: 600000 }) +
      sp(5, 'Top', 'first', { x: 457200, y: 1700000, w: 4000000, h: 600000 }),
  ],
  expect: expect({ 'reading-order': 1 }, { severity: { 'reading-order': 'review' } }),
});

add('pptx-reading-order-ok', {
  description: 'Stored order equals the visual order.',
  format: 'pptx',
  slides: [
    title('Order') +
      sp(3, 'Top', 'first', { x: 457200, y: 1700000, w: 4000000, h: 600000 }) +
      sp(4, 'Middle', 'second', { x: 457200, y: 3500000, w: 4000000, h: 600000 }) +
      sp(5, 'Bottom', 'third', { x: 457200, y: 5000000, w: 4000000, h: 600000 }),
  ],
  expect: expect({}),
});

add('pptx-contrast-low', {
  description: 'Light grey text (BFBFBF, 1.8:1) on the default white background.',
  format: 'pptx',
  slides: [
    title('Contrast') +
      sp(3, 'Grey', 'Pale', { x: 457200, y: 1700000, w: 4000000, h: 600000, color: 'BFBFBF' }),
  ],
  expect: expect({ 'color-contrast': 1 }),
});

add('pptx-contrast-large-ok', {
  description: '24 pt text at 3.03:1 passes the large-text threshold.',
  format: 'pptx',
  slides: [
    title('Contrast') +
      sp(3, 'Big', 'Big text', {
        x: 457200,
        y: 1700000,
        w: 4000000,
        h: 600000,
        color: '949494',
        sz: 2400,
      }),
  ],
  expect: expect({}),
});

add('pptx-contrast-theme-colour', {
  description: 'Theme colour bg1 (white) on a white slide, via clrMap and theme.',
  format: 'pptx',
  slides: [
    title('Contrast') +
      sp(3, 'White', 'Invisible', {
        x: 457200,
        y: 1700000,
        w: 4000000,
        h: 600000,
        color: '<a:schemeClr val="bg1"/>',
      }),
  ],
  expect: expect({ 'color-contrast': 1 }),
});

add('pptx-contrast-shape-fill', {
  description: 'White text on a dark shape fill passes; white on yellow fails.',
  format: 'pptx',
  slides: [
    title('Contrast') +
      sp(3, 'Dark', 'Readable', {
        x: 457200,
        y: 1700000,
        w: 4000000,
        h: 600000,
        color: 'FFFFFF',
        fill: '1F3864',
      }) +
      sp(4, 'Yellow', 'Hard', {
        x: 457200,
        y: 3000000,
        w: 4000000,
        h: 600000,
        color: 'FFFFFF',
        fill: 'FFFF00',
      }),
  ],
  expect: expect({ 'color-contrast': 1 }),
});

add('pptx-contrast-over-picture-not-evaluated', {
  description: 'Text over a picture cannot be evaluated: no finding (documented limitation).',
  format: 'pptx',
  slides: [
    title('Photo') +
      pic(4, 'Picture 3', 'Photo of a mountain at night', '', {
        x: 0,
        y: 1500000,
        w: 9144000,
        h: 4000000,
      }) +
      sp(3, 'Caption', 'Night sky', {
        x: 457200,
        y: 1700000,
        w: 4000000,
        h: 600000,
        color: 'FFFFFF',
      }),
  ],
  expect: expect({}),
});

add('pptx-auto-advance', {
  description: 'Slide advances after 5 seconds.',
  format: 'pptx',
  slides: [okSlide],
  slideExtras: ['<p:transition spd="med" advTm="5000"/>'],
  expect: expect({ 'auto-advance': 1 }),
});

add('pptx-media', {
  description: 'Video object: captions cannot be checked automatically (review).',
  format: 'pptx',
  slides: [
    okSlide +
      '<p:pic><p:nvPicPr><p:cNvPr id="9" name="Video 8" descr="Product demo video"/><p:cNvPicPr/><p:nvPr><a:videoFile r:link="rIdV"/></p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="rIdImg"/></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="3000000"/><a:ext cx="2000000" cy="1500000"/></a:xfrm></p:spPr></p:pic>',
  ],
  expect: expect({ 'media-alternatives': 1 }, { severity: { 'media-alternatives': 'review' } }),
});

for (const [name, v] of Object.entries(vectors)) {
  writeFileSync(new URL(`${name}.json`, out), JSON.stringify(v, null, 2) + '\n');
}
console.log(`wrote ${Object.keys(vectors).length} vectors`);
