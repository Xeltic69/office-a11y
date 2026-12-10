// Regenerates the sample files in examples/ (needs Node >= 22.18 or 24 for native TypeScript
// type stripping, because it re-uses the test package builder). The generated files are committed.
// Usage: npm run build && node scripts/make-examples.mjs
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { buildVector } from '../test/build.ts';
import { checkOffice, toSarif, VERSION } from '../dist/index.js';

const dir = new URL('../examples/', import.meta.url);
mkdirSync(new URL('output/', dir), { recursive: true });

const p = (t, s) =>
  `<w:p>${s ? `<w:pPr><w:pStyle w:val="${s}"/></w:pPr>` : ''}<w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const img = (name, descr) =>
  `<w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="${name}"${descr === null ? '' : ` descr="${descr}"`}/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
const cell = (t) => `<w:tc><w:tcPr/>${p(t)}</w:tc>`;
const row = (cs, header) =>
  `<w:tr>${header ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${cs.map(cell).join('')}</w:tr>`;
const table = (rows) =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>${rows.join('')}</w:tbl>`;
const link = (rid, t) =>
  `<w:p><w:hyperlink r:id="${rid}"><w:r><w:t>${t}</w:t></w:r></w:hyperlink></w:p>`;

const docs = {
  'report-good.docx': {
    description: 'Accessible sample report',
    format: 'docx',
    title: 'Quarterly sales report',
    body:
      p('Quarterly sales report', 'Heading1') +
      p('Sales doubled in the second quarter.') +
      p('Results', 'Heading2') +
      img('Picture 1', 'Bar chart: sales rose from 10 to 20 million between Q1 and Q2') +
      table([row(['Quarter', 'Sales'], true), row(['Q1', '10']), row(['Q2', '20'])]) +
      link('rId9', 'Read the sales methodology'),
    hyperlinks: { rId9: 'https://example.org/methodology' },
    expect: { counts: {} },
  },
  'report-bad.docx': {
    description: 'Sample report with typical problems',
    format: 'docx',
    title: 'Document1',
    body:
      p('Quarterly sales report', 'Heading1') +
      p('Sales doubled in the second quarter.') +
      p('Details', 'Heading3') +
      img('Picture 1', null) +
      img('Picture 2', 'IMG_2041.jpg') +
      table([row(['Quarter', 'Sales']), row(['Q1', '10']), row(['Q2', '20'])]) +
      link('rId9', 'click here') +
      '<w:p><w:r><w:rPr><w:color w:val="AAAAAA"/></w:rPr><w:t>Pale grey footnote</w:t></w:r></w:p>',
    hyperlinks: { rId9: 'https://example.org/methodology' },
    parts: {
      'word/styles.xml':
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style></w:styles>',
    },
    expect: { counts: {} },
  },
};

const sp = (id, name, text, ph, geom, rpr = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr>${ph ? `<p:ph type="${ph}"/>` : ''}</p:nvPr></p:nvSpPr><p:spPr>${geom ? `<a:xfrm><a:off x="${geom[0]}" y="${geom[1]}"/><a:ext cx="${geom[2]}" cy="${geom[3]}"/></a:xfrm>` : ''}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US">${rpr}</a:rPr><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`;
const pic = (id, name, descr) =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${name}"${descr === null ? '' : ` descr="${descr}"`}/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdImg"/></p:blipFill><p:spPr><a:xfrm><a:off x="457200" y="3000000"/><a:ext cx="3000000" cy="2000000"/></a:xfrm></p:spPr></p:pic>`;
const body = [457200, 1600200, 8229600, 800000];

const decks = {
  'slides-good.pptx': {
    description: 'Accessible sample deck',
    format: 'pptx',
    title: 'Product launch',
    slides: [
      sp(2, 'Title 1', 'Product launch', 'title') + sp(3, 'Body', 'Plan for 2027', null, body),
      sp(2, 'Title 1', 'Market size', 'title') +
        pic(4, 'Picture 3', 'Line chart: the market grows 30 percent per year'),
    ],
    expect: { counts: {} },
  },
  'slides-bad.pptx': {
    description: 'Sample deck with typical problems',
    format: 'pptx',
    title: null,
    slides: [
      sp(2, 'Title 1', 'Product launch', 'title'),
      sp(3, 'Text', 'Market size (no title placeholder)', null, body) + pic(4, 'Picture 3', null),
      sp(2, 'Title 1', 'Product launch', 'title') +
        sp(
          3,
          'Pale',
          'Hard to read',
          null,
          body,
          '<a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill>',
        ),
    ],
    expect: { counts: {} },
  },
};

// Workbooks: the good one is the clean golden vector; the bad one has no title, a default sheet
// name, red-only negative numbers, merged cells, low-contrast text and a picture without alt text.
const good = JSON.parse(
  readFileSync(new URL('../test-vectors/xlsx-clean.json', import.meta.url), 'utf8'),
);
const badSheet = good.sheets[0];
const books = {
  'budget-good.xlsx': good,
  'budget-bad.xlsx': {
    ...good,
    title: null,
    styles:
      '<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0;[Red]#,##0"/></numFmts>' +
      '<fonts count="2"><font><sz val="11"/></font><font><sz val="11"/><color rgb="FFAAAAAA"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border/></borders>' +
      '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0"/></cellXfs>',
    sheets: [
      {
        ...badSheet,
        name: 'Sheet1',
        content: badSheet.content
          .replace('<c r="B2"><v>-12</v></c>', '<c r="B2" s="1"><v>-12</v></c>')
          .replace('<c r="A2" t="inlineStr">', '<c r="A2" s="2" t="inlineStr">')
          .replace(
            '<hyperlinks>',
            '<mergeCells count="1"><mergeCell ref="A3:B3"/></mergeCells><hyperlinks>',
          ),
      },
    ],
    parts: {
      ...good.parts,
      'xl/drawings/drawing1.xml': good.parts['xl/drawings/drawing1.xml'].replace(
        / descr="[^"]*"/,
        '',
      ),
    },
  },
};

for (const [name, v] of Object.entries({ ...docs, ...decks, ...books })) {
  writeFileSync(new URL(name, dir), buildVector(v));
}

// Sample outputs for the README.
const bad = new URL('report-bad.docx', dir);
const report = checkOffice(new Uint8Array(readFileSync(bad)), {
  fileName: 'examples/report-bad.docx',
});
writeFileSync(new URL('output/report-bad.json', dir), JSON.stringify(report, null, 2) + '\n');
writeFileSync(
  new URL('output/report-bad.sarif', dir),
  JSON.stringify(toSarif([report], VERSION), null, 2) + '\n',
);
console.log('examples written');
