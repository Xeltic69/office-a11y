/**
 * Builds minimal DOCX/PPTX/XLSX packages from the JSON test vectors in test-vectors/.
 * The vector format is documented in test-vectors/README.md so that ports can reuse the data.
 */
import { strToU8, zipSync } from 'fflate';

export interface Vector {
  description: string;
  format: 'docx' | 'pptx' | 'xlsx';
  /** DOCX: inner XML of w:body. */
  body?: string;
  /** PPTX: shape XML placed inside p:spTree, one string per slide. */
  slides?: string[];
  /** Optional extra attributes/XML placed in each slide root before spTree (e.g. transition). */
  slideExtras?: Array<string | null>;
  /** Replace or add whole parts (full XML text); a null value removes a default part. */
  parts?: Record<string, string | null>;
  /** Document title written to docProps/core.xml; null omits the title element. */
  title?: string | null;
  /** External hyperlink targets by relationship id (main document, or per slide for PPTX). */
  hyperlinks?: Record<string, string>;
  slideHyperlinks?: Array<Record<string, string>>;
  /** XLSX: worksheets in workbook order; `content` is the inner XML of x:worksheet. */
  sheets?: Array<{
    name: string;
    content: string;
    state?: string;
    /** "chartsheet" builds a chart sheet (content = inner XML of x:chartsheet). */
    kind?: 'worksheet' | 'chartsheet';
    /** Relationships of the sheet part; `type` is the last segment, e.g. "hyperlink". */
    rels?: Array<{ id: string; type: string; target: string; external?: boolean }>;
  }>;
  /** XLSX: shared string table, one entry per si element (inner XML or plain text). */
  sharedStrings?: string[];
  /** XLSX: inner XML of x:styleSheet replacing the default styles. */
  styles?: string;
  expect: {
    /** Exact number of findings per rule id. Rules not listed must have zero findings. */
    counts: Record<string, number>;
    /** Optional severity expectations by rule id (all findings of the rule must match). */
    severity?: Record<string, string>;
    /** Optional: substrings that must appear in the messages of the given rule. */
    messageContains?: Record<string, string>;
  };
}

const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const DOCX_NS = `xmlns:w="${NS_W}" xmlns:r="${NS_R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative"`;
const PPTX_NS = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${NS_R}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:adec="http://schemas.microsoft.com/office/drawing/2017/decorative"`;

function rels(
  items: Array<{ id: string; type: string; target: string; external?: boolean }>,
): string {
  return (
    XML +
    `<Relationships xmlns="${PKG_REL}">` +
    items
      .map(
        (i) =>
          `<Relationship Id="${i.id}" Type="${i.type}" Target="${i.target.replace(/&/g, '&amp;')}"${i.external ? ' TargetMode="External"' : ''}/>`,
      )
      .join('') +
    '</Relationships>'
  );
}

function core(title: string | null | undefined): string {
  const t = title === undefined ? 'Accessible test document' : title;
  return (
    XML +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">' +
    (t === null ? '' : `<dc:title>${t}</dc:title>`) +
    '</cp:coreProperties>'
  );
}

const DEFAULT_STYLES =
  XML +
  `<w:styles xmlns:w="${NS_W}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="22"/><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault></w:docDefaults>` +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/></w:style>' +
  [1, 2, 3, 4]
    .map(
      (n) =>
        `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:pPr><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:sz w:val="${36 - n * 4}"/></w:rPr></w:style>`,
    )
    .join('') +
  '<w:style w:type="paragraph" w:styleId="ListBullet"><w:name w:val="List Bullet"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>' +
  '</w:styles>';

export function buildDocx(v: Vector): Uint8Array {
  const parts = new Map<string, string>();
  const hyper = Object.entries(v.hyperlinks ?? {}).map(([id, target]) => ({
    id,
    type: `${REL}/hyperlink`,
    target,
    external: true,
  }));
  parts.set(
    '[Content_Types].xml',
    XML +
      `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>',
  );
  parts.set(
    '_rels/.rels',
    rels([
      { id: 'rId1', type: `${REL}/officeDocument`, target: 'word/document.xml' },
      { id: 'rId2', type: `${PKG_REL}/metadata/core-properties`, target: 'docProps/core.xml' },
    ]),
  );
  parts.set(
    'word/_rels/document.xml.rels',
    rels([{ id: 'rIdStyles', type: `${REL}/styles`, target: 'styles.xml' }, ...hyper]),
  );
  parts.set('word/styles.xml', DEFAULT_STYLES);
  parts.set('docProps/core.xml', core(v.title));
  parts.set(
    'word/document.xml',
    `${XML}<w:document ${DOCX_NS}><w:body>${v.body ?? ''}</w:body></w:document>`,
  );
  return finish(parts, v);
}

const THEME = `${XML}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test"><a:themeElements><a:clrScheme name="Test"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fmtScheme name="Test"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:gradFill><a:gsLst/></a:gradFill><a:gradFill><a:gsLst/></a:gradFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;

const MASTER = `${XML}<p:sldMaster ${PPTX_NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:sldMaster>`;

const LAYOUT = `${XML}<p:sldLayout ${PPTX_NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Title Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="228600"/><a:ext cx="8229600" cy="914400"/></a:xfrm></p:spPr></p:sp></p:spTree></p:cSld></p:sldLayout>`;

export function buildPptx(v: Vector): Uint8Array {
  const slides = v.slides ?? [];
  const parts = new Map<string, string>();
  parts.set(
    '[Content_Types].xml',
    XML +
      `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>' +
      '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>' +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>',
  );
  parts.set(
    '_rels/.rels',
    rels([
      { id: 'rId1', type: `${REL}/officeDocument`, target: 'ppt/presentation.xml' },
      { id: 'rId2', type: `${PKG_REL}/metadata/core-properties`, target: 'docProps/core.xml' },
    ]),
  );
  parts.set('docProps/core.xml', core(v.title));
  parts.set(
    'ppt/presentation.xml',
    `${XML}<p:presentation ${PPTX_NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdM"/></p:sldMasterIdLst><p:sldIdLst>${slides
      .map((_, i) => `<p:sldId id="${256 + i}" r:id="rIdS${i + 1}"/>`)
      .join('')}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>`,
  );
  parts.set(
    'ppt/_rels/presentation.xml.rels',
    rels([
      { id: 'rIdM', type: `${REL}/slideMaster`, target: 'slideMasters/slideMaster1.xml' },
      ...slides.map((_, i) => ({
        id: `rIdS${i + 1}`,
        type: `${REL}/slide`,
        target: `slides/slide${i + 1}.xml`,
      })),
    ]),
  );
  parts.set('ppt/slideMasters/slideMaster1.xml', MASTER);
  parts.set(
    'ppt/slideMasters/_rels/slideMaster1.xml.rels',
    rels([{ id: 'rId1', type: `${REL}/theme`, target: '../theme/theme1.xml' }]),
  );
  parts.set('ppt/theme/theme1.xml', THEME);
  parts.set('ppt/slideLayouts/slideLayout1.xml', LAYOUT);
  parts.set(
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
    rels([{ id: 'rId1', type: `${REL}/slideMaster`, target: '../slideMasters/slideMaster1.xml' }]),
  );
  slides.forEach((shapes, i) => {
    const extra = v.slideExtras?.[i] ?? '';
    parts.set(
      `ppt/slides/slide${i + 1}.xml`,
      `${XML}<p:sld ${PPTX_NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes}</p:spTree></p:cSld>${extra}</p:sld>`,
    );
    const hyper = Object.entries(v.slideHyperlinks?.[i] ?? {}).map(([id, target]) => ({
      id,
      type: `${REL}/hyperlink`,
      target,
      external: true,
    }));
    parts.set(
      `ppt/slides/_rels/slide${i + 1}.xml.rels`,
      rels([
        { id: 'rIdL', type: `${REL}/slideLayout`, target: '../slideLayouts/slideLayout1.xml' },
        ...hyper,
      ]),
    );
  });
  return finish(parts, v);
}

const NS_X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const XLSX_NS = `xmlns="${NS_X}" xmlns:r="${NS_R}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"`;
const DEFAULT_XLSX_STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>';

export function buildXlsx(v: Vector): Uint8Array {
  const sheets = v.sheets ?? [];
  const parts = new Map<string, string>();
  parts.set(
    '[Content_Types].xml',
    XML +
      `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>',
  );
  parts.set(
    '_rels/.rels',
    rels([
      { id: 'rId1', type: `${REL}/officeDocument`, target: 'xl/workbook.xml' },
      { id: 'rId2', type: `${PKG_REL}/metadata/core-properties`, target: 'docProps/core.xml' },
    ]),
  );
  parts.set('docProps/core.xml', core(v.title));
  parts.set(
    'xl/workbook.xml',
    `${XML}<workbook ${XLSX_NS}><sheets>${sheets
      .map(
        (s, i) =>
          `<sheet name="${s.name}" sheetId="${i + 1}"${s.state ? ` state="${s.state}"` : ''} r:id="rIdS${i + 1}"/>`,
      )
      .join('')}</sheets></workbook>`,
  );
  const sheetPart = (s: { kind?: string }, i: number): string =>
    s.kind === 'chartsheet' ? `chartsheets/sheet${i + 1}.xml` : `worksheets/sheet${i + 1}.xml`;
  parts.set(
    'xl/_rels/workbook.xml.rels',
    rels([
      { id: 'rIdStyles', type: `${REL}/styles`, target: 'styles.xml' },
      { id: 'rIdSst', type: `${REL}/sharedStrings`, target: 'sharedStrings.xml' },
      ...sheets.map((s, i) => ({
        id: `rIdS${i + 1}`,
        type: `${REL}/${s.kind ?? 'worksheet'}`,
        target: sheetPart(s, i),
      })),
    ]),
  );
  parts.set(
    'xl/styles.xml',
    `${XML}<styleSheet xmlns="${NS_X}">${v.styles ?? DEFAULT_XLSX_STYLES}</styleSheet>`,
  );
  const sst = v.sharedStrings ?? [];
  parts.set(
    'xl/sharedStrings.xml',
    `${XML}<sst xmlns="${NS_X}" count="${sst.length}" uniqueCount="${sst.length}">${sst
      .map((x) => `<si>${x.startsWith('<') ? x : `<t>${x}</t>`}</si>`)
      .join('')}</sst>`,
  );
  sheets.forEach((s, i) => {
    const part = `xl/${sheetPart(s, i)}`;
    const root = s.kind ?? 'worksheet';
    parts.set(part, `${XML}<${root} ${XLSX_NS}>${s.content}</${root}>`);
    if (s.rels && s.rels.length > 0) {
      const dir = part.slice(0, part.lastIndexOf('/'));
      const file = part.slice(part.lastIndexOf('/') + 1);
      parts.set(
        `${dir}/_rels/${file}.rels`,
        rels(s.rels.map((r) => ({ ...r, type: `${REL}/${r.type}` }))),
      );
    }
  });
  return finish(parts, v);
}

function finish(parts: Map<string, string>, v: Vector): Uint8Array {
  for (const [name, content] of Object.entries(v.parts ?? {})) {
    if (content === null) parts.delete(name);
    else parts.set(name, content);
  }
  const files: Record<string, Uint8Array> = {};
  for (const [name, content] of parts) files[name] = strToU8(content);
  return zipSync(files);
}

export function buildVector(v: Vector): Uint8Array {
  if (v.format === 'xlsx') return buildXlsx(v);
  return v.format === 'docx' ? buildDocx(v) : buildPptx(v);
}
