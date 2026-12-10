import { makeFinding, truncate } from '../catalog.js';
import {
  HIGHLIGHT_COLORS,
  contrastRatio,
  parseHex,
  requiredRatio,
  toHex,
  type Rgb,
} from '../color.js';
import type { OpcPackage, PackageInfo } from '../package.js';
import type { Finding } from '../types.js';
import { child, childrenNamed, findAll, hasAncestor, relAttr, walk, type XNode } from '../xml.js';
import {
  SKIP_FALLBACK,
  altQualityIssue,
  coreTitle,
  drawingAlt,
  hyperlinkFieldTarget,
  titleOnlyFinding,
  genericTitleReason,
  isOn,
  isLanguageChange,
  langStatus,
  linkTextIssue,
  normalizeLinkText,
  normalizeTarget,
  type Emit,
} from './common.js';

const W_NO_DESCEND: ReadonlySet<string> = new Set(['Fallback', 'txbxContent']);

interface StyleDef {
  id: string;
  type: string;
  name: string;
  basedOn: string | undefined;
  isDefault: boolean;
  pPr: XNode | undefined;
  rPr: XNode | undefined;
}

class Styles {
  private readonly byId = new Map<string, StyleDef>();
  docDefaultsRPr: XNode | undefined;
  defaultParagraphStyle: string | undefined;

  constructor(root: XNode | undefined) {
    if (!root) return;
    const dd = child(root, 'docDefaults');
    this.docDefaultsRPr = child(child(dd, 'rPrDefault'), 'rPr');
    for (const s of childrenNamed(root, 'style')) {
      const id = s.attrs['styleId'];
      if (!id) continue;
      const def: StyleDef = {
        id,
        type: s.attrs['type'] ?? 'paragraph',
        name: child(s, 'name')?.attrs['val'] ?? id,
        basedOn: child(s, 'basedOn')?.attrs['val'],
        isDefault: isOn(s.attrs['default'], false),
        pPr: child(s, 'pPr'),
        rPr: child(s, 'rPr'),
      };
      this.byId.set(id, def);
      if (def.type === 'paragraph' && def.isDefault) this.defaultParagraphStyle = id;
    }
  }

  /** Style followed by its basedOn ancestors (cycle safe). */
  chain(styleId: string | undefined): StyleDef[] {
    const out: StyleDef[] = [];
    const seen = new Set<string>();
    let id = styleId;
    while (id && !seen.has(id)) {
      seen.add(id);
      const s = this.byId.get(id);
      if (!s) break;
      out.push(s);
      id = s.basedOn;
    }
    return out;
  }

  get(id: string | undefined): StyleDef | undefined {
    return id ? this.byId.get(id) : undefined;
  }
}

interface DocPart {
  part: string;
  root: XNode;
}

function enclosingParagraph(node: XNode): XNode | undefined {
  for (let n: XNode | null = node.parent; n; n = n.parent) if (n.name === 'p') return n;
  return undefined;
}

function num(v: string | undefined): number | undefined {
  if (v === undefined) return undefined;
  const n = Number(v);
  return Number.isFinite(n) ? n : undefined;
}

/** Everything the DOCX rules need, built once per file. */
export class DocxContext {
  readonly styles: Styles;
  readonly parts: DocPart[];
  readonly main: DocPart;
  readonly rels: Map<string, { target: string; external: boolean }>;
  private readonly paraIndex = new Map<XNode, number>();
  readonly stats: Record<string, number> = {};

  constructor(
    readonly pkg: OpcPackage,
    readonly info: PackageInfo,
  ) {
    const root = pkg.xml(info.mainPart);
    if (!root) throw new Error('main document part is not well-formed XML');
    this.main = { part: info.mainPart, root };
    const rels = pkg.rels(info.mainPart);
    this.rels = new Map(rels.map((r) => [r.id, { target: r.target, external: r.external }]));
    const stylesRel = rels.find((r) => r.type.endsWith('/styles'));
    const stylesRoot = stylesRel ? pkg.xml(stylesRel.target) : undefined;
    if (stylesRel && pkg.has(stylesRel.target) && !stylesRoot) {
      throw new Error(`styles part ${stylesRel.target} is not well-formed XML`);
    }
    this.styles = new Styles(stylesRoot);
    this.parts = [this.main];
    for (const r of rels) {
      if (r.external) continue;
      if (r.type.endsWith('/header') || r.type.endsWith('/footer')) {
        const x = pkg.xml(r.target);
        if (x) this.parts.push({ part: r.target, root: x });
        else if (pkg.has(r.target)) throw new Error(`part ${r.target} is not well-formed XML`);
      }
    }
    for (const p of this.parts) {
      let i = 0;
      walk(
        p.root,
        (n) => {
          if (n.name === 'p') this.paraIndex.set(n, ++i);
        },
        { skipSubtree: SKIP_FALLBACK },
      );
    }
  }

  paragraphNumber(node: XNode): number | undefined {
    for (let n: XNode | null = node; n; n = n.parent) {
      if (n.name === 'p') return this.paraIndex.get(n);
    }
    return undefined;
  }

  paragraphs(root: XNode): XNode[] {
    return findAll(root, 'p', { skipSubtree: SKIP_FALLBACK });
  }

  /** Text of a paragraph or run, without descending into text boxes or fallbacks. */
  text(node: XNode): string {
    let s = '';
    walk(
      node,
      (n) => {
        if (n.name === 't') s += n.text;
        else if (n.name === 'tab') s += '\t';
      },
      { skipSubtree: W_NO_DESCEND },
    );
    return s;
  }

  headingLevel(p: XNode): number | undefined {
    const pPr = child(p, 'pPr');
    const own = child(pPr, 'outlineLvl')?.attrs['val'];
    if (own !== undefined) {
      const n = Number(own);
      return n >= 0 && n < 9 ? n + 1 : undefined;
    }
    for (const s of this.styles.chain(child(pPr, 'pStyle')?.attrs['val'])) {
      const m = /^heading\s*(\d)$/i.exec(s.name);
      if (m) return Number(m[1]);
      const ol = child(s.pPr, 'outlineLvl')?.attrs['val'];
      if (ol !== undefined) {
        const n = Number(ol);
        return n >= 0 && n < 9 ? n + 1 : undefined;
      }
    }
    return undefined;
  }

  styleName(p: XNode): string {
    return this.styles.get(child(child(p, 'pPr'), 'pStyle')?.attrs['val'])?.name ?? '';
  }

  hasNumbering(p: XNode): boolean {
    const pPr = child(p, 'pPr');
    if (child(pPr, 'numPr')) return true;
    return this.styles
      .chain(child(pPr, 'pStyle')?.attrs['val'])
      .some((s) => !!child(s.pPr, 'numPr'));
  }

  /** First rPr child with the given name on run, run style, paragraph style, defaults. */
  runProp(run: XNode, name: string): XNode | undefined {
    const rPr = child(run, 'rPr');
    const direct = child(rPr, name);
    if (direct) return direct;
    for (const s of this.styles.chain(child(rPr, 'rStyle')?.attrs['val'])) {
      const v = child(s.rPr, name);
      if (v) return v;
    }
    const p = enclosingParagraph(run);
    if (p) {
      for (const s of this.styles.chain(child(child(p, 'pPr'), 'pStyle')?.attrs['val'])) {
        const v = child(s.rPr, name);
        if (v) return v;
      }
    }
    const def = this.styles.get(this.styles.defaultParagraphStyle);
    const dv = child(def?.rPr, name);
    if (dv) return dv;
    return child(this.styles.docDefaultsRPr, name);
  }

  loc(part: string, node: XNode, extra?: string): { part: string; description: string } {
    const n = this.paragraphNumber(node);
    const base = n ? `paragraph ${n}` : 'document';
    return { part, description: extra ? `${base}, ${extra}` : base };
  }
}

type DocxRule = (ctx: DocxContext, emit: Emit) => void;

// ---------------------------------------------------------------- document level

const documentTitle: DocxRule = (ctx, emit) => {
  const title = coreTitle(ctx.pkg, ctx.info.corePart);
  const loc = {
    part: ctx.info.corePart ?? 'docProps/core.xml',
    description: 'document properties',
  };
  if (!title) {
    emit(
      makeFinding(
        'document-title',
        'The document has no title in its properties (File > Info > Title).',
        loc,
      ),
    );
    return;
  }
  const generic = genericTitleReason(title);
  if (generic) {
    emit(
      makeFinding('document-title', `The document title is not descriptive: ${generic}.`, loc, {
        severity: 'warning',
        excerpt: title,
      }),
    );
  }
};

function defaultLanguage(ctx: DocxContext): string | undefined {
  let tag = child(ctx.styles.docDefaultsRPr, 'lang')?.attrs['val'];
  if (!tag) {
    for (const s of ctx.styles.chain(ctx.styles.defaultParagraphStyle)) {
      tag = child(s.rPr, 'lang')?.attrs['val'];
      if (tag) break;
    }
  }
  return tag;
}

const documentLanguage: DocxRule = (ctx, emit) => {
  const loc = { part: 'word/styles.xml', description: 'document defaults' };
  const tag = defaultLanguage(ctx);
  if (!tag) {
    emit(
      makeFinding(
        'document-language',
        'No default language is set in the document defaults or the Normal style; screen readers cannot choose the right voice.',
        loc,
      ),
    );
    return;
  }
  const st = langStatus(tag);
  if (st !== 'ok') {
    emit(
      makeFinding(
        'document-language',
        st === 'none-language'
          ? `The default language is "${tag}" (no language / not proofed).`
          : `The default language tag "${tag}" is not a valid language tag.`,
        loc,
        { severity: 'warning' },
      ),
    );
  }
};

const languageOfParts: DocxRule = (ctx, emit) => {
  const baseline = defaultLanguage(ctx);
  if (!baseline || langStatus(baseline) !== 'ok') return;
  for (const part of ctx.parts) {
    for (const run of findAll(part.root, 'r', { skipSubtree: SKIP_FALLBACK })) {
      const tag = child(child(run, 'rPr'), 'lang')?.attrs['val'];
      if (!isLanguageChange(tag, baseline)) continue;
      const excerpt = childrenNamed(run, 't')
        .map((text) => text.text)
        .join('')
        .trim();
      if (!excerpt) continue;
      const paragraph = ctx.paragraphNumber(run);
      emit(
        makeFinding(
          'language-of-parts',
          `This run is marked ${tag.trim()} and the document default is ${baseline.trim()}. Check that the tag matches the text.`,
          {
            part: part.part,
            description: paragraph === undefined ? 'text run' : `paragraph ${paragraph}`,
          },
          { excerpt },
        ),
      );
    }
  }
};

// ---------------------------------------------------------------- images

const imageRules: DocxRule = (ctx, emit) => {
  let images = 0;
  for (const part of ctx.parts) {
    for (const d of findAll(part.root, 'drawing', { skipSubtree: SKIP_FALLBACK })) {
      const holder = d.children.find((c) => c.name === 'inline' || c.name === 'anchor');
      const docPr = child(holder, 'docPr');
      const gd = holder ? findAll(holder, 'graphicData')[0] : undefined;
      const uri = gd?.attrs['uri'] ?? '';
      let kind: string | undefined;
      if (uri.endsWith('/picture')) kind = 'picture';
      else if (uri.endsWith('/chart') || uri.endsWith('/chartex')) kind = 'chart';
      else if (uri.endsWith('/diagram')) kind = 'diagram';
      else if (gd && findAll(gd, 'pic').length > 0) kind = 'picture group';
      if (!kind || !docPr) continue;
      if (isOn(docPr.attrs['hidden'], false)) continue;
      images++;
      const name = docPr.attrs['name'];
      const label = `${kind}${name ? ` "${name}"` : ''}`;
      const decorative = findAll(docPr, 'decorative').some((x) => isOn(x.attrs['val'], true));
      if (decorative) continue;
      const { alt, title, titleOnly } = drawingAlt(docPr);
      const loc = ctx.loc(part.part, d, label);
      if (titleOnly) {
        emit(titleOnlyFinding(kind, title, loc));
        continue;
      }
      if (!alt) {
        emit(
          makeFinding(
            'image-alt-missing',
            `The ${kind} has no alternative text and is not marked as decorative.`,
            loc,
          ),
        );
        continue;
      }
      const issue = altQualityIssue(alt, name);
      if (issue) {
        emit(
          makeFinding(
            'image-alt-quality',
            `The alternative text of the ${kind} is not useful: ${issue}.`,
            loc,
            { excerpt: alt },
          ),
        );
      }
    }
    // Legacy VML pictures and OLE object previews.
    for (const im of findAll(part.root, 'imagedata', { skipSubtree: SKIP_FALLBACK })) {
      if (hasAncestor(im, 'Fallback')) continue;
      const shape = im.parent;
      if (!shape) continue;
      images++;
      const alt = (shape.attrs['alt'] ?? '').trim();
      const loc = ctx.loc(part.part, im, 'legacy picture');
      if (!alt) {
        emit(
          makeFinding(
            'image-alt-missing',
            'The legacy (VML) picture has no alternative text.',
            loc,
          ),
        );
      } else {
        const issue = altQualityIssue(alt, shape.attrs['id']);
        if (issue) {
          emit(
            makeFinding(
              'image-alt-quality',
              `The alternative text of the legacy picture is not useful: ${issue}.`,
              loc,
              { excerpt: alt },
            ),
          );
        }
      }
    }
  }
  ctx.stats['images'] = images;
};

// ---------------------------------------------------------------- headings

const headingRules: DocxRule = (ctx, emit) => {
  let prev = 0;
  let count = 0;
  let words = 0;
  for (const p of ctx.paragraphs(ctx.main.root)) {
    const text = ctx.text(p).trim();
    const lvl = ctx.headingLevel(p);
    if (lvl === undefined) {
      if (text && !hasAncestor(p, 'txbxContent')) words += text.split(/\s+/).length;
      continue;
    }
    count++;
    const hasObject = findAll(p, 'drawing', { skipSubtree: SKIP_FALLBACK }).length > 0;
    if (!text && !hasObject) {
      emit(
        makeFinding('heading-empty', `Empty heading (level ${lvl}).`, ctx.loc(ctx.main.part, p)),
      );
      continue;
    }
    if (prev === 0 && lvl > 2) {
      emit(
        makeFinding(
          'heading-order',
          `The first heading is level ${lvl}; documents normally start at level 1.`,
          ctx.loc(ctx.main.part, p),
          { severity: 'review', excerpt: text },
        ),
      );
    } else if (prev > 0 && lvl > prev + 1) {
      emit(
        makeFinding(
          'heading-order',
          `Heading level jumps from ${prev} to ${lvl}.`,
          ctx.loc(ctx.main.part, p),
          { excerpt: text },
        ),
      );
    }
    prev = lvl;
  }
  ctx.stats['headings'] = count;
  ctx.stats['words'] = words;
  if (count === 0 && words >= 500) {
    emit(
      makeFinding(
        'heading-none',
        `The document has about ${words} words but no headings; structure is not available to assistive technology.`,
        { part: ctx.main.part, description: 'document' },
      ),
    );
  }
};

const fakeHeading: DocxRule = (ctx, emit) => {
  for (const p of ctx.paragraphs(ctx.main.root)) {
    if (hasAncestor(p, 'tbl') || hasAncestor(p, 'txbxContent')) continue;
    if (ctx.headingLevel(p) !== undefined || ctx.hasNumbering(p)) continue;
    const style = ctx.styleName(p).toLowerCase();
    if (/^(caption|title|subtitle|header|footer|toc|table of|footnote|endnote)/.test(style)) {
      continue;
    }
    const text = ctx.text(p).trim();
    if (!text || text.length > 80 || text.split(/\s+/).length > 12 || /[.,;:!?]$/.test(text)) {
      continue;
    }
    const runs = findAll(p, 'r', { skipSubtree: W_NO_DESCEND }).filter((r) => ctx.text(r).trim());
    if (runs.length === 0) continue;
    const allBigBold = runs.every((r) => {
      const b = ctx.runProp(r, 'b');
      const sz = num(ctx.runProp(r, 'sz')?.attrs['val']);
      return !!b && isOn(b.attrs['val']) && sz !== undefined && sz >= 28;
    });
    if (!allBigBold) continue;
    emit(
      makeFinding(
        'heading-fake',
        'Short, bold, large paragraph with a normal style: if this is a heading, apply a Heading style.',
        ctx.loc(ctx.main.part, p),
        { excerpt: text },
      ),
    );
  }
};

// ---------------------------------------------------------------- tables

const tableRules: DocxRule = (ctx, emit) => {
  const tables = findAll(ctx.main.root, 'tbl', { skipSubtree: SKIP_FALLBACK });
  let n = 0;
  for (const tbl of tables) {
    n++;
    const rows = childrenNamed(tbl, 'tr');
    const cols = Math.max(0, ...rows.map((r) => childrenNamed(r, 'tc').length));
    const loc = { part: ctx.main.part, description: `table ${n}` };
    const first = rows[0];
    const firstText = first
      ? truncate(
          childrenNamed(first, 'tc')
            .map((c) => ctx.text(c).trim())
            .join(' | '),
          60,
        )
      : '';
    if (rows.length >= 2 && cols >= 2) {
      const hdr = child(child(first, 'trPr'), 'tblHeader');
      if (!hdr || !isOn(hdr.attrs['val'])) {
        emit(
          makeFinding(
            'table-header',
            `The table (${rows.length} rows, ${cols} columns) does not mark its first row as a header row (Table Properties > Row > "Repeat as header row").`,
            loc,
            { excerpt: firstText },
          ),
        );
      }
    }
    let merged = 0;
    for (const row of rows) {
      for (const tc of childrenNamed(row, 'tc')) {
        const tcPr = child(tc, 'tcPr');
        const span = Number(child(tcPr, 'gridSpan')?.attrs['val'] ?? '1');
        if (span > 1 || child(tcPr, 'vMerge') || child(tcPr, 'hMerge')) merged++;
      }
    }
    if (merged > 0) {
      emit(
        makeFinding(
          'table-merged-cells',
          `The table has ${merged} merged cell${merged === 1 ? '' : 's'}; merged cells make table navigation harder for screen reader users.`,
          loc,
          { excerpt: firstText },
        ),
      );
    }
  }
  ctx.stats['tables'] = n;
};

// ---------------------------------------------------------------- links

interface DocLink {
  text: string;
  target: string;
  node: XNode;
  part: string;
}

function collectLinks(ctx: DocxContext): DocLink[] {
  const out: DocLink[] = [];
  for (const part of ctx.parts) {
    const partRels = new Map(ctx.pkg.rels(part.part).map((r) => [r.id, r]));
    for (const h of findAll(part.root, 'hyperlink', { skipSubtree: SKIP_FALLBACK })) {
      let text = ctx.text(h).trim();
      if (!text) {
        text = findAll(h, 'docPr')
          .map((d) => (d.attrs['descr'] ?? '').trim())
          .join(' ')
          .trim();
      }
      const id = relAttr(h);
      const rel = id ? partRels.get(id) : undefined;
      const target = rel ? rel.target : h.attrs['anchor'] ? `#${h.attrs['anchor']}` : '';
      out.push({ text, target, node: h, part: part.part });
    }
    for (const f of findAll(part.root, 'fldSimple', { skipSubtree: SKIP_FALLBACK })) {
      const target = hyperlinkFieldTarget(f.attrs['instr'] ?? '');
      if (target === undefined) continue;
      out.push({ text: ctx.text(f).trim(), target, node: f, part: part.part });
    }
    out.push(...complexFieldLinks(part));
  }
  return out;
}

interface OpenField {
  instr: string;
  text: string;
  inResult: boolean;
  node: XNode;
}

/**
 * HYPERLINK complex fields: w:fldChar begin, w:instrText, w:fldChar separate, the result runs,
 * w:fldChar end. Fields can span runs and paragraphs and can be nested (e.g. a PAGEREF inside a
 * table-of-contents link), so a stack is kept while walking the part in document order.
 */
function complexFieldLinks(part: DocPart): DocLink[] {
  const out: DocLink[] = [];
  const stack: OpenField[] = [];
  walk(
    part.root,
    (n) => {
      if (n.name === 'fldChar') {
        const type = n.attrs['fldCharType'];
        if (type === 'begin') stack.push({ instr: '', text: '', inResult: false, node: n });
        else if (type === 'separate') {
          const top = stack[stack.length - 1];
          if (top) top.inResult = true;
        } else if (type === 'end') {
          const f = stack.pop();
          const target = f ? hyperlinkFieldTarget(f.instr) : undefined;
          if (f && target !== undefined) {
            out.push({ text: f.text.trim(), target, node: f.node, part: part.part });
          }
        }
      } else if (n.name === 'instrText') {
        const top = stack[stack.length - 1];
        if (top && !top.inResult) top.instr += n.text;
      } else if (n.name === 't' || n.name === 'tab') {
        for (const f of stack) if (f.inResult) f.text += n.name === 't' ? n.text : '\t';
      }
    },
    { skipSubtree: SKIP_FALLBACK },
  );
  return out;
}

const linkRules: DocxRule = (ctx, emit) => {
  const links = collectLinks(ctx);
  ctx.stats['links'] = links.length;
  for (const l of links) {
    const issue = linkTextIssue(l.text);
    if (!issue) continue;
    const loc = ctx.loc(l.part, l.node, 'link');
    if (issue === 'empty') {
      emit(
        makeFinding(
          'link-text',
          'The hyperlink has no text, so screen readers announce only its address.',
          loc,
          { severity: 'error' },
        ),
      );
    } else if (issue === 'generic') {
      emit(
        makeFinding('link-text', 'The link text does not describe the target.', loc, {
          excerpt: l.text,
        }),
      );
    } else {
      emit(
        makeFinding(
          'link-text',
          'The link text is a raw URL; a descriptive text is easier to understand.',
          loc,
          { severity: 'review', excerpt: l.text },
        ),
      );
    }
  }
  const groups = new Map<string, DocLink[]>();
  for (const l of links) {
    const key = normalizeLinkText(l.text);
    // Numeric-only texts are citation or footnote numbers; they are not reported.
    if (!key || !l.target || /^\d+$/.test(key.replace(/\s/g, ''))) continue;
    const g = groups.get(key) ?? [];
    g.push(l);
    groups.set(key, g);
  }
  for (const g of groups.values()) {
    const targets = new Set(g.map((l) => normalizeTarget(l.target)));
    if (targets.size > 1) {
      const first = g[0] as DocLink;
      emit(
        makeFinding(
          'link-text-duplicate',
          `${g.length} links share the text "${truncate(first.text, 40)}" but point to ${targets.size} different targets.`,
          ctx.loc(first.part, first.node, 'link'),
          { excerpt: first.text },
        ),
      );
    }
  }
};

// ---------------------------------------------------------------- contrast

function shadeColor(shd: XNode | undefined): Rgb | 'unknown' | undefined {
  if (!shd) return undefined;
  const val = shd.attrs['val'] ?? 'clear';
  if (val === 'nil') return undefined;
  if (val === 'clear') {
    const fill = shd.attrs['fill'];
    if (!fill || fill === 'auto') return undefined;
    return parseHex(fill) ?? 'unknown';
  }
  if (val === 'solid') {
    const c = shd.attrs['color'];
    if (!c || c === 'auto') return undefined;
    return parseHex(c) ?? 'unknown';
  }
  return 'unknown';
}

interface ContrastHit {
  count: number;
  part: string;
  run: XNode;
  excerpt: string;
  ratio: number;
  need: number;
  fg: Rgb;
  bg: Rgb;
}

const contrastRule: DocxRule = (ctx, emit) => {
  const WHITE: Rgb = [255, 255, 255];
  const hits = new Map<string, ContrastHit>();
  for (const part of ctx.parts) {
    for (const r of findAll(part.root, 'r', { skipSubtree: SKIP_FALLBACK })) {
      const text = ctx.text(r);
      if (!text.trim()) continue;
      // Hidden text (w:vanish) is neither displayed nor printed, so it has no visible contrast.
      const vanish = ctx.runProp(r, 'vanish');
      if (vanish && isOn(vanish.attrs['val'])) continue;
      const fg = parseHex(ctx.runProp(r, 'color')?.attrs['val']);
      if (!fg) continue;
      const rPr = child(r, 'rPr');
      let bg: Rgb | undefined;
      let unknown = false;
      const hl = child(rPr, 'highlight')?.attrs['val'];
      if (hl && hl !== 'none') {
        bg = HIGHLIGHT_COLORS[hl];
        if (!bg) unknown = true;
      }
      const consider = (s: Rgb | 'unknown' | undefined): void => {
        if (bg || unknown || s === undefined) return;
        if (s === 'unknown') unknown = true;
        else bg = s;
      };
      consider(shadeColor(child(rPr, 'shd')));
      const p = enclosingParagraph(r);
      if (p) {
        consider(shadeColor(child(child(p, 'pPr'), 'shd')));
        for (const s of ctx.styles.chain(child(child(p, 'pPr'), 'pStyle')?.attrs['val'])) {
          consider(shadeColor(child(s.pPr, 'shd')));
        }
      }
      for (let a: XNode | null = r.parent; a && !bg && !unknown; a = a.parent) {
        if (a.name === 'tc') consider(shadeColor(child(child(a, 'tcPr'), 'shd')));
        if (a.name === 'tbl' && !bg) {
          // Table styles can add banding or header fills that are not evaluated here.
          const style = child(child(a, 'tblPr'), 'tblStyle')?.attrs['val'];
          if (style && style !== 'TableNormal' && style !== 'TableGrid') unknown = true;
        }
      }
      // Text boxes can sit on a shape fill that is not evaluated here.
      if (hasAncestor(r, 'txbxContent') && !bg) continue;
      if (unknown) continue;
      const finalBg: Rgb = bg ?? WHITE;
      const half = num(ctx.runProp(r, 'sz')?.attrs['val']);
      const bold = ctx.runProp(r, 'b');
      const need = requiredRatio(
        half === undefined ? undefined : half / 2,
        !!bold && isOn(bold.attrs['val']),
      );
      const ratio = contrastRatio(fg, finalBg);
      if (ratio >= need) continue;
      const key = `${toHex(fg)}|${toHex(finalBg)}|${need}`;
      const e = hits.get(key);
      if (e) e.count++;
      else
        hits.set(key, {
          count: 1,
          part: part.part,
          run: r,
          excerpt: text,
          ratio,
          need,
          fg,
          bg: finalBg,
        });
    }
  }
  for (const e of hits.values()) {
    const assumed = e.bg.every((v) => v === 255) ? ', background assumed white' : '';
    emit(
      makeFinding(
        'color-contrast',
        `Text colour #${toHex(e.fg)} on #${toHex(e.bg)} has contrast ${Math.floor(e.ratio * 100) / 100}:1; ${e.need}:1 is required (${e.count} text run${e.count === 1 ? '' : 's'}${assumed}).`,
        ctx.loc(e.part, e.run),
        { excerpt: e.excerpt },
      ),
    );
  }
};

// ---------------------------------------------------------------- lists, blank lines, floating objects

const BULLET_START = /^\s*(?:[•·▪■●○◦‣◆➢✓–—*-]|\(?\d{1,3}[.)])\s+\S/u;

const listManual: DocxRule = (ctx, emit) => {
  const body = child(ctx.main.root, 'body');
  if (!body) return;
  const paras = ctx.paragraphs(body).filter((p) => !hasAncestor(p, 'txbxContent'));
  let run: XNode[] = [];
  const flush = (): void => {
    if (run.length >= 2) {
      const first = run[0] as XNode;
      emit(
        makeFinding(
          'list-manual',
          `${run.length} consecutive paragraphs start with a typed bullet or number; use the list buttons so screen readers announce a list.`,
          ctx.loc(ctx.main.part, first),
          { excerpt: ctx.text(first) },
        ),
      );
    }
    run = [];
  };
  for (const p of paras) {
    if (!ctx.hasNumbering(p) && BULLET_START.test(ctx.text(p))) run.push(p);
    else flush();
  }
  flush();
};

const blankParagraphs: DocxRule = (ctx, emit) => {
  const body = child(ctx.main.root, 'body');
  if (!body) return;
  let run: XNode[] = [];
  const flush = (): void => {
    if (run.length >= 3) {
      emit(
        makeFinding(
          'blank-paragraphs',
          `${run.length} empty paragraphs in a row; use paragraph spacing instead of blank lines.`,
          ctx.loc(ctx.main.part, run[0] as XNode),
        ),
      );
    }
    run = [];
  };
  for (const c of body.children) {
    if (c.name !== 'p') {
      flush();
      continue;
    }
    const empty =
      !ctx.text(c).trim() &&
      findAll(c, 'drawing').length === 0 &&
      findAll(c, 'pict').length === 0 &&
      findAll(c, 'object').length === 0 &&
      !child(child(c, 'pPr'), 'sectPr') &&
      !findAll(c, 'br').some((b) => b.attrs['type'] === 'page' || b.attrs['type'] === 'column');
    if (empty) run.push(c);
    else flush();
  }
  flush();
};

const floatingContent: DocxRule = (ctx, emit) => {
  for (const part of ctx.parts) {
    for (const a of findAll(part.root, 'anchor', { skipSubtree: SKIP_FALLBACK })) {
      if (a.parent?.name !== 'drawing') continue;
      if (isOn(a.attrs['behindDoc'], false)) continue;
      const docPr = child(a, 'docPr');
      if (!docPr || isOn(docPr.attrs['hidden'], false)) continue;
      const hasText = findAll(a, 'txbxContent').some((t) => ctx.text(t).trim());
      const kind = hasText ? 'text box' : 'floating object';
      emit(
        makeFinding(
          'floating-content',
          `A ${kind} is anchored to a paragraph; check that it is read at a sensible position (or make it inline).`,
          ctx.loc(part.part, a, `"${docPr.attrs['name'] ?? kind}"`),
        ),
      );
    }
  }
};

const RULE_RUNNERS: DocxRule[] = [
  documentTitle,
  documentLanguage,
  languageOfParts,
  imageRules,
  headingRules,
  fakeHeading,
  tableRules,
  linkRules,
  contrastRule,
  listManual,
  blankParagraphs,
  floatingContent,
];

export function runDocxRules(
  pkg: OpcPackage,
  info: PackageInfo,
  enabled: (id: string) => boolean,
): { findings: Finding[]; stats: Record<string, number> } {
  const ctx = new DocxContext(pkg, info);
  const findings: Finding[] = [];
  const emit: Emit = (f) => {
    if (enabled(f.ruleId)) findings.push(f);
  };
  for (const r of RULE_RUNNERS) r(ctx, emit);
  return { findings, stats: ctx.stats };
}
