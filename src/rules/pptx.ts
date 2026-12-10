import { makeFinding, truncate } from '../catalog.js';
import {
  applyLuminance,
  contrastRatio,
  parseHex,
  requiredRatio,
  toHex,
  type Rgb,
} from '../color.js';
import type { OpcPackage, PackageInfo } from '../package.js';
import type { Finding } from '../types.js';
import { child, childrenNamed, findAll, relAttr, walk, type XNode } from '../xml.js';
import {
  SKIP_FALLBACK,
  altQualityIssue,
  drawingAlt,
  titleOnlyFinding,
  coreTitle,
  genericTitleReason,
  isOn,
  langStatus,
  linkTextIssue,
  normalizeLinkText,
  normalizeTarget,
  type Emit,
} from './common.js';

interface Rect {
  x: number;
  y: number;
  w: number;
  h: number;
}

interface Slide {
  number: number;
  part: string;
  root: XNode;
  layoutRoot: XNode | undefined;
  masterRoot: XNode | undefined;
  rels: Map<string, { target: string; external: boolean; type: string }>;
}

const SHAPE_NAMES = new Set(['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp']);
const THEME_SLOTS = [
  'dk1',
  'lt1',
  'dk2',
  'lt2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
];

function nvProps(shape: XNode): XNode | undefined {
  // nvSpPr, nvPicPr, nvGraphicFramePr, nvGrpSpPr, nvCxnSpPr all hold cNvPr as first child.
  const nv = shape.children.find((c) => c.name.startsWith('nv'));
  return child(nv, 'cNvPr');
}

function placeholder(shape: XNode): XNode | undefined {
  const nv = shape.children.find((c) => c.name.startsWith('nv'));
  return child(child(nv, 'nvPr'), 'ph');
}

function shapeText(shape: XNode): string {
  let s = '';
  const body = child(shape, 'txBody');
  if (!body) return s;
  walk(body, (n) => {
    if (n.name === 't') s += n.text;
  });
  return s;
}

function rectOf(xfrm: XNode | undefined): Rect | undefined {
  const off = child(xfrm, 'off');
  const ext = child(xfrm, 'ext');
  if (!off || !ext) return undefined;
  const x = Number(off.attrs['x']);
  const y = Number(off.attrs['y']);
  const w = Number(ext.attrs['cx']);
  const h = Number(ext.attrs['cy']);
  if (![x, y, w, h].every(Number.isFinite)) return undefined;
  return { x, y, w, h };
}

function shapeXfrm(shape: XNode): XNode | undefined {
  if (shape.name === 'graphicFrame') return child(shape, 'xfrm');
  if (shape.name === 'grpSp') return child(child(shape, 'grpSpPr'), 'xfrm');
  return child(child(shape, 'spPr'), 'xfrm');
}

function overlaps(a: Rect, b: Rect): boolean {
  return a.x < b.x + b.w && b.x < a.x + a.w && a.y < b.y + b.h && b.y < a.y + a.h;
}

export class PptxContext {
  readonly slides: Slide[] = [];
  readonly stats: Record<string, number> = {};
  slideW = 9144000;
  slideH = 6858000;
  private readonly themeCache = new Map<string, Map<string, Rgb>>();

  constructor(
    readonly pkg: OpcPackage,
    readonly info: PackageInfo,
  ) {
    const pres = pkg.xml(info.mainPart);
    if (!pres) throw new Error('presentation part is not well-formed XML');
    const sz = child(pres, 'sldSz');
    if (sz) {
      const w = Number(sz.attrs['cx']);
      const h = Number(sz.attrs['cy']);
      if (w > 0 && h > 0) {
        this.slideW = w;
        this.slideH = h;
      }
    }
    const presRels = new Map(pkg.rels(info.mainPart).map((r) => [r.id, r]));
    let n = 0;
    for (const sid of childrenNamed(child(pres, 'sldIdLst'), 'sldId')) {
      const rel = presRels.get(relAttr(sid) ?? '');
      if (!rel || rel.external) continue;
      const root = pkg.xml(rel.target);
      if (!root) {
        throw new Error(
          pkg.has(rel.target)
            ? `slide part ${rel.target} is not well-formed XML`
            : `slide part ${rel.target} is missing from the package`,
        );
      }
      const rels = pkg.rels(rel.target);
      const layoutRel = rels.find((r) => r.type.endsWith('/slideLayout'));
      const layoutRoot = layoutRel ? pkg.xml(layoutRel.target) : undefined;
      const masterRel = layoutRel
        ? pkg.rels(layoutRel.target).find((r) => r.type.endsWith('/slideMaster'))
        : undefined;
      const masterRoot = masterRel ? pkg.xml(masterRel.target) : undefined;
      n++;
      this.slides.push({
        number: n,
        part: rel.target,
        root,
        layoutRoot,
        masterRoot,
        rels: new Map(rels.map((r) => [r.id, r])),
      });
    }
    this.stats['slides'] = this.slides.length;
  }

  private theme(slide: Slide): Map<string, Rgb> {
    // The theme belongs to the master; look it up through the master's relationships.
    const masterPart = this.masterPartOf(slide);
    const key = masterPart ?? '';
    const cached = this.themeCache.get(key);
    if (cached) return cached;
    const colors = new Map<string, Rgb>();
    if (masterPart) {
      const themeRel = this.pkg.rels(masterPart).find((r) => r.type.endsWith('/theme'));
      const theme = themeRel ? this.pkg.xml(themeRel.target) : undefined;
      const scheme = theme ? findAll(theme, 'clrScheme')[0] : undefined;
      for (const slot of THEME_SLOTS) {
        const el = child(scheme, slot);
        const c = el?.children[0];
        if (!c) continue;
        const hex = c.name === 'sysClr' ? c.attrs['lastClr'] : c.attrs['val'];
        const rgb = parseHex(hex);
        if (rgb) colors.set(slot, rgb);
      }
    }
    this.themeCache.set(key, colors);
    return colors;
  }

  private masterPartOf(slide: Slide): string | undefined {
    const layoutRel = [...slide.rels.values()].find((r) => r.type.endsWith('/slideLayout'));
    if (!layoutRel) return undefined;
    return this.pkg.rels(layoutRel.target).find((r) => r.type.endsWith('/slideMaster'))?.target;
  }

  /** Resolve a DrawingML colour element to RGB; undefined when it cannot be computed. */
  resolveColor(el: XNode | undefined, slide: Slide, phClr?: Rgb): Rgb | undefined {
    if (!el) return undefined;
    let base: Rgb | undefined;
    if (el.name === 'srgbClr') base = parseHex(el.attrs['val']);
    else if (el.name === 'sysClr') base = parseHex(el.attrs['lastClr']);
    else if (el.name === 'prstClr') {
      const v = el.attrs['val'];
      base = v === 'black' ? [0, 0, 0] : v === 'white' ? [255, 255, 255] : undefined;
    } else if (el.name === 'schemeClr') {
      const val = el.attrs['val'] ?? '';
      if (val === 'phClr') base = phClr;
      else {
        const map = slide.masterRoot ? child(slide.masterRoot, 'clrMap') : undefined;
        const slot = ['bg1', 'tx1', 'bg2', 'tx2'].includes(val) ? (map?.attrs[val] ?? '') : val;
        base = this.theme(slide).get(slot);
      }
    }
    if (!base) return undefined;
    let lumMod: number | undefined;
    let lumOff: number | undefined;
    for (const m of el.children) {
      if (m.name === 'lumMod') lumMod = Number(m.attrs['val']);
      else if (m.name === 'lumOff') lumOff = Number(m.attrs['val']);
      else return undefined; // alpha, tint, shade, satMod, ... are not evaluated
    }
    return lumMod !== undefined || lumOff !== undefined
      ? applyLuminance(base, lumMod, lumOff)
      : base;
  }

  /** Solid slide background colour, or undefined when unknown (picture, gradient, theme style). */
  slideBackground(slide: Slide): Rgb | undefined {
    for (const root of [slide.root, slide.layoutRoot, slide.masterRoot]) {
      const bg = child(child(root, 'cSld'), 'bg');
      if (!bg) continue;
      const pr = child(bg, 'bgPr');
      if (pr) {
        const fill = pr.children[0];
        if (fill?.name === 'solidFill') return this.resolveColor(fill.children[0], slide);
        return undefined;
      }
      const ref = child(bg, 'bgRef');
      if (ref) {
        const idx = Number(ref.attrs['idx']);
        if (idx >= 1001) {
          const masterPart = this.masterPartOf(slide);
          const themeRel = masterPart
            ? this.pkg.rels(masterPart).find((r) => r.type.endsWith('/theme'))
            : undefined;
          const theme = themeRel ? this.pkg.xml(themeRel.target) : undefined;
          const list = theme ? findAll(theme, 'bgFillStyleLst')[0] : undefined;
          const entry = list?.children[idx - 1001];
          if (entry?.name === 'solidFill') {
            const phClr = this.resolveColor(ref.children[0], slide);
            return this.resolveColor(entry.children[0], slide, phClr);
          }
        }
        return undefined;
      }
      return undefined;
    }
    return parseHex('FFFFFF'); // no explicit background anywhere: Office default is white
  }

  /** Rectangle of a placeholder inherited from layout or master. */
  placeholderRect(shape: XNode, slide: Slide): Rect | undefined {
    const own = rectOf(shapeXfrm(shape));
    if (own) return own;
    const ph = placeholder(shape);
    if (!ph) return undefined;
    const type = ph.attrs['type'];
    const idx = ph.attrs['idx'];
    const find = (root: XNode | undefined, byIdx: boolean): Rect | undefined => {
      if (!root) return undefined;
      for (const s of findAll(child(root, 'cSld') ?? root, 'sp')) {
        const lph = placeholder(s);
        if (!lph) continue;
        const ok = byIdx
          ? idx !== undefined && lph.attrs['idx'] === idx
          : (lph.attrs['type'] ?? 'body') === normalizePhType(type);
        if (ok) {
          const r = rectOf(shapeXfrm(s));
          if (r) return r;
        }
      }
      return undefined;
    };
    return (
      find(slide.layoutRoot, true) ?? find(slide.layoutRoot, false) ?? find(slide.masterRoot, false)
    );
  }
}

function normalizePhType(t: string | undefined): string {
  if (t === 'ctrTitle') return 'title';
  if (t === 'subTitle' || t === 'obj' || t === undefined) return 'body';
  return t;
}

/** Walk shapes of a slide in stored (reading) order, descending into groups. */
function shapesOf(slide: Pick<Slide, 'root'>): XNode[] {
  const out: XNode[] = [];
  const tree = child(child(slide.root, 'cSld'), 'spTree');
  if (!tree) return out;
  const visit = (n: XNode): void => {
    for (const c of n.children) {
      if (c.name === 'AlternateContent') {
        const choice = child(c, 'Choice');
        if (choice) visit(choice);
        continue;
      }
      if (!SHAPE_NAMES.has(c.name)) continue;
      out.push(c);
      if (c.name === 'grpSp') visit(c);
    }
  };
  visit(tree);
  return out;
}

function topLevelShapes(slide: Slide): XNode[] {
  const tree = child(child(slide.root, 'cSld'), 'spTree');
  if (!tree) return [];
  const out: XNode[] = [];
  const visit = (n: XNode): void => {
    for (const c of n.children) {
      if (c.name === 'AlternateContent') {
        const choice = child(c, 'Choice');
        if (choice) visit(choice);
      } else if (SHAPE_NAMES.has(c.name)) out.push(c);
    }
  };
  visit(tree);
  return out;
}

type PptxRule = (ctx: PptxContext, emit: Emit) => void;

const slideLoc = (s: Slide, description?: string) => ({
  part: s.part,
  slide: s.number,
  ...(description ? { description } : {}),
});

const shapeLabel = (shape: XNode): string => {
  const name = nvProps(shape)?.attrs['name'];
  return name ? `shape "${name}"` : 'shape';
};

// ---------------------------------------------------------------- document level

const documentTitle: PptxRule = (ctx, emit) => {
  const title = coreTitle(ctx.pkg, ctx.info.corePart);
  const loc = {
    part: ctx.info.corePart ?? 'docProps/core.xml',
    description: 'document properties',
  };
  if (!title) {
    emit(
      makeFinding(
        'document-title',
        'The presentation has no title in its properties (File > Info > Title).',
        loc,
      ),
    );
    return;
  }
  const generic = genericTitleReason(title);
  if (generic) {
    emit(
      makeFinding('document-title', `The presentation title is not descriptive: ${generic}.`, loc, {
        severity: 'warning',
        excerpt: title,
      }),
    );
  }
};

const documentLanguage: PptxRule = (ctx, emit) => {
  if (ctx.slides.length === 0) return;
  const roots: XNode[] = [];
  const pres = ctx.pkg.xml(ctx.info.mainPart);
  if (pres) roots.push(pres);
  for (const s of ctx.slides) {
    roots.push(s.root);
    if (s.masterRoot) roots.push(s.masterRoot);
  }
  let first: string | undefined;
  for (const root of roots) {
    let ok = false;
    walk(root, (n) => {
      if ((n.name === 'rPr' || n.name === 'endParaRPr' || n.name === 'defRPr') && n.attrs['lang']) {
        first ??= n.attrs['lang'];
        if (langStatus(n.attrs['lang']) === 'ok') ok = true;
      }
    });
    if (ok) return;
  }
  const loc = { part: ctx.info.mainPart, description: 'presentation' };
  if (first === undefined) {
    emit(
      makeFinding(
        'document-language',
        'No text run carries a language (lang attribute); screen readers cannot choose the right voice.',
        loc,
      ),
    );
  } else {
    emit(
      makeFinding(
        'document-language',
        `The only language tag found is "${first}", which is not a usable language.`,
        loc,
        { severity: 'warning' },
      ),
    );
  }
};

// ---------------------------------------------------------------- titles

function slideTitle(slide: Slide): { shape: XNode; text: string } | undefined {
  for (const s of topLevelShapes(slide)) {
    if (s.name !== 'sp') continue;
    const ph = placeholder(s);
    const type = ph?.attrs['type'];
    if (type === 'title' || type === 'ctrTitle') return { shape: s, text: shapeText(s).trim() };
  }
  return undefined;
}

const slideTitles: PptxRule = (ctx, emit) => {
  const byTitle = new Map<string, number[]>();
  for (const slide of ctx.slides) {
    const t = slideTitle(slide);
    if (!t) {
      emit(
        makeFinding(
          'slide-title-missing',
          'The slide has no title placeholder; navigation and the slide list in screen readers rely on slide titles.',
          slideLoc(slide),
        ),
      );
    } else if (!t.text) {
      emit(
        makeFinding(
          'slide-title-missing',
          'The slide title placeholder is empty.',
          slideLoc(slide),
        ),
      );
    } else {
      const key = t.text.toLowerCase().replace(/\s+/g, ' ');
      const list = byTitle.get(key) ?? [];
      list.push(slide.number);
      byTitle.set(key, list);
    }
  }
  for (const [key, nums] of byTitle) {
    if (nums.length < 2) continue;
    const slide = ctx.slides[(nums[1] as number) - 1] as Slide;
    emit(
      makeFinding(
        'slide-title-duplicate',
        `The title is also used on slide${nums.length > 2 ? 's' : ''} ${nums.filter((n) => n !== nums[1]).join(', ')}; titles should identify each slide.`,
        slideLoc(slide),
        { excerpt: key },
      ),
    );
  }
};

// ---------------------------------------------------------------- images and media

const MEDIA_NAMES = new Set(['audioFile', 'videoFile', 'wavAudioFile', 'quickTimeFile', 'media']);

const imageRules: PptxRule = (ctx, emit) => {
  let images = 0;
  const containers: Array<{ part: string; root: XNode; slide?: Slide; templateLabel?: string }> =
    ctx.slides.map((slide) => ({ part: slide.part, root: slide.root, slide }));
  const contentTypePrefix = 'application/vnd.openxmlformats-officedocument.presentationml.';
  for (const part of ctx.pkg.partNames) {
    const contentType = ctx.pkg.contentType(part);
    if (
      contentType !== `${contentTypePrefix}slideLayout+xml` &&
      contentType !== `${contentTypePrefix}slideMaster+xml`
    )
      continue;
    const root = ctx.pkg.xml(part);
    if (!root) continue;
    const label = root.name === 'sldLayout' ? 'Slide layout' : 'Slide master';
    const name =
      child(root, 'cSld')?.attrs['name']?.trim() || part.slice(part.lastIndexOf('/') + 1);
    containers.push({ part, root, templateLabel: `${label} "${name}"` });
  }
  for (const container of containers) {
    for (const shape of shapesOf(container)) {
      if (container.templateLabel && shape.name !== 'pic') continue;
      const cNvPr = nvProps(shape);
      if (!cNvPr) continue;
      let kind: string | undefined;
      if (shape.name === 'pic') {
        const nvPr = child(child(shape, 'nvPicPr'), 'nvPr');
        const media = nvPr
          ? findAll(nvPr, 'audioFile').length + findAll(nvPr, 'videoFile').length
          : 0;
        kind = media > 0 ? 'media object' : 'picture';
      } else if (shape.name === 'graphicFrame') {
        const uri = findAll(shape, 'graphicData')[0]?.attrs['uri'] ?? '';
        if (uri.endsWith('/table')) continue;
        if (uri.endsWith('/chart') || uri.endsWith('/chartex')) kind = 'chart';
        else if (uri.endsWith('/diagram')) kind = 'diagram';
        else kind = 'embedded object';
      } else if (shape.name === 'sp') {
        const fill = child(child(shape, 'spPr'), 'blipFill');
        if (fill) kind = 'picture-filled shape';
      }
      if (!kind) continue;
      if (isOn(cNvPr.attrs['hidden'], false)) continue;
      images++;
      const decorative = findAll(cNvPr, 'decorative').some((x) => isOn(x.attrs['val'], true));
      if (decorative) continue;
      const name = cNvPr.attrs['name'];
      const { alt, title, titleOnly } = drawingAlt(cNvPr);
      const description = `${kind}${name ? ` "${name}"` : ''}`;
      const loc = container.slide
        ? slideLoc(container.slide, description)
        : { part: container.part, description: `${container.templateLabel}, ${description}` };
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
  }
  ctx.stats['images'] = images;
};

const mediaRule: PptxRule = (ctx, emit) => {
  for (const slide of ctx.slides) {
    for (const shape of shapesOf(slide)) {
      if (shape.name !== 'pic') continue;
      const nvPr = child(child(shape, 'nvPicPr'), 'nvPr');
      if (!nvPr) continue;
      let hasMedia = false;
      walk(nvPr, (n) => {
        if (MEDIA_NAMES.has(n.name)) hasMedia = true;
      });
      if (!hasMedia) continue;
      emit(
        makeFinding(
          'media-alternatives',
          'The slide contains audio or video. Check that captions, a transcript and (for video) audio description or a media alternative exist; this cannot be verified automatically.',
          slideLoc(slide, shapeLabel(shape)),
        ),
      );
    }
  }
};

// ---------------------------------------------------------------- tables

const tableRules: PptxRule = (ctx, emit) => {
  let tables = 0;
  for (const slide of ctx.slides) {
    for (const frame of shapesOf(slide)) {
      if (frame.name !== 'graphicFrame') continue;
      const tbl = findAll(frame, 'tbl', { skipSubtree: SKIP_FALLBACK })[0];
      if (!tbl) continue;
      tables++;
      const rows = childrenNamed(tbl, 'tr');
      const cols = childrenNamed(child(tbl, 'tblGrid'), 'gridCol').length;
      const loc = slideLoc(slide, shapeLabel(frame).replace('shape', 'table'));
      const firstText = rows[0] ? truncate(rowText(rows[0]), 60) : '';
      if (rows.length >= 2 && cols >= 2 && !isOn(child(tbl, 'tblPr')?.attrs['firstRow'], false)) {
        emit(
          makeFinding(
            'table-header',
            `The table (${rows.length} rows, ${cols} columns) has no header row (Table Design > Header Row).`,
            loc,
            { excerpt: firstText },
          ),
        );
      }
      let merged = 0;
      for (const tc of findAll(tbl, 'tc')) {
        const a = tc.attrs;
        if (
          Number(a['gridSpan'] ?? '1') > 1 ||
          Number(a['rowSpan'] ?? '1') > 1 ||
          isOn(a['hMerge'], false) ||
          isOn(a['vMerge'], false)
        ) {
          merged++;
        }
      }
      if (merged > 0) {
        emit(
          makeFinding(
            'table-merged-cells',
            `The table has ${merged} merged or split cell${merged === 1 ? '' : 's'}; merged cells make table navigation harder for screen reader users.`,
            loc,
            { excerpt: firstText },
          ),
        );
      }
    }
  }
  ctx.stats['tables'] = tables;
};

function rowText(tr: XNode): string {
  return childrenNamed(tr, 'tc')
    .map((tc) => {
      let s = '';
      walk(tc, (n) => {
        if (n.name === 't') s += n.text;
      });
      return s.trim();
    })
    .join(' | ');
}

// ---------------------------------------------------------------- links

interface SlideLink {
  text: string;
  target: string;
  slide: Slide;
  shape: XNode;
}

function collectLinks(ctx: PptxContext): SlideLink[] {
  const out: SlideLink[] = [];
  for (const slide of ctx.slides) {
    for (const shape of shapesOf(slide)) {
      const body = shape.name === 'sp' ? child(shape, 'txBody') : undefined;
      const paragraphs = body ? childrenNamed(body, 'p') : [];
      if (shape.name === 'graphicFrame') {
        for (const tc of findAll(shape, 'tc')) {
          for (const p of childrenNamed(child(tc, 'txBody'), 'p')) paragraphs.push(p);
        }
      }
      for (const p of paragraphs) {
        let cur: { key: string; text: string; target: string } | undefined;
        const flush = (): void => {
          if (cur) out.push({ text: cur.text, target: cur.target, slide, shape });
          cur = undefined;
        };
        for (const r of p.children) {
          if (r.name !== 'r') {
            if (r.name === 'br') continue;
            continue;
          }
          const link = child(child(r, 'rPr'), 'hlinkClick');
          if (!link) {
            flush();
            continue;
          }
          const rid = relAttr(link) ?? '';
          const action = link.attrs['action'] ?? '';
          const rel = rid ? slide.rels.get(rid) : undefined;
          const target = rel ? rel.target : action;
          const key = `${rid}|${action}`;
          const t = child(r, 't')?.text ?? '';
          if (cur && cur.key === key) cur.text += t;
          else {
            flush();
            cur = { key, text: t, target };
          }
        }
        flush();
      }
    }
  }
  return out;
}

const linkRules: PptxRule = (ctx, emit) => {
  const links = collectLinks(ctx);
  ctx.stats['links'] = links.length;
  for (const l of links) {
    const issue = linkTextIssue(l.text);
    if (!issue) continue;
    const loc = slideLoc(l.slide, `link in ${shapeLabel(l.shape)}`);
    if (issue === 'empty') {
      emit(
        makeFinding('link-text', 'The hyperlink has no visible text.', loc, { severity: 'error' }),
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
  const groups = new Map<string, SlideLink[]>();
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
      const first = g[0] as SlideLink;
      emit(
        makeFinding(
          'link-text-duplicate',
          `${g.length} links share the text "${truncate(first.text, 40)}" but point to ${targets.size} different targets.`,
          slideLoc(first.slide, `link in ${shapeLabel(first.shape)}`),
          { excerpt: first.text },
        ),
      );
    }
  }
};

// ---------------------------------------------------------------- timing

const autoAdvance: PptxRule = (ctx, emit) => {
  for (const slide of ctx.slides) {
    for (const t of findAll(slide.root, 'transition', { skipSubtree: SKIP_FALLBACK })) {
      const adv = t.attrs['advTm'];
      if (adv === undefined) continue;
      const ms = Number(adv);
      emit(
        makeFinding(
          'auto-advance',
          `The slide advances automatically after ${Number.isFinite(ms) ? ms / 1000 : adv} s; viewers cannot control the pace (Transitions > Advance Slide > After).`,
          slideLoc(slide),
        ),
      );
      break;
    }
  }
};

// ---------------------------------------------------------------- reading order

interface ContentShape {
  shape: XNode;
  rect: Rect | undefined;
  isTitle: boolean;
}

function contentShapes(ctx: PptxContext, slide: Slide): ContentShape[] {
  const out: ContentShape[] = [];
  for (const s of topLevelShapes(slide)) {
    const cNvPr = nvProps(s);
    if (cNvPr && isOn(cNvPr.attrs['hidden'], false)) continue;
    const ph = placeholder(s);
    const type = ph?.attrs['type'];
    if (type === 'dt' || type === 'ftr' || type === 'sldNum') continue;
    let content = false;
    if (s.name === 'sp') content = shapeText(s).trim().length > 0;
    else if (s.name === 'pic' || s.name === 'graphicFrame' || s.name === 'grpSp') {
      const decorative = cNvPr
        ? findAll(cNvPr, 'decorative').some((x) => isOn(x.attrs['val'], true))
        : false;
      content = !decorative;
    }
    if (!content) continue;
    out.push({
      shape: s,
      rect: ctx.placeholderRect(s, slide),
      isTitle: type === 'title' || type === 'ctrTitle',
    });
  }
  return out;
}

function visualOrder(items: ContentShape[], slideH: number): ContentShape[] {
  const sorted = [...items].sort((a, b) => (a.rect?.y ?? 0) - (b.rect?.y ?? 0));
  const tol = slideH * 0.1;
  const rows: ContentShape[][] = [];
  let rowTop = -Infinity;
  for (const it of sorted) {
    const y = it.rect?.y ?? 0;
    if (rows.length === 0 || y > rowTop + tol) {
      rows.push([it]);
      rowTop = y;
    } else (rows[rows.length - 1] as ContentShape[]).push(it);
  }
  return rows.flatMap((r) => r.sort((a, b) => (a.rect?.x ?? 0) - (b.rect?.x ?? 0)));
}

const readingOrder: PptxRule = (ctx, emit) => {
  for (const slide of ctx.slides) {
    const items = contentShapes(ctx, slide);
    if (items.length < 2) continue;
    const titleIdx = items.findIndex((i) => i.isTitle);
    if (titleIdx > 0) {
      emit(
        makeFinding(
          'reading-order',
          `The title is read at position ${titleIdx + 1} of ${items.length}; move it first in the Selection Pane order (screen readers read the list bottom to top).`,
          slideLoc(slide, shapeLabel((items[titleIdx] as ContentShape).shape)),
        ),
      );
      continue;
    }
    if (items.length < 3 || items.some((i) => !i.rect)) continue;
    const visual = visualOrder(items, ctx.slideH);
    const pos = new Map(visual.map((v, i) => [v, i]));
    let discordant = 0;
    let pairs = 0;
    for (let i = 0; i < items.length; i++) {
      for (let j = i + 1; j < items.length; j++) {
        pairs++;
        if (
          (pos.get(items[i] as ContentShape) as number) >
          (pos.get(items[j] as ContentShape) as number)
        ) {
          discordant++;
        }
      }
    }
    if (discordant / pairs >= 0.4) {
      const label = (c: ContentShape): string => nvProps(c.shape)?.attrs['name'] ?? c.shape.name;
      emit(
        makeFinding(
          'reading-order',
          `The stored reading order differs from the visual order (${discordant} of ${pairs} pairs). Stored: ${items.slice(0, 6).map(label).join(' > ')}; visual: ${visual.slice(0, 6).map(label).join(' > ')}.`,
          slideLoc(slide),
        ),
      );
    }
  }
};

// ---------------------------------------------------------------- contrast

type Fill = { kind: 'solid'; rgb: Rgb } | { kind: 'none' } | { kind: 'unknown' };

function shapeFill(ctx: PptxContext, shape: XNode, slide: Slide): Fill {
  const spPr = child(shape, 'spPr');
  const fill = spPr?.children.find((c) =>
    ['solidFill', 'noFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'].includes(c.name),
  );
  if (fill?.name === 'solidFill') {
    const rgb = ctx.resolveColor(fill.children[0], slide);
    return rgb ? { kind: 'solid', rgb } : { kind: 'unknown' };
  }
  if (fill?.name === 'noFill') return { kind: 'none' };
  if (fill) return { kind: 'unknown' };
  const fillRef = child(child(shape, 'style'), 'fillRef');
  if (fillRef && Number(fillRef.attrs['idx']) > 0) return { kind: 'unknown' };
  return { kind: 'none' };
}

/** Rectangles of anything on layout/master/slide that could sit behind text. */
function layerRects(slide: Slide, slideRect: Rect, exceptShape: XNode | undefined): Rect[] {
  const rects: Rect[] = [];
  const consider = (root: XNode | undefined, isSlide: boolean): void => {
    const tree = child(child(root, 'cSld'), 'spTree');
    if (!tree) return;
    const visit = (n: XNode, groupRect: Rect | undefined): void => {
      for (const c of n.children) {
        if (c.name === 'AlternateContent') {
          const ch = child(c, 'Choice');
          if (ch) visit(ch, groupRect);
          continue;
        }
        if (!SHAPE_NAMES.has(c.name) || c === exceptShape) continue;
        const rect = rectOf(shapeXfrm(c)) ?? groupRect ?? slideRect;
        if (c.name === 'grpSp') {
          visit(c, rect);
          continue;
        }
        if (c.name === 'cxnSp') continue;
        if (!isSlide && placeholder(c)) continue;
        let layered = false;
        if (c.name === 'pic') layered = true;
        else if (c.name === 'graphicFrame') layered = true;
        else if (c.name === 'sp') {
          const spPr = child(c, 'spPr');
          const hasFill = spPr?.children.some((x) =>
            ['solidFill', 'gradFill', 'blipFill', 'pattFill'].includes(x.name),
          );
          const styled = Number(child(child(c, 'style'), 'fillRef')?.attrs['idx'] ?? '0') > 0;
          layered = !!hasFill || (styled && !spPr?.children.some((x) => x.name === 'noFill'));
        }
        if (layered) rects.push(rect);
      }
    };
    visit(tree, undefined);
  };
  consider(slide.root, true);
  consider(slide.layoutRoot, false);
  consider(slide.masterRoot, false);
  return rects;
}

interface PContrastHit {
  count: number;
  slide: Slide;
  shape: XNode;
  excerpt: string;
  ratio: number;
  need: number;
  fg: Rgb;
  bg: Rgb;
}

const contrastRule: PptxRule = (ctx, emit) => {
  for (const slide of ctx.slides) {
    const slideRect: Rect = { x: 0, y: 0, w: ctx.slideW, h: ctx.slideH };
    const slideBg = ctx.slideBackground(slide);
    const hits = new Map<string, PContrastHit>();
    for (const shape of shapesOf(slide)) {
      if (shape.name !== 'sp') continue;
      const body = child(shape, 'txBody');
      if (!body) continue;
      const own = shapeFill(ctx, shape, slide);
      let bg: Rgb | undefined;
      if (own.kind === 'solid') bg = own.rgb;
      else if (own.kind === 'none') {
        if (!slideBg) continue;
        const rect = ctx.placeholderRect(shape, slide) ?? slideRect;
        if (layerRects(slide, slideRect, shape).some((r) => overlaps(r, rect))) continue;
        bg = slideBg;
      } else continue;
      for (const p of childrenNamed(body, 'p')) {
        for (const r of childrenNamed(p, 'r')) {
          const text = child(r, 't')?.text ?? '';
          if (!text.trim()) continue;
          const rPr = child(r, 'rPr');
          const fillEl = rPr?.children.find((c) => c.name === 'solidFill');
          if (!fillEl) continue;
          const fg = ctx.resolveColor(fillEl.children[0], slide);
          if (!fg) continue;
          const sz = Number(rPr?.attrs['sz']);
          const need = requiredRatio(
            Number.isFinite(sz) && sz > 0 ? sz / 100 : undefined,
            isOn(rPr?.attrs['b'], false),
          );
          const ratio = contrastRatio(fg, bg);
          if (ratio >= need) continue;
          const key = `${toHex(fg)}|${toHex(bg)}|${need}`;
          const e = hits.get(key);
          if (e) e.count++;
          else hits.set(key, { count: 1, slide, shape, excerpt: text, ratio, need, fg, bg });
        }
      }
    }
    for (const e of hits.values()) {
      emit(
        makeFinding(
          'color-contrast',
          `Text colour #${toHex(e.fg)} on #${toHex(e.bg)} has contrast ${Math.floor(e.ratio * 100) / 100}:1; ${e.need}:1 is required (${e.count} text run${e.count === 1 ? '' : 's'}).`,
          slideLoc(slide, shapeLabel(e.shape)),
          { excerpt: e.excerpt },
        ),
      );
    }
  }
};

const RULE_RUNNERS: PptxRule[] = [
  documentTitle,
  documentLanguage,
  slideTitles,
  imageRules,
  mediaRule,
  tableRules,
  linkRules,
  autoAdvance,
  readingOrder,
  contrastRule,
];

export function runPptxRules(
  pkg: OpcPackage,
  info: PackageInfo,
  enabled: (id: string) => boolean,
): { findings: Finding[]; stats: Record<string, number> } {
  const ctx = new PptxContext(pkg, info);
  const findings: Finding[] = [];
  const emit: Emit = (f) => {
    if (enabled(f.ruleId)) findings.push(f);
  };
  for (const r of RULE_RUNNERS) r(ctx, emit);
  return { findings, stats: ctx.stats };
}
