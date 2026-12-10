import { makeFinding, truncate } from '../catalog.js';
import { contrastRatio, parseHex, requiredRatio, toHex, type Rgb } from '../color.js';
import type { OpcPackage, PackageInfo } from '../package.js';
import type { Finding, Location } from '../types.js';
import { child, childrenNamed, findAll, relAttr, walk, type XNode } from '../xml.js';
import {
  SKIP_FALLBACK,
  altQualityIssue,
  coreTitle,
  drawingAlt,
  genericTitleReason,
  isOn,
  linkTextIssue,
  normalizeLinkText,
  normalizeTarget,
  titleOnlyFinding,
  type Emit,
} from './common.js';

/*
 * XLSX (SpreadsheetML, ECMA-376 Part 1 clause 18) rules. The rule set follows Microsoft's
 * "Accessibility best practices with Excel spreadsheets" (alternative text, table header rows,
 * descriptive sheet names, no merged cells, contrast, descriptive links) plus WCAG 1.4.1 for
 * negative numbers that are shown only in red, and the shared document title rule.
 */

interface Sheet {
  name: string;
  /** 1-based position in the workbook. */
  index: number;
  part: string;
  root: XNode;
  kind: 'worksheet' | 'chartsheet';
  state: string;
}

interface CellFormat {
  fontId: number;
  fillId: number;
  numFmtId: number;
}

interface Font {
  color: Rgb | 'auto' | 'unknown';
  sizePt: number | undefined;
  bold: boolean;
}

function int(v: string | undefined, fallback = 0): number {
  const n = Number(v);
  return Number.isInteger(n) && n >= 0 ? n : fallback;
}

/** ARGB "FFRRGGBB" (or RRGGBB) to RGB; theme and indexed colours return 'unknown'. */
function spreadsheetColor(c: XNode | undefined): Rgb | 'auto' | 'unknown' {
  if (!c) return 'auto';
  if (isOn(c.attrs['auto'], false)) return 'auto';
  const rgb = c.attrs['rgb'];
  if (rgb === undefined) return 'unknown';
  const hex = rgb.length === 8 ? rgb.slice(2) : rgb;
  return parseHex(hex) ?? 'unknown';
}

class Styles {
  readonly xfs: CellFormat[] = [];
  readonly fonts: Font[] = [];
  /** Solid fill colour, undefined for "no fill", 'unknown' for patterns, gradients, theme colours. */
  readonly fills: Array<Rgb | 'unknown' | undefined> = [];
  readonly numFmts = new Map<number, string>();

  constructor(root: XNode | undefined) {
    if (!root) return;
    for (const f of childrenNamed(child(root, 'numFmts'), 'numFmt')) {
      this.numFmts.set(int(f.attrs['numFmtId'], -1), f.attrs['formatCode'] ?? '');
    }
    for (const f of childrenNamed(child(root, 'fonts'), 'font')) {
      const sz = Number(child(f, 'sz')?.attrs['val']);
      const b = child(f, 'b');
      this.fonts.push({
        color: spreadsheetColor(child(f, 'color')),
        sizePt: Number.isFinite(sz) && sz > 0 ? sz : undefined,
        bold: !!b && isOn(b.attrs['val']),
      });
    }
    for (const f of childrenNamed(child(root, 'fills'), 'fill')) {
      const pf = child(f, 'patternFill');
      if (!pf) {
        this.fills.push('unknown');
        continue;
      }
      const type = pf.attrs['patternType'] ?? 'none';
      if (type === 'none') this.fills.push(undefined);
      else if (type === 'solid') {
        const c = spreadsheetColor(child(pf, 'fgColor'));
        this.fills.push(c === 'auto' ? 'unknown' : c);
      } else this.fills.push('unknown');
    }
    for (const xf of childrenNamed(child(root, 'cellXfs'), 'xf')) {
      this.xfs.push({
        fontId: int(xf.attrs['fontId']),
        fillId: int(xf.attrs['fillId']),
        numFmtId: int(xf.attrs['numFmtId']),
      });
    }
  }
}

/** Text of a shared string item or inline string (t and r/t, without phonetic runs). */
function richText(node: XNode | undefined): string {
  if (!node) return '';
  let s = '';
  for (const c of node.children) {
    if (c.name === 't') s += c.text;
    else if (c.name === 'r') s += child(c, 't')?.text ?? '';
  }
  return s;
}

/** Whether a shared or inline string carries own run colours (rich text). */
function hasRunColor(node: XNode | undefined): boolean {
  return !!node && childrenNamed(node, 'r').some((r) => !!child(child(r, 'rPr'), 'color'));
}

/** Split a number format code into its sections at ";" outside quotes and escapes. */
export function formatSections(code: string): string[] {
  const out: string[] = [];
  let cur = '';
  let quoted = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i] as string;
    if (!quoted && ch === '\\' && i + 1 < code.length) {
      cur += ch + code[++i];
      continue;
    }
    if (ch === '"') quoted = !quoted;
    if (ch === ';' && !quoted) {
      out.push(cur);
      cur = '';
      continue;
    }
    cur += ch;
  }
  out.push(cur);
  return out;
}

/**
 * True when a number format shows negative numbers in red without any other indicator: the
 * second (negative) section contains [Red] but no minus sign, no parentheses and no literal text.
 * `_x` (space as wide as x) and `*x` (repeat x to fill) do not display x as an indicator.
 */
export function isRedOnlyNegative(code: string): boolean {
  const sections = formatSections(code);
  if (sections.length < 2) return false;
  const neg = sections[1] as string;
  if (!/\[red\]/i.test(neg)) return false;
  let rest = '';
  let literal = false;
  for (let i = 0; i < neg.length; i++) {
    const ch = neg[i] as string;
    if (ch === '[') {
      const end = neg.indexOf(']', i);
      i = end === -1 ? neg.length : end;
    } else if (ch === '_' || ch === '*') {
      i++;
    } else if (ch === '\\') {
      const next = neg[++i];
      if (next !== undefined && next.trim()) literal = true;
    } else if (ch === '"') {
      const end = neg.indexOf('"', i + 1);
      const text = neg.slice(i + 1, end === -1 ? neg.length : end);
      if (text.trim()) literal = true;
      i = end === -1 ? neg.length : end;
    } else rest += ch;
  }
  return !literal && !/[-()−]/.test(rest);
}

const DEFAULT_SHEET_NAME =
  /^(sheet|tabelle|feuil|hoja|foglio|planilha|plan|blad|ark|arkusz|taul|munkalap|list|chart|diagramm|graphique|gráfico|grafico)\s*\d+$/i;

const GENERIC_COLUMN = /^(column|spalte|colonne|columna|colonna|coluna|kolumn|kolom)\s*\d+$/i;

type XlsxRule = (ctx: XlsxContext, emit: Emit) => void;

export class XlsxContext {
  readonly sheets: Sheet[] = [];
  readonly styles: Styles;
  readonly sharedStrings: XNode[] = [];
  readonly stats: Record<string, number> = {};

  constructor(
    readonly pkg: OpcPackage,
    readonly info: PackageInfo,
  ) {
    const wb = pkg.xml(info.mainPart);
    if (!wb) throw new Error('workbook part is not well-formed XML');
    const rels = pkg.rels(info.mainPart);
    const byId = new Map(rels.map((r) => [r.id, r]));
    const stylesRel = rels.find((r) => !r.external && r.type.endsWith('/styles'));
    this.styles = new Styles(stylesRel ? pkg.xml(stylesRel.target) : undefined);
    const sstRel = rels.find((r) => !r.external && r.type.endsWith('/sharedStrings'));
    const sst = sstRel ? pkg.xml(sstRel.target) : undefined;
    if (sstRel && pkg.has(sstRel.target) && !sst) {
      throw new Error(`shared strings part ${sstRel.target} is not well-formed XML`);
    }
    this.sharedStrings = childrenNamed(sst, 'si');
    let index = 0;
    for (const s of childrenNamed(child(wb, 'sheets'), 'sheet')) {
      index++;
      const id = relAttr(s);
      const rel = id ? byId.get(id) : undefined;
      if (!rel || rel.external) continue;
      const kind = rel.type.endsWith('/worksheet')
        ? 'worksheet'
        : rel.type.endsWith('/chartsheet')
          ? 'chartsheet'
          : undefined;
      if (!kind) continue; // dialog and macro sheets are not checked
      const root = pkg.xml(rel.target);
      if (!root) {
        if (pkg.has(rel.target)) throw new Error(`sheet part ${rel.target} is not well-formed XML`);
        continue;
      }
      this.sheets.push({
        name: s.attrs['name'] ?? `sheet ${index}`,
        index,
        part: rel.target,
        root,
        kind,
        state: s.attrs['state'] ?? 'visible',
      });
    }
  }

  /** Sheets a user can see; hidden and very hidden sheets are not presented to anyone. */
  visibleSheets(): Sheet[] {
    return this.sheets.filter((s) => s.state === 'visible');
  }

  loc(sheet: Sheet, extra?: string): Location {
    const base = `sheet "${sheet.name}"`;
    return { part: sheet.part, sheet: sheet.name, description: extra ? `${base}, ${extra}` : base };
  }

  /** Displayed string of a cell (shared, inline, formula string or raw value). */
  cellText(c: XNode): string {
    const t = c.attrs['t'] ?? 'n';
    if (t === 'inlineStr') return richText(child(c, 'is'));
    const v = child(c, 'v')?.text ?? '';
    if (t === 's') return richText(this.sharedStrings[int(v, -1)]);
    return v;
  }

  /** The string item of a shared or inline string cell, for rich-text checks. */
  cellString(c: XNode): XNode | undefined {
    const t = c.attrs['t'];
    if (t === 'inlineStr') return child(c, 'is');
    if (t === 's') return this.sharedStrings[int(child(c, 'v')?.text, -1)];
    return undefined;
  }
}

function cells(sheet: Sheet): XNode[] {
  return findAll(sheet.root, 'c');
}

// ---------------------------------------------------------------- workbook level

const documentTitle: XlsxRule = (ctx, emit) => {
  const title = coreTitle(ctx.pkg, ctx.info.corePart);
  const loc = {
    part: ctx.info.corePart ?? 'docProps/core.xml',
    description: 'document properties',
  };
  if (!title) {
    emit(
      makeFinding(
        'document-title',
        'The workbook has no title in its properties (File > Info > Title).',
        loc,
      ),
    );
    return;
  }
  const generic = genericTitleReason(title);
  if (generic) {
    emit(
      makeFinding('document-title', `The workbook title is not descriptive: ${generic}.`, loc, {
        severity: 'warning',
        excerpt: title,
      }),
    );
  }
};

const sheetNames: XlsxRule = (ctx, emit) => {
  ctx.stats['sheets'] = ctx.sheets.length;
  ctx.stats['hiddenSheets'] = ctx.sheets.length - ctx.visibleSheets().length;
  for (const s of ctx.visibleSheets()) {
    if (DEFAULT_SHEET_NAME.test(s.name.trim())) {
      emit(
        makeFinding(
          'sheet-name',
          `The ${s.kind === 'chartsheet' ? 'chart sheet' : 'sheet'} tab has the default name "${s.name}"; a descriptive name helps users find content.`,
          ctx.loc(s),
          { excerpt: s.name },
        ),
      );
    }
  }
};

// ---------------------------------------------------------------- images and charts

const imageRules: XlsxRule = (ctx, emit) => {
  let images = 0;
  for (const sheet of ctx.visibleSheets()) {
    for (const rel of ctx.pkg.rels(sheet.part)) {
      if (rel.external || !rel.type.endsWith('/drawing')) continue;
      const drawing = ctx.pkg.xml(rel.target);
      if (!drawing) continue;
      walk(
        drawing,
        (shape) => {
          let kind: string | undefined;
          let nv: XNode | undefined;
          if (shape.name === 'pic') {
            kind = 'picture';
            nv = child(child(shape, 'nvPicPr'), 'cNvPr');
          } else if (shape.name === 'graphicFrame') {
            const uri = findAll(shape, 'graphicData')[0]?.attrs['uri'] ?? '';
            if (uri.endsWith('/chart') || uri.endsWith('/chartex')) kind = 'chart';
            else if (uri.endsWith('/diagram')) kind = 'diagram';
            else kind = 'embedded object';
            nv = child(child(shape, 'nvGraphicFramePr'), 'cNvPr');
          } else if (shape.name === 'sp' && child(child(shape, 'spPr'), 'blipFill')) {
            kind = 'picture-filled shape';
            nv = child(child(shape, 'nvSpPr'), 'cNvPr');
          }
          if (!kind || !nv || isOn(nv.attrs['hidden'], false)) return;
          images++;
          if (findAll(nv, 'decorative').some((x) => isOn(x.attrs['val'], true))) return;
          const name = nv.attrs['name'];
          const loc = ctx.loc(sheet, `${kind}${name ? ` "${name}"` : ''}`);
          const { alt, title, titleOnly } = drawingAlt(nv);
          if (titleOnly) {
            emit(titleOnlyFinding(kind, title, loc));
            return;
          }
          if (!alt) {
            emit(
              makeFinding(
                'image-alt-missing',
                `The ${kind} has no alternative text and is not marked as decorative.`,
                loc,
              ),
            );
            return;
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
        },
        { skipSubtree: SKIP_FALLBACK },
      );
    }
  }
  ctx.stats['images'] = images;
};

// ---------------------------------------------------------------- tables and merged cells

const tableRules: XlsxRule = (ctx, emit) => {
  let tables = 0;
  for (const sheet of ctx.visibleSheets()) {
    if (sheet.kind !== 'worksheet') continue;
    for (const rel of ctx.pkg.rels(sheet.part)) {
      if (rel.external || !rel.type.endsWith('/table')) continue;
      const t = ctx.pkg.xml(rel.target);
      if (!t) continue;
      tables++;
      const name = t.attrs['displayName'] ?? t.attrs['name'] ?? '';
      const loc = ctx.loc(sheet, `table "${name}" (${t.attrs['ref'] ?? '?'})`);
      // ECMA-376 Part 1 clause 18.5 (tables): headerRowCount defaults to 1; 0 means the table has no header row.
      if (int(t.attrs['headerRowCount'], 1) === 0) {
        emit(
          makeFinding(
            'table-header',
            'The table has no header row, so screen readers cannot announce column headers.',
            loc,
          ),
        );
        continue;
      }
      const cols = childrenNamed(child(t, 'tableColumns'), 'tableColumn');
      const generic = cols.filter((c) => GENERIC_COLUMN.test((c.attrs['name'] ?? '').trim()));
      if (cols.length > 0 && generic.length === cols.length) {
        emit(
          makeFinding(
            'table-header',
            `All ${cols.length} column headers of the table are generated placeholders (e.g. "${generic[0]?.attrs['name'] ?? ''}").`,
            loc,
            { severity: 'warning', excerpt: generic[0]?.attrs['name'] },
          ),
        );
      }
    }
    const merges = childrenNamed(child(sheet.root, 'mergeCells'), 'mergeCell')
      .map((m) => m.attrs['ref'] ?? '')
      .filter(Boolean);
    if (merges.length > 0) {
      const shown = merges.slice(0, 3).join(', ') + (merges.length > 3 ? ', …' : '');
      emit(
        makeFinding(
          'table-merged-cells',
          `The sheet has ${merges.length} merged cell range${merges.length === 1 ? '' : 's'} (${shown}); merged cells make navigation harder for screen reader users.`,
          ctx.loc(sheet),
        ),
      );
    }
  }
  ctx.stats['tables'] = tables;
};

// ---------------------------------------------------------------- links

interface SheetLink {
  text: string;
  target: string;
  sheet: Sheet;
  ref: string;
}

function collectLinks(ctx: XlsxContext): SheetLink[] {
  const out: SheetLink[] = [];
  for (const sheet of ctx.visibleSheets()) {
    if (sheet.kind !== 'worksheet') continue;
    const rels = new Map(ctx.pkg.rels(sheet.part).map((r) => [r.id, r]));
    const byRef = new Map<string, XNode>();
    for (const c of cells(sheet)) if (c.attrs['r']) byRef.set(c.attrs['r'], c);
    const linked = new Set<string>();
    for (const h of childrenNamed(child(sheet.root, 'hyperlinks'), 'hyperlink')) {
      const ref = h.attrs['ref'] ?? '';
      // A hyperlink can cover a range; its text is the text of the first cell.
      const first = ref.split(':')[0] ?? '';
      const cell = byRef.get(first);
      const display = h.attrs['display'];
      const text = cell ? ctx.cellText(cell) : (display ?? '');
      const id = relAttr(h);
      const rel = id ? rels.get(id) : undefined;
      const target = rel ? rel.target : h.attrs['location'] ? `#${h.attrs['location']}` : '';
      linked.add(first);
      out.push({ text, target, sheet, ref });
    }
    // HYPERLINK("target", "text") worksheet functions; the cached value is the displayed text.
    for (const c of byRef.values()) {
      const f = child(c, 'f')?.text ?? '';
      const m = /^\s*HYPERLINK\s*\(\s*(?:"((?:[^"]|"")*)")?/i.exec(f);
      if (!m || linked.has(c.attrs['r'] ?? '')) continue;
      out.push({
        text: ctx.cellText(c),
        target: (m[1] ?? '').replace(/""/g, '"'),
        sheet,
        ref: c.attrs['r'] ?? '',
      });
    }
  }
  return out;
}

const linkRules: XlsxRule = (ctx, emit) => {
  const links = collectLinks(ctx);
  ctx.stats['links'] = links.length;
  for (const l of links) {
    const issue = linkTextIssue(l.text);
    if (!issue) continue;
    const loc = ctx.loc(l.sheet, `cell ${l.ref}, link`);
    if (issue === 'empty') {
      emit(
        makeFinding(
          'link-text',
          'The hyperlink cell has no text, so screen readers announce only its address.',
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
  const groups = new Map<string, SheetLink[]>();
  for (const l of links) {
    const key = normalizeLinkText(l.text);
    if (!key || !l.target || /^\d+$/.test(key.replace(/\s/g, ''))) continue;
    const g = groups.get(key) ?? [];
    g.push(l);
    groups.set(key, g);
  }
  for (const g of groups.values()) {
    const targets = new Set(g.map((l) => normalizeTarget(l.target)));
    if (targets.size > 1) {
      const first = g[0] as SheetLink;
      emit(
        makeFinding(
          'link-text-duplicate',
          `${g.length} links share the text "${truncate(first.text, 40)}" but point to ${targets.size} different targets.`,
          ctx.loc(first.sheet, `cell ${first.ref}, link`),
          { excerpt: first.text },
        ),
      );
    }
  }
};

// ---------------------------------------------------------------- colour

interface ContrastHit {
  count: number;
  sheet: Sheet;
  ref: string;
  excerpt: string;
  ratio: number;
  need: number;
  fg: Rgb;
  bg: Rgb;
}

/**
 * Cell text contrast for explicit RGB font and solid fill colours. Theme and indexed colours,
 * pattern and gradient fills, rich-text runs with own colours and conditional formatting are
 * skipped, never guessed. A cell without fill is assumed to be on a white background.
 */
const colorRules: XlsxRule = (ctx, emit) => {
  const WHITE: Rgb = [255, 255, 255];
  const hits = new Map<string, ContrastHit>();
  const redOnly = new Map<number, { count: number; sheet: Sheet; ref: string; code: string }>();
  const redOnlyCache = new Map<number, boolean>();
  for (const sheet of ctx.visibleSheets()) {
    if (sheet.kind !== 'worksheet') continue;
    for (const c of cells(sheet)) {
      const xf = ctx.styles.xfs[int(c.attrs['s'])];
      if (!xf) continue;
      const t = c.attrs['t'] ?? 'n';
      // Red-only negative numbers (WCAG 1.4.1): only cells that actually hold a negative number.
      if (t === 'n') {
        const v = Number(child(c, 'v')?.text);
        const code = ctx.styles.numFmts.get(xf.numFmtId);
        if (code !== undefined && Number.isFinite(v) && v < 0) {
          let red = redOnlyCache.get(xf.numFmtId);
          if (red === undefined) {
            red = isRedOnlyNegative(code);
            redOnlyCache.set(xf.numFmtId, red);
          }
          if (red) {
            const e = redOnly.get(xf.numFmtId);
            if (e) e.count++;
            else redOnly.set(xf.numFmtId, { count: 1, sheet, ref: c.attrs['r'] ?? '?', code });
          }
        }
      }
      const text = ctx.cellText(c);
      if (!text.trim()) continue;
      const font = ctx.styles.fonts[xf.fontId];
      if (!font || font.color === 'auto' || font.color === 'unknown') continue;
      if (hasRunColor(ctx.cellString(c))) continue;
      const fill = ctx.styles.fills[xf.fillId];
      if (fill === 'unknown') continue;
      const bg = fill ?? WHITE;
      const need = requiredRatio(font.sizePt, font.bold);
      const ratio = contrastRatio(font.color, bg);
      if (ratio >= need) continue;
      const key = `${toHex(font.color)}|${toHex(bg)}|${need}`;
      const e = hits.get(key);
      if (e) e.count++;
      else
        hits.set(key, {
          count: 1,
          sheet,
          ref: c.attrs['r'] ?? '?',
          excerpt: text,
          ratio,
          need,
          fg: font.color,
          bg,
        });
    }
  }
  for (const e of hits.values()) {
    const assumed = e.bg.every((v) => v === 255) ? ', background assumed white' : '';
    emit(
      makeFinding(
        'color-contrast',
        `Text colour #${toHex(e.fg)} on #${toHex(e.bg)} has contrast ${Math.floor(e.ratio * 100) / 100}:1; ${e.need}:1 is required (${e.count} cell${e.count === 1 ? '' : 's'}${assumed}).`,
        ctx.loc(e.sheet, `cell ${e.ref}`),
        { excerpt: e.excerpt },
      ),
    );
  }
  for (const e of redOnly.values()) {
    emit(
      makeFinding(
        'color-negative-numbers',
        `${e.count} negative number${e.count === 1 ? ' is' : 's are'} shown only in red (number format "${truncate(e.code, 40)}"); add a minus sign or parentheses.`,
        ctx.loc(e.sheet, `cell ${e.ref}`),
        { excerpt: e.code },
      ),
    );
  }
};

const RULE_RUNNERS: XlsxRule[] = [
  documentTitle,
  sheetNames,
  imageRules,
  tableRules,
  linkRules,
  colorRules,
];

export function runXlsxRules(
  pkg: OpcPackage,
  info: PackageInfo,
  enabled: (id: string) => boolean,
): { findings: Finding[]; stats: Record<string, number> } {
  const ctx = new XlsxContext(pkg, info);
  const findings: Finding[] = [];
  const emit: Emit = (f) => {
    if (enabled(f.ruleId)) findings.push(f);
  };
  for (const r of RULE_RUNNERS) r(ctx, emit);
  return { findings, stats: ctx.stats };
}
