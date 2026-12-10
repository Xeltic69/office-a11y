import { makeFinding } from '../catalog.js';
import type { Finding, Location } from '../types.js';
import { child, type XNode } from '../xml.js';
import type { OpcPackage } from '../package.js';

export type Emit = (f: Finding) => void;

/** Skipping mc:Fallback avoids double counting content that exists once per rendering branch. */
export const SKIP_FALLBACK: ReadonlySet<string> = new Set(['Fallback']);

const GENERIC_TITLES =
  /^(document|doc|word document|presentation|powerpoint presentation|untitled|untitled document|slide|slides|new document|title|book|workbook|spreadsheet|excel workbook|mappe)\s*\d*$/i;

/** Returns a reason when the title is a placeholder, undefined when it looks usable. */
export function genericTitleReason(title: string): string | undefined {
  const t = title.trim();
  if (/\.(docx?|pptx?|dotx?|potx?|ppsx?|xlsx?|xlsm|xltx)$/i.test(t))
    return 'it looks like a file name';
  if (/^microsoft (word|powerpoint|excel)\s*-/i.test(t)) {
    return 'it is the default "Microsoft Word/PowerPoint/Excel -" title';
  }
  if (GENERIC_TITLES.test(t)) return 'it is a generic placeholder';
  return undefined;
}

/** Read `title` from docProps/core.xml (Dublin Core). Returns undefined when missing or empty. */
export function coreTitle(pkg: OpcPackage, corePart: string | undefined): string | undefined {
  if (!corePart) return undefined;
  const root = pkg.xml(corePart);
  if (!root) return undefined;
  const t = child(root, 'title');
  const text = t?.text.trim();
  return text ? text : undefined;
}

const BCP47_LIKE = /^[A-Za-z]{2,3}(-[A-Za-z0-9]{1,8})*$/;

export type LangStatus = 'ok' | 'invalid' | 'none-language';

export function langStatus(tag: string): LangStatus {
  const t = tag.trim();
  if (/^(zxx|und|x-none|none)$/i.test(t)) return 'none-language';
  return BCP47_LIKE.test(t) ? 'ok' : 'invalid';
}

/** Compare usable explicit tags without treating case or padding as a language change. */
export function isLanguageChange(tag: string | undefined, baseline: string): tag is string {
  return (
    tag !== undefined &&
    langStatus(tag) === 'ok' &&
    tag.trim().toLowerCase() !== baseline.trim().toLowerCase()
  );
}

const FILE_EXT = /\.(png|jpe?g|gif|bmp|tiff?|svg|emf|wmf|webp|heic|ico|mp4|mov|avi|wav|mp3)$/i;
const BARE_WORD =
  /^(image|picture|photo|photograph|graphic|figure|chart|diagram|icon|logo|screenshot|illustration|bild|grafik|foto|imagen|imagem|immagine)\s*\d*$/i;
const DEFAULT_NAME =
  /^(picture|image|graphic|chart|diagram|content placeholder|object|group|smartart graphic|screenshot|audio|video|media|table|bild|grafik)\s*\d+$/i;

/** Returns why an alternative text is not useful, or undefined when nothing suspicious. */
export function altQualityIssue(alt: string, objectName: string | undefined): string | undefined {
  const a = alt.trim();
  if (!a) return undefined;
  if (FILE_EXT.test(a)) return 'it looks like a file name';
  if (BARE_WORD.test(a)) return 'it is a bare generic word';
  if (objectName && a.toLowerCase() === objectName.trim().toLowerCase() && DEFAULT_NAME.test(a)) {
    return 'it repeats the default object name';
  }
  if (/description automatically generated/i.test(a)) {
    return 'it is auto-generated text ("Description automatically generated") that was not reviewed';
  }
  return undefined;
}

const GENERIC_LINK_TEXT = new Set([
  'here',
  'click here',
  'click',
  'link',
  'this link',
  'a link',
  'read more',
  'more',
  'learn more',
  'more info',
  'more information',
  'details',
  'see more',
  'this',
  'page',
  'this page',
  'website',
  'this website',
  'download',
  'go',
  'link to',
  'hier',
  'klick hier',
  'klicken sie hier',
  'mehr',
  'weiterlesen',
  'mehr erfahren',
  'ici',
  'cliquez ici',
  'aqui',
  'aquí',
  'haga clic aquí',
  'clic aquí',
]);

export type LinkIssue = 'empty' | 'generic' | 'url';

export function normalizeLinkText(text: string): string {
  return text
    .toLowerCase()
    .replace(/[^\p{L}\p{N}\s]/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function linkTextIssue(text: string): LinkIssue | undefined {
  const t = text.trim();
  if (!t) return 'empty';
  if (/^(https?:\/\/|www\.)\S+$/i.test(t)) return 'url';
  if (GENERIC_LINK_TEXT.has(normalizeLinkText(t))) return 'generic';
  return undefined;
}

export function normalizeTarget(target: string): string {
  return target.trim().replace(/\/+$/, '').toLowerCase();
}

/** Interpret an OOXML on/off attribute value; `whenMissing` applies when it is absent. */
export function isOn(v: string | undefined, whenMissing = true): boolean {
  if (v === undefined) return whenMissing;
  return !/^(0|false|off)$/i.test(v);
}

/**
 * Alternative text of a DrawingML object from its non-visual properties (wp:docPr, p:cNvPr,
 * xdr:cNvPr). ECMA-376 Part 1 defines `descr` as the alternative text; `title` is a separate
 * title/caption that current Office versions no longer expose in the Alt Text pane, so a
 * title alone is reported (`titleOnly`) instead of being accepted as alternative text.
 */
export function drawingAlt(nv: XNode): { alt: string; title: string; titleOnly: boolean } {
  const alt = (nv.attrs['descr'] ?? '').trim();
  const title = (nv.attrs['title'] ?? '').trim();
  return { alt, title, titleOnly: !alt && !!title };
}

/**
 * Target of a Word HYPERLINK field instruction (ECMA-376 Part 1, 17.16 fields), e.g.
 * `HYPERLINK "https://example.org" \o "tip"` or `HYPERLINK \l "_Toc1"`. Returns undefined when
 * the instruction is not a HYPERLINK field, "" when it has no target.
 */
export function hyperlinkFieldTarget(instr: string): string | undefined {
  const m = /^\s*HYPERLINK(?:\s+|$)([\s\S]*)$/i.exec(instr);
  if (!m) return undefined;
  const tokens = [...(m[1] as string).matchAll(/"([^"]*)"|(\S+)/g)].map((t) => ({
    quoted: t[1] !== undefined,
    v: (t[1] ?? t[2]) as string,
  }));
  let url = '';
  let anchor = '';
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i] as { quoted: boolean; v: string };
    if (!t.quoted && t.v.startsWith('\\')) {
      const sw = t.v.slice(1).toLowerCase();
      // \l bookmark, \o tooltip and \t target frame take an argument; \m and \n do not.
      if (sw === 'l' || sw === 'o' || sw === 't') {
        const arg = tokens[++i];
        if (sw === 'l' && arg) anchor = arg.v;
      }
      continue;
    }
    if (!url) url = t.v;
  }
  if (anchor) return url ? `${url}#${anchor}` : `#${anchor}`;
  return url;
}

/** Finding for an object that has a title but no alternative text (description). */
export function titleOnlyFinding(kind: string, title: string, loc: Location): Finding {
  return makeFinding(
    'image-alt-missing',
    `The ${kind} has only a title, no alternative text (description). ECMA-376 defines the description as the alternative text; current Office versions edit only the description.`,
    loc,
    { severity: 'warning', excerpt: title },
  );
}
