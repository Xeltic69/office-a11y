/**
 * Minimal, dependency-free XML reader for OOXML parts.
 *
 * Only what OOXML needs: elements, attributes, text, CDATA, comments, processing
 * instructions and the five predefined plus numeric character references. Names are
 * reduced to their local part (the namespace prefix is dropped) because every rule works
 * on one part at a time where local names are unambiguous. DOCTYPE declarations are
 * skipped and custom entities are never expanded, which rules out entity-expansion attacks.
 */

export interface XNode {
  /** Local element name without namespace prefix, e.g. "p" for "w:p". */
  name: string;
  /**
   * Attributes keyed by local name (prefix dropped), e.g. "val" for "w:val". Prefixed attributes
   * are additionally available under their qualified name, e.g. "r:id" (needed because
   * <p:sldId id="256" r:id="rId2"> has two attributes with the local name "id").
   */
  attrs: Record<string, string>;
  /** Child elements in document order. */
  children: XNode[];
  /** Concatenated direct text content (including CDATA). */
  text: string;
  parent: XNode | null;
}

export class XmlParseError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'XmlParseError';
  }
}

const NAMED_ENTITIES: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
};

function decodeEntities(s: string): string {
  if (s.indexOf('&') === -1) return s;
  return s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (m, ref: string) => {
    if (ref.startsWith('#x')) return safeCodePoint(parseInt(ref.slice(2), 16), m);
    if (ref.startsWith('#')) return safeCodePoint(parseInt(ref.slice(1), 10), m);
    return NAMED_ENTITIES[ref] ?? m;
  });
}

function safeCodePoint(cp: number, fallback: string): string {
  if (!Number.isFinite(cp) || cp < 0 || cp > 0x10ffff || (cp >= 0xd800 && cp <= 0xdfff)) {
    return fallback;
  }
  return String.fromCodePoint(cp);
}

function localName(qname: string): string {
  const i = qname.indexOf(':');
  return i === -1 ? qname : qname.slice(i + 1);
}

const MAX_DEPTH = 512;

/** Parse an XML document and return its root element. */
export function parseXml(input: string): XNode {
  let src = input;
  if (src.charCodeAt(0) === 0xfeff) src = src.slice(1);
  const len = src.length;
  let pos = 0;
  let root: XNode | null = null;
  let cur: XNode | null = null;
  let depth = 0;

  while (pos < len) {
    const lt = src.indexOf('<', pos);
    if (lt === -1) {
      break;
    }
    if (lt > pos && cur) {
      cur.text += decodeEntities(src.slice(pos, lt));
    }
    pos = lt;
    if (src.startsWith('<!--', pos)) {
      const end = src.indexOf('-->', pos + 4);
      if (end === -1) throw new XmlParseError('Unterminated comment');
      pos = end + 3;
    } else if (src.startsWith('<![CDATA[', pos)) {
      const end = src.indexOf(']]>', pos + 9);
      if (end === -1) throw new XmlParseError('Unterminated CDATA section');
      if (cur) cur.text += src.slice(pos + 9, end);
      pos = end + 3;
    } else if (src.startsWith('<?', pos)) {
      const end = src.indexOf('?>', pos + 2);
      if (end === -1) throw new XmlParseError('Unterminated processing instruction');
      pos = end + 2;
    } else if (src.startsWith('<!', pos)) {
      // DOCTYPE or similar: skip, honouring one level of [...] internal subset.
      let i = pos + 2;
      let bracket = 0;
      while (i < len) {
        const c = src[i];
        if (c === '[') bracket++;
        else if (c === ']') bracket--;
        else if (c === '>' && bracket <= 0) break;
        i++;
      }
      if (i >= len) throw new XmlParseError('Unterminated declaration');
      pos = i + 1;
    } else if (src.startsWith('</', pos)) {
      const end = src.indexOf('>', pos + 2);
      if (end === -1) throw new XmlParseError('Unterminated end tag');
      const name = localName(src.slice(pos + 2, end).trim());
      if (!cur || cur.name !== name) {
        throw new XmlParseError(`Unexpected end tag </${name}>`);
      }
      cur = cur.parent;
      depth--;
      pos = end + 1;
    } else {
      // Start tag
      let i = pos + 1;
      let quote = '';
      while (i < len) {
        const c = src[i];
        if (quote) {
          if (c === quote) quote = '';
        } else if (c === '"' || c === "'") {
          quote = c;
        } else if (c === '>') {
          break;
        }
        i++;
      }
      if (i >= len) throw new XmlParseError('Unterminated start tag');
      let body = src.slice(pos + 1, i);
      const selfClose = body.endsWith('/');
      if (selfClose) body = body.slice(0, -1);
      const nameMatch = /^\s*([^\s/>]+)/.exec(body);
      if (!nameMatch) throw new XmlParseError('Empty element name');
      const node: XNode = {
        name: localName(nameMatch[1] as string),
        attrs: {},
        children: [],
        text: '',
        parent: cur,
      };
      const attrRe = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
      const rest = body.slice(nameMatch[0].length);
      let m: RegExpExecArray | null;
      while ((m = attrRe.exec(rest)) !== null) {
        const qn = m[1] as string;
        if (qn === 'xmlns' || qn.startsWith('xmlns:')) continue;
        const ln = localName(qn);
        const value = decodeEntities((m[2] ?? m[3]) as string);
        // The first occurrence wins so that "w:val" is not shadowed by a later foreign "x:val".
        if (!(ln in node.attrs)) node.attrs[ln] = value;
        // Prefixed attributes are also kept under their qualified name (e.g. "r:id").
        if (ln !== qn) node.attrs[qn] = value;
      }
      if (cur) cur.children.push(node);
      else if (!root) root = node;
      else throw new XmlParseError('Multiple root elements');
      if (!selfClose) {
        cur = node;
        depth++;
        if (depth > MAX_DEPTH) throw new XmlParseError('Element nesting too deep');
      }
      pos = i + 1;
    }
  }
  if (cur) throw new XmlParseError(`Unclosed element <${cur.name}>`);
  if (!root) throw new XmlParseError('No root element');
  return root;
}

/** First direct child with the given local name. */
export function child(node: XNode | null | undefined, name: string): XNode | undefined {
  if (!node) return undefined;
  return node.children.find((c) => c.name === name);
}

/** All direct children with the given local name. */
export function childrenNamed(node: XNode | null | undefined, name: string): XNode[] {
  if (!node) return [];
  return node.children.filter((c) => c.name === name);
}

/** Follow a path of direct children, e.g. path(n, "rPr", "color"). */
export function path(node: XNode | null | undefined, ...names: string[]): XNode | undefined {
  let n: XNode | undefined | null = node;
  for (const nm of names) {
    n = child(n, nm);
    if (!n) return undefined;
  }
  return n ?? undefined;
}

export interface WalkOptions {
  /** Element names whose subtree is skipped (the element itself is still visited). */
  skipSubtree?: ReadonlySet<string>;
}

/** Depth-first, document-order walk. The visitor may return false to skip the subtree. */
export function walk(
  node: XNode,
  visit: (n: XNode) => boolean | void,
  opts: WalkOptions = {},
): void {
  const r = visit(node);
  if (r === false) return;
  if (opts.skipSubtree?.has(node.name)) return;
  for (const c of node.children) walk(c, visit, opts);
}

/** Collect all descendants (including the node) with the given local name. */
export function findAll(node: XNode, name: string, opts: WalkOptions = {}): XNode[] {
  const out: XNode[] = [];
  walk(
    node,
    (n) => {
      if (n.name === name) out.push(n);
    },
    opts,
  );
  return out;
}

/** True if the node has an ancestor (excluding itself) with the given name. */
export function hasAncestor(node: XNode, name: string): boolean {
  for (let p = node.parent; p; p = p.parent) if (p.name === name) return true;
  return false;
}

/** Relationship id attribute (r:id, r:embed, r:link) of an element. */
export function relAttr(node: XNode | undefined, name = 'id'): string | undefined {
  if (!node) return undefined;
  const direct = node.attrs[`r:${name}`];
  if (direct !== undefined) return direct;
  for (const k of Object.keys(node.attrs)) {
    if (k.endsWith(`:${name}`) && !k.startsWith('w:')) return node.attrs[k];
  }
  return undefined;
}
