import { unzipSync, strFromU8 } from 'fflate';
import { parseXml, type XNode, XmlParseError } from './xml.js';
import { OfficeA11yError, type OfficeFormat } from './types.js';

/** Limits that protect against zip bombs. */
export const MAX_INPUT_BYTES = 256 * 1024 * 1024;
export const MAX_PART_BYTES = 64 * 1024 * 1024;
export const MAX_TOTAL_UNCOMPRESSED = 512 * 1024 * 1024;

export interface Relationship {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

/** A loaded Open Packaging Conventions package (only XML and .rels parts are decompressed). */
export class OpcPackage {
  private readonly files: Record<string, Uint8Array>;
  private readonly cache = new Map<string, XNode | null>();
  readonly partNames: string[];

  constructor(files: Record<string, Uint8Array>) {
    this.files = files;
    this.partNames = Object.keys(files);
  }

  has(part: string): boolean {
    return part in this.files;
  }

  /** Parse an XML part. Returns undefined if the part does not exist or is not well-formed. */
  xml(part: string): XNode | undefined {
    if (this.cache.has(part)) return this.cache.get(part) ?? undefined;
    const bytes = this.files[part];
    let node: XNode | null = null;
    if (bytes) {
      try {
        node = parseXml(decodeText(bytes));
      } catch (e) {
        if (!(e instanceof XmlParseError)) throw e;
        node = null;
      }
    }
    this.cache.set(part, node);
    return node ?? undefined;
  }

  /** Relationships of a part ("" = package level). */
  rels(part: string): Relationship[] {
    const relsPart = relsPartFor(part);
    const root = this.xml(relsPart);
    if (!root) return [];
    const out: Relationship[] = [];
    for (const r of root.children) {
      if (r.name !== 'Relationship') continue;
      const external = (r.attrs['TargetMode'] ?? '').toLowerCase() === 'external';
      const rawTarget = r.attrs['Target'] ?? '';
      out.push({
        id: r.attrs['Id'] ?? '',
        type: r.attrs['Type'] ?? '',
        target: external ? rawTarget : resolveTarget(part, rawTarget),
        external,
      });
    }
    return out;
  }

  /** Content type of a part according to [Content_Types].xml. */
  contentType(part: string): string | undefined {
    const root = this.xml('[Content_Types].xml');
    if (!root) return undefined;
    const lower = part.toLowerCase();
    let byDefault: string | undefined;
    for (const c of root.children) {
      if (
        c.name === 'Override' &&
        (c.attrs['PartName'] ?? '').replace(/^\//, '').toLowerCase() === lower
      ) {
        return c.attrs['ContentType'];
      }
      if (c.name === 'Default') {
        const ext = (c.attrs['Extension'] ?? '').toLowerCase();
        if (ext && lower.endsWith('.' + ext)) byDefault = c.attrs['ContentType'];
      }
    }
    return byDefault;
  }
}

function decodeText(bytes: Uint8Array): string {
  // UTF-16 with BOM is allowed by XML but never produced by Office; handle it anyway.
  if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder('utf-16le').decode(bytes);
  }
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder('utf-16be').decode(bytes);
  }
  return strFromU8(bytes);
}

export function relsPartFor(part: string): string {
  if (part === '') return '_rels/.rels';
  const i = part.lastIndexOf('/');
  const dir = i === -1 ? '' : part.slice(0, i + 1);
  const file = i === -1 ? part : part.slice(i + 1);
  return `${dir}_rels/${file}.rels`;
}

/** Resolve a relationship target against the source part to a package part name. */
export function resolveTarget(sourcePart: string, target: string): string {
  if (target.startsWith('/')) return normalizePath(target.slice(1));
  const i = sourcePart.lastIndexOf('/');
  const dir = i === -1 ? '' : sourcePart.slice(0, i + 1);
  return normalizePath(dir + target);
}

function normalizePath(p: string): string {
  const out: string[] = [];
  for (const seg of p.split('/')) {
    if (seg === '' || seg === '.') continue;
    if (seg === '..') out.pop();
    else out.push(seg);
  }
  return out.join('/');
}

export function openPackage(input: Uint8Array | ArrayBuffer): OpcPackage {
  const data = input instanceof Uint8Array ? input : new Uint8Array(input);
  if (data.length > MAX_INPUT_BYTES) {
    throw new OfficeA11yError('too-large', 'Input is larger than the supported maximum.');
  }
  if (
    data.length >= 8 &&
    data[0] === 0xd0 &&
    data[1] === 0xcf &&
    data[2] === 0x11 &&
    data[3] === 0xe0
  ) {
    throw new OfficeA11yError(
      'legacy-binary',
      'This is an OLE2 compound file: either a legacy binary .doc/.ppt file or a password-protected OOXML file. Only unencrypted .docx and .pptx are supported.',
    );
  }
  if (data.length < 4 || data[0] !== 0x50 || data[1] !== 0x4b) {
    throw new OfficeA11yError('not-a-zip', 'The input is not a ZIP-based Office Open XML file.');
  }
  let total = 0;
  let files: Record<string, Uint8Array>;
  try {
    files = unzipSync(data, {
      filter: (f) => {
        if (f.originalSize > MAX_PART_BYTES) {
          throw new OfficeA11yError('too-large', `Part ${f.name} is too large.`);
        }
        const lower = f.name.toLowerCase();
        const wanted = lower.endsWith('.xml') || lower.endsWith('.rels');
        if (wanted) {
          total += f.originalSize;
          if (total > MAX_TOTAL_UNCOMPRESSED) {
            throw new OfficeA11yError(
              'too-large',
              'Package expands to more than the supported maximum.',
            );
          }
        }
        return wanted;
      },
    });
  } catch (e) {
    if (e instanceof OfficeA11yError) throw e;
    throw new OfficeA11yError(
      'corrupt',
      `The ZIP container could not be read: ${(e as Error).message}`,
    );
  }
  return new OpcPackage(files);
}

const REL_OFFICE_DOC = '/officeDocument';
const REL_CORE = '/metadata/core-properties';

const DOCX_TYPES = [
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',
  'application/vnd.ms-word.document.macroEnabled.main+xml',
  'application/vnd.ms-word.template.macroEnabledTemplate.main+xml',
];
const PPTX_TYPES = [
  'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
  'application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml',
  'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml',
  'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml',
  'application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml',
  'application/vnd.ms-powerpoint.template.macroEnabledTemplate.main+xml',
];

const XLSX_TYPES = [
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml',
  'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
  'application/vnd.ms-excel.template.macroEnabled.main+xml',
];

export interface PackageInfo {
  format: OfficeFormat;
  mainPart: string;
  corePart: string | undefined;
}

export function detectFormat(pkg: OpcPackage): PackageInfo {
  if (!pkg.has('[Content_Types].xml')) {
    throw new OfficeA11yError(
      'unsupported',
      'ZIP file without [Content_Types].xml: not an Office Open XML package.',
    );
  }
  const rels = pkg.rels('');
  const main = rels.find((r) => !r.external && r.type.endsWith(REL_OFFICE_DOC));
  if (!main) {
    throw new OfficeA11yError('unsupported', 'The package has no officeDocument relationship.');
  }
  if (!pkg.has(main.target)) {
    throw new OfficeA11yError(
      'corrupt',
      `The main part ${main.target} named by the package relationships is missing.`,
    );
  }
  const ct = pkg.contentType(main.target) ?? '';
  let format: OfficeFormat | undefined;
  if (DOCX_TYPES.includes(ct)) format = 'docx';
  else if (PPTX_TYPES.includes(ct)) format = 'pptx';
  else if (XLSX_TYPES.includes(ct)) format = 'xlsx';
  if (!format) {
    if (ct.startsWith('application/vnd.ms-excel.sheet.binary')) {
      throw new OfficeA11yError(
        'unsupported',
        'Binary Excel workbooks (.xlsb) are not supported (only DOCX, PPTX and XLSX).',
      );
    }
    throw new OfficeA11yError(
      'unsupported',
      `Unsupported main part content type: ${ct || 'unknown'}.`,
    );
  }
  const core = rels.find((r) => !r.external && r.type.endsWith(REL_CORE));
  return { format, mainPart: main.target, corePart: core?.target };
}
