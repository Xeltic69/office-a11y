import { readdir, readFile, stat, writeFile } from 'node:fs/promises';
import { basename, join } from 'node:path';
import { checkOffice, listRules } from './check.js';
import { formatText } from './format.js';
import { toSarif } from './sarif.js';
import { OfficeA11yError, type Report, type Severity } from './types.js';
import { VERSION } from './index.js';

const EXTENSIONS = [
  '.docx',
  '.docm',
  '.dotx',
  '.pptx',
  '.pptm',
  '.ppsx',
  '.potx',
  '.xlsx',
  '.xlsm',
  '.xltx',
];

export interface CliIo {
  out: (s: string) => void;
  err: (s: string) => void;
  readStdin: () => Promise<Uint8Array>;
}

const defaultIo: CliIo = {
  out: (s) => void process.stdout.write(s),
  err: (s) => void process.stderr.write(s),
  readStdin: async () => {
    const chunks: Buffer[] = [];
    for await (const c of process.stdin) chunks.push(c as Buffer);
    return Buffer.concat(chunks);
  },
};

export const HELP = `office-a11y ${VERSION}
Accessibility checker for DOCX, PPTX and XLSX files (WCAG 2.2, EN 301 549 clause 10).

Usage:
  office-a11y [options] <file-or-directory>...
  office-a11y [options] -            read one file from standard input

Options:
  -f, --format <text|json|sarif>   output format (default: text)
  -o, --output <file>              write the report to a file instead of stdout
      --fail-on <level>            exit with 1 when findings at this level or worse exist:
                                   error (default), warning, review, none
      --only <ids>                 comma separated rule ids: run only these rules
      --disable <ids>              comma separated rule ids: skip these rules
      --list-rules                 print the rule catalogue (use -f json for JSON) and exit
  -h, --help                       show this help
  -v, --version                    show the version

Directories are searched recursively for ${EXTENSIONS.join(', ')}.
Exit codes: 0 = nothing at or above --fail-on, 1 = findings, 2 = usage error or a file
could not be read or analysed.

Automated checks find only part of the accessibility issues; a clean run is not a
statement of conformance.
`;

interface Options {
  format: 'text' | 'json' | 'sarif';
  output?: string;
  failOn: Severity | 'none';
  only: string[];
  disable: string[];
  listRules: boolean;
  help: boolean;
  version: boolean;
  inputs: string[];
}

class UsageError extends Error {}

function splitIds(v: string): string[] {
  return v
    .split(',')
    .map((s) => s.trim())
    .filter(Boolean);
}

export function parseArgs(argv: string[]): Options {
  const o: Options = {
    format: 'text',
    failOn: 'error',
    only: [],
    disable: [],
    listRules: false,
    help: false,
    version: false,
    inputs: [],
  };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i] as string;
    const value = (): string => {
      const eq = a.indexOf('=');
      if (a.startsWith('--') && eq !== -1) return a.slice(eq + 1);
      const v = argv[++i];
      if (v === undefined) throw new UsageError(`Option ${a} needs a value.`);
      return v;
    };
    const name = a.startsWith('--') ? a.split('=')[0] : a;
    switch (name) {
      case '-h':
      case '--help':
        o.help = true;
        break;
      case '-v':
      case '--version':
        o.version = true;
        break;
      case '--list-rules':
        o.listRules = true;
        break;
      case '-f':
      case '--format': {
        const v = value();
        if (v !== 'text' && v !== 'json' && v !== 'sarif') {
          throw new UsageError(`Unknown format "${v}" (use text, json or sarif).`);
        }
        o.format = v;
        break;
      }
      case '-o':
      case '--output':
        o.output = value();
        break;
      case '--fail-on': {
        const v = value();
        if (v !== 'error' && v !== 'warning' && v !== 'review' && v !== 'none') {
          throw new UsageError(`Unknown --fail-on level "${v}".`);
        }
        o.failOn = v;
        break;
      }
      case '--only':
        o.only.push(...splitIds(value()));
        break;
      case '--disable':
        o.disable.push(...splitIds(value()));
        break;
      default:
        if (a.startsWith('-') && a !== '-') throw new UsageError(`Unknown option ${a}.`);
        o.inputs.push(a);
    }
  }
  return o;
}

async function expand(inputs: string[]): Promise<string[]> {
  const files: string[] = [];
  const visit = async (p: string): Promise<void> => {
    if (p === '-') {
      files.push(p);
      return;
    }
    const s = await stat(p);
    if (s.isDirectory()) {
      const entries = (await readdir(p)).sort();
      for (const e of entries) {
        if (e === 'node_modules' || e === '.git') continue;
        const full = join(p, e);
        const es = await stat(full);
        if (es.isDirectory()) await visit(full);
        else if (isOffice(e)) files.push(full);
      }
    } else {
      files.push(p);
    }
  };
  for (const i of inputs) await visit(i);
  return files;
}

function isOffice(name: string): boolean {
  const lower = name.toLowerCase();
  return !lower.startsWith('~$') && EXTENSIONS.some((e) => lower.endsWith(e));
}

const RANK: Record<Severity, number> = { error: 0, warning: 1, review: 2 };

export async function main(argv: string[], io: CliIo = defaultIo): Promise<number> {
  let opts: Options;
  try {
    opts = parseArgs(argv);
  } catch (e) {
    if (!(e instanceof UsageError)) throw e;
    io.err(`office-a11y: ${e.message}\nTry "office-a11y --help".\n`);
    return 2;
  }
  if (opts.help) {
    io.out(HELP);
    return 0;
  }
  if (opts.version) {
    io.out(`${VERSION}\n`);
    return 0;
  }
  if (opts.listRules) {
    const rules = listRules();
    if (opts.format === 'json') io.out(JSON.stringify(rules, null, 2) + '\n');
    else {
      for (const r of rules) {
        io.out(
          `${r.id.padEnd(22)} ${r.severity.padEnd(8)} ${r.appliesTo.join('+').padEnd(10)} WCAG ${r.wcag.join(', ')} / EN 301 549 ${r.en301549.join(', ')}\n    ${r.title}\n`,
        );
      }
    }
    return 0;
  }
  if (opts.inputs.length === 0) {
    io.err('office-a11y: no input files.\nTry "office-a11y --help".\n');
    return 2;
  }

  let files: string[];
  try {
    files = await expand(opts.inputs);
  } catch (e) {
    io.err(`office-a11y: ${(e as Error).message}\n`);
    return 2;
  }
  if (files.length === 0) {
    io.err('office-a11y: no .docx, .pptx or .xlsx files found.\n');
    return 2;
  }

  const reports: Report[] = [];
  const failures: Array<{ file: string; error: string; code: string }> = [];
  for (const f of files) {
    try {
      const data = f === '-' ? await io.readStdin() : await readFile(f);
      const name = f === '-' ? 'stdin' : f;
      reports.push(
        checkOffice(new Uint8Array(data), {
          fileName: name,
          disable: opts.disable,
          only: opts.only,
        }),
      );
    } catch (e) {
      if (e instanceof OfficeA11yError) {
        failures.push({ file: f, error: e.message, code: e.code });
      } else if (e instanceof Error && e.message.startsWith('Unknown rule id')) {
        io.err(`office-a11y: ${e.message}\n`);
        return 2;
      } else {
        failures.push({ file: f, error: (e as Error).message, code: 'io' });
      }
    }
  }

  let text: string;
  if (opts.format === 'json') {
    text =
      JSON.stringify(
        {
          tool: { name: 'office-a11y', version: VERSION },
          disclaimer:
            'Automated checks find only part of the accessibility issues and do not certify conformance.',
          reports,
          errors: failures,
        },
        null,
        2,
      ) + '\n';
  } else if (opts.format === 'sarif') {
    text = JSON.stringify(toSarif(reports, VERSION), null, 2) + '\n';
  } else {
    text =
      formatText([...reports, ...failures.map((x) => ({ file: x.file, error: x.error }))]) + '\n';
  }
  if (opts.output) {
    await writeFile(opts.output, text, 'utf8');
    io.err(`office-a11y: report written to ${basename(opts.output)}\n`);
  } else {
    io.out(text);
  }
  for (const x of failures) {
    if (opts.format !== 'text') io.err(`office-a11y: ${x.file}: ${x.error}\n`);
  }

  if (failures.length > 0) return 2;
  if (opts.failOn === 'none') return 0;
  const limit = RANK[opts.failOn];
  const bad = reports.some((r) => r.findings.some((f) => RANK[f.severity] <= limit));
  return bad ? 1 : 0;
}
