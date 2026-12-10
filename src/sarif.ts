import { RULES } from './catalog.js';
import type { Finding, Report, Severity } from './types.js';

export const TOOL_NAME = 'office-a11y';
export const TOOL_URI = 'https://github.com/Xeltic69/office-a11y';
export const SARIF_SCHEMA = 'https://json.schemastore.org/sarif-2.1.0.json';

const LEVEL: Record<Severity, 'error' | 'warning' | 'note'> = {
  error: 'error',
  warning: 'warning',
  review: 'note',
};

export interface SarifLog {
  $schema: string;
  version: '2.1.0';
  runs: unknown[];
}

function fileUri(file: string): string {
  // SARIF artifactLocation.uri is a URI reference: use forward slashes and percent-encode.
  return file
    .replace(/\\/g, '/')
    .split('/')
    .map((seg) => encodeURIComponent(seg).replace(/%3A$/i, ':'))
    .join('/');
}

function logicalName(f: Finding): string {
  const parts: string[] = [f.location.part];
  if (f.location.description) parts.push(f.location.description);
  return parts.join(' / ');
}

/** Build a SARIF 2.1.0 log (one run) for one or more reports. */
export function toSarif(reports: Report[], toolVersion: string): SarifLog {
  const used = new Set<string>();
  for (const r of reports) for (const f of r.findings) used.add(f.ruleId);
  const rules = RULES.map((r) => ({
    id: r.id,
    name: r.id
      .split('-')
      .map((w) => w.charAt(0).toUpperCase() + w.slice(1))
      .join(''),
    shortDescription: { text: r.title },
    fullDescription: { text: r.description },
    helpUri: r.helpUri,
    defaultConfiguration: { level: LEVEL[r.severity] },
    properties: {
      tags: [
        'accessibility',
        ...r.wcag.map((s) => `wcag-${s}`),
        ...r.en301549.map((c) => `en301549-${c}`),
      ],
      appliesTo: r.appliesTo,
    },
  }));
  const index = new Map(rules.map((r, i) => [r.id, i]));
  const results = reports.flatMap((rep) =>
    rep.findings.map((f) => {
      const uri = fileUri(rep.file ?? `document.${rep.format}`);
      const result: Record<string, unknown> = {
        ruleId: f.ruleId,
        ruleIndex: index.get(f.ruleId),
        level: LEVEL[f.severity],
        message: { text: f.message },
        locations: [
          {
            physicalLocation: { artifactLocation: { uri } },
            logicalLocations: [{ fullyQualifiedName: logicalName(f), kind: 'member' }],
          },
        ],
        properties: {
          wcag: f.wcag,
          en301549: f.en301549,
          severity: f.severity,
          ...(f.location.slide !== undefined ? { slide: f.location.slide } : {}),
          ...(f.location.sheet !== undefined ? { sheet: f.location.sheet } : {}),
          ...(f.excerpt ? { excerpt: f.excerpt } : {}),
        },
      };
      return result;
    }),
  );
  const artifacts = reports.map((r) => ({
    location: { uri: fileUri(r.file ?? `document.${r.format}`) },
  }));
  return {
    $schema: SARIF_SCHEMA,
    version: '2.1.0',
    runs: [
      {
        tool: {
          driver: {
            name: TOOL_NAME,
            version: toolVersion,
            informationUri: TOOL_URI,
            rules,
          },
        },
        artifacts,
        results,
      },
    ],
  };
}
