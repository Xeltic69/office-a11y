/** Severity of a finding. "review" means a human must judge; it is never a proven failure. */
export type Severity = 'error' | 'warning' | 'review';

export type OfficeFormat = 'docx' | 'pptx' | 'xlsx';

export interface Location {
  /** Package part the finding refers to, e.g. "word/document.xml", "ppt/slides/slide3.xml" or "xl/worksheets/sheet1.xml". */
  part: string;
  /** 1-based slide number (PPTX only). */
  slide?: number;
  /** Worksheet or chart sheet name (XLSX only). */
  sheet?: string;
  /** Human readable position, e.g. `paragraph 12` or `shape "Picture 4"`. */
  description?: string;
}

export interface Finding {
  ruleId: string;
  severity: Severity;
  message: string;
  /** WCAG 2.2 success criteria numbers, e.g. ["1.1.1"]. */
  wcag: string[];
  /** EN 301 549 V3.2.1 clause 10 clause numbers, e.g. ["10.1.1.1"]. */
  en301549: string[];
  location: Location;
  /** Short text excerpt that helps to find the spot (never more than 80 characters). */
  excerpt?: string;
}

export interface RuleInfo {
  id: string;
  title: string;
  description: string;
  severity: Severity;
  appliesTo: OfficeFormat[];
  wcag: string[];
  en301549: string[];
  helpUri: string;
}

export interface Summary {
  error: number;
  warning: number;
  review: number;
  total: number;
}

export interface Report {
  /** File name or path as given by the caller (may be undefined for in-memory input). */
  file?: string;
  format: OfficeFormat;
  findings: Finding[];
  summary: Summary;
  /** Ids of the rules that ran. */
  rulesRun: string[];
  /** Counts that help to judge coverage (e.g. slides, images, tables). */
  stats: Record<string, number>;
}

export interface CheckOptions {
  /** Name used in reports; also used to name-check generic titles. */
  fileName?: string;
  /** Rule ids to skip. */
  disable?: string[];
  /** If set, only these rule ids run. */
  only?: string[];
}

export class OfficeA11yError extends Error {
  readonly code:
    'not-a-zip' | 'encrypted' | 'legacy-binary' | 'unsupported' | 'corrupt' | 'too-large';
  constructor(code: OfficeA11yError['code'], message: string) {
    super(message);
    this.name = 'OfficeA11yError';
    this.code = code;
  }
}
