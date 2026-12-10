export { checkOffice, listRules, summarize } from './check.js';
export { toSarif, type SarifLog } from './sarif.js';
export { formatText } from './format.js';
export { OfficeA11yError } from './types.js';
export type {
  CheckOptions,
  Finding,
  Location,
  OfficeFormat,
  Report,
  RuleInfo,
  Severity,
  Summary,
} from './types.js';
export { contrastRatio, relativeLuminance, parseHex } from './color.js';
export const VERSION = '0.2.0';
