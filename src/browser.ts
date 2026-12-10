// Entry point of the browser bundle (global `OfficeA11y`). Everything runs locally: no network.
export {
  checkOffice,
  listRules,
  summarize,
  toSarif,
  formatText,
  OfficeA11yError,
  VERSION,
} from './index.js';
