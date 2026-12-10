// Builds dist/office-a11y.browser.js (IIFE, global "OfficeA11y") with esbuild.
import { build } from 'esbuild';

await build({
  entryPoints: ['src/browser.ts'],
  bundle: true,
  format: 'iife',
  globalName: 'OfficeA11y',
  target: 'es2022',
  platform: 'browser',
  minify: true,
  outfile: 'dist/office-a11y.browser.js',
  legalComments: 'none',
});
