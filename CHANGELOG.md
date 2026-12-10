# Changelog

All notable changes are documented here. The project follows [Semantic Versioning](https://semver.org/).

## 0.1.0

First public release (alpha).

- TypeScript library (`checkOffice`) for Node >= 20 and the browser, a CLI (`office-a11y`) and a
  single-file browser bundle (`dist/office-a11y.browser.js`).
- 21 rules for DOCX and PPTX mapped to WCAG 2.2 success criteria and EN 301 549 V3.2.1 clause 10:
  document title and language, alternative text (missing / not useful), heading structure,
  table headers and merged cells, link text, text contrast, manual lists, blank paragraphs,
  floating objects, slide titles, reading order, media and automatic slide advance.
- JSON and SARIF 2.1.0 output (validated against the OASIS schema in the tests), text output for
  terminals, `--only` / `--disable` / `--fail-on` options, exit codes 0 / 1 / 2.
- 63 data-driven golden test vectors in `test-vectors/`.
