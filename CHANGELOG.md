# Changelog

All notable changes are documented here. The project follows [Semantic Versioning](https://semver.org/).

## 0.2.0

- **XLSX support** (`.xlsx`, `.xlsm`, `.xltx`): workbook title, alternative text of pictures,
  charts and shapes in drawings, Excel table header rows (missing or only generated `Column1`
  names), merged cells, hyperlink text (cell hyperlinks and `HYPERLINK()` formulas) and duplicate
  link texts, cell text contrast for explicit colours. Hidden sheets are skipped. Binary `.xlsb`
  workbooks are rejected with a clear message.
- New XLSX rules `sheet-name` (default tab names such as `Sheet1`, WCAG 2.4.6) and
  `color-negative-numbers` (number formats that show negative values only in red, WCAG 1.4.1).
- DOCX: `HYPERLINK` complex fields (`w:fldChar` / `w:instrText`, including nested fields and
  `\l` bookmarks) are now read for the link rules.
- Alternative text is taken from `descr` only; an object with only a `title` is reported as a
  `image-alt-missing` warning instead of being accepted.
- Fixes: hidden DOCX text (`w:vanish`) no longer produces contrast findings; a package whose main
  part is missing is reported as `corrupt`; control and bidi characters from documents and file
  names are escaped in the text output.
- Dev dependency: vitest 4.1.12 (clears `npm audit` advisories in the test toolchain).
- 89 golden test vectors (26 new), 131 tests.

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
