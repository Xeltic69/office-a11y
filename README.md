# office-a11y

[![CI](https://github.com/Xeltic69/office-a11y/actions/workflows/ci.yml/badge.svg)](https://github.com/Xeltic69/office-a11y/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/Xeltic69/office-a11y?sort=semver)](https://github.com/Xeltic69/office-a11y/releases/latest)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
![Language](https://img.shields.io/github/languages/top/Xeltic69/office-a11y)
[![Last commit](https://img.shields.io/github/last-commit/Xeltic69/office-a11y)](https://github.com/Xeltic69/office-a11y/commits/main)
![Status: alpha](https://img.shields.io/badge/status-alpha-orange.svg)

An embeddable accessibility checker for **DOCX, PPTX and XLSX** files. It reads the Office Open XML
package directly (no Office, no LibreOffice, no pandoc, no network) and reports problems such as
missing alternative text, skipped heading levels, tables without header rows, empty slide titles,
default sheet names, negative numbers shown only in red, non-descriptive links and low text
contrast. Every finding is mapped to the **WCAG 2.2** success
criterion and the matching **EN 301 549 V3.2.1 clause 10** (non-web documents) requirement. It is a
TypeScript library for Node 20+ and for the browser (files never leave the page), plus a CLI with
text, JSON and SARIF 2.1.0 output.

> **Automated checks do not certify conformance.** They find only part of the accessibility
> problems in a document (for example they cannot judge whether an alternative text is _correct_,
> whether the language is plain, or whether a video has good captions). A clean run does not mean a
> document is accessible, and findings of severity `review` need a human decision. This is not legal
> advice.

Status: **alpha** (v0.2.0). Rules and output fields may change before 1.0.

## Why this exists, and what exists already

Public institutions have to make documents accessible: in the US the Title II rule of the ADA
(28 CFR part 35, subpart H) covers course materials in learning management systems, and the DOJ's
interim final rule of 2026-04-20
([91 FR 20902](https://www.federalregister.gov/documents/2026/04/20/2026-07663/extension-of-compliance-dates-for-nondiscrimination-on-the-basis-of-disability-accessibility-of-web))
moved the compliance dates to 2027-04-26 and 2028-04-26. In the EU, the Web Accessibility Directive
points to EN 301 549, whose clause 10 applies WCAG-based requirements to non-web documents. Teams
that run Moodle, Canvas, Open edX, Nextcloud or a repository still lack a free library they can call
on an uploaded file:

- **Microsoft's Accessibility Checker** and **LibreOffice's built-in checker** work inside the
  desktop apps; neither is a library or a command-line tool for server-side use.
- **Blackboard Ally** and **Grackle** are commercial services.
- **UDOIT** (Canvas) lists DOCX/PPTX among its "unscannable" files
  ([#67](https://github.com/ucfopen/UDOIT/issues/67), [#381](https://github.com/ucfopen/UDOIT/issues/381),
  [#899](https://github.com/ucfopen/UDOIT/issues/899)). Moodle's free Brickfield tools check HTML
  content only; checking files needs the paid edition.
- Small open-source tools exist and are worth a look:
  [altscribe](https://pypi.org/project/altscribe/) (Python, pandoc plus an LLM; converts the file
  first, so OOXML details such as slide reading order are lost),
  [preflight-a11y](https://github.com/huhu954/preflight-a11y) (browser-only DOCX/PPTX preflight),
  [jdmiller/pptx-accessibility-scanner](https://github.com/jdmiller/pptx-accessibility-scanner),
  [riclyme/ally-pptx-accessibility](https://github.com/riclyme/ally-pptx-accessibility) and
  [pdj0006/powerpoint-accessibility-checker](https://github.com/pdj0006/powerpoint-accessibility-checker)
  (PowerPoint only).

What this project adds: one dependency-light TypeScript core that runs on the server **and** in the
browser, handles DOCX, PPTX **and** XLSX, produces machine-readable output (JSON, SARIF for GitHub code
scanning and other tools) with the WCAG and EN 301 549 mapping, and ships its test vectors as data
so ports can reuse them.

## Install

From GitHub (Node >= 20; the `prepare` script builds the package on install):

```sh
npm install github:Xeltic69/office-a11y          # library + CLI in a project
npx --yes github:Xeltic69/office-a11y --help      # one-off CLI run
```

npm 11 may print an `allow-scripts` notice for the `prepare` build of a Git dependency; the build still runs
(checked with npm 11.17 and Node 24 in a clean folder).

The browser bundle (`dist/office-a11y.browser.js`, global `OfficeA11y`) is attached to each
[release](https://github.com/Xeltic69/office-a11y/releases) and is also produced by `npm run build`.

## Quickstart

CLI:

```sh
npx office-a11y report.docx slides.pptx budget.xlsx # text report
npx office-a11y docs/ --format sarif -o out.sarif   # folders are searched recursively
npx office-a11y docs/ --format json --fail-on warning
cat upload.docx | npx office-a11y -                 # standard input
npx office-a11y --list-rules
```

Exit codes: `0` nothing at or above `--fail-on` (default `error`), `1` findings, `2` usage error or a
file that could not be read or analysed. Options: `-f/--format text|json|sarif`, `-o/--output`,
`--fail-on error|warning|review|none`, `--only id,id`, `--disable id,id`.

Library:

```ts
import { readFile } from 'node:fs/promises';
import { checkOffice, toSarif, OfficeA11yError } from 'office-a11y';

try {
  const report = checkOffice(await readFile('report.docx'), { fileName: 'report.docx' });
  console.log(report.summary); // { error: 3, warning: 2, review: 1, total: 6 }
  for (const f of report.findings) {
    console.log(f.severity, f.ruleId, f.wcag, f.en301549, f.location, f.message);
  }
  const sarif = toSarif([report], '0.1.0'); // SARIF 2.1.0 object
} catch (e) {
  if (e instanceof OfficeA11yError) console.error(e.code, e.message); // not-a-zip, legacy-binary, ...
}
```

Browser (see [`examples/browser.html`](examples/browser.html)):

```html
<script src="office-a11y.browser.js"></script>
<script>
  const report = OfficeA11y.checkOffice(new Uint8Array(await file.arrayBuffer()));
</script>
```

More in [`examples/`](examples): sample files (`report-bad.docx`, `slides-bad.pptx`, `budget-bad.xlsx`, accessible
counterparts), sample JSON/SARIF output, an upload-hook sketch for LMS or repository integrations,
and a GitHub Actions workflow that uploads SARIF to code scanning.

Example output for `examples/report-bad.docx`:

```text
error   image-alt-missing  (paragraph 4, picture "Picture 1") The picture has no alternative text and is not marked as decorative.  [WCAG 1.1.1; EN 301 549 10.1.1.1]
error   table-header       (table 1) The table (3 rows, 2 columns) does not mark its first row as a header row ...  [WCAG 1.3.1; EN 301 549 10.1.3.1]
error   color-contrast     (paragraph 13) Text colour #AAAAAA on #FFFFFF has contrast 2.32:1; 4.5:1 is required ...  [WCAG 1.4.3; EN 301 549 10.1.4.3]
warning heading-order      (paragraph 3) Heading level jumps from 1 to 3.  [WCAG 1.3.1, 2.4.6; EN 301 549 10.1.3.1, 10.2.4.6]
```

## Rules

`office-a11y --list-rules` prints the catalogue. Severity: `error` = the criterion is not met as far
as the file shows; `warning` = very likely a problem; `review` = a person must decide. "all" means
DOCX, PPTX and XLSX.

| Rule                                             | Applies to | Default                                                              | WCAG                                                                                                                                                            | EN 301 549                   |
| ------------------------------------------------ | ---------- | -------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------- | ---------------------------- |
| `document-title`                                 | all        | error                                                                | [2.4.2](https://www.w3.org/WAI/WCAG22/Understanding/page-titled.html)                                                                                           | 10.2.4.2                     |
| `document-language`                              | DOCX, PPTX | error                                                                | [3.1.1](https://www.w3.org/WAI/WCAG22/Understanding/language-of-page.html)                                                                                      | 10.3.1.1                     |
| `language-of-parts`                              | DOCX, PPTX | review                                                               | [3.1.2](https://www.w3.org/WAI/WCAG22/Understanding/language-of-parts.html)                                                                                     | 10.3.1.2                     |
| `image-alt-missing`                              | all        | error                                                                | [1.1.1](https://www.w3.org/WAI/WCAG22/Understanding/non-text-content.html)                                                                                      | 10.1.1.1                     |
| `image-alt-quality`                              | all        | warning                                                              | 1.1.1                                                                                                                                                           | 10.1.1.1                     |
| `heading-order`, `heading-none`, `heading-empty` | DOCX       | warning (`heading-order` review when only the first heading is deep) | [1.3.1](https://www.w3.org/WAI/WCAG22/Understanding/info-and-relationships.html), [2.4.6](https://www.w3.org/WAI/WCAG22/Understanding/headings-and-labels.html) | 10.1.3.1, 10.2.4.6           |
| `heading-fake`                                   | DOCX       | review                                                               | 1.3.1                                                                                                                                                           | 10.1.3.1                     |
| `table-header`                                   | all        | error                                                                | 1.3.1                                                                                                                                                           | 10.1.3.1                     |
| `table-merged-cells`                             | all        | warning                                                              | 1.3.1                                                                                                                                                           | 10.1.3.1                     |
| `link-text`, `link-text-duplicate`               | all        | warning (empty link: error, raw URL: review)                         | [2.4.4](https://www.w3.org/WAI/WCAG22/Understanding/link-purpose-in-context.html)                                                                               | 10.2.4.4                     |
| `color-contrast`                                 | all        | error                                                                | [1.4.3](https://www.w3.org/WAI/WCAG22/Understanding/contrast-minimum.html)                                                                                      | 10.1.4.3                     |
| `list-manual`                                    | DOCX       | warning                                                              | 1.3.1                                                                                                                                                           | 10.1.3.1                     |
| `blank-paragraphs`                               | DOCX       | review                                                               | 1.3.1                                                                                                                                                           | 10.1.3.1                     |
| `floating-content`                               | DOCX       | review                                                               | [1.3.2](https://www.w3.org/WAI/WCAG22/Understanding/meaningful-sequence.html)                                                                                   | 10.1.3.2                     |
| `slide-title-missing`                            | PPTX       | warning                                                              | 2.4.2, 2.4.6                                                                                                                                                    | 10.2.4.2, 10.2.4.6           |
| `slide-title-duplicate`                          | PPTX       | review                                                               | 2.4.2, 2.4.6                                                                                                                                                    | 10.2.4.2, 10.2.4.6           |
| `reading-order`                                  | PPTX       | review                                                               | 1.3.2                                                                                                                                                           | 10.1.3.2                     |
| `media-alternatives`                             | PPTX       | review                                                               | 1.2.1, 1.2.2, 1.2.3                                                                                                                                             | 10.1.2.1, 10.1.2.2, 10.1.2.3 |
| `auto-advance`                                   | PPTX       | warning                                                              | [2.2.1](https://www.w3.org/WAI/WCAG22/Understanding/timing-adjustable.html)                                                                                     | 10.2.2.1                     |
| `sheet-name`                                     | XLSX       | warning                                                              | [2.4.6](https://www.w3.org/WAI/WCAG22/Understanding/headings-and-labels.html)                                                                                   | 10.2.4.6                     |
| `color-negative-numbers`                         | XLSX       | error                                                                | [1.4.1](https://www.w3.org/WAI/WCAG22/Understanding/use-of-color.html)                                                                                          | 10.1.4.1                     |

### Supported specifications and assumptions

- [WCAG 2.2](https://www.w3.org/TR/WCAG22/). Every criterion used here is unchanged from WCAG 2.1
  (WCAG 2.2 added new criteria and obsoleted 4.1.1). The ADA Title II rule and
  [EN 301 549 V3.2.1](https://www.etsi.org/deliver/etsi_en/301500_301599/301549/03.02.01_60/en_301549v030201p.pdf)
  reference WCAG 2.1 Level AA; EN 301 549 clause 10 reuses the criteria as `10.<WCAG number>` (for
  example 1.1.1 becomes 10.1.1.1) and words 2.4.2 and 3.1.1 for "documents".
- Office Open XML ([ECMA-376](https://ecma-international.org/publications-and-standards/standards/ecma-376/),
  ISO/IEC 29500) transitional and strict markup; element names are matched without namespace
  prefixes. "Mark as decorative" is read from the Microsoft extension
  [`decorative`](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-odrawxml/)
  (`http://schemas.microsoft.com/office/drawing/2017/decorative`, [MS-ODRAWXML]).
- Contrast uses the WCAG relative-luminance formula; large text is at least 18 pt, or 14 pt bold.
- XLSX rules follow Microsoft's
  [Accessibility best practices with Excel spreadsheets](https://support.microsoft.com/en-us/office/make-your-excel-documents-accessible-to-people-with-disabilities-6cc05fc5-1314-48b5-8eb3-683e49b3e593)
  (alt text, table header rows, descriptive sheet names, no merged cells, contrast, link text) and
  [WCAG 1.4.1 Use of Color](https://www.w3.org/WAI/WCAG22/Understanding/use-of-color.html) for
  number formats such as `#,##0;[Red]#,##0` (ECMA-376 Part 1, clause 18.8 styles, `numFmt`). An Excel table
  (`x:table`) has a header row unless `headerRowCount="0"` (clause 18.5 tables).
- Assumptions: an unset DOCX page background is white; a table with fewer than two rows or two
  columns is a layout table and needs no header row; a document with fewer than 500 words does not
  need headings; link texts are matched against a short list of English (plus a few German, French
  and Spanish) phrases.

## Limitations (read this before relying on the output)

- Not checked: the _correctness_ of alternative text, reading order of DOCX floating objects,
  captions and audio description, plain language, document structure inside text boxes, PDF output,
  ODF, legacy binary `.doc`/`.ppt`/`.xls` and binary `.xlsb`, password-protected files (reported as
  unsupported).
- Contrast is evaluated only for **explicit solid colours** (and theme colours with `lumMod`/`lumOff`).
  Text over pictures, gradients, theme background styles or table styles is skipped, never guessed.
  A slide with a picture or filled shape that overlaps the text box is skipped for contrast.
  DOCX text inside text boxes without own shading is skipped. DOCX hidden text (`w:vanish`) is not
  checked for contrast.
- XLSX: only visible worksheets and chart sheets are checked (hidden sheets are skipped). Cell
  contrast uses explicit RGB font and solid fill colours only; theme and indexed colours, pattern
  and gradient fills, rich-text runs with their own colour, conditional formatting and cells using
  the automatic font colour are skipped. A cell without fill is assumed to be on white. Red-only
  negative numbers are detected from custom number formats (the built-in red formats all use
  parentheses) and reported only when a cell actually holds a negative value. Workbook language
  (`document-language`), comments/notes, form controls and pivot tables are not checked.
- `reading-order`, `heading-fake`, `blank-paragraphs`, `floating-content` and `list-manual` are
  heuristics and may produce false positives; the first four are `review` items by design.
- Language: only the document default is checked (SC 3.1.1), not language changes of passages (3.1.2).
- Findings carry paragraph numbers, table numbers, slide numbers and shape names, not page numbers
  (Office files have no stored pagination).
- PPTX layouts and masters are not themselves checked, only slides.
- Alternative text is read from `descr` only. An object that has only a `title` is reported as a
  warning (ECMA-376 defines `descr` as the alternative text; current Office versions edit only the
  description).
- Alpha software: rule precision was measured on a small public corpus (below), not on your documents.

## Tested against

- **89 golden test vectors** (`test-vectors/*.json`, data files documented in
  [`test-vectors/README.md`](test-vectors/README.md)) plus unit, CLI and output tests: 131 tests
  in total. The SARIF output is validated against the official OASIS SARIF 2.1.0 JSON schema.
- **Real-world check**: `node scripts/realworld.mjs <dir>` over the public
  [Apache POI](https://github.com/apache/poi) `test-data/document` and `test-data/slideshow`
  folders (225 `.docx`/`.pptx` files; analysed read-only, nothing executed). This is a software
  test corpus: many files are synthetic or come from bug reports, only 7 are downloads from real
  university and NGO sites, so the rates below say little about typical documents.
  - 198 files analysed (114 DOCX, 84 PPTX) in about 4 s on a laptop (about 20 ms per file), no
    crashes. 27 files were rejected with a clear error: 24 truncated or fuzzer-generated
    ZIP archives, 1 file with absurd XML nesting, 2 password-protected or legacy binary files.
  - 1,175 findings. Files with at least one `error`: 104 of 114 DOCX, 51 of 84 PPTX; files without
    any finding: 9 DOCX, 7 PPTX.
  - Most frequent: document title missing or generic (138 files), slide without title (58 files,
    225 slides), pictures without alternative text (53 files, 311 pictures), tables without header
    row (28 files), contrast failures (22 files), reading-order review items (21 files).
  - **Agreement with independent implementations** (a separate Python script using
    `zipfile` and `ElementTree`/regular expressions, no shared code): document title missing 113/113
    DOCX files, table without header row 113/113 DOCX files, slides without a title 84/84 PPTX files,
    pictures without alternative text 217 of 217 `p:pic` elements in PPTX (83 of 84 files; the
    84th differs only because this tool also checks picture-filled shapes). This validates the
    implementation of those rules, not that the rules are the right ones.
  - **XLSX (v0.2.0)**: the same script over Apache POI `test-data/spreadsheet` (367 `.xlsx`/`.xlsm`
    files): 348 analysed in about 7 s, no crashes; 19 rejected with a clear error (14 fuzzer or
    truncated ZIP archives, 3 legacy binary or encrypted files, 2 packages without an Office main
    part or content types). Most frequent: workbook title missing (343 files), default sheet names
    (238 files, 516 sheets), merged cells (44 files), pictures and charts without alternative text
    (38 files, 101 objects), contrast failures (16 files, mostly pure red `#FF0000` text on white,
    3.99:1), generated or missing table headers (3 files). No red-only negative number formats
    occur in this corpus; that rule is covered by test vectors only. Spot checks of the contrast,
    table and link findings looked plausible.
  - **Not measured**: false-positive rates of the heuristic rules (reading order, fake headings,
    contrast near thresholds). Spot checks of findings on the corpus looked plausible.

## Development

```sh
npm install     # builds dist/ via "prepare"
npm test        # vitest
npm run lint    # eslint + prettier --check
```

See [CONTRIBUTING.md](CONTRIBUTING.md). Rules must cite their primary source. MIT licensed, see
[LICENSE](LICENSE).
