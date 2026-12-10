# Test vectors

Each `*.json` file describes one tiny DOCX, PPTX or XLSX package and the findings that a correct
checker must report. The files are plain data so that ports to other languages can reuse them.
`schema/sarif-schema-2.1.0.json` is the OASIS SARIF 2.1.0 schema used to validate the SARIF output.

```jsonc
{
  "description": "what is tested",
  "format": "docx", // or "pptx", "xlsx"
  "body": "<w:p>...</w:p>", // DOCX: inner XML of <w:body>
  "slides": ["<p:sp>...</p:sp>"], // PPTX: shapes inside <p:spTree>, one string per slide
  "slideExtras": ["<p:transition .../>"], // PPTX optional: XML after </p:cSld> per slide
  "title": null, // docProps/core.xml dc:title; omitted = "Accessible test document"; null = no title
  "hyperlinks": { "rId9": "https://example.org" }, // DOCX external links
  "slideHyperlinks": [{ "rId9": "https://example.org" }], // PPTX external links per slide
  "sheets": [{ "name": "Data", "content": "<sheetData>...</sheetData>" }], // XLSX worksheets
  "sharedStrings": ["Region"], // XLSX shared strings (si inner XML or plain text)
  "styles": "<fonts>...</fonts>...", // XLSX: inner XML of x:styleSheet
  "parts": { "word/styles.xml": "<full xml>" }, // replace or add whole parts; null removes
  "expect": {
    "counts": { "image-alt-missing": 1 }, // exact finding count per rule, all other rules: 0
    "severity": { "image-alt-missing": "error" },
    "messageContains": { "color-contrast": "2.32:1" },
  },
}
```

Default package (`test/build.ts`): a DOCX with `word/styles.xml` (default language `en-US`, styles
`Normal`, `Title`, `Heading1`-`Heading4`, `ListBullet`) and a title; a PPTX with one layout (a title
placeholder), one master (colour map, white background through `bgRef`) and a standard Office colour
theme, `sldSz` 9144000 x 6858000 EMU. Vectors contain only what differs from this default.

Regenerate the DOCX/PPTX JSON files with `node scripts/gen-vectors.mjs`. XLSX vectors and the
vectors added in v0.2.0 are maintained by hand; the full field list is the `Vector` interface in
`test/build.ts`.
