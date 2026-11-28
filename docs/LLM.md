# LLM-ready text: `@abhishekvardanbotta/docrender/llm`

`toLLM` turns a document into compact text for an LLM prompt, using the same parsers as the viewer.
It runs in Node and in browsers, needs no DOM, and loads no CSS.

```ts
import { toLLM, readRowsTool, LLM_FORMATS } from '@abhishekvardanbotta/docrender/llm';
```

## Why

| Sending the file | What the model is billed for |
|---|---|
| PDF as an attachment | Each page's text **and** an image of the page (up to ~1,568 image tokens per page) |
| Office file dumped as text | Every row, every repeated header and footer, stored numbers instead of displayed ones |
| `toLLM(file).text` | The content, once, as displayed, with big tables summarised and fetchable on demand |

## API

### `toLLM(input, options?) → Promise<LlmDocument>`

`input`: `File`, `Blob`, `ArrayBuffer`, `Uint8Array` / Node `Buffer`, `URL`, a URL string, or
`{ data, name?, mimeType? }`. The format is detected from the bytes, not the name.

| Option | Default | Meaning |
|---|---|---|
| `format` | detected | Force a format (`'xlsx'`, `'pdf'`, …). |
| `name` | file name | Name in the output's `# heading`. |
| `maxSheetRows` | `60` | Sheets and tables with more rows show head + tail + a column profile. `Infinity` keeps every row. |
| `maxTextLines` | `2000` | Text, Markdown, YAML, XML, HTML, RTF and logs with more lines show head + tail (+ log-level counts). |
| `chartPrecision` | `4` | Significant figures for fractional chart values; whole numbers are always exact. `0` keeps full precision. |
| `collapseRepeats` | `true` | PDF: long lines repeated verbatim become `[repeats p.N]`. |
| `maxChars` | none | Hard cap on output characters, cut at a line boundary and reported (`truncated: true`). |
| `password` | none | PDF password. |

### `LlmDocument`

| Field | |
|---|---|
| `text` | The compact text to put in the prompt. |
| `format`, `name` | Detected format and display name. |
| `tokensEstimate` | Characters ÷ 4. Use your provider's token counter for exact numbers. |
| `omitted` | Ranges the budget left out: `{ sheet, from, to }` (1-based rows; `sheet: 'lines'` for text). |
| `truncated` | `true` when `maxChars` cut the text. |
| `readRows(sheet?, from, to)` | Rows (or lines) `from`..`to`, inclusive, at most 500 per call, in the same format. Throws for documents without budgeted tables. |

### `readRowsTool`

A tool definition for the model to fetch omitted rows: `{ name: 'read_rows', description, input_schema }`.
`input_schema` is JSON Schema (`{ sheet?, from, to }`); OpenAI-style APIs call that field `parameters`.
Offer it when `doc.omitted.length > 0`, and answer each call with `doc.readRows(sheet, from, to)`.

```ts
// Anthropic Messages API, sketch
const doc = await toLLM(buffer);
const tools = doc.omitted.length ? [readRowsTool] : [];
// … when the model calls read_rows:
const result = doc.readRows(input.sheet, input.from, input.to);
```

### `LLM_FORMATS`

`pdf, docx, doc, odt, rtf, xlsx, xls, ods, csv, tsv, pptx, ppt, odp, epub, json, md, txt, yaml, xml, html`.
Images (PNG, JPEG, SVG…) are not converted: send them to a vision model as images. Scanned PDFs with
no text layer return a `[no text layer: … needs OCR]` note.

## Output format

Every output starts with `# <name>`. Then, by format:

**Spreadsheets** (XLSX, XLS, ODS; CSV, TSV and JSON record arrays as one-sheet tables)

```
Cells tab-separated; rows consecutive unless a line starts with @rowNumber.

## Summary
Regional performance – FY2025
Generated	Saturday, February 14, 2026 9:30 AM
@4	Region	Q1	Q2	Q3	Q4	Total	Growth	Share
North	$ 22,349,850	…	$66M	-3.6%	20.3%
Chart "Quarterly revenue by region" (bar, USD)
categories: North, South, East, West, Central
Q1: 22349850 14377459 21994050 13960453 19774590

## Orders
@1	Order	Date	Region	Product	Units	Price	Revenue	Margin
SO-100000	2025-01-01	Central	Borealis	139	475.07	$66,034.73	26.23%
…
[4995 rows not shown: rows 5-4999; use read_rows to see them]
@5000	SO-104998	…
profile of 5000 rows:
Date: dates 2025-01-01..2025-12-31
Region: 5 values: South 1012, East 1005, Central 1000, North 998, West 985
Revenue: $12.07..$191,152.92, sum $250,673,171.55, mean $50,134.63
```

- Values are the displayed text (number formats applied), links as `[text](url)`.
- `@N` marks a jump in row numbers, so every row stays citable without numbering every line.
- Hidden sheets are marked `(hidden)`; hidden columns are listed and blanked.
- JSON: an array of records (or an object wrapping one, e.g. `{count, orders: […]}`) becomes a table;
  one level of nesting flattens to `a.b`, arrays of plain values stay as `["a","b"]`. Anything deeper
  is minified JSON.

**Slides** (PPTX, PPT, ODP): `## 3. Title`, body text with `- ` bullets by level, tables
tab-separated, charts as series, `[picture: description]`, `notes: …`.

**Word processing** (DOCX, DOC, ODT, RTF): headings as `##`…, lists as `- ` / `1. ` (including list
styles), tables tab-separated (merged cells blank), footnotes as `[^1]` with their text under `notes:`,
charts as series, `[image: description]`, page headers and footers once at the top.

**PDF**: `[p.N]` page markers, larger text as `##` headings, table cells tab-separated by their
horizontal gaps, running headers/footers (repeated in the page margins) listed once and removed.

**Text, HTML, EPUB**: tidied text; HTML and EPUB keep headings, lists, links, table cells and image
alt text; runs of identical lines collapse to `[previous line repeated N more times]`.

## Trade-offs to know

- Fractional chart values are rounded to 4 significant figures (`chartPrecision`). Cell values never are.
- Budgeted tables and text are complete only together with `read_rows`; set `maxSheetRows` /
  `maxTextLines` to `Infinity` if you cannot offer tools.
- `[repeats p.N]` only applies to identical long lines in PDFs; turn it off with `collapseRepeats: false`.
- DOC and PPT (97-2003) are text-only recovery, as in the viewer.
