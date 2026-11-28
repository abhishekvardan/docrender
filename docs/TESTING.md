# Testing

| Command | What it runs |
|---|---|
| `npm run fixtures` | Regenerates the test corpus in `fixtures/` (deterministic). |
| `npm test` | Vitest unit and integration suite (happy-dom). |
| `npm run test:visual` | Playwright: renders every fixture in Chromium and compares against baselines in `test/visual/__screenshots__`, plus behavioural browser tests. |
| `npm run test:visual:update` | Re-records baselines after an intended rendering change. Review the PNG diffs like code. |
| `npm run test:reference` | Fidelity benchmark against a reference application (see below). |
| `npm run typecheck` | `tsc --noEmit` over the library, tests, scripts and demo. |

## Test corpus (`scripts/make-fixtures.ts`)

Third-party writers are used where they exist, so the files look like what real producers emit:

| Fixture | Produced by | Exercises |
|---|---|---|
| `sample.pdf`, `large-300-pages.pdf` | pdf-lib | Mixed page sizes, fonts, vector, image, link annotation, metadata, search, virtualisation |
| `sample.docx` | `docx` library, plus an injected native chart part | Styles, custom paragraph style, numbering and bullets, table with row and column spans and shading, image, header and footer with page fields, footnote, hyperlink, page break, chart |
| `sample.xlsx` | Authored from ECMA-376 | Every styling feature listed in FORMATS.md, plus a 50,000-row sheet and a hidden sheet |
| `sample.xls`, `sample.ods` | SheetJS writers | Values, formulas, merges, widths, dates |
| `sample.pptx` | PptxGenJS, plus injected transition and timing XML | Master with slide number, shapes, line with arrow, bullets and numbering at levels, charts (bar, pie), table with colspan, images including a rounded crop, notes, fade, push and click builds |
| `sample.odt`, `sample.odp` | Authored from ODF 1.3 | Style inheritance, lists, tables with spans, frames and images, footnotes, page breaks (explicit and soft), master pages and custom shapes |
| `sample.rtf` | Authored from RTF 1.9 | Code page, `\u`, formatting, table, PNG picture, HYPERLINK field, page break |
| `sample.epub` | Authored from EPUB 3.3 | OPF, nav and NCX, CSS, image, cross-chapter link |
| `sample.doc`, `sample.ppt` | Authored from MS-DOC and MS-PPT, in a SheetJS CFB container | Piece table (compressed and Unicode), field codes, cell and page marks. Slide lists, text roles, notes. |
| Text and data | Inline | Encodings, front matter, GFM, an XSS probe, JSON Lines, YAML anchors, CSV quoting, a 200k-line log, 100k-row JSON |

## Demo app and third-party producers

The fixtures above come from the same JS libraries the project uses in development, so they can share blind spots with the code. [`apps/streamlit`](../apps/streamlit) adds a second corpus from different producers (`samples.py`):
- python-docx and python-pptx, which start from Microsoft-authored default templates
- openpyxl, reportlab and odfpy
- hand-written RTF and EPUB

`npx tsx scripts/drive-streamlit.ts <outDir>` drives the running app in Chromium. It renders every sample, prints the diagnostics docrender reported and saves screenshots. The generated files can also be copied to `fixtures/py/` (git-ignored) and captured through the harness with `scripts/capture.ts --only=py/<file>`.

### Findings from the demo app

The first run against this corpus found six defects that the original suites had not caught. All are fixed and covered by regression tests (`real-world producer regressions` in `formats.test.ts`, and the source tests in `core.test.ts`):

| Defect | Cause | Fix |
|---|---|---|
| Every XLSX, PPTX, large JSON or CSV over 64 KiB, loaded from a URL served by Tornado (Streamlit), failed or rendered truncated data | Chromium stitched the cached 64 KiB `Range` sniff into the later full download and returned a 200 with a corrupt body. The Vite dev server ignores `Range`, so this path had never run. | The sniff uses `cache: 'no-store'`. Full downloads are length-checked against the announced size, refetched once with `cache: 'reload'`, then rejected (`FETCH_FAILED`) rather than parsed corrupt. |
| openpyxl charts drawn empty (axis 0–1, "Series 1…4") with no warning | Charts were drawn only from the cached values in the chart part; openpyxl, XlsxWriter and pandas write references without caches | Charts are parsed after all sheets, and references resolve against the cells (`chartResolver`). If a series still can't be resolved, a warning is raised. |
| python-pptx tables unstyled | Table referenced PowerPoint's default built-in style by GUID only; `tableStyles.xml` was empty | Built-in presets (`table-styles.ts`). An unknown GUID is reported instead of silently unstyled. |
| Table-style header text black instead of white | Presets write `fontRef → prstClr black` *and* a direct `schemeClr lt1`; the fontRef colour was taken first | A direct colour child now wins. This also affects decks saved by PowerPoint. |
| `blockArc` drawn as a pie wedge; `smileyFace` fell back to a rectangle | Missing or incorrect preset geometry | Both implemented |
| Word list items spaced apart | docx-preview ignores `contextualSpacing` (set on Word's List Bullet, List Number and List Paragraph styles) | Applied after rendering at style level |

**Still open** (seen in this corpus, not yet addressed): DOCX table-style header emphasis (for example *Light Grid* bold header rows) is partial in docx-preview. Wide numbers and dates in XLSX cells are clipped instead of shown as `####`. Paragraph-level `contextualSpacing` is ignored.

## Visual regression versus reference applications

Two complementary checks:

1. **Regression baselines** (`npm run test:visual`). This catches *changes*: any rendering difference over 1% of pixels fails the run. The baselines were recorded from docrender itself and reviewed by eye, so they protect against regressions. On their own they do not prove fidelity.
2. **Reference comparison** (`npm run test:reference`). This measures *fidelity*:
   - LibreOffice converts each Office, ODF or RTF fixture to PDF.
   - PDF.js rasterises that PDF, and docrender renders the original natively.
   - The first pages are normalised and compared with pixelmatch.
   - The output is `artifacts/reference/report.md`, plus side-by-side and diff PNGs.

   Pass `--min=0.85` to gate CI on a similarity threshold. For a Microsoft Office reference, export PDFs from Office into `fixtures/_reference/<name>.pdf` and run with `--no-convert`.

   LibreOffice was not installed in the environment where this repository was developed. The comparison pipeline was validated end to end with a PDF as its own reference (100.0% similarity), but **no LibreOffice-versus-docrender scores have been recorded yet**. Run it on a machine with LibreOffice to produce the first report.

Baselines are platform-dependent because of font rasterisation. Record and compare them on the same OS image as CI, for example the official Playwright Docker image.
