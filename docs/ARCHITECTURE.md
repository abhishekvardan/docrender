# Architecture

```
 input (File | Blob | ArrayBuffer | typed array | URL | {url,init} | {data,name})
   │
   ▼  core/source.ts      lazy DocumentSource: head() (64 KiB, ranged GET for URLs), bytes(), blob(), text()
   ▼  core/detect.ts      magic bytes → container (ZIP: [Content_Types]/mimetype, CFB: stream names)
   │                      → content sniffing → extension → MIME            ⇒ DetectedFormat {format, via, confidence}
   ▼  core/registry.ts    candidates(format): exact adapters by fidelity×priority, then '*' catch-alls,
   │                      filtered by minFidelity, `adapter` preference first
   ▼  core/engine.ts      for each candidate: load (dynamic import) → canRender? → render(ctx)
   │                      failure → clear surface, record {adapter, reason}, try the next one
   ▼  RenderedDocument    uniform handle: paging, zoom, search, text, outline, metadata, actions, events
   ▼  viewer/viewer.ts    optional chrome (toolbar, outline, search UI, badges, i18n, themes)
   ▼  react/index.tsx     <DocumentViewer>, <DocumentView>, useDocument()
```

## Contracts (`src/core/types.ts`)

- **`RenderAdapter`**: `{ id, name, formats, fidelity, priority?, canRender?(), render(ctx) }`. An adapter renders into `ctx.container`, an empty `.dr-surface` element that it owns, and returns an `AdapterDocument`. Only `destroy()` is required. The engine supplies generic behaviour for anything the adapter leaves out:
  - CSS zoom
  - DOM search highlighted with the CSS Custom Highlight API, which never mutates the adapter's DOM
  - `innerText` for text extraction
  - single-page paging
- **`AdapterRegistration`**: the same metadata plus `load()`. Built-in adapters are registrations, so the core bundle contains no engines. Every engine is a separate chunk that is downloaded only when a file of that format is opened (see the build output: core ≈ 24 kB gzip).
- **`Fidelity`**: `native > high > structural > text`. It is reported to hosts so the UI can tell users when they are looking at a reduced rendering. `minFidelity` lets an LMS refuse to show a lossy fallback.

## Fallback chains

| Format | Chain (first that succeeds wins) |
|---|---|
| pdf | pdfjs → raw |
| docx | docx-preview → raw |
| xlsx | docrender-xlsx (styled, worker) → sheetjs (values) → raw |
| xls | conversion (if configured) → sheetjs → raw |
| pptx | docrender-pptx → raw |
| doc / ppt | conversion (if configured) → legacy text/slide recovery → raw |
| odt / odp | native ODF → raw |
| ods | sheetjs → raw |
| md / json / xml / yaml / csv / tsv / html / rtf | dedicated viewer → plain-text fallback → raw |

An adapter that *declines* (`canRender` returns a reason, e.g. "no conversionEndpoint configured") is recorded silently. An adapter that *fails* is recorded and surfaced as a warning. Both appear in `doc.fallbacks`.

## Large documents

| Mechanism | Where |
|---|---|
| Lazy byte access: 64 KiB sniff via HTTP `Range`, full fetch only when needed, streamed progress | `core/source.ts` |
| HTTP range streaming of remote PDFs, so the first page renders before the download finishes | `adapters/pdf.ts` (PDF.js `url` + `rangeChunkSize`) |
| Lazy ZIP: the central directory is parsed once and entries inflate on demand; XML parts under 4 MB are cached, media is never pinned | `core/zip.ts` |
| Page virtualisation: placeholders sized from viewports; canvases mount near the viewport and are released far from it, with a render budget (default 14) | `adapters/pdf.ts`, `core/paging.ts` (`LazyMount`) |
| Slide and chapter virtualisation: slides, ODP pages and EPUB chapters render on approach | pptx, odf, epub adapters |
| Two-axis grid virtualisation: prefix sums plus binary search over variable row heights and column widths; frozen panes via nested `position: sticky` bands | `adapters/sheet/grid.ts` |
| Line, row and tree virtualisation with a fixed row height; very tall lists map scroll fraction to row index so browser element-height limits don't truncate | `core/virtual.ts`, `adapters/text/*` |
| Model-level search: search covers the parsed model (cells, lines, tree nodes, PDF text content, EPUB chapters), so virtualised content is searchable; the hit is then revealed | each adapter's `search` / `revealHit` |
| Web Workers: XLSX parsing, SheetJS, CSV, line indexing and large JSON run in one shared module worker (`worker/parse.worker.ts`), falling back to in-thread execution if workers are unavailable (CSP, SSR, tests). PDF.js has its own worker | `core/worker.ts`, `worker/tasks.ts` |

Measured in this repository (Chromium, dev build, `scripts/capture.ts`):
- **300-page PDF:** interactive in about 1.7 s, with at most 14 canvases alive.
- **200,000-line log (14 MB):** about 1.1 s, with fewer than 150 rows in the DOM.
- **XLSX with a 50,000-row sheet:** about 5 s to parse in the worker. The DOM is bounded by the viewport.

## Native renderers written for docrender

- **SpreadsheetML** (`adapters/sheet`):
  - A DOM-free parser covering styles (fonts, fills, borders, alignment, rotation, indent, wrap), number formats (a full Excel format engine, `numfmt.ts`), themes with tints and the indexed palette, and rich text.
  - Merges, sizes and hidden rows/columns, frozen panes, hyperlinks, comments, images, charts, and conditional formats (cellIs, colorScale, dataBar).
  - The grid reproduces Excel text overflow into empty neighbours and auto-fits rows without stored heights.
- **DrawingML / PresentationML** (`adapters/ooxml`, `adapters/pptx`):
  - Inheritance: slide → layout → master placeholders, list styles, body properties, colour-map overrides and backgrounds.
  - Geometry: 109 preset shapes plus custom geometry, with the full guide-formula language and `arcTo` (`geometry.ts`).
  - Fills: solid, gradient, picture and pattern, plus theme style references.
  - Lines: dashes and arrowheads. Effects: shadows.
  - Text: selectable HTML, autofit, bullets and auto-numbering, spacing, vertical text, hyperlinks, fields.
  - Tables with table styles, charts (`chart.ts`), SmartArt via its stored drawing, OLE previews, and audio/video.
  - Presentation mode with transitions and click builds (`anim.ts`, `show.ts`).
- **Charts** (`adapters/ooxml/chart.ts`): bar/column (clustered, stacked, 100%), line, area, pie, doughnut, scatter, radar and combo charts. They're drawn from the cached values stored in the file, which is exactly what Office displays. The same engine serves PPTX, XLSX and DOCX: docx-preview gets each chart as a pre-rendered SVG picture injected into the package before rendering.
- **ODF** (`adapters/odf.ts`): every style family is compiled to scoped CSS classes, with parent-style chains. ODT pages come from page layout plus explicit and soft page breaks, and support headers and footers, footnotes, lists, tables and frames. ODP renders slides, master pages and custom shapes.
- **RTF** (`adapters/rtf.ts`):
  - Character set: code pages including DBCS, `\u` Unicode.
  - Formatting: character and paragraph formatting.
  - Content: tables with merges and shading, PNG/JPEG pictures, HYPERLINK fields, page size and margins, page breaks.
- **EPUB** (`adapters/epub.ts`):
  - Structure: OPF spine, nav and NCX tables of contents.
  - Rendering: the publisher's CSS, with resources rewritten to blob URLs inside script-free sandboxed frames; fixed-layout books are supported.
  - Fonts and links: IDPF and Adobe font de-obfuscation; cross-chapter links.
- **Legacy binary** (`core/cfb.ts`, `adapters/legacy.ts`):
  - CFB container: header, DIFAT, FAT, mini-FAT and directory.
  - DOC: the MS-DOC piece table, with compressed and Unicode pieces and field codes versus results.
  - PPT: the MS-PPT record tree, with title, body and notes roles.

## Security model

- **No document code runs in the host page.**
  - HTML documents render in `<iframe sandbox>` without `allow-scripts`, after DOMPurify.
  - EPUB chapters render in script-free sandboxed frames, and `<script>` is also stripped.
  - Markdown raw HTML is sanitised.
  - SVG is sanitised and shown through `<img>`.
- **Defence in depth:** sanitiser output is re-checked by `verifySanitized()` (`adapters/rich.ts`). If an environment makes DOMPurify ineffective, which happened under happy-dom during development, any surviving script, event-handler attribute or `javascript:` URL makes the adapter **fail closed**. Markdown then renders raw HTML as text, and HTML or SVG falls back to plain text.
- **Links:**
  - Document hyperlinks open with `rel="noopener noreferrer"`.
  - `javascript:`, `data:` and `vbscript:` hrefs in ODF are neutralised.
  - PDF.js runs with `isEvalSupported: false`.
- **Containment:** search reveal scrolls only the viewer's own scroll container, never the host page.

## Extending

See [ADAPTERS.md](ADAPTERS.md).
