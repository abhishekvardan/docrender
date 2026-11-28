# Prior-art research and benchmark

This was researched before implementation began (November 2026). It covers the projects named in the brief and the engines evaluated for each format, and it explains the decisions that shaped docrender.

## The projects named in the brief

| Project | What it is | License | Rendering approach | Formats | Takeaways for docrender |
|---|---|---|---|---|---|
| **ONLYOFFICE** (DocumentServer, sdkjs, x2t) | Full online office suite | **AGPL-3.0** (Community). Enterprise and Developer editions are proprietary | A C++ converter (x2t) turns files into its internal format. A JavaScript canvas engine draws pages (the editors are canvas-based) | DOCX/XLSX/PPTX, ODF, legacy binary, PDF, RTF, EPUB… | The highest open-source fidelity for Office files, but it needs a server stack. AGPL means embedding it in a proprietary SaaS obliges you to release source. So it can't be bundled in a permissively licensed library. **docrender supports it as an optional conversion back end** (`conversionEndpoint`) instead of linking it. |
| **PDF.js** (Mozilla) | Reference web PDF engine | **Apache-2.0** | Native: canvas raster, selectable text layer, annotation and link data, range requests, Web Worker | PDF (plus XFA forms) | The de-facto standard and fully native. **docrender uses it as the PDF adapter**, adding page virtualisation, a link layer, outline and labels, and search. |
| **FileVista** (GleamTech) | Commercial self-hosted web file manager. Its viewer is sold separately as DocumentUltimate | **Proprietary**. The public GitHub repository only hosts release binaries | The vendor says the viewer has been "based on pdfjs" since v9.0. Office files are converted on the server and then viewed through PDF.js. Claims 70+ formats, read-only | Office, ODF, PDF, images, CAD… | Broad coverage via server conversion to PDF. That is the architecture the brief asks us *not* to make the default, because conversion loses the document's structure, reflow, live text styling, slide builds and spreadsheet interactivity. docrender keeps conversion only as a last-resort fallback. |
| **Zrimo** | — | — | — | — | **Not found.** Neither standard nor extended web searches turned up any public repository, package or product page by that name. It wasn't evaluated. If you have a link, it can be added. |
| **Pagus** (`pagus-kit/pagus`) | PPTX renderer | **MIT** | Native: PPTX is parsed into an intermediate representation, then rendered to SVG strings (`foreignObject` for text and tables). A React viewer offers CSS-based transition and entrance-effect playback | PPTX only | It validates the native-DrawingML approach, metric-compatible font substitution (Carlito/Caladea) and embedded-font de-obfuscation. Its documented chart support is pie/doughnut. Unlike Pagus, docrender renders text as HTML so it stays selectable and searchable without `foreignObject` quirks. It also covers bar, line, area, scatter, radar and combo charts, SmartArt (via the stored drawing), tables with table styles, and media. Pagus could be plugged in as an alternative PPTX adapter. |
| **omni-doc-viewer** (npm, v0.2.0) | Single React/vanilla component wrapping several engines | **MIT** (bundled engines keep their own licenses) | Delegates: pdfjs-dist, docx-preview, SheetJS CE (`@e965/xlsx`), pptx-preview with emf-converter, marked with DOMPurify | PDF, DOCX, XLSX/XLS, PPTX, CSV, MD, text, code, JSON, HTML, media. **Legacy .doc/.ppt are explicitly unsupported** | A good "previewer". Its own docs call PPTX "a *readable preview*" (no animations, charts, SmartArt or notes) and state that XLSX loses styling, since SheetJS CE doesn't expose it. Engines are lazy-loaded, PDF and tables are virtualised, and core and React are split. docrender keeps those good ideas but writes the engines that fidelity depends on: a styled XLSX grid and a full PPTX renderer, plus ODF, RTF, EPUB and legacy recovery. |

## Format engines evaluated

| Format | Candidate | License | Verdict |
|---|---|---|---|
| PDF | **pdfjs-dist 6.5** | Apache-2.0 | ✅ Used. It's the reference engine. |
| DOCX | **docx-preview 0.4** | Apache-2.0 | ✅ Used. Paginated HTML with styles, numbering, tables, headers/footers, footnotes and embedded fonts. Its maintainers warn the internals may change, so it is wrapped behind the adapter interface. It doesn't draw charts, so docrender pre-renders them (see ARCHITECTURE.md). |
| DOCX | mammoth | BSD-2 | ❌ Semantic HTML only. It discards formatting by design. |
| XLSX | SheetJS CE (`@e965/xlsx` mirror) | Apache-2.0 | ⚠️ Values, number formats, merges and sizes, but CE drops fonts, borders and fills. Used for **XLS and ODS** and as the XLSX fallback. |
| XLSX | ExcelJS | MIT | ⚠️ Keeps styles, but it's large, Node-oriented and can't parse in a worker without bundling. Rejected in favour of a native SpreadsheetML parser. |
| XLSX | **docrender SpreadsheetML parser** | — | ✅ Written for this project. It is DOM-free and runs in a Web Worker. |
| PPTX | pptx-preview / PPTXjs / Pagus | various / MIT | ⚠️ See above. Coverage is limited for charts, tables, animations and inheritance. Native renderer written instead. |
| ODT/ODP | WebODF | AGPL-3.0, unmaintained | ❌ The license and maintenance status rule it out. Native renderer written instead. |
| EPUB | epub.js | BSD-2 | ⚠️ Workable, but it pulls in its own rendition and pagination model and executes the book in a less locked-down frame. A small native renderer with sandboxed, script-free frames was written instead. |
| RTF | rtf.js | MIT | ⚠️ Old, and EMF-centric. Native tokenizer written instead. |
| DOC/PPT | LibreOffice / ONLYOFFICE (server) | MPL-2.0 / AGPL-3.0 | ✅ As an **optional conversion service**. In-browser, docrender recovers the text natively from the binary formats. |
| Markdown | **markdown-it 15** + **DOMPurify 3** | MIT / MPL-2.0 or Apache-2.0 | ✅ Used. |
| CSV | **PapaParse 5** | MIT | ✅ Used (in a worker). |
| YAML | **yaml 2** | ISC | ✅ Used. |
| ZIP | **fflate** | MIT | ✅ Used, with lazy per-entry inflation via docrender's central-directory reader. |

## Fidelity comparison (qualitative, against each tool's documented behaviour)

| Capability | omni-doc-viewer | Pagus | FileVista | ONLYOFFICE | **docrender** |
|---|---|---|---|---|---|
| Runs fully client-side | ✅ | ✅ | ❌ server | ❌ server | ✅ (conversion optional) |
| Native PDF (text layer, links) | ✅ | — | ✅ (pdf.js) | ✅ | ✅ |
| DOCX pagination and styles | ✅ docx-preview | — | via PDF | ✅✅ | ✅ docx-preview + charts |
| XLSX styling (fonts, fills, borders) | ❌ | — | via PDF | ✅✅ | ✅ |
| XLSX frozen panes, merges, conditional formats, charts | partial | — | via PDF | ✅✅ | ✅ |
| PPTX charts / tables / SmartArt | ❌ / partial / ❌ | pie only / ✅ / ? | via PDF | ✅✅ | ✅ / ✅ / ✅ (stored drawing) |
| PPTX transitions and build animations | ❌ | ✅ (CSS) | ❌ | ✅ | ✅ (Web Animations, slide-show mode) |
| ODT / ODP / ODS | ❌ | — | ✅ | ✅ | ✅ / ✅ / structural |
| Legacy DOC / PPT | ❌ | — | ✅ | ✅ | text recovery, or ✅ via conversion |
| RTF / EPUB | ❌ | — | ✅ / ? | ✅ / ✅ | ✅ / ✅ |
| Virtualisation of very large files | PDF, tables | ? | n/a | ✅ | PDF, slides, sheets (2-axis), text, JSON, CSV |
| Web Workers | pdf.js | ? | n/a | ✅ | pdf.js + parse worker (XLSX, CSV, text index, JSON) |
| Pluggable adapters with fallback chain | ❌ | — | ❌ | ❌ | ✅ |

"✅✅" means layout-engine-grade fidelity, the same as the desktop application.

## Rust/WASM assessment

WASM pays off where a format needs heavy, byte-level work that is CPU-bound in the browser: decompressing EMF/WMF, MTX/EOT embedded PowerPoint fonts, and layout-engine-grade text shaping.

None of the currently shipped adapters is CPU-bound in practice:
- **Already compiled engines:** PDF.js and fflate are already highly optimised.
- **Native parsers:** XLSX, PPTX, ODF and RTF spend their time on DOM construction, not parsing, and parsing already runs off the main thread.

There was also no Rust toolchain in the build environment, so code that couldn't be compiled or tested wasn't shipped.

The adapter and worker-task seams in the code are where WASM modules plug in. Planned candidates:
- EMF/WMF → SVG, for pictures in legacy Office files and many DOCX/PPTX files.
- MTX/EOT font decoding.
- A WASM build of a real layout engine for legacy DOC.

## Sources

- [omni-doc-viewer on pkgstats](https://www.pkgstats.com/pkg:omni-doc-viewer), its [package.json](https://cdn.jsdelivr.net/npm/omni-doc-viewer/package.json) and [README](https://cdn.jsdelivr.net/npm/omni-doc-viewer/README.md)
- [Pagus llms.txt](https://pagus-kit.github.io/Pagus/llms.txt) and [llms-full.txt](https://pagus-kit.github.io/Pagus/llms-full.txt) (repository: github.com/pagus-kit/pagus)
- [GleamTech FileVista product page](https://gleamtech.com/filevista), [FileVista release notes](https://support.gleamtech.com/news/root.aspx?page=4), [GleamTech support: using the document viewer only](https://support.gleamtech.com/community/a6274/is-there-a-way-to-use-the-document-viewer-only.aspx), [FileVista on AlternativeTo](https://alternativeto.net/software/filevista/about)
- [ONLYOFFICE sdkjs (license in README)](https://github.com/ONLYOFFICE/sdkjs), [DocumentServer on ecosyste.ms](https://awesome.ecosyste.ms/projects/github.com%2FONLYOFFICE%2FDocumentServer)
- [docx-preview on npm-compare](https://npm-compare.com/docx-preview), [docxjs on ecosyste.ms](https://awesome.ecosyste.ms/projects/github.com%2FVolodymyrBaydalka%2Fdocxjs)
- License data for the remaining packages comes from the npm registry (`npm view <pkg> license`).
