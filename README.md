# docrender

docrender is reusable document-rendering infrastructure for the browser. One API renders Office, OpenDocument, PDF, RTF, EPUB and text/data formats **natively**: documents are rebuilt from their own structure as selectable, searchable HTML, SVG or canvas, rather than flattened into images or a server-made PDF.

```bash
npm i @abhishekvardanbotta/docrender
```

One package instead of a PDF library, a Word library, a spreadsheet library and a slide renderer wired together by hand: 21 formats (PDF, DOCX, XLSX, PPTX, DOC, XLS, PPT, EPUB, plus ODT, ODS, ODP, RTF, Markdown, JSON, YAML, XML, CSV, TSV, TXT, HTML and images), one API.

```ts
import { renderDocument } from '@abhishekvardanbotta/docrender';
import '@abhishekvardanbotta/docrender/style.css';

const doc = await renderDocument(element, file);   // File | Blob | ArrayBuffer | Uint8Array | URL | string
doc.format.format;        // 'pptx'   (detected from bytes, not the file name)
doc.adapter.fidelity;     // 'high'
doc.pageCount;            // 12       (pages, slides, sheets or chapters: see doc.pageUnit)
await doc.goToPage(3);
await doc.setZoom('fit-width');
const hits = await doc.search('revenue');   // searches virtualised content too
doc.revealHit(hits[0]);
doc.actions.present?.run();                  // PPTX slide show with transitions and builds
doc.destroy();
```

With chrome (toolbar, outline, search, fidelity badge, light and dark themes):

```ts
import { createViewer } from '@abhishekvardanbotta/docrender';
createViewer(element, { source: 'https://example.org/report.xlsx', sidebar: 'open' });
```

React:

```tsx
import { DocumentViewer, useDocument } from '@abhishekvardanbotta/docrender/react';

<DocumentViewer source={file} onLoad={(doc) => console.log(doc.pageCount)} />

const { ref, doc, loading, error, page } = useDocument(url);   // headless: bring your own UI
<div ref={ref} style={{ height: 600, display: 'flex' }} />
```

## LLM-ready text (`/llm`, new in 0.2)

Attaching a file to an LLM is expensive: a PDF is sent as text **plus an image of every page**, and Office files are usually dumped as raw text with every row and repeated header. `toLLM` turns a document into compact, lossless text from the same parsers the viewer uses, in Node or the browser (no DOM):

```ts
import { toLLM, readRowsTool } from '@abhishekvardanbotta/docrender/llm';

const doc = await toLLM(file);          // File | Blob | ArrayBuffer | Uint8Array | Buffer | URL | { data, name }
doc.text;                               // put this in the prompt instead of the file
doc.tokensEstimate;                     // ≈ characters ÷ 4
doc.omitted;                            // [{ sheet: 'Orders', from: 5, to: 4999 }]: rows the budget left out
doc.readRows('Orders', 3000, 3050);     // answer the model's read_rows tool call (readRowsTool is its schema)
```

- **Values as Excel shows them** (`$66M`, `-3.6%`, `Saturday, February 14, 2026 9:30 AM`), not the stored `66487137` / `-0.0357`.
- **Charts as data** (`North: 26 29 28 11`) from XLSX, PPTX and DOCX, not an image.
- **Big tables on a budget:** sheets, CSV and JSON record arrays over 60 rows become head + tail + a per-column profile; the model fetches any range with `read_rows`. Long text and logs likewise (with counts per log level).
- **No filler:** tab-separated cells, row numbers only where rows skip, PDF headers/footers once.

On the project's benchmark (XLSX + PPTX + PDF, 82 facts checked against openpyxl / python-pptx / pypdf): docrender 82/82 facts in ≈ 2,000 tokens, a one-library-per-format script 72/82 in ≈ 83,000, MarkItDown 61/82 in ≈ 103,000. Method, caveats and every output: [bench/](bench/README.md). Full API and output format: [docs/LLM.md](docs/LLM.md).

## Formats

| Office | OpenDocument | Documents | Text and data |
|---|---|---|---|
| DOCX · DOC · XLSX · XLS · PPTX · PPT | ODT · ODP · ODS | PDF · RTF · EPUB | TXT · MD · JSON · XML · CSV · TSV · YAML · HTML · images |

Each format has a primary adapter and a fallback chain, and every document reports its **fidelity** (`native`, `high`, `structural` or `text`). See **[docs/FORMATS.md](docs/FORMATS.md)** for exactly what is preserved and what isn't.

- **Native engines written for docrender:**
  - A styled XLSX grid (Excel number formats, conditional formats, frozen panes, charts, 2-axis virtualisation).
  - A PPTX renderer (master/layout inheritance, 109 preset shapes plus custom geometry, tables, charts, SmartArt, media, and transitions and build animations).
  - ODT and ODP, RTF, EPUB, and legacy DOC/PPT content recovery.
- **Best-in-class OSS engines where they exist:** PDF.js for PDF, and docx-preview for DOCX (extended with chart rendering).
- **Optional server conversion** (LibreOffice, Gotenberg or ONLYOFFICE) for legacy binary formats: `renderDocument(el, file, { conversionEndpoint: '/convert' })`.

## Built for large documents and enterprise hosts

- **Lazy everywhere.** Each engine is a separate chunk; the core is about 24 kB gzip. Remote PDFs stream with HTTP range requests, and ZIP entries inflate on demand.
- **Virtualised.**
  - PDF pages (render budget), slides, chapters, a 2-axis spreadsheet grid, and line, row and tree lists.
  - A 300-page PDF keeps at most 14 canvases. A 200k-line log keeps fewer than 150 rows in the DOM.
- **Web Workers** parse XLSX, CSV, large JSON and text indexes off the main thread, falling back to in-thread execution where workers aren't allowed.
- **Pluggable.** Register your own adapters, or override the built-in ones; the fallback chains are automatic. See [docs/ADAPTERS.md](docs/ADAPTERS.md).
- **Safe.**
  - No document code ever runs in the host page: HTML and EPUB render in script-free sandboxes, and Markdown and SVG are sanitised.
  - Sanitiser output is independently verified, and the adapter fails closed if anything executable survives.
  - Search reveal scrolls only the viewer's own scroll container, never the host page.
- **Accessible chrome.** Keyboard shortcuts (Ctrl+F, Ctrl+/−, PageUp/PageDown), ARIA roles, focus states, i18n labels, and theming through CSS custom properties.

## Development

```bash
npm install
npm run dev                 # playground at http://localhost:5288 (fixtures included; drop your own files)
npm test                    # unit + integration (100 tests)
npm run test:visual         # Playwright: 21 formats rendered in Chromium vs baselines + behaviour tests (27)
npm run test:reference      # fidelity vs LibreOffice-converted references (needs soffice)
npm run build               # ESM library + .d.ts in dist/
npm run demo:streamlit      # upload-and-inspect demo app (Python + Streamlit, see apps/streamlit)
```

### Demo app

[`apps/streamlit`](apps/streamlit) is a Streamlit app that embeds the real docrender bundle. Upload any file, or fetch one from a URL, and it renders in the browser. A diagnostics panel shows the detected format, the adapter chosen, its fidelity, the fallback chain, reported losses, timing and extracted text. It can also generate a sample set with python-docx, openpyxl, python-pptx, reportlab and odfpy. These are deliberately different producers from the JS test fixtures, and they found real bugs (see [docs/TESTING.md](docs/TESTING.md#findings-from-the-demo-app)).

| Doc | |
|---|---|
| [docs/RESEARCH.md](docs/RESEARCH.md) | Prior-art research: ONLYOFFICE, PDF.js, FileVista, Pagus, omni-doc-viewer (Zrimo could not be found), with licenses and fidelity |
| [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) | Pipeline, contracts, fallback chains, large-document strategy, security model |
| [docs/FORMATS.md](docs/FORMATS.md) | Support matrix, fidelity and known limitations per format |
| [docs/ADAPTERS.md](docs/ADAPTERS.md) | Writing adapters, worker tasks, the conversion-service contract |
| [docs/TESTING.md](docs/TESTING.md) | Fixture corpus, visual regression, reference comparison |

## License

Apache-2.0. Every runtime dependency is permissively licensed, and no AGPL code is included (see [NOTICE](NOTICE)).
