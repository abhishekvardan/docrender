# docrender demo (Streamlit)

Upload a document, or fetch one from a URL, and see how docrender renders it. A diagnostics panel shows what docrender detected and how it rendered the file.

The viewer is the real library bundle, not a re-implementation. Files are never converted on the server: Streamlit only serves the bytes, and docrender parses and renders them in the browser exactly as a host application would.

## Run

```bash
# from the docrender folder
npm install
pip install -r apps/streamlit/requirements.txt
npm run demo:streamlit           # builds the component, then: streamlit run app.py
# → http://localhost:8501
```

Or run the two steps yourself: `npm run build:streamlit`, then `cd apps/streamlit && streamlit run app.py`.

## What's in the app

| Tab | |
|---|---|
| **Render** | Drag in one or several files (500 MB limit per file, set in `.streamlit/config.toml`) or paste a URL, which the server downloads to avoid CORS. Switch between uploaded files. The panel next to the viewer reports:<ul><li>the detected format, how it was detected and with what confidence</li><li>the adapter chosen and its fidelity, plus the adapters skipped (fallback chain)</li><li>fidelity notes: features seen but not reproduced (late notes from lazily rendered pages are included)</li><li>render time, page, slide or sheet count, metadata and an extracted-text sample</li></ul> |
| **Sample catalogue** | The generated samples, what each one exercises, a status from the last render and a download link |
| **How it works** | Which engine handles which format, and how to read the diagnostics |

The sidebar's **Generate samples** button builds the sample set with `samples.py`. You can set the row count and PDF length, for example 100k-row spreadsheets or 300-page PDFs, for load testing:

| File | Producer | Exercises |
|---|---|---|
| `annual-review.docx` | python-docx (Word's default template) | Styles, lists, table style with shading and merges, picture, header and footer with fields, hyperlink, landscape section |
| `fy2025-workbook.xlsx` | openpyxl | Number formats, conditional formats, frozen panes, comments, charts without value caches, image, hidden column and sheet, a sheet of difficult number formats |
| `board-deck.pptx` | python-pptx (PowerPoint's default template) | Layouts, four chart types, built-in table style, 16 preset shapes, gradients, connectors, picture placeholder, notes |
| `fy2025-report.pdf` | reportlab | Multi-page flowables, bookmarks, tables, image, links |
| `handbook.odt`, `inventory.ods` | odfpy | ODF styles, lists, tables, typed cells |
| `field-report.rtf`, `coastal-stories.epub` | hand-written | Code pages and Unicode, tables, fields; OPF, nav, publisher CSS, links |
| CSV, JSON, YAML, XML, Markdown, log, HTML, TXT | stdlib | Large data, YAML anchors, namespaces and CDATA, GFM and unsafe HTML, and a page whose script must never run |

You can also run the generator directly: `python samples.py [outDir]`.

## Automated run

With the app running, `npx tsx scripts/drive-streamlit.ts <outDir>` (from the docrender folder) clicks through every sample in Chromium. It prints the diagnostics and saves one screenshot per file. The first run found six real defects; they are listed in [docs/TESTING.md](../../docs/TESTING.md#findings-from-the-demo-app).

## Notes

- Uploads are stored under `static/uploads/` with a content-hash prefix, so re-uploading a file doesn't create a duplicate. Delete the folder to clear them.
- **This is a local demo, not a hardened service.** Anyone who can reach the port can upload files, and can make the server fetch any URL. Don't expose it publicly as it is.
- "No fidelity warnings" means docrender didn't report any loss. It does not mean the render is pixel-identical to Office. To judge that, compare with the original application, or run `npm run test:reference` on a machine with LibreOffice.
