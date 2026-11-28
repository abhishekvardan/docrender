// Visual-test harness: renders ?file=<fixture> without chrome and reports the outcome on window.
import { renderDocument, type RenderedDocument } from '../src/index';

declare global { interface Window { __result?: Record<string, unknown>; __doc?: RenderedDocument } }

const q = new URLSearchParams(location.search);
const file = q.get('file') ?? 'sample.pdf';
const page = Number(q.get('page') ?? 0);
const host = document.getElementById('host')!;
const warnings: string[] = [];

renderDocument(host, `/${file}`, { page, onWarning: (w) => warnings.push(w) })
  .then(async (doc) => {
    window.__doc = doc;
    await document.fonts?.ready;
    // let lazily mounted pages, images and canvases settle before screenshots
    await new Promise((r) => setTimeout(r, 600));
    window.__result = { ok: true, format: doc.format.format, adapter: doc.adapter.id, fidelity: doc.adapter.fidelity, pageCount: doc.pageCount, page: doc.page, warnings, fallbacks: doc.fallbacks };
  })
  .catch((e: Error) => { window.__result = { ok: false, error: String(e?.message ?? e), warnings }; });
