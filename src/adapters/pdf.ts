// PDF — rendered by PDF.js (Mozilla, Apache-2.0), the reference web PDF engine. Pages are
// virtualised: placeholders sized from each page's viewport, canvases rendered when a page nears
// the viewport and released when it is far away (bounded memory for 1000+ page files). Includes a
// selectable text layer, link layer (external + internal destinations), outline, page labels,
// metadata, HiDPI rendering, zoom re-rendering, and full-text search over PDF text content.
// Remote URLs are opened with HTTP range requests so the first page shows before the full download.
import type { AdapterDocument, OutlineItem, RenderAdapter, SearchHit } from '../core/types';
import { LazyMount, PageTracker, el, revealInScroller } from '../core/paging';
import type { PDFDocumentProxy, PDFPageProxy, RenderTask } from 'pdfjs-dist';

type PdfJs = typeof import('pdfjs-dist');
let pdfjsPromise: Promise<PdfJs> | undefined;

export async function loadPdfJs(workerSrc?: string): Promise<PdfJs> {
  pdfjsPromise ??= (async () => {
    const pdfjs = await import('pdfjs-dist');
    if (!pdfjs.GlobalWorkerOptions.workerSrc && !pdfjs.GlobalWorkerOptions.workerPort) {
      pdfjs.GlobalWorkerOptions.workerSrc = workerSrc ?? (await import('pdfjs-dist/build/pdf.worker.min.mjs?url')).default;
    }
    return pdfjs;
  })();
  return pdfjsPromise;
}

interface PageSlot { el: HTMLDivElement; index: number; w: number; h: number; rendered: number; task?: RenderTask; textLayer?: { cancel(): void }; busy?: Promise<void> }

export const pdfAdapter: RenderAdapter = {
  id: 'pdfjs',
  name: 'PDF.js',
  formats: ['pdf'],
  fidelity: 'native',
  priority: 100,
  async render(ctx): Promise<AdapterDocument> {
    const o = ctx.adapterOptions as { workerSrc?: string; cMapUrl?: string; standardFontDataUrl?: string; maxRenderedPages?: number; password?: string; textLayer?: boolean };
    const pdfjs = await loadPdfJs(o.workerSrc);
    const src = ctx.source;
    const params: Record<string, unknown> = {
      isEvalSupported: false,
      cMapUrl: o.cMapUrl, cMapPacked: true, standardFontDataUrl: o.standardFontDataUrl,
      password: o.password,
      enableXfa: true,
    };
    if (src.url && !src.url.startsWith('blob:') && !src.url.startsWith('data:')) { params.url = src.url; params.rangeChunkSize = 256 * 1024; }
    else params.data = (await src.bytes()).slice(); // PDF.js transfers (detaches) the buffer it is given
    const task = pdfjs.getDocument(params as Parameters<PdfJs['getDocument']>[0]);
    task.onProgress = (p: { loaded: number; total: number }) => ctx.progress({ phase: 'fetch', loaded: p.loaded, total: p.total });
    const onAbort = () => task.destroy();
    ctx.signal.addEventListener('abort', onAbort, { once: true });
    let doc: PDFDocumentProxy;
    try { doc = await task.promise; }
    catch (e) {
      if ((e as Error).name === 'PasswordException') throw new Error('PDF is password-protected (pass adapterOptions.pdfjs.password)');
      throw e;
    }

    const root = ctx.container;
    root.classList.add('dr-paged');
    const pagesEl = el('div', { class: 'dr-pages' });
    root.append(pagesEl);
    const dpr = Math.min(3, globalThis.devicePixelRatio || 1);
    const scale = 96 / 72; // CSS px per PDF point at 100 % — the same as Acrobat / PDF.js "actual size"
    let zoom = 1;
    const maxRendered = o.maxRenderedPages ?? 14;

    // Size placeholders: query every page's viewport lazily in batches; until known, use page 1's.
    const first = await doc.getPage(1);
    const vp1 = first.getViewport({ scale: 1 });
    const slots: PageSlot[] = [];
    for (let i = 0; i < doc.numPages; i++) {
      const p = el('div', { class: 'dr-page dr-pdf-page', 'data-page-index': i, role: 'region', 'aria-label': `Page ${i + 1}` });
      slots.push({ el: p, index: i, w: vp1.width, h: vp1.height, rendered: 0 });
      pagesEl.append(p);
    }
    const sizeSlot = (s: PageSlot) => { s.el.style.width = `${s.w * scale * zoom}px`; s.el.style.height = `${s.h * scale * zoom}px`; s.el.style.setProperty('--total-scale-factor', String(scale * zoom)); s.el.style.setProperty('--scale-factor', String(scale * zoom)); };
    slots.forEach(sizeSlot);
    // Refine sizes in the background (mixed page sizes / rotations are common).
    void (async () => {
      for (let i = 1; i < doc.numPages && !ctx.signal.aborted; i++) {
        try { const pg = await doc.getPage(i + 1); const v = pg.getViewport({ scale: 1 }); if (v.width !== slots[i].w || v.height !== slots[i].h) { slots[i].w = v.width; slots[i].h = v.height; sizeSlot(slots[i]); } } catch { /* page error: keep estimate */ }
      }
    })();

    const renderedOrder: PageSlot[] = [];
    const renderSlot = async (s: PageSlot) => {
      const target = scale * zoom;
      if (s.rendered === target || s.busy) return;
      s.busy = (async () => {
        let page: PDFPageProxy;
        try { page = await doc.getPage(s.index + 1); } catch (e) { s.el.replaceChildren(el('div', { class: 'dr-page-error' }, `Page ${s.index + 1} could not be loaded: ${(e as Error).message}`)); return; }
        const vp = page.getViewport({ scale: target });
        s.w = vp.width / target; s.h = vp.height / target; sizeSlot(s);
        const canvas = el('canvas', { class: 'dr-pdf-canvas' });
        // Cap canvas pixels (~16.7 M) so huge zooms do not crash the tab.
        const ratio = Math.min(dpr, Math.sqrt(16_777_216 / (vp.width * vp.height)));
        canvas.width = Math.floor(vp.width * ratio); canvas.height = Math.floor(vp.height * ratio);
        canvas.style.width = `${vp.width}px`; canvas.style.height = `${vp.height}px`;
        s.task?.cancel(); s.textLayer?.cancel();
        const rt = page.render({ canvas, canvasContext: canvas.getContext('2d')!, viewport: vp, transform: ratio !== 1 ? [ratio, 0, 0, ratio, 0, 0] : undefined, annotationMode: pdfjs.AnnotationMode.ENABLE });
        s.task = rt;
        try { await rt.promise; } catch (e) { if ((e as Error).name === 'RenderingCancelledException') return; throw e; }
        const layers: HTMLElement[] = [canvas];
        if (o.textLayer !== false) {
          const tl = el('div', { class: 'textLayer dr-textlayer' });
          const textLayer = new pdfjs.TextLayer({ textContentSource: page.streamTextContent({ includeMarkedContent: true }), container: tl, viewport: vp });
          s.textLayer = textLayer;
          layers.push(tl);
          textLayer.render().catch(() => {});
        }
        // Link layer
        try {
          const annots = await page.getAnnotations({ intent: 'display' });
          const links = el('div', { class: 'dr-pdf-links' });
          for (const a of annots as { subtype: string; rect: number[]; url?: string; unsafeUrl?: string; dest?: unknown }[]) {
            if (a.subtype !== 'Link') continue;
            const [x1, y1] = vp.convertToViewportPoint(a.rect[0], a.rect[1]); const [x2, y2] = vp.convertToViewportPoint(a.rect[2], a.rect[3]);
            const link = el('a', { class: 'dr-pdf-link', style: `left:${Math.min(x1, x2)}px;top:${Math.min(y1, y2)}px;width:${Math.abs(x2 - x1)}px;height:${Math.abs(y2 - y1)}px` });
            if (a.url) { link.href = a.url; link.target = '_blank'; link.rel = 'noopener noreferrer'; link.title = a.url; }
            else if (a.dest) { link.href = '#'; link.onclick = (ev) => { ev.preventDefault(); void goToDest(a.dest); }; }
            else continue;
            links.append(link);
          }
          if (links.childElementCount) layers.push(links);
        } catch { /* annotations optional */ }
        s.el.replaceChildren(...layers);
        s.rendered = target;
        renderedOrder.push(s);
        // Evict the least recently rendered pages beyond the budget.
        while (renderedOrder.length > maxRendered) {
          const old = renderedOrder.shift()!;
          if (old === s || isNear(old)) { renderedOrder.push(old); if (renderedOrder.length > maxRendered * 2) break; continue; }
          release(old);
        }
      })().finally(() => { s.busy = undefined; });
      return s.busy;
    };
    const isNear = (s: PageSlot) => Math.abs(s.index - tracker.page) <= 2;
    const release = (s: PageSlot) => {
      s.task?.cancel(); s.textLayer?.cancel();
      for (const c of Array.from(s.el.querySelectorAll('canvas'))) { (c as HTMLCanvasElement).width = 0; (c as HTMLCanvasElement).height = 0; }
      s.el.replaceChildren();
      s.rendered = 0;
      const k = renderedOrder.indexOf(s); if (k >= 0) renderedOrder.splice(k, 1);
    };

    const byEl = new Map(slots.map((s) => [s.el, s] as const));
    const lazy = new LazyMount(root, (e) => { const s = byEl.get(e as HTMLDivElement); if (s) void renderSlot(s).catch((err) => ctx.warn(`Page ${s.index + 1}: ${(err as Error).message}`)); }, (e) => { const s = byEl.get(e as HTMLDivElement); if (s && s.rendered) release(s); });
    slots.forEach((s) => lazy.observe(s.el));
    const tracker = new PageTracker(root, () => slots.map((s) => s.el));

    async function goToDest(dest: unknown) {
      try {
        const explicit = typeof dest === 'string' ? await doc.getDestination(dest) : (dest as unknown[]);
        if (!explicit) return;
        const ref = explicit[0];
        const idx = typeof ref === 'number' ? ref : await doc.getPageIndex(ref as Parameters<PDFDocumentProxy['getPageIndex']>[0]);
        tracker.goTo(idx);
      } catch { /* broken destination */ }
    }

    // Outline, labels, metadata
    let outline: OutlineItem[] = [];
    try {
      const raw = await doc.getOutline();
      const conv = async (items: NonNullable<typeof raw>): Promise<OutlineItem[]> => Promise.all(items.map(async (it) => {
        let page: number | undefined;
        try {
          const d = typeof it.dest === 'string' ? await doc.getDestination(it.dest) : it.dest;
          if (d) page = typeof d[0] === 'number' ? d[0] : await doc.getPageIndex(d[0]);
        } catch { /* ignore */ }
        return { title: it.title, page, dest: it.url ?? undefined, children: it.items?.length ? await conv(it.items) : undefined };
      }));
      if (raw) outline = await conv(raw);
    } catch { /* no outline */ }
    let labels: string[] | undefined;
    try { labels = (await doc.getPageLabels()) ?? undefined; } catch { /* none */ }
    const metadata: Record<string, unknown> = { pages: doc.numPages };
    try { const m = await doc.getMetadata(); Object.assign(metadata, m.info as object); } catch { /* none */ }

    // Search: cache page texts; positions via the DOM text layer when the page is rendered.
    const texts: (string | undefined)[] = [];
    const pageText = async (i: number) => {
      if (texts[i] !== undefined) return texts[i]!;
      const tc = await (await doc.getPage(i + 1)).getTextContent();
      texts[i] = tc.items.map((it) => ('str' in it ? it.str + (it.hasEOL ? '\n' : '') : '')).join('');
      return texts[i]!;
    };
    let lastHits: SearchHit[] = [];
    let lastQuery = '';

    return {
      pageCount: doc.numPages,
      pageUnit: 'page',
      pageLabels: labels,
      outline,
      metadata,
      getCurrentPage: () => tracker.page,
      onPageChange: (cb) => tracker.onChange(cb),
      goToPage: (i) => tracker.goTo(i),
      contentWidth: () => Math.max(...slots.slice(0, 5).map((s) => s.w * scale)),
      setZoom: async (z) => {
        const keep = tracker.page;
        zoom = z;
        for (const s of slots) { sizeSlot(s); if (s.rendered) release(s); }
        tracker.goTo(keep);
        // re-render visible pages (LazyMount will also trigger as they intersect)
        for (const s of slots.slice(Math.max(0, keep - 1), keep + 2)) void renderSlot(s).catch(() => {});
      },
      async search(q, opts) {
        lastQuery = q;
        const hits: SearchHit[] = [];
        const needle = opts?.caseSensitive ? q : q.toLowerCase();
        for (let i = 0; i < doc.numPages && hits.length < 2000; i++) {
          const t = await pageText(i);
          const hay = opts?.caseSensitive ? t : t.toLowerCase();
          for (let k = hay.indexOf(needle); k >= 0; k = hay.indexOf(needle, k + needle.length)) hits.push({ index: hits.length, page: i, excerpt: t.slice(Math.max(0, k - 40), k + q.length + 40).replace(/\s+/g, ' ') });
        }
        lastHits = hits;
        return hits;
      },
      revealHit(hit) {
        if (hit.page === undefined) return;
        tracker.goTo(hit.page);
        const s = slots[hit.page];
        const mark = async () => {
          await renderSlot(s);
          const nth = lastHits.filter((h) => h.page === hit.page).indexOf(hit);
          s.el.querySelectorAll('.dr-hit').forEach((e) => e.classList.remove('dr-hit'));
          // Highlight the first text-layer span containing the hit's central text.
          const spans = Array.from(s.el.querySelectorAll('.textLayer span')) as HTMLElement[];
          const needle = lastQuery.toLowerCase();
          let seen = 0;
          for (const sp of spans) {
            const txt = (sp.textContent ?? '').toLowerCase();
            let k = txt.indexOf(needle);
            while (k >= 0) { if (seen === nth) { sp.classList.add('dr-hit'); revealInScroller(sp); return; } seen++; k = txt.indexOf(needle, k + needle.length); }
          }
        };
        void mark();
      },
      getText: async () => { const parts: string[] = []; for (let i = 0; i < doc.numPages; i++) parts.push(await pageText(i)); return parts.join('\n\f'); },
      destroy() {
        ctx.signal.removeEventListener('abort', onAbort);
        lazy.destroy(); tracker.destroy();
        slots.forEach(release);
        void task.destroy();
      },
    } satisfies AdapterDocument;
  },
};

export default pdfAdapter;
