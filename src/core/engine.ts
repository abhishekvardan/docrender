// The rendering engine: source → detection → adapter selection → render with fallback chain →
// a uniform RenderedDocument handle (paging, zoom, search, text, events) regardless of format.
import { AdapterRegistry } from './registry';
import { revealInScroller } from './paging';
import { createSource } from './source';
import { detectFormat } from './detect';
import {
  DocRenderError, type AdapterDocument, type DocumentEvent, type DocumentInput, type DocumentSource,
  type RenderContext, type RenderOptions, type RenderedDocument, type SearchHit, type DetectedFormat,
} from './types';

export interface EngineOptions { registry: AdapterRegistry }

type Listener = (e: DocumentEvent) => void;

export class DocumentEngine {
  constructor(readonly registry: AdapterRegistry) {}

  async detect(input: DocumentInput | DocumentSource, override?: RenderOptions['format']): Promise<DetectedFormat> {
    const src = isSource(input) ? input : createSource(input);
    return detectFormat(src, override);
  }

  async render(container: HTMLElement, input: DocumentInput | DocumentSource, options: RenderOptions = {}): Promise<RenderedDocument> {
    const listeners = new Map<string, Set<Listener>>();
    const emit = (e: DocumentEvent) => listeners.get(e.type)?.forEach((l) => l(e));
    const warnings: string[] = [];
    const warn = (message: string) => { if (warnings.includes(message)) return; warnings.push(message); options.onWarning?.(message); emit({ type: 'warning', message }); };
    const progress = (p: import('./types').Progress) => { options.onProgress?.(p); emit({ type: 'progress', progress: p }); };

    const ctrl = new AbortController();
    const onAbort = () => ctrl.abort();
    options.signal?.addEventListener('abort', onAbort);
    const source = isSource(input) ? input : createSource(input, { onProgress: progress, signal: ctrl.signal });

    progress({ phase: 'detect' });
    const detected = await detectFormat(source, options.format);
    const candidates = this.registry.candidates(detected.format, { prefer: options.adapter, minFidelity: options.minFidelity });
    if (!candidates.length) {
      throw new DocRenderError(`No adapter registered for format "${detected.format}"${source.name ? ` (${source.name})` : ''}`, 'UNSUPPORTED_FORMAT');
    }

    container.classList.add('dr-root');
    const fallbacks: { adapter: string; reason: string }[] = [];
    let failures = 0; // adapters that tried and failed (declines are expected and silent)
    const errors: unknown[] = [];
    const workers = options.workers ?? typeof Worker !== 'undefined';

    for (const reg of candidates) {
      if (ctrl.signal.aborted) throw new DocRenderError('Aborted', 'ABORTED');
      let adapter;
      try { adapter = await this.registry.load(reg); } catch (e) { fallbacks.push({ adapter: reg.id, reason: `failed to load: ${(e as Error).message}` }); errors.push(e); failures++; continue; }
      const ctxBase = { source, detected, options };
      const ok = adapter.canRender ? await adapter.canRender(ctxBase) : true;
      if (ok !== true) { fallbacks.push({ adapter: reg.id, reason: typeof ok === 'string' ? ok : 'declined' }); continue; }

      const surface = document.createElement('div');
      surface.className = `dr-surface dr-format-${detected.format} dr-adapter-${adapter.id}`;
      surface.tabIndex = 0;
      container.replaceChildren(surface);
      const ctx: RenderContext = { ...ctxBase, container: surface, adapterOptions: options.adapterOptions?.[adapter.id] ?? {}, signal: ctrl.signal, progress, warn, workers };
      try {
        progress({ phase: 'parse', message: adapter.name });
        const doc = await adapter.render(ctx);
        if (failures) {
          const prev = fallbacks[fallbacks.length - 1];
          emit({ type: 'fallback', from: prev.adapter, to: adapter.id, reason: prev.reason });
          warn(`Rendered with ${adapter.name} (${adapter.fidelity} fidelity) after ${fallbacks.map((f) => `${f.adapter}: ${f.reason}`).join('; ')}`);
        }
        progress({ phase: 'render' });
        const handle = wrap(doc, { adapter, detected, surface, listeners, emit, warnings, fallbacks, ctrl, options, cleanup: () => options.signal?.removeEventListener('abort', onAbort) });
        if (options.zoom !== undefined && options.zoom !== 1) await handle.setZoom(options.zoom);
        if (options.page) await handle.goToPage(options.page);
        return handle;
      } catch (e) {
        if (ctrl.signal.aborted || (e as Error)?.name === 'AbortError') throw new DocRenderError('Aborted', 'ABORTED');
        if (e instanceof DocRenderError && e.code === 'FETCH_FAILED') throw e;
        surface.remove();
        fallbacks.push({ adapter: adapter.id, reason: (e as Error)?.message ?? String(e) });
        errors.push(e);
        failures++;
      }
    }
    throw new DocRenderError(
      `Could not render ${detected.format}${source.name ? ` "${source.name}"` : ''}: ${fallbacks.map((f) => `${f.adapter} → ${f.reason}`).join('; ')}`,
      fallbacks.length ? 'RENDER_FAILED' : 'NO_ADAPTER', errors);
  }
}

function isSource(x: unknown): x is DocumentSource {
  return !!x && typeof x === 'object' && typeof (x as DocumentSource).head === 'function' && typeof (x as DocumentSource).bytes === 'function';
}

interface WrapArgs {
  adapter: import('./types').RenderAdapter; detected: DetectedFormat; surface: HTMLElement;
  listeners: Map<string, Set<Listener>>; emit: (e: DocumentEvent) => void; warnings: string[];
  fallbacks: { adapter: string; reason: string }[]; ctrl: AbortController; options: RenderOptions; cleanup(): void;
}

function wrap(doc: AdapterDocument, a: WrapArgs): RenderedDocument {
  let page = doc.getCurrentPage?.() ?? 0;
  let zoom = 1;
  let destroyed = false;
  const pageCount = Math.max(1, doc.pageCount ?? 1);
  const unsub = doc.onPageChange?.((i) => { if (i !== page) { page = i; a.emit({ type: 'pagechange', page: i }); } });
  const dom = new DomSearch(a.surface);

  const handle: RenderedDocument = {
    format: a.detected,
    adapter: { id: a.adapter.id, name: a.adapter.name, fidelity: a.adapter.fidelity },
    pageCount,
    pageUnit: doc.pageUnit ?? 'page',
    pageLabels: doc.pageLabels,
    outline: doc.outline ?? [],
    metadata: doc.metadata ?? {},
    warnings: a.warnings,
    fallbacks: a.fallbacks,
    actions: doc.actions ?? {},
    get page() { return page; },
    get zoom() { return zoom; },
    async goToPage(i) {
      const n = Math.min(pageCount - 1, Math.max(0, Math.floor(i)));
      if (doc.goToPage) await doc.goToPage(n);
      if (n !== page) { page = n; a.emit({ type: 'pagechange', page: n }); }
    },
    next() { return handle.goToPage(page + 1); },
    prev() { return handle.goToPage(page - 1); },
    async setZoom(z) {
      let target: number;
      if (z === 'fit-width') {
        const natural = doc.contentWidth?.() ?? (a.surface.firstElementChild as HTMLElement | null)?.scrollWidth ?? a.surface.clientWidth;
        target = natural > 0 ? (a.surface.clientWidth - 32) / natural : 1;
      } else target = z;
      target = Math.min(8, Math.max(0.1, target));
      if (doc.setZoom) await doc.setZoom(target);
      else for (const c of Array.from(a.surface.children)) (c as HTMLElement).style.zoom = String(target);
      zoom = target;
      a.emit({ type: 'zoomchange', zoom: target });
    },
    async search(q, opts) {
      if (!q) { dom.clear(); return []; }
      return doc.search ? doc.search(q, opts) : dom.search(q, opts?.caseSensitive);
    },
    revealHit(hit) { doc.revealHit && doc.search ? doc.revealHit(hit) : dom.reveal(hit); },
    async getText() { return doc.getText ? doc.getText() : a.surface.innerText ?? a.surface.textContent ?? ''; },
    on(type, cb) {
      let set = a.listeners.get(type);
      if (!set) a.listeners.set(type, (set = new Set()));
      set.add(cb as Listener);
      return () => set!.delete(cb as Listener);
    },
    destroy() {
      if (destroyed) return;
      destroyed = true;
      a.ctrl.abort();
      unsub?.();
      dom.clear();
      try { doc.destroy(); } finally { a.surface.remove(); a.listeners.clear(); a.cleanup(); }
    },
  };
  return handle;
}

/** Generic search over rendered DOM text. Highlights with the CSS Custom Highlight API when
 *  available, so the adapter's DOM is never mutated. */
export class DomSearch {
  private ranges: Range[] = [];
  constructor(private root: HTMLElement) {}

  search(q: string, caseSensitive = false): SearchHit[] {
    this.clear();
    const walker = document.createTreeWalker(this.root, NodeFilter.SHOW_TEXT);
    const nodes: Text[] = [];
    let full = '';
    const starts: number[] = [];
    for (let n = walker.nextNode(); n; n = walker.nextNode()) {
      const p = n.parentElement;
      if (p && (p.closest('script,style') || p.closest('[aria-hidden="true"]:not(.dr-textlayer)'))) continue;
      nodes.push(n as Text); starts.push(full.length); full += (n as Text).data;
    }
    const hay = caseSensitive ? full : full.toLowerCase();
    const needle = caseSensitive ? q : q.toLowerCase();
    const hits: SearchHit[] = [];
    for (let i = hay.indexOf(needle); i >= 0 && hits.length < 5000; i = hay.indexOf(needle, i + needle.length)) {
      const r = this.rangeAt(nodes, starts, i, i + needle.length);
      if (!r) continue;
      this.ranges.push(r);
      const pageEl = (r.startContainer.parentElement)?.closest('[data-page-index]');
      hits.push({ index: hits.length, excerpt: full.slice(Math.max(0, i - 40), i + needle.length + 40).replace(/\s+/g, ' '), page: pageEl ? Number(pageEl.getAttribute('data-page-index')) : undefined });
    }
    const H = (globalThis as unknown as { Highlight?: new (...r: Range[]) => unknown; CSS?: { highlights?: Map<string, unknown> } });
    if (H.Highlight && H.CSS?.highlights) H.CSS.highlights.set('dr-search', new H.Highlight(...this.ranges));
    return hits;
  }

  reveal(hit: SearchHit) {
    const r = this.ranges[hit.index];
    if (!r) return;
    const H = (globalThis as unknown as { Highlight?: new (...r: Range[]) => unknown; CSS?: { highlights?: Map<string, unknown> } });
    if (H.Highlight && H.CSS?.highlights) H.CSS.highlights.set('dr-search-current', new H.Highlight(r));
    const target = r.startContainer.parentElement;
    if (target) revealInScroller(target);
  }

  private rangeAt(nodes: Text[], starts: number[], a: number, b: number): Range | undefined {
    let lo = 0, hi = starts.length - 1;
    while (lo < hi) { const mid = (lo + hi + 1) >> 1; if (starts[mid] <= a) lo = mid; else hi = mid - 1; }
    let endIdx = lo;
    while (endIdx + 1 < nodes.length && starts[endIdx + 1] < b) endIdx++;
    const r = document.createRange();
    try {
      r.setStart(nodes[lo], a - starts[lo]);
      r.setEnd(nodes[endIdx], Math.min(nodes[endIdx].length, b - starts[endIdx]));
    } catch { return undefined; }
    return r;
  }

  clear() {
    this.ranges = [];
    const H = (globalThis as unknown as { CSS?: { highlights?: Map<string, unknown> } });
    H.CSS?.highlights?.delete('dr-search');
    H.CSS?.highlights?.delete('dr-search-current');
  }
}
