// Framework-agnostic viewer chrome around the engine: toolbar (outline, paging, zoom, search
// with hit navigation, format actions, download, full screen), outline sidebar, fidelity badge
// and warnings, progress and error states, keyboard shortcuts, theming and i18n labels.
import { DocumentEngine } from '../core/engine';
import type { AdapterRegistry } from '../core/registry';
import type { DocumentInput, RenderOptions, RenderedDocument, SearchHit, OutlineItem, Progress } from '../core/types';
import { el, revealInScroller } from '../core/paging';
import { createSource } from '../core/source';

export interface ViewerOptions extends RenderOptions {
  source?: DocumentInput;
  /** Defaults to the shared registry with all built-in adapters. */
  registry?: AdapterRegistry;
  /** false hides the toolbar entirely; an array chooses and orders items. */
  toolbar?: false | ToolbarItem[];
  sidebar?: boolean | 'open';
  theme?: 'light' | 'dark' | 'auto';
  labels?: Partial<typeof LABELS>;
  className?: string;
  onLoad?(doc: RenderedDocument): void;
  onError?(err: Error): void;
  onPageChange?(page: number): void;
}

export type ToolbarItem = 'sidebar' | 'paging' | 'zoom' | 'search' | 'actions' | 'download' | 'fullscreen' | 'info';
const DEFAULT_TOOLBAR: ToolbarItem[] = ['sidebar', 'paging', 'zoom', 'search', 'actions', 'info', 'download', 'fullscreen'];

const LABELS = {
  outline: 'Outline', prev: 'Previous', next: 'Next', zoomIn: 'Zoom in', zoomOut: 'Zoom out', fitWidth: 'Fit width', search: 'Search',
  download: 'Download', fullscreen: 'Full screen', loading: 'Loading…', of: 'of', noResults: 'No results', results: 'results', warnings: 'Notes',
  page: 'Page', slide: 'Slide', sheet: 'Sheet', chapter: 'Chapter', section: 'Section', error: 'This document could not be displayed',
};

export interface Viewer {
  readonly element: HTMLElement;
  readonly document: RenderedDocument | undefined;
  load(source: DocumentInput, options?: RenderOptions): Promise<RenderedDocument>;
  destroy(): void;
}

const ICON: Record<string, string> = {
  sidebar: '<path d="M3 4h18v16H3zM9 4v16"/>', prev: '<path d="M15 18l-6-6 6-6"/>', next: '<path d="M9 6l6 6-6 6"/>',
  minus: '<path d="M5 12h14"/>', plus: '<path d="M12 5v14M5 12h14"/>', fit: '<path d="M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5"/>',
  search: '<circle cx="11" cy="11" r="7"/><path d="M20 20l-4-4"/>', up: '<path d="M6 15l6-6 6 6"/>', down: '<path d="M6 9l6 6 6-6"/>',
  download: '<path d="M12 4v11M7 10l5 5 5-5M5 20h14"/>', full: '<path d="M4 9V4h5M15 4h5v5M20 15v5h-5M9 20H4v-5"/>', play: '<path d="M7 5l12 7-12 7z"/>', info: '<circle cx="12" cy="12" r="9"/><path d="M12 11v6M12 7.5v.5"/>',
};
const icon = (k: string) => `<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICON[k]}</svg>`;

function btn(label: string, ic: string, cls = ''): HTMLButtonElement {
  const b = el('button', { type: 'button', class: `dr-btn ${cls}`, title: label, 'aria-label': label });
  b.innerHTML = icon(ic);
  return b;
}

export function createViewerWith(host: HTMLElement, opts: ViewerOptions & { registry: AdapterRegistry }): Viewer {
  const L = { ...LABELS, ...opts.labels };
  const engine = new DocumentEngine(opts.registry);
  const rootEl = el('div', { class: `dr-viewer ${opts.className ?? ''}`, 'data-theme': opts.theme ?? 'auto' });
  const toolbarEl = el('div', { class: 'dr-toolbar', role: 'toolbar', 'aria-label': 'Document toolbar' });
  const body = el('div', { class: 'dr-body' });
  const side = el('nav', { class: 'dr-sidebar', 'aria-label': L.outline });
  const stage = el('div', { class: 'dr-stage' });
  const progress = el('div', { class: 'dr-progress', role: 'progressbar', 'aria-hidden': 'true' });
  const status = el('div', { class: 'dr-overlay', role: 'status', 'aria-live': 'polite' });
  body.append(side, stage);
  rootEl.append(toolbarEl, progress, body, status);
  host.append(rootEl);
  if (opts.sidebar === 'open') rootEl.classList.add('dr-sidebar-open');

  // ---- toolbar ----
  const items = opts.toolbar === false ? [] : opts.toolbar ?? DEFAULT_TOOLBAR;
  const sideBtn = btn(L.outline, 'sidebar');
  const prevBtn = btn(L.prev, 'prev'), nextBtn = btn(L.next, 'next');
  const pageInput = el('input', { class: 'dr-page-input', type: 'text', inputmode: 'numeric', 'aria-label': L.page, value: '1' });
  const pageTotal = el('span', { class: 'dr-page-total' });
  const pageUnit = el('span', { class: 'dr-page-unit' });
  const zoomOut = btn(L.zoomOut, 'minus'), zoomIn = btn(L.zoomIn, 'plus'), fitBtn = btn(L.fitWidth, 'fit');
  const zoomLabel = el('span', { class: 'dr-zoom-label', 'aria-live': 'polite' }, '100%');
  const searchWrap = el('div', { class: 'dr-search', role: 'search' });
  const searchInput = el('input', { class: 'dr-search-input', type: 'search', placeholder: L.search, 'aria-label': L.search });
  const searchCount = el('span', { class: 'dr-search-count', 'aria-live': 'polite' });
  const hitPrev = btn(L.prev, 'up'), hitNext = btn(L.next, 'down');
  searchWrap.innerHTML = `<span class="dr-search-icon">${icon('search')}</span>`;
  searchWrap.append(searchInput, searchCount, hitPrev, hitNext);
  const actionsEl = el('div', { class: 'dr-actions' });
  const infoBtn = el('button', { type: 'button', class: 'dr-badge', 'aria-haspopup': 'dialog' });
  const infoPop = el('div', { class: 'dr-info-pop', role: 'dialog', hidden: '' });
  const dlBtn = btn(L.download, 'download'), fsBtn = btn(L.fullscreen, 'full');
  const group = (...c: HTMLElement[]) => { const g = el('div', { class: 'dr-group' }); g.append(...c); return g; };
  for (const it of items) {
    if (it === 'sidebar') toolbarEl.append(group(sideBtn));
    if (it === 'paging') toolbarEl.append(group(prevBtn, pageUnit, pageInput, pageTotal, nextBtn));
    if (it === 'zoom') toolbarEl.append(group(zoomOut, zoomLabel, zoomIn, fitBtn));
    if (it === 'search') toolbarEl.append(searchWrap);
    if (it === 'actions') toolbarEl.append(actionsEl);
    if (it === 'info') { const g = group(infoBtn); g.classList.add('dr-info'); g.append(infoPop); toolbarEl.append(g); }
    if (it === 'download') toolbarEl.append(group(dlBtn));
    if (it === 'fullscreen') toolbarEl.append(group(fsBtn));
  }

  let doc: RenderedDocument | undefined;
  let source: DocumentInput | undefined;
  let hits: SearchHit[] = [];
  let hitIdx = -1;
  let loadSeq = 0;
  let unsubs: (() => void)[] = [];

  const setDisabled = (on: boolean) => { for (const b of [prevBtn, nextBtn, zoomIn, zoomOut, fitBtn, hitPrev, hitNext, dlBtn]) b.disabled = on; pageInput.disabled = on; searchInput.disabled = on; };
  setDisabled(true);

  const updatePaging = () => {
    if (!doc) return;
    pageInput.value = String(doc.page + 1);
    pageTotal.textContent = `${L.of} ${doc.pageCount}`;
    pageUnit.textContent = L[doc.pageUnit] ?? '';
    prevBtn.disabled = doc.page <= 0;
    nextBtn.disabled = doc.page >= doc.pageCount - 1;
    side.querySelectorAll('.dr-outline-item').forEach((a) => a.classList.toggle('dr-active', Number((a as HTMLElement).dataset.page) === doc!.page));
  };
  const updateZoom = () => { if (doc) zoomLabel.textContent = `${Math.round(doc.zoom * 100)}%`; };

  const buildOutline = (items: OutlineItem[], labels?: string[], count = 0) => {
    side.replaceChildren();
    const list = items.length ? items : (labels ?? Array.from({ length: count > 1 ? count : 0 }, (_, i) => `${i + 1}`)).map((title, page) => ({ title, page }));
    const mk = (its: OutlineItem[], depth: number): HTMLElement => {
      const ul = el('ul', { class: 'dr-outline', role: depth ? 'group' : 'tree' });
      for (const it of its.slice(0, 2000)) {
        const li = el('li', { role: 'treeitem' });
        const a = el('button', { type: 'button', class: 'dr-outline-item', 'data-page': it.page ?? '', style: `padding-left:${8 + depth * 12}px`, title: it.title }, it.title || '—');
        a.onclick = () => {
          if (it.page !== undefined && it.page >= 0) void doc?.goToPage(it.page);
          else if (typeof it.dest === 'string') { const t = stage.querySelector(`#${CSS.escape(it.dest)}`); if (t) revealInScroller(t, 'start'); }
        };
        li.append(a);
        if (it.children?.length) li.append(mk(it.children, depth + 1));
        ul.append(li);
      }
      return ul;
    };
    if (list.length) side.append(mk(list, 0));
    rootEl.classList.toggle('dr-has-outline', list.length > 0);
  };

  const showInfo = () => {
    if (!doc) return;
    const f = doc.adapter.fidelity;
    infoBtn.textContent = `${doc.format.format.toUpperCase()} · ${f}`;
    infoBtn.dataset.fidelity = f;
    infoBtn.classList.toggle('dr-badge-warn', doc.warnings.length > 0);
    infoBtn.title = `${doc.adapter.name} — ${f} fidelity${doc.warnings.length ? ` — ${doc.warnings.length} note(s)` : ''}`;
    const meta = Object.entries(doc.metadata).filter(([, v]) => v !== undefined && v !== null && typeof v !== 'object').slice(0, 14);
    infoPop.innerHTML = '';
    infoPop.append(
      el('div', { class: 'dr-info-row' }, el('b', {}, 'Renderer'), ` ${doc.adapter.name}`),
      el('div', { class: 'dr-info-row' }, el('b', {}, 'Fidelity'), ` ${f}`),
      el('div', { class: 'dr-info-row' }, el('b', {}, 'Detected'), ` ${doc.format.format} via ${doc.format.via} (${Math.round(doc.format.confidence * 100)}%)`),
      ...meta.map(([k, v]) => el('div', { class: 'dr-info-row' }, el('b', {}, k), ` ${String(v).slice(0, 120)}`)),
    );
    if (doc.fallbacks.length) infoPop.append(el('div', { class: 'dr-info-sub' }, 'Fallbacks: ' + doc.fallbacks.map((x) => `${x.adapter} (${x.reason})`).join('; ')));
    if (doc.warnings.length) { const ul = el('ul', { class: 'dr-warnings' }); for (const w of doc.warnings.slice(0, 50)) ul.append(el('li', {}, w)); infoPop.append(el('div', { class: 'dr-info-sub' }, L.warnings), ul); }
  };

  const showProgress = (p: Progress) => {
    rootEl.classList.add('dr-loading');
    if (p.total && p.loaded !== undefined) progress.style.setProperty('--p', String(Math.min(1, p.loaded / p.total)));
  };

  async function load(src: DocumentInput, o: RenderOptions = {}): Promise<RenderedDocument> {
    const seq = ++loadSeq;
    unsubs.forEach((u) => u()); unsubs = [];
    doc?.destroy(); doc = undefined;
    hits = []; hitIdx = -1; searchInput.value = ''; searchCount.textContent = '';
    source = src;
    setDisabled(true);
    actionsEl.replaceChildren();
    side.replaceChildren();
    status.className = 'dr-overlay dr-overlay-loading';
    status.textContent = L.loading;
    progress.style.setProperty('--p', '0');
    rootEl.classList.add('dr-loading');
    try {
      const d = await engine.render(stage, src, { ...opts, ...o, onProgress: (p) => { showProgress(p); opts.onProgress?.(p); o.onProgress?.(p); } });
      if (seq !== loadSeq) { d.destroy(); throw Object.assign(new Error('superseded'), { name: 'AbortError' }); }
      doc = d;
      status.className = 'dr-overlay'; status.textContent = '';
      rootEl.classList.remove('dr-loading');
      setDisabled(false);
      buildOutline(d.outline, d.pageLabels, d.pageCount);
      for (const [k, a] of Object.entries(d.actions)) { const b = el('button', { type: 'button', class: 'dr-btn dr-btn-text', 'data-action': k }); b.innerHTML = `${k === 'present' ? icon('play') : ''}<span>${a.label}</span>`; b.onclick = () => a.run(); actionsEl.append(b); }
      unsubs.push(d.on('pagechange', (e) => { updatePaging(); opts.onPageChange?.(e.page); }), d.on('zoomchange', updateZoom), d.on('warning', showInfo));
      if (o.zoom === undefined && opts.zoom === undefined && d.pageUnit === 'page' && ['pdf'].includes(d.format.format)) await d.setZoom('fit-width').catch(() => {});
      updatePaging(); updateZoom(); showInfo();
      opts.onLoad?.(d);
      return d;
    } catch (e) {
      if ((e as Error).name === 'AbortError' || (e as Error).message === 'superseded') throw e;
      rootEl.classList.remove('dr-loading');
      status.className = 'dr-overlay dr-overlay-error';
      status.replaceChildren(el('strong', {}, L.error), el('div', { class: 'dr-error-detail' }, (e as Error).message));
      opts.onError?.(e as Error);
      throw e;
    }
  }

  // ---- interactions ----
  sideBtn.onclick = () => rootEl.classList.toggle('dr-sidebar-open');
  prevBtn.onclick = () => void doc?.prev();
  nextBtn.onclick = () => void doc?.next();
  pageInput.onchange = () => { const n = parseInt(pageInput.value, 10); if (doc && Number.isFinite(n)) void doc.goToPage(n - 1); };
  const steps = [0.25, 0.33, 0.5, 0.67, 0.75, 0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4];
  zoomIn.onclick = () => { if (doc) void doc.setZoom(steps.find((s) => s > doc!.zoom + 0.01) ?? doc.zoom); };
  zoomOut.onclick = () => { if (doc) void doc.setZoom([...steps].reverse().find((s) => s < doc!.zoom - 0.01) ?? doc.zoom); };
  fitBtn.onclick = () => void doc?.setZoom('fit-width');
  let searchTimer: ReturnType<typeof setTimeout> | undefined;
  const runSearch = async () => {
    if (!doc) return;
    const q = searchInput.value;
    hits = q ? await doc.search(q) : [];
    if (!q) { await doc.search(''); searchCount.textContent = ''; return; }
    hitIdx = hits.length ? 0 : -1;
    searchCount.textContent = hits.length ? `1/${hits.length}` : L.noResults;
    if (hits.length) doc.revealHit(hits[0]);
  };
  searchInput.oninput = () => { clearTimeout(searchTimer); searchTimer = setTimeout(runSearch, 250); };
  const step = (d: number) => { if (!doc || !hits.length) return; hitIdx = (hitIdx + d + hits.length) % hits.length; searchCount.textContent = `${hitIdx + 1}/${hits.length}`; doc.revealHit(hits[hitIdx]); };
  searchInput.onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); step(e.shiftKey ? -1 : 1); } if (e.key === 'Escape') { searchInput.value = ''; void runSearch(); } };
  hitPrev.onclick = () => step(-1); hitNext.onclick = () => step(1);
  infoBtn.onclick = () => { infoPop.hidden = !infoPop.hidden; };
  const onDocClick = (e: MouseEvent) => { if (!infoPop.hidden && !(e.target as Element).closest?.('.dr-info')) infoPop.hidden = true; };
  document.addEventListener('click', onDocClick);
  dlBtn.onclick = async () => {
    if (!source) return;
    const s = createSource(source);
    const blob = await s.blob();
    const a = el('a', { href: URL.createObjectURL(blob), download: s.name ?? `document.${doc?.format.format ?? 'bin'}` });
    a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  };
  fsBtn.onclick = () => { if (document.fullscreenElement) void document.exitFullscreen(); else void rootEl.requestFullscreen?.(); };
  rootEl.addEventListener('keydown', (e) => {
    if ((e.target as HTMLElement).closest('input,textarea')) return;
    if ((e.ctrlKey || e.metaKey) && e.key === 'f') { e.preventDefault(); searchInput.focus(); }
    else if ((e.ctrlKey || e.metaKey) && (e.key === '=' || e.key === '+')) { e.preventDefault(); zoomIn.click(); }
    else if ((e.ctrlKey || e.metaKey) && e.key === '-') { e.preventDefault(); zoomOut.click(); }
    else if (e.key === 'PageDown' && doc && doc.pageCount > 1 && doc.pageUnit !== 'page') { e.preventDefault(); void doc.next(); }
    else if (e.key === 'PageUp' && doc && doc.pageCount > 1 && doc.pageUnit !== 'page') { e.preventDefault(); void doc.prev(); }
  });

  if (opts.source) load(opts.source).catch(() => {});

  return {
    element: rootEl,
    get document() { return doc; },
    load,
    destroy() { loadSeq++; clearTimeout(searchTimer); document.removeEventListener('click', onDocClick); unsubs.forEach((u) => u()); doc?.destroy(); rootEl.remove(); },
  };
}
