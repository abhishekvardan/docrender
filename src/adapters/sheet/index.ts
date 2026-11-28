import type { AdapterDocument, RenderAdapter, RenderContext } from '../../core/types';
import { runTask } from '../../core/worker';
import { ZipArchive, UrlPool } from '../../core/zip';
import { WorkbookView } from './grid';
import type { WorkbookModel } from './model';

function mount(ctx: RenderContext, wb: WorkbookModel, media: (p: string) => string | undefined, cleanup: () => void): AdapterDocument {
  for (const w of wb.warnings) ctx.warn(w);
  if (!wb.sheets.length) throw new Error('Workbook contains no renderable sheets');
  const listeners = new Set<(i: number) => void>();
  const view = new WorkbookView(wb, { media, onSheetChange: (i) => listeners.forEach((l) => l(i)) });
  ctx.container.append(view.el);
  // The grid manages its own scrolling; the surface must not scroll as well.
  ctx.container.classList.add('dr-surface-fill');
  const names = view.visibleSheets.map((i) => wb.sheets[i].name);
  return {
    pageCount: names.length,
    pageUnit: 'sheet',
    pageLabels: names,
    outline: names.map((title, page) => ({ title, page })),
    metadata: { engine: wb.engine, sheets: wb.sheets.length, date1904: wb.date1904 },
    getCurrentPage: () => view.page,
    goToPage: (i) => view.show(i),
    setZoom: (z) => view.setZoom(z),
    contentWidth: () => view.contentWidth(),
    onPageChange: (cb) => { listeners.add(cb); return () => listeners.delete(cb); },
    search: async (q, o) => view.search(q, o?.caseSensitive),
    revealHit: (h) => view.reveal(h),
    getText: async () => view.text(),
    destroy: () => { view.destroy(); cleanup(); },
  };
}

export const xlsxAdapter: RenderAdapter = {
  id: 'docrender-xlsx',
  name: 'docrender SpreadsheetML renderer',
  formats: ['xlsx'],
  fidelity: 'high',
  priority: 10,
  async render(ctx) {
    const bytes = await ctx.source.bytes();
    const wb = await runTask('xlsx', { bytes }, { workers: ctx.workers, signal: ctx.signal });
    const pool = new UrlPool();
    let zip: ZipArchive | undefined;
    const cache = new Map<string, string>();
    const media = (p: string) => {
      if (cache.has(p)) return cache.get(p);
      zip ??= new ZipArchive(bytes);
      const b = zip.blob(p);
      const u = b ? pool.create(b) : undefined;
      if (u) cache.set(p, u);
      return u;
    };
    return mount(ctx, wb, media, () => pool.revokeAll());
  },
};

export const sheetjsAdapter: RenderAdapter = {
  id: 'sheetjs',
  name: 'SheetJS CE (values & layout)',
  formats: ['xls', 'ods', 'xlsx', 'csv'],
  fidelity: 'structural',
  priority: 0,
  async render(ctx) {
    const bytes = await ctx.source.bytes();
    const wb = await runTask('sheetjs', { bytes }, { workers: ctx.workers, signal: ctx.signal });
    return mount(ctx, wb, () => undefined, () => {});
  },
};

export { WorkbookView };
