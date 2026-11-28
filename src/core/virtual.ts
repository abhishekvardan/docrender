// Fixed-row-height virtual list. Renders only the rows in (and near) the viewport, so a
// 5-million-line log or a 1-million-row CSV costs the same DOM as a 50-line one.
// Browsers cap element height (~33 M px in Chromium), so very tall lists are scaled: the
// spacer height is clamped and scroll position is mapped proportionally.

const MAX_PX = 15_000_000;

export interface VirtualListOptions {
  count: number;
  rowHeight: number;
  overscan?: number;
  renderRow(index: number): HTMLElement;
  /** Optional sticky header element placed above the rows. */
  header?: HTMLElement;
  className?: string;
}

export class VirtualList {
  readonly el: HTMLDivElement;
  private spacer: HTMLDivElement;
  private layer: HTMLDivElement;
  private rendered = new Map<number, HTMLElement>();
  private raf = 0;
  private opts: Required<Omit<VirtualListOptions, 'header' | 'className'>> & VirtualListOptions;

  constructor(private scroller: HTMLElement, opts: VirtualListOptions) {
    this.opts = { overscan: 12, ...opts };
    this.el = document.createElement('div');
    this.el.className = `dr-vlist ${opts.className ?? ''}`;
    if (opts.header) { opts.header.classList.add('dr-vlist-header'); this.el.append(opts.header); }
    this.spacer = document.createElement('div');
    this.spacer.className = 'dr-vlist-spacer';
    this.layer = document.createElement('div');
    this.layer.className = 'dr-vlist-layer';
    this.spacer.append(this.layer);
    this.el.append(this.spacer);
    this.layout();
    this.onScroll = this.onScroll.bind(this);
    scroller.addEventListener('scroll', this.onScroll, { passive: true });
    if (typeof ResizeObserver !== 'undefined') { this.ro = new ResizeObserver(() => this.update()); this.ro.observe(scroller); }
  }
  private ro?: ResizeObserver;

  private get total() { return this.opts.count * this.opts.rowHeight; }

  private layout() {
    this.spacer.style.height = `${Math.min(this.total, MAX_PX)}px`;
    this.spacer.style.position = 'relative';
  }

  setCount(n: number) { this.opts.count = n; this.layout(); this.invalidate(); }
  setRowHeight(h: number) { this.opts.rowHeight = h; this.layout(); this.invalidate(); }

  invalidate() { for (const r of this.rendered.values()) r.remove(); this.rendered.clear(); this.update(); }

  private onScroll() { if (!this.raf) this.raf = requestAnimationFrame(() => { this.raf = 0; this.update(); }); }

  /** Offset of the list's top within the scroller's content. */
  private listTop() {
    return this.spacer.getBoundingClientRect().top - this.scroller.getBoundingClientRect().top + this.scroller.scrollTop;
  }

  // Scroll position maps to a fractional first row: first = frac * (count - visibleRows), where
  // frac = scrolled / maxScroll. With an unclamped spacer this is exactly scrolled / rowHeight;
  // with a clamped one it still reaches the very last row at the bottom.
  private geometry() {
    const h = this.opts.rowHeight;
    const viewH = this.scroller.clientHeight || 800;
    const spacerH = Math.min(this.total, MAX_PX);
    const rel = Math.max(0, this.scroller.scrollTop - this.listTop());
    const maxScroll = Math.max(1, spacerH - viewH);
    const visibleRows = viewH / h;
    const span = Math.max(0, this.opts.count - visibleRows);
    const firstExact = this.total <= MAX_PX ? rel / h : Math.min(1, rel / maxScroll) * span;
    return { h, viewH, rel, maxScroll, span, firstExact, spacerH };
  }

  update() {
    const { count, overscan } = this.opts;
    const g = this.geometry();
    const base = Math.floor(g.firstExact);
    const first = Math.max(0, base - overscan);
    const last = Math.min(count - 1, Math.ceil(g.firstExact + g.viewH / g.h) + overscan);
    // The layer is pinned so that row `base` sits at its exact fractional position in the viewport.
    const layerTop = Math.min(g.spacerH, Math.max(0, g.rel - (g.firstExact - base) * g.h));
    this.layer.style.position = 'absolute';
    this.layer.style.left = '0';
    this.layer.style.right = '0';
    this.layer.style.top = `${layerTop}px`;
    const anchorChanged = this.anchor !== base;
    this.anchor = base;
    for (const [i, row] of this.rendered) if (i < first || i > last) { row.remove(); this.rendered.delete(i); }
    for (let i = first; i <= last; i++) {
      let row = this.rendered.get(i);
      if (!row) {
        row = this.opts.renderRow(i);
        row.style.position = 'absolute';
        row.style.height = `${g.h}px`;
        row.style.left = '0';
        row.style.right = '0';
        row.dataset.row = String(i);
        this.layer.append(row);
        this.rendered.set(i, row);
      } else if (!anchorChanged) continue;
      row.style.top = `${(i - base) * g.h}px`;
    }
  }
  private anchor = -1;

  scrollToIndex(i: number, align: 'start' | 'center' = 'start') {
    const g = this.geometry();
    const target = align === 'center' ? Math.max(0, i - g.viewH / g.h / 2) : i;
    const rel = this.total <= MAX_PX ? target * g.h : (g.span ? Math.min(1, target / g.span) : 0) * g.maxScroll;
    this.scroller.scrollTop = rel + this.listTop();
    this.update();
  }

  firstVisible(): number { return Math.max(0, Math.floor(this.geometry().firstExact)); }

  destroy() { this.scroller.removeEventListener('scroll', this.onScroll); this.ro?.disconnect(); cancelAnimationFrame(this.raf); this.el.remove(); }
}
