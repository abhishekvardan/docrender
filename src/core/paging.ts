// Shared helpers for paged layouts: current-page tracking, scrolling to a page, and lazy
// (virtualised) materialisation of page content as pages approach the viewport.

export class PageTracker {
  private io: IntersectionObserver | undefined;
  private ratios = new Map<Element, number>();
  private current = 0;
  private listeners = new Set<(i: number) => void>();

  constructor(private root: HTMLElement, private pages: () => HTMLElement[]) {
    if (typeof IntersectionObserver === 'undefined') return;
    this.io = new IntersectionObserver((entries) => {
      for (const e of entries) this.ratios.set(e.target, e.isIntersecting ? e.intersectionRatio : 0);
      // Most visible page; ties go to the earlier page.
      const list = this.pages();
      let best = this.current, bestR = -1;
      list.forEach((p, i) => { const r = this.ratios.get(p) ?? 0; if (r > bestR + 1e-3) { best = i; bestR = r; } });
      if (bestR > 0 && best !== this.current) { this.current = best; this.listeners.forEach((l) => l(best)); }
    }, { root, threshold: [0, 0.1, 0.25, 0.5, 0.75, 1] });
    for (const p of pages()) this.io.observe(p);
  }

  observe(el: HTMLElement) { this.io?.observe(el); }
  get page() { return this.current; }
  onChange(cb: (i: number) => void) { this.listeners.add(cb); return () => this.listeners.delete(cb); }

  goTo(i: number, behavior: ScrollBehavior = 'auto') {
    const p = this.pages()[i];
    if (!p) return;
    this.current = i;
    const top = p.getBoundingClientRect().top - this.root.getBoundingClientRect().top + this.root.scrollTop - 8;
    this.root.scrollTo({ top, behavior });
    this.listeners.forEach((l) => l(i));
  }

  destroy() { this.io?.disconnect(); this.listeners.clear(); }
}

/** Calls `show(el)` when an element comes within `margin` of the viewport and `hide(el)` when it
 *  moves far away — the basis of page virtualisation for PDF and slides. */
export class LazyMount {
  private io: IntersectionObserver | undefined;
  private far: IntersectionObserver | undefined;
  constructor(root: HTMLElement, show: (el: HTMLElement) => void, hide?: (el: HTMLElement) => void, margin = 1200) {
    if (typeof IntersectionObserver === 'undefined') { this.fallback = show; return; }
    this.io = new IntersectionObserver((es) => es.forEach((e) => e.isIntersecting && show(e.target as HTMLElement)), { root, rootMargin: `${margin}px 0px` });
    if (hide) this.far = new IntersectionObserver((es) => es.forEach((e) => !e.isIntersecting && hide(e.target as HTMLElement)), { root, rootMargin: `${margin * 4}px 0px` });
  }
  private fallback?: (el: HTMLElement) => void;
  observe(el: HTMLElement) { if (this.fallback) this.fallback(el); this.io?.observe(el); this.far?.observe(el); }
  destroy() { this.io?.disconnect(); this.far?.disconnect(); }
}

export function el<K extends keyof HTMLElementTagNameMap>(tag: K, attrs: Record<string, string | number | undefined> = {}, ...children: (Node | string | null | undefined)[]): HTMLElementTagNameMap[K] {
  const e = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v === undefined) continue;
    if (k === 'style') e.style.cssText = String(v);
    else if (k === 'class') e.className = String(v);
    else e.setAttribute(k, String(v));
  }
  for (const c of children) if (c != null) e.append(c);
  return e;
}

/** Scroll `target` into view inside its nearest scrollable ancestor only. Unlike
 *  Element.scrollIntoView this never scrolls the host page or other ancestors. */
export function revealInScroller(target: Element, block: 'start' | 'center' = 'center') {
  let sc = target.parentElement;
  while (sc && !(sc.scrollHeight > sc.clientHeight && /(auto|scroll)/.test(getComputedStyle(sc).overflowY))) sc = sc.parentElement;
  if (!sc) return;
  const t = target.getBoundingClientRect(), c = sc.getBoundingClientRect();
  const delta = t.top - c.top - (block === 'center' ? (sc.clientHeight - t.height) / 2 : 8);
  sc.scrollTop += delta;
  const dx = t.left - c.left;
  if (dx < 0 || dx + t.width > sc.clientWidth) sc.scrollLeft += dx - 16;
}

export function abortable(signal: AbortSignal) {
  if (signal.aborted) throw Object.assign(new Error('Aborted'), { name: 'AbortError' });
}
