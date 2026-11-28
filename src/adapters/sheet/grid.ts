// Spreadsheet grid renderer for WorkbookModel. Two-axis virtualisation with variable row heights
// and column widths (prefix sums + binary search), frozen panes via nested CSS sticky bands,
// Excel-like text overflow into empty neighbours, merges, borders, fills, rich text, rotation,
// conditional formatting, hyperlinks, comments, images and charts, sheet tabs.
import type { WorkbookModel, SheetModel, Cell, CellStyle, Merge, CondRule, Drawing } from './model';
import { renderChartSvg } from '../ooxml/chart';
import { colName } from './xlsx-parse';
import type { SearchHit } from '../../core/types';
import { cssFont } from '../ooxml/fonts';
export { cssFont };

const HDR_W = 46, HDR_H = 22;
const EXTRA_ROWS = 40, EXTRA_COLS = 8;

interface Axis { sizes: Float64Array; offs: Float64Array; count: number }

function axis(count: number, dflt: number, sizes: Record<number, number>, hidden: number[]): Axis {
  const s = new Float64Array(count), o = new Float64Array(count + 1);
  const hid = new Set(hidden);
  for (let i = 0; i < count; i++) { s[i] = hid.has(i) ? 0 : sizes[i] ?? dflt; o[i + 1] = o[i] + s[i]; }
  return { sizes: s, offs: o, count };
}
function indexAt(a: Axis, px: number): number {
  let lo = 0, hi = a.count - 1;
  while (lo < hi) { const m = (lo + hi + 1) >> 1; if (a.offs[m] <= px) lo = m; else hi = m - 1; }
  return lo;
}

const BORDER: Record<string, string> = {
  thin: '1px solid', medium: '2px solid', thick: '3px solid', dashed: '1px dashed', dotted: '1px dotted', double: '3px double', hair: '1px dotted',
  mediumDashed: '2px dashed', dashDot: '1px dashed', mediumDashDot: '2px dashed', dashDotDot: '1px dotted', mediumDashDotDot: '2px dotted', slantDashDot: '2px dashed',
};

export function fontCss(f: CellStyle['font'] | undefined, dflt: { name: string; size: number }): string {
  const name = f?.name ?? dflt.name;
  const size = f?.size ?? dflt.size;
  let s = `font-family:${cssFont(name)};font-size:${(size * 96) / 72}px;`;
  if (f?.bold) s += 'font-weight:700;';
  if (f?.italic) s += 'font-style:italic;';
  const deco = [f?.underline ? 'underline' : '', f?.strike ? 'line-through' : ''].filter(Boolean).join(' ');
  if (deco) s += `text-decoration:${deco};${f?.underline === 'double' ? 'text-decoration-style:double;' : ''}`;
  if (f?.color) s += `color:${f.color};`;
  if (f?.vertAlign) s += `vertical-align:${f.vertAlign === 'superscript' ? 'super' : 'sub'};font-size:${(size * 96 * 0.75) / 72}px;`;
  return s;
}

export interface SheetViewOptions { onSheetChange?(i: number): void; showTabs?: boolean; media(path: string): string | undefined }

export class WorkbookView {
  readonly el: HTMLDivElement;
  private grid!: HTMLDivElement;
  private inner!: HTMLDivElement;
  private corner!: HTMLDivElement; private top!: HTMLDivElement; private left!: HTMLDivElement; private body!: HTMLDivElement;
  private tabs: HTMLDivElement;
  private sheetIndex = -1;
  private sh!: SheetModel;
  private rows!: Axis; private cols!: Axis;
  private frozenH = 0; private frozenW = 0;
  private raf = 0;
  private zoom = 1;
  private userZoom = 1;
  private mergeAt = new Map<string, Merge>();
  private covered = new Set<string>();
  private styleCss: string[] = [];
  private cfStats = new Map<CondRule, { min: number; max: number }>();
  private highlight?: { r: number; c: number };
  private ro?: ResizeObserver;
  readonly visibleSheets: number[];

  constructor(private wb: WorkbookModel, private opts: SheetViewOptions) {
    this.el = document.createElement('div');
    this.el.className = 'dr-sheet';
    this.tabs = document.createElement('div');
    this.tabs.className = 'dr-sheet-tabs';
    this.tabs.setAttribute('role', 'tablist');
    this.visibleSheets = wb.sheets.map((s, i) => (s.hidden ? -1 : i)).filter((i) => i >= 0);
    if (!this.visibleSheets.length && wb.sheets.length) this.visibleSheets = [0];
    this.styleCss = wb.styles.map((s) => this.cssForStyle(s));
    this.visibleSheets.forEach((si, k) => {
      const b = document.createElement('button');
      b.type = 'button';
      b.className = 'dr-sheet-tab';
      b.setAttribute('role', 'tab');
      b.textContent = wb.sheets[si].name;
      if (wb.sheets[si].tabColor) b.style.borderBottomColor = wb.sheets[si].tabColor!;
      b.onclick = () => this.show(k);
      this.tabs.append(b);
    });
    this.buildGrid();
    this.el.append(this.grid);
    if (opts.showTabs !== false && this.visibleSheets.length) this.el.append(this.tabs);
    const start = Math.max(0, this.visibleSheets.indexOf(wb.activeSheet));
    this.show(start);
  }

  private buildGrid() {
    this.grid = document.createElement('div');
    this.grid.className = 'dr-sheet-grid';
    this.grid.tabIndex = 0;
    this.inner = document.createElement('div');
    this.inner.className = 'dr-sheet-inner';
    const mk = (cls: string) => { const d = document.createElement('div'); d.className = cls; return d; };
    this.corner = mk('dr-sheet-corner'); this.top = mk('dr-sheet-top'); this.left = mk('dr-sheet-left'); this.body = mk('dr-sheet-body');
    this.inner.append(this.corner, this.top, this.left, this.body);
    this.grid.append(this.inner);
    this.grid.addEventListener('scroll', () => { if (!this.raf) this.raf = requestAnimationFrame(() => { this.raf = 0; this.paint(); }); }, { passive: true });
    if (typeof ResizeObserver !== 'undefined') { this.ro = new ResizeObserver(() => this.paint()); this.ro.observe(this.grid); }
  }

  get page() { return Math.max(0, this.visibleSheets.indexOf(this.sheetIndex)); }

  show(k: number) {
    const si = this.visibleSheets[k];
    if (si === undefined || si === this.sheetIndex) return;
    this.sheetIndex = si;
    this.sh = this.wb.sheets[si];
    const sh = this.sh;
    Array.from(this.tabs.children).forEach((b, i) => { b.classList.toggle('dr-active', i === k); b.setAttribute('aria-selected', String(i === k)); });
    const nR = Math.max(sh.rowCount + EXTRA_ROWS, sh.frozen.rows + 1);
    const nC = Math.max(sh.colCount + EXTRA_COLS, sh.frozen.cols + 1);
    this.rows = axis(nR, sh.defaultRowHeight, { ...this.autoHeights(sh), ...sh.rowHeights }, sh.hiddenRows);
    this.cols = axis(nC, sh.defaultColWidth, sh.colWidths, sh.hiddenCols);
    this.mergeAt.clear(); this.covered.clear(); this.cfStats.clear();
    for (const m of sh.merges) {
      this.mergeAt.set(`${m.r1},${m.c1}`, m);
      const area = (m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1);
      if (area < 200000) for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) this.covered.add(`${r},${c}`);
    }
    const hdr = sh.showHeaders;
    const hw = hdr ? HDR_W : 0, hh = hdr ? HDR_H : 0;
    this.frozenH = this.rows.offs[Math.min(sh.frozen.rows, nR)];
    this.frozenW = this.cols.offs[Math.min(sh.frozen.cols, nC)];
    const totalW = this.cols.offs[nC], totalH = this.rows.offs[nR];
    this.inner.style.cssText = `display:grid;grid-template-columns:${hw + this.frozenW}px ${totalW - this.frozenW}px;grid-template-rows:${hh + this.frozenH}px ${totalH - this.frozenH}px;direction:ltr;`;
    this.el.classList.toggle('dr-sheet-nogrid', !sh.showGrid);
    this.el.classList.toggle('dr-sheet-rtl', sh.rtl);
    this.applyZoom();
    this.grid.scrollTo(0, 0);
    this.renderDrawings();
    this.paint(true);
    this.opts.onSheetChange?.(k);
  }

  /** Excel auto-fits rows that have no stored height; approximate that for wrapped and rotated
   *  text so content is not clipped (producers other than Excel often omit `ht`). */
  private autoHeights(sh: SheetModel): Record<number, number> {
    const out: Record<number, number> = {};
    for (const rk of Object.keys(sh.rows)) {
      const r = Number(rk);
      if (sh.rowHeights[r] !== undefined) continue;
      let h = 0;
      for (const ck of Object.keys(sh.rows[r])) {
        const cell = sh.rows[r][Number(ck)];
        const st = this.wb.styles[cell.s];
        if (!cell.text || !st?.align) continue;
        const px = ((st.font?.size ?? this.wb.defaultFont.size) * 96) / 72;
        const textW = cell.text.length * px * 0.55;
        if (st.align.rotation) {
          const a = st.align.rotation === 255 ? Math.PI / 2 : ((st.align.rotation > 90 ? st.align.rotation - 90 : st.align.rotation) * Math.PI) / 180;
          h = Math.max(h, textW * Math.sin(a) + px * Math.cos(a) + 6);
        } else if (st.align.wrap) {
          const colW = (sh.colWidths[Number(ck)] ?? sh.defaultColWidth) - 6;
          const lines = cell.text.split('\n').reduce((n, line) => n + Math.max(1, Math.ceil((line.length * px * 0.5) / Math.max(10, colW))), 0);
          h = Math.max(h, lines * px * 1.2 + 4);
        }
      }
      if (h > sh.defaultRowHeight) out[r] = Math.min(409 * 96 / 72, Math.ceil(h));
    }
    return out;
  }

  setZoom(z: number) { this.userZoom = z; this.applyZoom(); this.paint(true); }
  private applyZoom() { this.zoom = (this.sh?.zoom ?? 1) * this.userZoom; this.inner.style.zoom = String(this.zoom); }

  contentWidth() { return (this.cols.offs[Math.min(this.cols.count, this.sh.colCount + 1)] + HDR_W) * (this.sh.zoom ?? 1); }

  private cssForStyle(s: CellStyle | undefined): string {
    if (!s) return '';
    let css = fontCss(s.font, this.wb.defaultFont);
    if (s.fill) css += `background:${s.fill};`;
    const a = s.align;
    if (a?.wrap) css += 'white-space:pre-wrap;word-break:break-word;';
    if (a?.indent) css += `padding-left:${a.indent * 9 + 2}px;`;
    if (a?.v === 'top') css += 'align-items:flex-start;'; else if (a?.v === 'center') css += 'align-items:center;'; else css += 'align-items:flex-end;';
    return css;
  }

  private borderEl(s: CellStyle | undefined): HTMLElement | undefined {
    const b = s?.border;
    if (!b) return undefined;
    const d = document.createElement('div');
    d.className = 'dr-cell-b';
    const side = (k: 'l' | 'r' | 't' | 'b', prop: string) => { const x = b[k]; if (x) d.style.setProperty(prop, `${BORDER[x.style] ?? '1px solid'} ${x.color ?? '#000'}`); };
    side('l', 'border-left'); side('r', 'border-right'); side('t', 'border-top'); side('b', 'border-bottom');
    if (b.diagUp || b.diagDown) {
      const col = (b.diagUp ?? b.diagDown)!.color ?? '#000';
      d.style.backgroundImage = [b.diagDown ? `linear-gradient(to top right, transparent calc(50% - 0.6px), ${col} 50%, transparent calc(50% + 0.6px))` : '', b.diagUp ? `linear-gradient(to bottom right, transparent calc(50% - 0.6px), ${col} 50%, transparent calc(50% + 0.6px))` : ''].filter(Boolean).join(',');
    }
    return d;
  }

  private visibleRange() {
    const z = this.zoom;
    const hh = this.sh.showHeaders ? HDR_H : 0, hw = this.sh.showHeaders ? HDR_W : 0;
    const top = this.grid.scrollTop / z, left = this.grid.scrollLeft / z;
    const vh = (this.grid.clientHeight || 600) / z, vw = (this.grid.clientWidth || 900) / z;
    const r0 = indexAt(this.rows, top + this.frozenH), r1 = indexAt(this.rows, top + vh - hh) + 1;
    const c0 = indexAt(this.cols, left + this.frozenW), c1 = indexAt(this.cols, left + vw - hw) + 1;
    return { r0: Math.max(this.sh.frozen.rows, r0 - 2), r1: Math.min(this.rows.count - 1, r1 + 2), c0: Math.max(this.sh.frozen.cols, c0 - 1), c1: Math.min(this.cols.count - 1, c1 + 1) };
  }

  private lastKey = '';
  paint(force = false) {
    if (!this.sh) return;
    const v = this.visibleRange();
    const key = `${v.r0},${v.r1},${v.c0},${v.c1}`;
    if (!force && key === this.lastKey) return;
    this.lastKey = key;
    const sh = this.sh;
    const fr = sh.frozen.rows, fc = sh.frozen.cols;
    const hdr = sh.showHeaders;
    const hh = hdr ? HDR_H : 0, hw = hdr ? HDR_W : 0;
    // body: scrolling rows × scrolling cols. Coordinates are relative to the band origin.
    this.fillBand(this.body, v.r0, v.r1, v.c0, v.c1, this.frozenH, this.frozenW, 0, 0);
    // top band: frozen rows × scrolling cols (+ column headers)
    this.fillBand(this.top, 0, fr - 1, v.c0, v.c1, 0, this.frozenW, hh, 0, hdr ? 'cols' : undefined);
    // left band: scrolling rows × frozen cols (+ row headers)
    this.fillBand(this.left, v.r0, v.r1, 0, fc - 1, this.frozenH, 0, 0, hw, hdr ? 'rows' : undefined);
    // corner: frozen × frozen (+ select-all box)
    this.fillBand(this.corner, 0, fr - 1, 0, fc - 1, 0, 0, hh, hw, hdr ? 'corner' : undefined);
  }

  private fillBand(band: HTMLElement, r0: number, r1: number, c0: number, c1: number, oy: number, ox: number, padTop: number, padLeft: number, headers?: 'cols' | 'rows' | 'corner') {
    const frag = document.createDocumentFragment();
    const sh = this.sh;
    const X = (c: number) => this.cols.offs[c] - ox + padLeft;
    const Y = (r: number) => this.rows.offs[r] - oy + padTop;
    if (headers === 'cols' || headers === 'corner') {
      const cs = headers === 'corner' ? 0 : c0, ce = headers === 'corner' ? sh.frozen.cols - 1 : c1;
      if (headers === 'corner') frag.append(div('dr-hdr dr-hdr-corner', `left:0;top:0;width:${HDR_W}px;height:${HDR_H}px`));
      for (let c = cs; c <= ce; c++) {
        if (!this.cols.sizes[c]) continue;
        const h = div('dr-hdr dr-hdr-col', `left:${X(c)}px;top:0;width:${this.cols.sizes[c]}px;height:${HDR_H}px`);
        h.textContent = colName(c);
        frag.append(h);
      }
    }
    if (headers === 'rows' || headers === 'corner') {
      const rs = headers === 'corner' ? 0 : r0, re = headers === 'corner' ? sh.frozen.rows - 1 : r1;
      for (let r = rs; r <= re; r++) {
        if (!this.rows.sizes[r]) continue;
        const h = div('dr-hdr dr-hdr-row', `left:0;top:${Y(r)}px;width:${HDR_W}px;height:${this.rows.sizes[r]}px`);
        h.textContent = String(r + 1);
        frag.append(h);
      }
    }
    if (r1 >= r0 && c1 >= c0) {
      // gridlines
      if (sh.showGrid) {
        const w = this.cols.offs[c1 + 1] - this.cols.offs[c0], h = this.rows.offs[r1 + 1] - this.rows.offs[r0];
        for (let r = r0; r <= r1; r++) if (this.rows.sizes[r]) frag.append(div('dr-gl dr-gl-h', `left:${X(c0)}px;top:${Y(r + 1) - 1}px;width:${w}px`));
        for (let c = c0; c <= c1; c++) if (this.cols.sizes[c]) frag.append(div('dr-gl dr-gl-v', `left:${X(c + 1) - 1}px;top:${Y(r0)}px;height:${h}px`));
      }
      const drawn = new Set<Merge>();
      for (let r = r0; r <= r1; r++) {
        const rh = this.rows.sizes[r];
        if (!rh) continue;
        const row = sh.rows[r];
        const rowStyle = sh.rowStyles[r];
        for (let c = c0; c <= c1; c++) {
          const cw = this.cols.sizes[c];
          if (!cw) continue;
          const k = `${r},${c}`;
          if (this.covered.has(k)) {
            // anchor outside the band's range? render it once so merged text stays visible
            const m = sh.merges.find((mm) => r >= mm.r1 && r <= mm.r2 && c >= mm.c1 && c <= mm.c2);
            if (m && !drawn.has(m) && (m.r1 < r0 || m.c1 < c0)) { drawn.add(m); this.cellEl(frag, m.r1, m.c1, X, Y, m); }
            continue;
          }
          const cell = row?.[c];
          const m = this.mergeAt.get(k);
          if (m) { drawn.add(m); this.cellEl(frag, r, c, X, Y, m); continue; }
          if (!cell) {
            const ds = rowStyle ?? sh.colStyles[c];
            if (ds && (this.wb.styles[ds]?.fill || this.wb.styles[ds]?.border)) this.cellEl(frag, r, c, X, Y, undefined, { v: null, t: 'z', text: '', s: ds });
            continue;
          }
          this.cellEl(frag, r, c, X, Y, undefined, cell, c1);
        }
      }
    }
    band.replaceChildren(frag);
  }

  private cellEl(frag: DocumentFragment, r: number, c: number, X: (c: number) => number, Y: (r: number) => number, merge?: Merge, cell = this.sh.rows[r]?.[c], cEnd = c) {
    const st = cell ? this.wb.styles[cell.s] : undefined;
    let w = merge ? this.cols.offs[merge.c2 + 1] - this.cols.offs[merge.c1] : this.cols.sizes[c];
    const h = merge ? this.rows.offs[merge.r2 + 1] - this.rows.offs[merge.r1] : this.rows.sizes[r];
    let x = X(c);
    const text = cell?.text ?? '';
    const isNum = cell?.t === 'n';
    let hAlign = st?.align?.h ?? 'general';
    if (hAlign === 'general') hAlign = isNum ? 'right' : cell?.t === 'b' || cell?.t === 'e' ? 'center' : 'left';
    const wrap = !!st?.align?.wrap;
    // Excel overflow: unwrapped text spills into empty neighbours (left-aligned → right, etc.).
    if (!merge && text && !wrap && !isNum && !st?.align?.rotation) {
      const row = this.sh.rows[r];
      const empty = (cc: number) => { const n = row?.[cc]; return (!n || n.t === 'z') && !this.covered.has(`${r},${cc}`) && !this.mergeAt.has(`${r},${cc}`); };
      const approx = text.length * ((st?.font?.size ?? this.wb.defaultFont.size) * 0.62 * 96 / 72) + 6;
      if (approx > w) {
        if (hAlign === 'left' || hAlign === 'center') {
          let cc = c + 1; let ww = w;
          while (ww < approx && cc < this.cols.count && empty(cc)) { ww += this.cols.sizes[cc]; cc++; }
          if (hAlign === 'center') { let lc = c - 1; let extra = 0; while (extra < (approx - w) / 2 && lc >= 0 && empty(lc)) { extra += this.cols.sizes[lc]; lc--; } x -= extra; ww += extra; }
          w = ww;
        } else if (hAlign === 'right') {
          let cc = c - 1; let ww = w;
          while (ww < approx && cc >= 0 && empty(cc)) { ww += this.cols.sizes[cc]; x -= this.cols.sizes[cc]; cc--; }
          w = ww;
        }
      }
    }
    void cEnd;
    const d = div('dr-cell', `left:${x}px;top:${Y(r)}px;width:${w}px;height:${h}px;${cell ? this.styleCss[cell.s] ?? '' : ''}`);
    d.style.justifyContent = hAlign === 'right' ? 'flex-end' : hAlign === 'center' || hAlign === 'centerContinuous' ? 'center' : 'flex-start';
    if (hAlign === 'justify' || hAlign === 'distributed') d.style.textAlign = 'justify';
    if (merge && !st?.fill) d.classList.add('dr-cell-merged');
    if (st?.fill) d.classList.add('dr-cell-filled');
    // conditional formatting
    if (this.sh.conditional.length && cell) this.applyConditional(d, r, c, cell);
    if (cell?.color) d.style.color = cell.color;
    if (text) {
      const t = document.createElement(cell?.link ? 'a' : 'span');
      t.className = 'dr-cell-t';
      if (cell?.link) { (t as HTMLAnchorElement).href = cell.link; if (!cell.link.startsWith('#')) { (t as HTMLAnchorElement).target = '_blank'; (t as HTMLAnchorElement).rel = 'noopener noreferrer'; } }
      if (cell?.rich) for (const run of cell.rich) { const s = document.createElement('span'); s.style.cssText = run.font ? fontCss(run.font, { name: st?.font?.name ?? this.wb.defaultFont.name, size: st?.font?.size ?? this.wb.defaultFont.size }) : ''; s.textContent = run.text; t.append(s); }
      else t.textContent = text;
      const rot = st?.align?.rotation;
      if (rot) {
        if (rot === 255) { t.style.writingMode = 'vertical-rl'; t.style.textOrientation = 'upright'; }
        else { const deg = rot <= 90 ? -rot : rot - 90; t.style.transform = `rotate(${deg}deg)`; t.style.whiteSpace = 'nowrap'; d.style.justifyContent = 'center'; d.style.alignItems = 'center'; d.style.overflow = 'visible'; d.style.zIndex = '2'; }
      }
      d.append(t);
    }
    if (cell?.comment) { d.classList.add('dr-cell-comment'); d.title = cell.comment; }
    if (this.highlight && this.highlight.r === r && this.highlight.c === c) d.classList.add('dr-cell-hit');
    const b = this.borderEl(st);
    if (b) d.append(b);
    frag.append(d);
  }

  private applyConditional(d: HTMLElement, r: number, c: number, cell: Cell) {
    for (const rule of this.sh.conditional) {
      if (!rule.ref.some((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2)) continue;
      const v = typeof cell.v === 'number' ? cell.v : NaN;
      if (rule.type === 'cellIs' && rule.dxf && Number.isFinite(v)) {
        const f = (rule.formula ?? []).map(Number);
        const op = rule.op;
        const ok = op === 'greaterThan' ? v > f[0] : op === 'lessThan' ? v < f[0] : op === 'greaterThanOrEqual' ? v >= f[0] : op === 'lessThanOrEqual' ? v <= f[0]
          : op === 'equal' ? v === f[0] : op === 'notEqual' ? v !== f[0] : op === 'between' ? v >= Math.min(f[0], f[1]) && v <= Math.max(f[0], f[1]) : op === 'notBetween' ? v < Math.min(f[0], f[1]) || v > Math.max(f[0], f[1]) : false;
        if (ok) { if (rule.dxf.fill) d.style.background = rule.dxf.fill; if (rule.dxf.font?.color) d.style.color = rule.dxf.font.color; if (rule.dxf.font?.bold) d.style.fontWeight = '700'; }
      } else if ((rule.type === 'colorScale' || rule.type === 'dataBar') && Number.isFinite(v)) {
        const st = this.stats(rule);
        const t = st.max > st.min ? (v - st.min) / (st.max - st.min) : 0.5;
        if (rule.type === 'colorScale' && rule.colors?.length) d.style.background = scaleColor(rule.colors, t);
        if (rule.type === 'dataBar') d.style.backgroundImage = `linear-gradient(to right, ${rule.color} ${Math.round(t * 100)}%, transparent ${Math.round(t * 100)}%)`;
      }
    }
  }

  private stats(rule: CondRule) {
    let s = this.cfStats.get(rule);
    if (s) return s;
    let min = Infinity, max = -Infinity;
    for (const m of rule.ref) for (let r = m.r1; r <= Math.min(m.r2, this.sh.rowCount); r++) { const row = this.sh.rows[r]; if (!row) continue; for (let c = m.c1; c <= Math.min(m.c2, this.sh.colCount); c++) { const v = row[c]?.v; if (typeof v === 'number') { min = Math.min(min, v); max = Math.max(max, v); } } }
    s = { min, max }; this.cfStats.set(rule, s);
    return s;
  }

  private drawingLayer?: HTMLDivElement;
  private renderDrawings() {
    this.drawingLayer?.remove();
    this.drawingLayer = undefined;
    if (!this.sh.drawings.length) return;
    const layer = document.createElement('div');
    layer.className = 'dr-sheet-drawings';
    // Positioned in sheet coordinates inside the scrolling inner element (below the sticky
    // header/frozen bands, which therefore correctly cover drawings scrolled underneath them).
    const hw = this.sh.showHeaders ? HDR_W : 0, hh = this.sh.showHeaders ? HDR_H : 0;
    const pos = (p: Drawing['from']) => ({ x: this.cols.offs[Math.min(p.c, this.cols.count)] + p.dx + hw, y: this.rows.offs[Math.min(p.r, this.rows.count)] + p.dy + hh });
    for (const d of this.sh.drawings) {
      const a = pos(d.from);
      const b = d.to ? pos(d.to) : { x: a.x + (d.ext?.w ?? 480), y: a.y + (d.ext?.h ?? 288) };
      const w = Math.max(8, b.x - a.x), h = Math.max(8, b.y - a.y);
      const box = div('dr-sheet-drawing', `left:${a.x}px;top:${a.y}px;width:${w}px;height:${h}px`);
      if (d.kind === 'image' && d.image) { const url = this.opts.media(d.image); if (url) { const img = document.createElement('img'); img.src = url; img.alt = d.name ?? ''; img.draggable = false; box.append(img); } }
      else if (d.kind === 'chart' && d.chart) { box.classList.add('dr-chart'); box.innerHTML = renderChartSvg(d.chart, w, h); }
      else if (d.kind === 'shape') { box.classList.add('dr-sheet-shape'); box.textContent = d.text ?? ''; }
      layer.append(box);
    }
    this.drawingLayer = layer;
    this.inner.append(layer);
  }

  search(q: string, caseSensitive = false): SearchHit[] {
    const hits: (SearchHit & { r: number; c: number })[] = [];
    const needle = caseSensitive ? q : q.toLowerCase();
    this.visibleSheets.forEach((si, k) => {
      const sh = this.wb.sheets[si];
      for (const rk of Object.keys(sh.rows).map(Number).sort((a, b) => a - b)) {
        const row = sh.rows[rk];
        for (const ck of Object.keys(row).map(Number).sort((a, b) => a - b)) {
          const t = row[ck].text;
          if (t && (caseSensitive ? t : t.toLowerCase()).includes(needle)) hits.push({ index: hits.length, page: k, excerpt: `${sh.name}!${colName(ck)}${rk + 1}: ${t.slice(0, 80)}`, r: rk, c: ck });
        }
      }
    });
    return hits;
  }

  reveal(hit: SearchHit & { r?: number; c?: number }) {
    if (hit.page !== undefined) this.show(hit.page);
    if (hit.r === undefined || hit.c === undefined) return;
    this.highlight = { r: hit.r, c: hit.c };
    const z = this.zoom;
    this.grid.scrollTo({ top: Math.max(0, (this.rows.offs[hit.r] - this.frozenH) * z - this.grid.clientHeight / 3), left: Math.max(0, (this.cols.offs[hit.c] - this.frozenW) * z - this.grid.clientWidth / 3) });
    this.paint(true);
  }

  text(): string {
    return this.visibleSheets.map((si) => {
      const sh = this.wb.sheets[si];
      const lines = [`# ${sh.name}`];
      for (const rk of Object.keys(sh.rows).map(Number).sort((a, b) => a - b)) {
        const row = sh.rows[rk];
        const max = Math.max(...Object.keys(row).map(Number));
        const cells: string[] = [];
        for (let c = 0; c <= max; c++) cells.push(row[c]?.text ?? '');
        lines.push(cells.join('\t'));
      }
      return lines.join('\n');
    }).join('\n\n');
  }

  destroy() { this.ro?.disconnect(); cancelAnimationFrame(this.raf); this.el.remove(); }
}

function div(cls: string, style: string) { const d = document.createElement('div'); d.className = cls; d.style.cssText = style; return d; }

function scaleColor(colors: string[], t: number): string {
  const rgb = colors.map((c) => [1, 3, 5].map((i) => parseInt(c.slice(i, i + 2), 16)));
  const seg = rgb.length - 1;
  const p = Math.min(seg - 1e-9, Math.max(0, t * seg));
  const i = Math.floor(p), f = p - i;
  const a = rgb[i], b = rgb[Math.min(seg, i + 1)];
  return `rgb(${a.map((v, k) => Math.round(v + (b[k] - v) * f)).join(',')})`;
}
