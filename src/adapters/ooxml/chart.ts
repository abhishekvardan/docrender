// DrawingML charts (c:chartSpace) → model → SVG. Uses the cached series values stored in the
// part (exactly what Office displays without recalculation). Pure functions: run in workers.
// Supported plots: bar/column (clustered, stacked, 100 %), line, area, pie, doughnut, scatter,
// radar; combo charts (several plots sharing axes). 3-D variants are drawn as their 2-D form.
import { parseXml, root, kid, kids, attr, path, descendants, textOf, type XNode } from '../../core/xml';
import { resolveColor, css, type Theme, DEFAULT_THEME } from './color';

export interface ChartSeries { name: string; values: (number | null)[]; xValues?: (number | null)[]; color?: string; line?: string; marker?: boolean; pointColors?: (string | undefined)[] }
export interface ChartPlot {
  kind: 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'radar';
  dir: 'col' | 'bar';
  grouping: 'clustered' | 'stacked' | 'percentStacked' | 'standard';
  series: ChartSeries[];
  varyColors: boolean;
  holeSize: number;
  secondary?: boolean;
}
export interface ChartModel {
  title?: string;
  categories: string[];
  plots: ChartPlot[];
  legend?: 'r' | 'l' | 't' | 'b' | 'tr';
  dataLabels: boolean;
  numFormat?: string;
  unsupported?: string[];
  /** A series referenced cells but the file stored no cached values and no resolver could supply them. */
  missingData?: boolean;
  axisTitles: { cat?: string; val?: string };
}

const PLOTS: Record<string, ChartPlot['kind']> = {
  barChart: 'bar', bar3DChart: 'bar', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area',
  pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter', bubbleChart: 'scatter', radarChart: 'radar',
};

function richText(n: XNode | undefined): string | undefined {
  if (!n) return undefined;
  const t = descendants(n, 't').map(textOf).join('');
  if (t) return t;
  const cache = descendants(n, 'v').map(textOf).join(' ');
  return cache || undefined;
}

/** Resolves a chart data reference (e.g. `'Q1 data'!$B$2:$B$9`) to cell values. Hosts that have the
 *  workbook (the XLSX adapter) supply one, so charts whose producer wrote no value cache (openpyxl,
 *  XlsxWriter and pandas do not) still draw. Excel does the same: it recalculates on open. */
export type ChartRefResolver = (formula: string) => { nums: (number | null)[]; strs: string[] } | undefined;

function refFormula(ref: XNode | undefined): string | undefined {
  const f = descendants(ref ?? { name: '', local: '', attrs: {}, children: [] }, 'f')[0];
  return f ? textOf(f).trim() || undefined : undefined;
}

function cacheValues(ref: XNode | undefined, resolve?: ChartRefResolver, missing?: () => void): (number | null)[] {
  const c = kid(ref, 'numCache') ?? kid(ref, 'numLit') ?? descendants(ref, 'numCache')[0];
  if (!c || !kids(c, 'pt').length) {
    const f = refFormula(ref);
    const r = f && resolve ? resolve(f) : undefined;
    if (r) return r.nums;
    if (f) missing?.();
    if (!c) return [];
  }
  const n = Number(attr(kid(c, 'ptCount'), 'val') ?? 0);
  const out: (number | null)[] = new Array(n).fill(null);
  for (const pt of kids(c, 'pt')) { const i = Number(attr(pt, 'idx')); const v = parseFloat(textOf(kid(pt, 'v'))); if (i < n || !n) out[i] = Number.isFinite(v) ? v : null; }
  return out;
}

function cacheStrings(ref: XNode | undefined, resolve?: ChartRefResolver): string[] {
  if (!ref) return [];
  const c = kid(ref, 'strCache') ?? kid(ref, 'strLit') ?? kid(ref, 'numCache') ?? kid(ref, 'numLit') ?? descendants(ref, 'strCache')[0] ?? descendants(ref, 'lvl')[0];
  if (!c || !descendants(c, 'pt').length) {
    const f = refFormula(ref);
    const r = f && resolve ? resolve(f) : undefined;
    if (r) return r.strs;
    if (!c) return [];
  }
  const n = Number(attr(kid(c, 'ptCount'), 'val') ?? 0);
  const out: string[] = new Array(n).fill('');
  for (const pt of descendants(c, 'pt')) { const i = Number(attr(pt, 'idx')); out[i] = textOf(kid(pt, 'v')); }
  return out;
}

function fillOf(spPr: XNode | undefined, theme: Theme): string | undefined {
  const f = kid(spPr, 'solidFill');
  if (f) return css(resolveColor(f, theme));
  const g = kid(spPr, 'gradFill');
  if (g) return css(resolveColor(descendants(g, 'gs')[0], theme));
  return undefined;
}

export function parseChart(xml: string, theme: Theme = DEFAULT_THEME, resolve?: ChartRefResolver): ChartModel {
  const cs = root(parseXml(xml));
  const chart = kid(cs, 'chart');
  const plotArea = kid(chart, 'plotArea');
  const model: ChartModel = { categories: [], plots: [], dataLabels: false, axisTitles: {}, unsupported: [] };
  const titleEl = kid(chart, 'title');
  if (titleEl) model.title = richText(kid(titleEl, 'tx')) ?? (kid(chart, 'autoTitleDeleted') && attr(kid(chart, 'autoTitleDeleted'), 'val') === '1' ? undefined : undefined);
  const legend = kid(chart, 'legend');
  if (legend) model.legend = (attr(kid(legend, 'legendPos'), 'val') as ChartModel['legend']) ?? 'r';
  // axis titles
  for (const ax of [...kids(plotArea, 'catAx'), ...kids(plotArea, 'dateAx')]) model.axisTitles.cat ??= richText(kid(kid(ax, 'title'), 'tx'));
  for (const ax of kids(plotArea, 'valAx')) model.axisTitles.val ??= richText(kid(kid(ax, 'title'), 'tx'));
  const valAx = kids(plotArea, 'valAx')[0];
  model.numFormat = attr(kid(valAx, 'numFmt'), 'formatCode');

  let colorIdx = 0;
  const accents = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];
  const autoColor = (i: number) => {
    const base = theme.colors[accents[i % 6]];
    // Office darkens/lightens accents on each cycle; approximate with alternating shade.
    const cycle = Math.floor(i / 6);
    return css(resolveColor({ name: 'a:srgbClr', local: 'srgbClr', attrs: { val: base }, children: cycle ? [{ name: 'a:lumMod', local: 'lumMod', attrs: { val: String(cycle % 2 ? 60000 : 80000) }, children: [] }] : [] }, theme));
  };

  for (const p of kids(plotArea)) {
    const kind = PLOTS[p.local];
    if (!kind) { if (/Chart$/.test(p.local)) model.unsupported!.push(p.local); continue; }
    const plot: ChartPlot = {
      kind,
      dir: attr(kid(p, 'barDir'), 'val') === 'bar' ? 'bar' : 'col',
      grouping: (attr(kid(p, 'grouping'), 'val') as ChartPlot['grouping']) ?? (kind === 'bar' ? 'clustered' : 'standard'),
      varyColors: attr(kid(p, 'varyColors'), 'val') === '1',
      holeSize: Number(attr(kid(p, 'holeSize'), 'val') ?? (kind === 'doughnut' ? 50 : 0)),
      series: [],
    };
    if (kid(p, 'dLbls') && attr(kid(kid(p, 'dLbls'), 'showVal'), 'val') === '1') model.dataLabels = true;
    for (const ser of kids(p, 'ser')) {
      const name = cacheStrings(kid(ser, 'tx'), resolve)[0] || textOf(path(ser, 'tx', 'v')) || `Series ${plot.series.length + 1}`;
      const values = cacheValues(kid(ser, 'val') ?? kid(ser, 'yVal'), resolve, () => { model.missingData = true; });
      const xv = kid(ser, 'xVal');
      const cats = cacheStrings(kid(ser, 'cat') ?? xv, resolve);
      if (cats.length > model.categories.length) model.categories = cats;
      const spPr = kid(ser, 'spPr');
      const explicit = fillOf(spPr, theme);
      const lineColor = css(resolveColor(path(spPr, 'ln', 'solidFill'), theme));
      if (kid(ser, 'dLbls') && attr(kid(kid(ser, 'dLbls'), 'showVal'), 'val') === '1') model.dataLabels = true;
      const s: ChartSeries = {
        name: name || `Series ${plot.series.length + 1}`,
        values,
        xValues: xv ? cacheValues(xv, resolve) : undefined,
        color: explicit ?? (kind === 'line' || kind === 'scatter' || kind === 'radar' ? lineColor : undefined) ?? autoColor(colorIdx),
        line: lineColor,
        marker: attr(path(ser, 'marker', 'symbol'), 'val') !== 'none',
      };
      if (plot.varyColors || kind === 'pie' || kind === 'doughnut') {
        s.pointColors = values.map((_, i) => autoColor(i));
        for (const dp of kids(ser, 'dPt')) { const i = Number(attr(kid(dp, 'idx'), 'val')); const c = fillOf(kid(dp, 'spPr'), theme); if (c) s.pointColors[i] = c; }
      }
      colorIdx++;
      plot.series.push(s);
    }
    model.plots.push(plot);
  }
  if (!model.title && model.plots.length === 1 && model.plots[0].series.length === 1 && titleEl) model.title = model.plots[0].series[0].name;
  return model;
}

// ---- rendering -----------------------------------------------------------------------------

function esc(s: string) { return s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!); }

function niceScale(min: number, max: number, ticks = 5) {
  if (min === max) { max = min + 1; if (min > 0) min = 0; }
  const span = max - min;
  const raw = span / ticks;
  const mag = 10 ** Math.floor(Math.log10(raw));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => span / s <= ticks + 0.5) ?? 10 * mag;
  return { min: Math.floor(min / step) * step, max: Math.ceil(max / step) * step, step };
}

function fmtNum(v: number, pct = false) {
  if (pct) return `${Math.round(v * 100)}%`;
  const a = Math.abs(v);
  if (a >= 1e9) return `${+(v / 1e9).toFixed(1)}B`;
  if (a >= 1e6) return `${+(v / 1e6).toFixed(1)}M`;
  if (a >= 1e4) return `${+(v / 1e3).toFixed(1)}K`;
  return String(+v.toFixed(2));
}

export function renderChartSvg(m: ChartModel, width: number, height: number, opts: { font?: string; textColor?: string; gridColor?: string } = {}): string {
  const font = opts.font ?? 'Calibri, Carlito, Arial, sans-serif';
  const tc = opts.textColor ?? '#595959';
  const gc = opts.gridColor ?? '#D9D9D9';
  const fs = Math.max(9, Math.min(14, Math.round(Math.min(width, height) / 28)));
  const parts: string[] = [];
  let top = 8, left = 8, right = width - 8, bottom = height - 8;
  if (m.title) { parts.push(`<text x="${width / 2}" y="${top + fs * 1.3}" text-anchor="middle" font-size="${Math.round(fs * 1.35)}" fill="${tc}">${esc(m.title)}</text>`); top += fs * 2; }

  const allSeries = m.plots.flatMap((p) => p.series);
  const isPie = m.plots.length > 0 && m.plots.every((p) => p.kind === 'pie' || p.kind === 'doughnut');
  // legend entries
  const legendItems: { name: string; color: string }[] = isPie
    ? m.categories.map((c, i) => ({ name: c || `${i + 1}`, color: m.plots[0].series[0]?.pointColors?.[i] ?? '#888' }))
    : allSeries.map((s) => ({ name: s.name, color: s.color ?? '#888' }));
  if (m.legend && legendItems.length) {
    const lh = fs * 1.5;
    if (m.legend === 'b' || m.legend === 't') {
      const itemW = legendItems.map((l) => fs * 1.6 + l.name.length * fs * 0.55 + fs);
      const totalW = itemW.reduce((a, b) => a + b, 0);
      let x = Math.max(left, (width - totalW) / 2);
      const y = m.legend === 'b' ? bottom - lh / 2 : top + lh / 2;
      legendItems.forEach((l, i) => {
        parts.push(`<rect x="${x}" y="${y - fs * 0.4}" width="${fs * 0.8}" height="${fs * 0.8}" fill="${l.color}"/><text x="${x + fs * 1.1}" y="${y + fs * 0.35}" font-size="${fs}" fill="${tc}">${esc(l.name)}</text>`);
        x += itemW[i];
      });
      if (m.legend === 'b') bottom -= lh * 1.4; else top += lh * 1.4;
    } else {
      const lw = Math.min(width * 0.3, Math.max(...legendItems.map((l) => l.name.length)) * fs * 0.55 + fs * 2);
      const x0 = m.legend === 'l' ? left : right - lw;
      let y = (top + bottom) / 2 - (legendItems.length * lh) / 2 + lh / 2;
      for (const l of legendItems) {
        parts.push(`<rect x="${x0}" y="${y - fs * 0.4}" width="${fs * 0.8}" height="${fs * 0.8}" fill="${l.color}"/><text x="${x0 + fs * 1.1}" y="${y + fs * 0.35}" font-size="${fs}" fill="${tc}">${esc(l.name)}</text>`);
        y += lh;
      }
      if (m.legend === 'l') left += lw + fs; else right -= lw + fs;
    }
  }

  if (isPie) {
    const p = m.plots[0];
    const s = p.series[0];
    if (s) {
      const cx = (left + right) / 2, cy = (top + bottom) / 2, r = Math.max(4, Math.min(right - left, bottom - top) / 2 - 4);
      const hole = p.kind === 'doughnut' ? (r * p.holeSize) / 100 : 0;
      const vals = s.values.map((v) => Math.max(0, v ?? 0));
      const sum = vals.reduce((a, b) => a + b, 0) || 1;
      let a0 = -Math.PI / 2;
      vals.forEach((v, i) => {
        const a1 = a0 + (v / sum) * Math.PI * 2;
        const large = a1 - a0 > Math.PI ? 1 : 0;
        const pt = (rad: number, a: number) => `${cx + rad * Math.cos(a)},${cy + rad * Math.sin(a)}`;
        const fill = s.pointColors?.[i] ?? s.color;
        if (v / sum >= 0.9999) parts.push(`<circle cx="${cx}" cy="${cy}" r="${r}" fill="${fill}"/>` + (hole ? `<circle cx="${cx}" cy="${cy}" r="${hole}" fill="#fff"/>` : ''));
        else if (v > 0) parts.push(`<path d="M${hole ? pt(hole, a0) : `${cx},${cy}`} L${pt(r, a0)} A${r},${r} 0 ${large} 1 ${pt(r, a1)} ${hole ? `L${pt(hole, a1)} A${hole},${hole} 0 ${large} 0 ${pt(hole, a0)}` : ''}Z" fill="${fill}" stroke="#fff" stroke-width="1"/>`);
        if (m.dataLabels && v > 0) { const am = (a0 + a1) / 2; const lr = hole ? (r + hole) / 2 : r * 0.65; parts.push(`<text x="${cx + lr * Math.cos(am)}" y="${cy + lr * Math.sin(am) + fs * 0.35}" text-anchor="middle" font-size="${fs}" fill="#fff">${fmtNum(v)}</text>`); }
        a0 = a1;
      });
    }
    return wrapSvg(parts, width, height, font);
  }

  // Cartesian plots
  const cats = m.categories.length ? m.categories : Array.from({ length: Math.max(0, ...allSeries.map((s) => s.values.length)) }, (_, i) => String(i + 1));
  const n = cats.length || 1;
  let vmin = 0, vmax = 0;
  for (const p of m.plots) {
    if (p.kind === 'radar') continue;
    if (p.grouping === 'stacked' || p.grouping === 'percentStacked') {
      for (let i = 0; i < n; i++) {
        let pos = 0, neg = 0; const tot = p.series.reduce((a, s) => a + Math.abs(s.values[i] ?? 0), 0) || 1;
        for (const s of p.series) { let v = s.values[i] ?? 0; if (p.grouping === 'percentStacked') v /= tot; if (v >= 0) pos += v; else neg += v; }
        vmax = Math.max(vmax, pos); vmin = Math.min(vmin, neg);
      }
    } else for (const s of p.series) for (const v of s.values) if (v != null) { vmax = Math.max(vmax, v); vmin = Math.min(vmin, v); }
  }
  const pct = m.plots.some((p) => p.grouping === 'percentStacked');
  const sc = pct ? { min: Math.min(0, vmin), max: 1, step: 0.2 } : niceScale(vmin, vmax);
  const horizontal = m.plots.some((p) => p.kind === 'bar' && p.dir === 'bar');
  const labelW = horizontal ? Math.min(width * 0.3, Math.max(...cats.map((c) => c.length), 2) * fs * 0.55 + 6) : Math.max(...[sc.min, sc.max].map((v) => fmtNum(v, pct).length)) * fs * 0.6 + 8;
  const px0 = left + labelW + (m.axisTitles.val && !horizontal ? fs * 1.4 : 0), px1 = right - 4, py0 = top + 4, py1 = bottom - fs * 1.8 - (m.axisTitles.cat ? fs * 1.4 : 0);
  if (m.axisTitles.cat) parts.push(`<text x="${(px0 + px1) / 2}" y="${bottom - 2}" text-anchor="middle" font-size="${fs}" fill="${tc}">${esc(m.axisTitles.cat)}</text>`);
  if (m.axisTitles.val) parts.push(`<text transform="translate(${left + fs},${(py0 + py1) / 2}) rotate(-90)" text-anchor="middle" font-size="${fs}" fill="${tc}">${esc(m.axisTitles.val)}</text>`);
  const vpos = (v: number) => horizontal ? px0 + ((v - sc.min) / (sc.max - sc.min)) * (px1 - px0) : py1 - ((v - sc.min) / (sc.max - sc.min)) * (py1 - py0);
  // gridlines + value labels
  for (let v = sc.min; v <= sc.max + sc.step / 2; v += sc.step) {
    const p = vpos(v);
    if (horizontal) parts.push(`<line x1="${p}" y1="${py0}" x2="${p}" y2="${py1}" stroke="${gc}"/><text x="${p}" y="${py1 + fs * 1.2}" text-anchor="middle" font-size="${fs}" fill="${tc}">${fmtNum(v, pct)}</text>`);
    else parts.push(`<line x1="${px0}" y1="${p}" x2="${px1}" y2="${p}" stroke="${gc}"/><text x="${px0 - 4}" y="${p + fs * 0.35}" text-anchor="end" font-size="${fs}" fill="${tc}">${fmtNum(v, pct)}</text>`);
  }
  const band = ((horizontal ? py1 - py0 : px1 - px0)) / n;
  const cpos = (i: number) => horizontal ? py0 + band * (i + 0.5) : px0 + band * (i + 0.5);
  // category labels (thinned when crowded)
  const every = Math.max(1, Math.ceil((n * fs * 3) / (horizontal ? py1 - py0 : px1 - px0)));
  cats.forEach((c, i) => {
    if (i % every) return;
    if (horizontal) parts.push(`<text x="${px0 - 4}" y="${cpos(i) + fs * 0.35}" text-anchor="end" font-size="${fs}" fill="${tc}">${esc(c)}</text>`);
    else parts.push(`<text x="${cpos(i)}" y="${py1 + fs * 1.3}" text-anchor="middle" font-size="${fs}" fill="${tc}">${esc(c.length > 14 ? c.slice(0, 13) + '…' : c)}</text>`);
  });
  const zero = vpos(Math.max(sc.min, 0));
  const barPlots = m.plots.filter((p) => p.kind === 'bar');
  for (const p of m.plots) {
    if (p.kind === 'bar') {
      const stacked = p.grouping === 'stacked' || p.grouping === 'percentStacked';
      const groups = stacked ? 1 : p.series.length;
      const gw = band * 0.7 / Math.max(1, barPlots.length === 1 ? 1 : 1);
      const bw = gw / groups;
      for (let i = 0; i < n; i++) {
        let pos = 0, neg = 0;
        const tot = p.series.reduce((a, s) => a + Math.abs(s.values[i] ?? 0), 0) || 1;
        p.series.forEach((s, k) => {
          let v = s.values[i]; if (v == null) return;
          if (p.grouping === 'percentStacked') v /= tot;
          const base = stacked ? (v >= 0 ? pos : neg) : 0;
          const a = vpos(base), b = vpos(base + v);
          if (stacked) { if (v >= 0) pos += v; else neg += v; }
          const off = cpos(i) - gw / 2 + (stacked ? 0 : k * bw);
          const fill = s.pointColors?.[i] ?? s.color;
          if (horizontal) parts.push(`<rect x="${Math.min(a, b)}" y="${off}" width="${Math.abs(b - a)}" height="${bw * 0.95}" fill="${fill}"/>`);
          else parts.push(`<rect x="${off}" y="${Math.min(a, b)}" width="${bw * 0.95}" height="${Math.abs(b - a)}" fill="${fill}"/>`);
          if (m.dataLabels) parts.push(horizontal ? `<text x="${Math.max(a, b) + 3}" y="${off + bw * 0.5 + fs * 0.35}" font-size="${fs * 0.9}" fill="${tc}">${fmtNum(s.values[i]!)}</text>` : `<text x="${off + bw / 2}" y="${Math.min(a, b) - 3}" text-anchor="middle" font-size="${fs * 0.9}" fill="${tc}">${fmtNum(s.values[i]!)}</text>`);
        });
      }
    } else if (p.kind === 'line' || p.kind === 'area' || p.kind === 'scatter') {
      const stacked = p.grouping === 'stacked' || p.grouping === 'percentStacked';
      const acc = new Array(n).fill(0);
      const xs = p.kind === 'scatter' ? p.series.flatMap((s) => (s.xValues ?? []).filter((x): x is number => x != null)) : [];
      const xsc = xs.length ? niceScale(Math.min(...xs), Math.max(...xs)) : undefined;
      for (const s of p.series) {
        const pts: [number, number][] = [];
        s.values.forEach((v0, i) => {
          if (v0 == null) return;
          const v = stacked ? (acc[i] += v0) : v0;
          const x = xsc && s.xValues?.[i] != null ? px0 + ((s.xValues[i]! - xsc.min) / (xsc.max - xsc.min)) * (px1 - px0) : cpos(i);
          pts.push([x, vpos(v)]);
        });
        if (!pts.length) continue;
        const d = pts.map((q, i) => `${i ? 'L' : 'M'}${q[0].toFixed(1)},${q[1].toFixed(1)}`).join('');
        if (p.kind === 'area') parts.push(`<path d="${d}L${pts[pts.length - 1][0]},${zero}L${pts[0][0]},${zero}Z" fill="${s.color}" fill-opacity="0.85"/>`);
        else {
          if (p.kind === 'line' || s.line) parts.push(`<path d="${d}" fill="none" stroke="${s.line ?? s.color}" stroke-width="2.25" stroke-linejoin="round"/>`);
          if (s.marker !== false || p.kind === 'scatter') for (const q of pts) parts.push(`<circle cx="${q[0]}" cy="${q[1]}" r="3" fill="${s.color}"/>`);
        }
      }
    } else if (p.kind === 'radar') {
      const cx = (px0 + px1) / 2, cy = (py0 + py1) / 2, r = Math.min(px1 - px0, py1 - py0) / 2;
      const max = Math.max(1e-9, ...p.series.flatMap((s) => s.values.map((v) => v ?? 0)));
      for (let k = 1; k <= 4; k++) parts.push(`<polygon points="${cats.map((_, i) => { const a = -Math.PI / 2 + (i / n) * Math.PI * 2; return `${cx + (r * k) / 4 * Math.cos(a)},${cy + (r * k) / 4 * Math.sin(a)}`; }).join(' ')}" fill="none" stroke="${gc}"/>`);
      for (const s of p.series) parts.push(`<polygon points="${s.values.map((v, i) => { const a = -Math.PI / 2 + (i / n) * Math.PI * 2; const rr = ((v ?? 0) / max) * r; return `${cx + rr * Math.cos(a)},${cy + rr * Math.sin(a)}`; }).join(' ')}" fill="${s.color}" fill-opacity="0.25" stroke="${s.color}" stroke-width="2"/>`);
    }
  }
  // axis line
  parts.push(horizontal ? `<line x1="${zero}" y1="${py0}" x2="${zero}" y2="${py1}" stroke="#BFBFBF"/>` : `<line x1="${px0}" y1="${zero}" x2="${px1}" y2="${zero}" stroke="#BFBFBF"/>`);
  return wrapSvg(parts, width, height, font);
}

function wrapSvg(parts: string[], w: number, h: number, font: string) {
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" font-family="${esc(font)}" role="img">${parts.join('')}</svg>`;
}
