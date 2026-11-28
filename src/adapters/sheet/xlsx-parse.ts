// Native SpreadsheetML (XLSX/XLSM) parser → WorkbookModel. DOM-free, so it runs in a worker.
// Preserves: cell values + number formats, fonts, fills, borders, alignment/wrap/rotation/indent,
// rich text, merges, column widths/row heights, hidden rows/cols, frozen panes, gridline and
// RTL settings, tab colours, hyperlinks, comments, images, charts, conditional formats
// (cellIs / colorScale / dataBar), row/column default styles.
import { ZipArchive, resolvePath } from '../../core/zip';
import { parseXml, root, kid, kids, attr, num, textOf, descendants, path, type XNode } from '../../core/xml';
import { parseTheme, sheetColor, INDEXED, type Theme } from '../ooxml/color';
import { parseChart, type ChartRefResolver } from '../ooxml/chart';
import { BUILTIN_FORMATS, formatValue } from './numfmt';
import type { Cell, CellStyle, WorkbookModel, SheetModel, Drawing, RichRun, Merge, CondRule, BorderSide } from './model';

const MDW = 7; // max digit width of Calibri 11 at 96 dpi

export function colWidthPx(w: number) { return Math.trunc(((256 * w + Math.trunc(128 / MDW)) / 256) * MDW); }
const ptToPx = (pt: number) => (pt * 96) / 72;
const EMU_PX = 9525;

export function decodeRef(ref: string): { r: number; c: number } {
  let c = 0, i = 0;
  while (i < ref.length) { const ch = ref.charCodeAt(i); if (ch >= 65 && ch <= 90) c = c * 26 + ch - 64; else if (ch >= 97 && ch <= 122) c = c * 26 + ch - 96; else if (ch !== 36) break; i++; }
  return { c: c - 1, r: parseInt(ref.slice(i).replace('$', ''), 10) - 1 };
}
export function decodeRange(ref: string): Merge {
  const [a, b = a] = ref.split(':');
  const A = decodeRef(a), B = decodeRef(b);
  return { r1: Math.min(A.r, B.r), c1: Math.min(A.c, B.c), r2: Math.max(A.r, B.r), c2: Math.max(A.c, B.c) };
}
export function colName(c: number) { let s = ''; c++; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }

function rels(zip: ZipArchive, part: string): Record<string, { target: string; type: string; external: boolean }> {
  const dir = part.split('/'); const file = dir.pop();
  const relPath = [...dir, '_rels', `${file}.rels`].join('/');
  const x = zip.text(relPath);
  const out: Record<string, { target: string; type: string; external: boolean }> = {};
  if (!x) return out;
  for (const r of kids(root(parseXml(x)), 'Relationship')) {
    const external = attr(r, 'TargetMode') === 'External';
    const t = attr(r, 'Target') ?? '';
    out[attr(r, 'Id')!] = { target: external ? t : resolvePath(part, t), type: (attr(r, 'Type') ?? '').split('/').pop()!, external };
  }
  return out;
}

function fontOf(n: XNode | undefined, theme: Theme, indexed: string[]): CellStyle['font'] {
  if (!n) return undefined;
  const f: NonNullable<CellStyle['font']> = {};
  const name = attr(kid(n, 'name') ?? kid(n, 'rFont'), 'val'); if (name) f.name = name;
  const sz = num(kid(n, 'sz'), 'val'); if (sz) f.size = sz;
  if (kid(n, 'b') && attr(kid(n, 'b'), 'val') !== '0' && attr(kid(n, 'b'), 'val') !== 'false') f.bold = true;
  if (kid(n, 'i') && attr(kid(n, 'i'), 'val') !== '0' && attr(kid(n, 'i'), 'val') !== 'false') f.italic = true;
  if (kid(n, 'strike') && attr(kid(n, 'strike'), 'val') !== '0') f.strike = true;
  const u = kid(n, 'u'); if (u) { const v = attr(u, 'val') ?? 'single'; if (v !== 'none') f.underline = v.startsWith('double') ? 'double' : 'single'; }
  const va = attr(kid(n, 'vertAlign'), 'val'); if (va === 'superscript' || va === 'subscript') f.vertAlign = va;
  const color = sheetColor(kid(n, 'color'), theme, indexed); if (color) f.color = color;
  // scheme fonts (minor/major) map to the theme fonts
  const scheme = attr(kid(n, 'scheme'), 'val');
  if (scheme === 'minor') f.name = theme.minorFont; else if (scheme === 'major') f.name = theme.majorFont;
  return f;
}

function fillOf(n: XNode | undefined, theme: Theme, indexed: string[], dxf = false): string | undefined {
  if (!n) return undefined;
  const pf = kid(n, 'patternFill');
  if (pf) {
    const type = attr(pf, 'patternType') ?? (dxf ? 'solid' : 'none');
    if (type === 'none') return undefined;
    // In DXFs, the solid fill colour is bgColor; in cell fills it is fgColor.
    const fg = sheetColor(kid(pf, 'fgColor'), theme, indexed), bg = sheetColor(kid(pf, 'bgColor'), theme, indexed);
    if (type === 'solid') return dxf ? bg ?? fg : fg ?? bg;
    return fg ?? bg; // patterned fills approximated by the foreground colour
  }
  const gf = kid(n, 'gradientFill');
  if (gf) return sheetColor(kid(kids(gf, 'stop')[0], 'color'), theme, indexed);
  return undefined;
}

function borderOf(n: XNode | undefined, theme: Theme, indexed: string[]): CellStyle['border'] {
  if (!n) return undefined;
  const side = (k: string): BorderSide | undefined => {
    const s = kid(n, k);
    const style = attr(s, 'style');
    if (!s || !style || style === 'none') return undefined;
    return { style, color: sheetColor(kid(s, 'color'), theme, indexed) ?? '#000000' };
  };
  const b: NonNullable<CellStyle['border']> = { l: side('left') ?? side('start'), r: side('right') ?? side('end'), t: side('top'), b: side('bottom') };
  const d = side('diagonal');
  if (d) { if (attr(n, 'diagonalUp') === '1') b.diagUp = d; if (attr(n, 'diagonalDown') === '1') b.diagDown = d; }
  return b.l || b.r || b.t || b.b || b.diagUp || b.diagDown ? b : undefined;
}

function alignOf(a: XNode | undefined): CellStyle['align'] {
  if (!a) return undefined;
  const al: NonNullable<CellStyle['align']> = {};
  const h = attr(a, 'horizontal'); if (h) al.h = h as never;
  const v = attr(a, 'vertical'); if (v) al.v = v as never;
  if (attr(a, 'wrapText') === '1' || attr(a, 'wrapText') === 'true') al.wrap = true;
  if (attr(a, 'shrinkToFit') === '1') al.shrink = true;
  const ind = num(a, 'indent'); if (ind) al.indent = ind;
  const rot = num(a, 'textRotation'); if (rot) al.rotation = rot;
  return al;
}

export function parseXlsx(bytes: Uint8Array): WorkbookModel {
  const zip = new ZipArchive(bytes);
  const warnings: string[] = [];
  const ct = zip.text('[Content_Types].xml') ?? '';
  // Locate the workbook part via the package relationships (it is not always xl/workbook.xml).
  const pkgRels = rels(zip, '');
  const wbPath = Object.values(pkgRels).find((r) => r.type === 'officeDocument')?.target?.replace(/^\//, '') ?? 'xl/workbook.xml';
  const wbXml = zip.text(wbPath);
  if (!wbXml) throw new Error(`Workbook part ${wbPath} not found${/EncryptedPackage/.test(ct) ? ' (file is encrypted)' : ''}`);
  const wb = root(parseXml(wbXml));
  const wbRels = rels(zip, wbPath);
  const relOf = (type: string) => Object.values(wbRels).find((r) => r.type === type)?.target;

  const theme = parseTheme(relOf('theme') ? zip.text(relOf('theme')!) : undefined);
  const date1904 = ['1', 'true'].includes(attr(kid(wb, 'workbookPr'), 'date1904') ?? '');

  // ---- styles ----
  const stylesXml = relOf('styles') ? zip.text(relOf('styles')!) : undefined;
  const st = stylesXml ? root(parseXml(stylesXml)) : undefined;
  const indexed = kids(path(st, 'colors', 'indexedColors'), 'rgbColor').map((c) => (attr(c, 'rgb') ?? 'FF000000').slice(2));
  const idx = indexed.length ? indexed : INDEXED;
  const numFmts: Record<number, string> = { ...BUILTIN_FORMATS };
  for (const f of kids(kid(st, 'numFmts'), 'numFmt')) numFmts[Number(attr(f, 'numFmtId'))] = attr(f, 'formatCode') ?? 'General';
  const fonts = kids(kid(st, 'fonts'), 'font').map((f) => fontOf(f, theme, idx));
  const fills = kids(kid(st, 'fills'), 'fill').map((f) => fillOf(f, theme, idx));
  const borders = kids(kid(st, 'borders'), 'border').map((b) => borderOf(b, theme, idx));
  const styles: CellStyle[] = kids(kid(st, 'cellXfs'), 'xf').map((xf) => {
    const s: CellStyle = {};
    const font = fonts[num(xf, 'fontId', 0)!]; if (font) s.font = font;
    const fill = fills[num(xf, 'fillId', 0)!]; if (fill) s.fill = fill;
    const border = borders[num(xf, 'borderId', 0)!]; if (border) s.border = border;
    const al = alignOf(kid(xf, 'alignment')); if (al) s.align = al;
    const nf = numFmts[num(xf, 'numFmtId', 0)!]; if (nf && nf !== 'General') s.numFmt = nf;
    return s;
  });
  if (!styles.length) styles.push({});
  const dxfs: CellStyle[] = kids(kid(st, 'dxfs'), 'dxf').map((d) => {
    const s: CellStyle = {};
    const f = fontOf(kid(d, 'font'), theme, idx); if (f && Object.keys(f).length) s.font = f;
    const fl = fillOf(kid(d, 'fill'), theme, idx, true); if (fl) s.fill = fl;
    const b = borderOf(kid(d, 'border'), theme, idx); if (b) s.border = b;
    const nf = kid(d, 'numFmt'); if (nf) s.numFmt = attr(nf, 'formatCode');
    return s;
  });
  const defaultFont = { name: fonts[0]?.name ?? theme.minorFont ?? 'Calibri', size: fonts[0]?.size ?? 11 };

  // ---- shared strings ----
  const sst: { text: string; rich?: RichRun[] }[] = [];
  const sstPath = relOf('sharedStrings');
  if (sstPath && zip.has(sstPath)) {
    for (const si of kids(root(parseXml(zip.text(sstPath)!, { keepWhitespace: true })), 'si')) {
      const runs = kids(si, 'r');
      if (runs.length) {
        const rich = runs.map((r) => ({ text: textOf(kid(r, 't')), font: fontOf(kid(r, 'rPr'), theme, idx) }));
        sst.push({ text: rich.map((r) => r.text).join(''), rich });
      } else sst.push({ text: textOf(kid(si, 't')) });
    }
  }

  // ---- sheets ----
  const sheets: SheetModel[] = [];
  const pendingCharts: PendingChart[] = [];
  for (const s of kids(kid(wb, 'sheets'), 'sheet')) {
    const rid = attr(s, 'r:id') ?? attr(s, 'id');
    const target = rid ? wbRels[rid]?.target : undefined;
    const name = attr(s, 'name') ?? `Sheet${sheets.length + 1}`;
    const hidden = (attr(s, 'state') ?? 'visible') !== 'visible';
    if (!target || !zip.has(target)) { warnings.push(`Sheet "${name}" has no worksheet part (chartsheet/dialog sheets are not rendered)`); continue; }
    if (wbRels[rid!]?.type === 'chartsheet') {
      sheets.push(chartSheet(zip, target, name, hidden, theme, pendingCharts));
      continue;
    }
    try { sheets.push(parseSheet(zip, target, name, hidden, { sst, styles, dxfs, theme, idx, date1904, warnings, pendingCharts })); }
    catch (e) { warnings.push(`Sheet "${name}" could not be parsed: ${(e as Error).message}`); }
  }
  // ---- charts (after all sheets, so references across sheets resolve) ----
  const resolve = chartResolver(sheets);
  for (const pc of pendingCharts) {
    try {
      pc.drawing.chart = parseChart(pc.xml, theme, resolve);
      for (const u of pc.drawing.chart.unsupported ?? []) warnings.push(`Sheet "${pc.sheet}": chart type ${u} not rendered`);
      if (pc.drawing.chart.missingData) warnings.push(`Sheet "${pc.sheet}": a chart references data that could not be resolved`);
    } catch (e) {
      warnings.push(`Sheet "${pc.sheet}": chart could not be parsed (${(e as Error).message})`);
    }
  }
  for (const sh of sheets) sh.drawings = sh.drawings.filter((d) => d.kind !== 'chart' || d.chart);
  const activeSheet = num(path(wb, 'bookViews', 'workbookView'), 'activeTab', 0)!;
  return { sheets, styles, date1904, activeSheet: Math.min(activeSheet, Math.max(0, sheets.length - 1)), defaultFont, warnings, engine: 'docrender-xlsx' };
}

const colIndex = (letters: string) => [...letters.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1;
const AREA = /^(?:'((?:[^']|'')+)'|([^!'(),]+))!\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/;

/** Resolves chart references such as `Summary!$B$5:$B$9`, `'Q1 data'!$A$2:$A$13` or unions
 *  `(Sheet1!$A$1,Sheet1!$A$3:$A$4)` against parsed cells: numbers from raw values (dates stay
 *  serials, as in Excel), strings from the formatted display text. */
export function chartResolver(sheets: SheetModel[]): ChartRefResolver {
  const byName = new Map(sheets.map((s) => [s.name.toLowerCase(), s]));
  return (formula) => {
    const body = formula.trim().replace(/^\((.*)\)$/s, '$1');
    const areas: string[] = [];
    let cur = '', quoted = false;
    for (const ch of body) {
      if (ch === "'") quoted = !quoted;
      if (ch === ',' && !quoted) { areas.push(cur); cur = ''; } else cur += ch;
    }
    areas.push(cur);
    const nums: (number | null)[] = [], strs: string[] = [];
    for (const a of areas) {
      const m = AREA.exec(a.trim());
      if (!m) return undefined;
      const sh = byName.get((m[1]?.replace(/''/g, "'") ?? m[2]).trim().toLowerCase());
      if (!sh) return undefined;
      const c1 = colIndex(m[3]), r1 = Number(m[4]) - 1;
      const c2 = m[5] ? colIndex(m[5]) : c1, r2 = m[6] ? Number(m[6]) - 1 : r1;
      if ((r2 - r1 + 1) * (c2 - c1 + 1) > 1_000_000) return undefined;
      for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
        for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
          const cell = sh.rows[r]?.[c];
          const v = cell?.v;
          nums.push(typeof v === 'number' ? v : typeof v === 'string' && v.trim() !== '' && Number.isFinite(Number(v)) ? Number(v) : null);
          strs.push(cell ? cell.text || (v == null ? '' : String(v)) : '');
        }
      }
    }
    return { nums, strs };
  };
}

function emptySheet(name: string, hidden: boolean): SheetModel {
  return { name, hidden, rowCount: 0, colCount: 0, defaultColWidth: 64, defaultRowHeight: 20, colWidths: {}, hiddenCols: [], rowHeights: {}, hiddenRows: [], rows: {}, merges: [], frozen: { rows: 0, cols: 0 }, showGrid: true, showHeaders: true, rtl: false, zoom: 1, drawings: [], conditional: [], rowStyles: {}, colStyles: {} };
}

function chartSheet(zip: ZipArchive, target: string, name: string, hidden: boolean, theme: Theme, pending: PendingChart[]): SheetModel {
  const sh = emptySheet(name, hidden);
  sh.showGrid = false; sh.showHeaders = false;
  const r = rels(zip, target);
  const drawingPath = Object.values(r).find((x) => x.type === 'drawing')?.target;
  if (drawingPath) sh.drawings = parseDrawing(zip, drawingPath, theme, pending, name);
  for (const d of sh.drawings) { d.from = { r: 0, c: 0, dx: 0, dy: 0 }; d.to = undefined; d.ext = { w: 900, h: 560 }; }
  return sh;
}

interface Ctx { sst: { text: string; rich?: RichRun[] }[]; styles: CellStyle[]; dxfs: CellStyle[]; theme: Theme; idx: string[]; date1904: boolean; warnings: string[]; pendingCharts: PendingChart[] }

function parseSheet(zip: ZipArchive, target: string, name: string, hidden: boolean, ctx: Ctx): SheetModel {
  const x = root(parseXml(zip.text(target)!, { keepWhitespace: false }));
  const sh = emptySheet(name, hidden);
  const r = rels(zip, target);
  sh.tabColor = sheetColor(path(x, 'sheetPr', 'tabColor'), ctx.theme, ctx.idx);
  const view = path(x, 'sheetViews', 'sheetView');
  if (view) {
    sh.showGrid = attr(view, 'showGridLines') !== '0' && attr(view, 'showGridLines') !== 'false';
    sh.showHeaders = attr(view, 'showRowColHeaders') !== '0';
    sh.rtl = attr(view, 'rightToLeft') === '1';
    sh.zoom = (num(view, 'zoomScale', 100)! || 100) / 100;
    const pane = kid(view, 'pane');
    if (pane && (attr(pane, 'state') === 'frozen' || attr(pane, 'state') === 'frozenSplit')) {
      sh.frozen = { rows: num(pane, 'ySplit', 0)!, cols: num(pane, 'xSplit', 0)! };
    }
  }
  const fmt = kid(x, 'sheetFormatPr');
  if (fmt) {
    const drh = num(fmt, 'defaultRowHeight'); if (drh) sh.defaultRowHeight = Math.round(ptToPx(drh));
    const dcw = num(fmt, 'defaultColWidth');
    const base = num(fmt, 'baseColWidth');
    if (dcw) sh.defaultColWidth = colWidthPx(dcw);
    else if (base) sh.defaultColWidth = base * MDW + 8;
  }
  for (const c of kids(kid(x, 'cols'), 'col')) {
    const min = num(c, 'min', 1)! - 1, max = Math.min(num(c, 'max', 1)! - 1, 16383);
    const w = num(c, 'width');
    const hid = attr(c, 'hidden') === '1' || attr(c, 'hidden') === 'true';
    const style = num(c, 'style');
    // Whole-sheet column ranges (1..16384) are common; record styles sparsely only up to used range.
    for (let i = min; i <= Math.min(max, min + 2000); i++) {
      if (w !== undefined) sh.colWidths[i] = colWidthPx(w);
      if (hid) sh.hiddenCols.push(i);
      if (style) sh.colStyles[i] = style;
    }
  }
  let maxR = -1, maxC = -1;
  let rowCursor = -1;
  const { sst, styles, date1904 } = ctx;
  for (const row of kids(kid(x, 'sheetData'), 'row')) {
    const ri = row.attrs.r ? parseInt(row.attrs.r, 10) - 1 : rowCursor + 1;
    rowCursor = ri;
    const ht = num(row, 'ht');
    if (ht !== undefined && (row.attrs.customHeight === '1' || row.attrs.customHeight === 'true' || ht)) sh.rowHeights[ri] = Math.round(ptToPx(ht));
    if (row.attrs.hidden === '1' || row.attrs.hidden === 'true') sh.hiddenRows.push(ri);
    if (row.attrs.customFormat === '1' && row.attrs.s) sh.rowStyles[ri] = Number(row.attrs.s);
    let colCursor = -1;
    const cells: Record<number, Cell> = {};
    for (const c of row.children) {
      if (typeof c === 'string' || c.local !== 'c') continue;
      const ci = c.attrs.r ? decodeRef(c.attrs.r).c : colCursor + 1;
      colCursor = ci;
      const s = c.attrs.s ? Number(c.attrs.s) : 0; // absent s = style 0 (row/col styles apply to missing cells only)
      const t = c.attrs.t ?? 'n';
      const vEl = kid(c, 'v');
      const fEl = kid(c, 'f');
      const raw = vEl ? textOf(vEl) : undefined;
      let cell: Cell;
      const style = styles[s] ?? styles[0];
      if (t === 's') {
        const e = sst[Number(raw)];
        cell = { v: e?.text ?? '', t: 's', text: e?.text ?? '', s, rich: e?.rich };
      } else if (t === 'inlineStr') {
        const is = kid(c, 'is');
        const runs = kids(is, 'r');
        const rich = runs.length ? runs.map((rr) => ({ text: textOf(kid(rr, 't')), font: fontOf(kid(rr, 'rPr'), ctx.theme, ctx.idx) })) : undefined;
        const text = rich ? rich.map((q) => q.text).join('') : textOf(kid(is, 't'));
        cell = { v: text, t: 's', text, s, rich };
      } else if (t === 'b') cell = { v: raw === '1', t: 'b', text: raw === '1' ? 'TRUE' : 'FALSE', s };
      else if (t === 'e') cell = { v: raw ?? '#N/A', t: 'e', text: raw ?? '#N/A', s };
      else if (t === 'str') cell = { v: raw ?? '', t: 's', text: raw ?? '', s };
      else if (t === 'd') {
        const ms = Date.parse(raw ?? '');
        const serial = Number.isFinite(ms) ? ms / 86400000 + (date1904 ? 24107 : 25569) : NaN;
        const f = formatValue(serial, style?.numFmt ?? 'yyyy-mm-dd', date1904);
        cell = { v: serial, t: 'n', text: f.text, color: f.color, s };
      } else if (raw !== undefined && raw !== '') {
        const n = Number(raw);
        const f = formatValue(n, style?.numFmt, date1904);
        cell = { v: n, t: 'n', text: f.text, color: f.color, s };
      } else cell = { v: null, t: 'z', text: '', s };
      // Text sections (`@" units"`) apply to every string cell: shared, inline and formula strings.
      if (cell.t === 's' && style?.numFmt?.includes('@')) cell.text = formatValue(cell.v, style.numFmt).text;
      if (fEl) cell.f = textOf(fEl) || undefined;
      if (cell.t === 'z' && !s) continue; // empty unstyled
      cells[ci] = cell;
      if (cell.t !== 'z' || s) { if (ci > maxC) maxC = ci; if (ri > maxR) maxR = ri; }
    }
    if (Object.keys(cells).length) sh.rows[ri] = cells;
    if (ri > maxR && (ht !== undefined)) maxR = Math.max(maxR, ri);
  }
  for (const m of kids(kid(x, 'mergeCells'), 'mergeCell')) {
    const ref = attr(m, 'ref'); if (!ref) continue;
    const mr = decodeRange(ref); sh.merges.push(mr);
    maxR = Math.max(maxR, mr.r2); maxC = Math.max(maxC, mr.c2);
  }
  for (const h of kids(kid(x, 'hyperlinks'), 'hyperlink')) {
    const ref = attr(h, 'ref'); if (!ref) continue;
    const { r: hr, c: hc } = decodeRef(ref.split(':')[0]);
    const rid = attr(h, 'r:id') ?? attr(h, 'id');
    const link = rid && r[rid] ? r[rid].target : attr(h, 'location') ? `#${attr(h, 'location')}` : undefined;
    const cell = sh.rows[hr]?.[hc];
    if (cell && link) cell.link = link;
  }
  // conditional formatting
  for (const cf of kids(x, 'conditionalFormatting')) {
    const ref = (attr(cf, 'sqref') ?? '').split(/\s+/).filter(Boolean).map(decodeRange);
    for (const rule of kids(cf, 'cfRule')) {
      const type = attr(rule, 'type') ?? '';
      const cr: CondRule = { ref, type, op: attr(rule, 'operator'), formula: kids(rule, 'formula').map(textOf) };
      const dxfId = num(rule, 'dxfId'); if (dxfId !== undefined) cr.dxf = ctx.dxfs[dxfId];
      if (type === 'colorScale') cr.colors = kids(kid(rule, 'colorScale'), 'color').map((c) => sheetColor(c, ctx.theme, ctx.idx) ?? '#FFFFFF');
      if (type === 'dataBar') cr.color = sheetColor(path(rule, 'dataBar', 'color'), ctx.theme, ctx.idx) ?? '#638EC6';
      sh.conditional.push(cr);
    }
  }
  // comments (legacy notes)
  const commentsPath = Object.values(r).find((q) => q.type === 'comments')?.target;
  if (commentsPath && zip.has(commentsPath)) {
    for (const cm of descendants(root(parseXml(zip.text(commentsPath)!)), 'comment')) {
      const { r: cr, c: cc } = decodeRef(attr(cm, 'ref') ?? 'A1');
      const text = descendants(cm, 't').map(textOf).join('');
      const row = (sh.rows[cr] ??= {});
      const cell = (row[cc] ??= { v: null, t: 'z', text: '', s: 0 });
      cell.comment = text;
      maxR = Math.max(maxR, cr); maxC = Math.max(maxC, cc);
    }
  }
  const drawingRel = Object.values(r).find((q) => q.type === 'drawing');
  if (drawingRel && zip.has(drawingRel.target)) {
    sh.drawings = parseDrawing(zip, drawingRel.target, ctx.theme, ctx.pendingCharts, name);
    for (const d of sh.drawings) { maxR = Math.max(maxR, d.to?.r ?? d.from.r + 10); maxC = Math.max(maxC, d.to?.c ?? d.from.c + 5); }
  }
  if (descendants(x, 'sparklineGroups').length) ctx.warnings.push(`Sheet "${name}": sparklines are not rendered`);
  if (kid(x, 'tableParts')) { /* table styling comes through cell styles in most producers */ }
  sh.rowCount = maxR + 1;
  sh.colCount = maxC + 1;
  return sh;
}

function anchorPoint(n: XNode | undefined) {
  return { c: Number(textOf(kid(n, 'col')) || 0), r: Number(textOf(kid(n, 'row')) || 0), dx: Number(textOf(kid(n, 'colOff')) || 0) / EMU_PX, dy: Number(textOf(kid(n, 'rowOff')) || 0) / EMU_PX };
}

/** Charts are parsed after every sheet is loaded so that series without a value cache can be
 *  resolved from cells on any sheet (see ChartRefResolver). */
type PendingChart = { drawing: Drawing; xml: string; sheet: string };

function parseDrawing(zip: ZipArchive, dPath: string, theme: Theme, pending: PendingChart[], sheet: string): Drawing[] {
  const x = root(parseXml(zip.text(dPath)!));
  const dr = rels(zip, dPath);
  const out: Drawing[] = [];
  for (const a of kids(x)) {
    if (!/Anchor$/.test(a.local)) continue;
    const from = a.local === 'absoluteAnchor' ? { r: 0, c: 0, dx: num(kid(a, 'pos'), 'x', 0)! / EMU_PX, dy: num(kid(a, 'pos'), 'y', 0)! / EMU_PX } : anchorPoint(kid(a, 'from'));
    const to = a.local === 'twoCellAnchor' ? anchorPoint(kid(a, 'to')) : undefined;
    const extEl = kid(a, 'ext');
    const ext = extEl ? { w: num(extEl, 'cx', 0)! / EMU_PX, h: num(extEl, 'cy', 0)! / EMU_PX } : undefined;
    const pic = kid(a, 'pic');
    const frame = kid(a, 'graphicFrame');
    const sp = kid(a, 'sp');
    if (pic) {
      const embed = attr(descendants(pic, 'blip')[0], 'r:embed');
      const img = embed ? dr[embed]?.target : undefined;
      if (img) out.push({ kind: 'image', from, to, ext, image: img, name: attr(path(pic, 'nvPicPr', 'cNvPr'), 'descr') });
    } else if (frame) {
      const ch = descendants(frame, 'chart')[0];
      const rid = attr(ch, 'r:id') ?? attr(ch, 'id');
      const chartPath = rid ? dr[rid]?.target : undefined;
      if (chartPath && zip.has(chartPath)) {
        const drawing: Drawing = { kind: 'chart', from, to, ext };
        out.push(drawing);
        pending.push({ drawing, xml: zip.text(chartPath)!, sheet });
      }
    } else if (sp) {
      const text = descendants(sp, 't').map(textOf).join(' ').trim();
      if (text) out.push({ kind: 'shape', from, to, ext, text });
    }
  }
  return out;
}
