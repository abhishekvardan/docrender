// Spreadsheet-like inputs (XLSX, XLS, ODS, CSV/TSV, JSON record arrays) → compact text.
// Cells are tab-separated; row numbers appear only where rows skip (`@15<TAB>…`); sheets bigger
// than the row budget show head + tail + a per-column profile, and `readRows` returns any range.
import { colName } from '../adapters/sheet/xlsx-parse';
import { formatValue, isDateFormat } from '../adapters/sheet/numfmt';
import type { Cell, SheetModel, WorkbookModel } from '../adapters/sheet/model';
import { chartLines, clean } from './shared';

export interface OmittedRows { sheet: string; from: number; to: number }

function cellText(c: Cell | undefined): string {
  if (!c) return '';
  const t = clean(c.text ?? '');
  return c.link && t ? `[${t}](${c.link})` : t;
}

function rowCells(sheet: SheetModel, r: number, c0: number, c1: number): string | undefined {
  const row = sheet.rows[r];
  if (!row) return undefined;
  const cells: string[] = [];
  for (let c = c0; c <= c1; c++) cells.push(sheet.hiddenCols.includes(c) ? '' : cellText(row[c]));
  while (cells.length && !cells[cells.length - 1]) cells.pop();
  return cells.length ? cells.join('\t') : undefined;
}

function emitRows(sheet: SheetModel, rows: number[], c0: number, c1: number, out: string[], prev = -2) {
  for (const r of rows) {
    const line = rowCells(sheet, r, c0, c1)!;
    out.push(r === prev + 1 ? line : `@${r + 1}\t${line}`);
    prev = r;
  }
}

function usedCols(sheet: SheetModel): [number, number] {
  let c0 = Infinity, c1 = -1;
  for (const row of Object.values(sheet.rows)) for (const [c, cell] of Object.entries(row)) {
    if (cell && clean(cell.text ?? '') !== '') { c0 = Math.min(c0, +c); c1 = Math.max(c1, +c); }
  }
  return c1 < 0 ? [0, -1] : [c0, c1];
}

const rowsWithContent = (sheet: SheetModel, c0: number, c1: number) =>
  Object.keys(sheet.rows).map(Number).filter((r) => rowCells(sheet, r, c0, c1) !== undefined).sort((a, b) => a - b);

function profileColumn(wb: WorkbookModel, sheet: SheetModel, c: number, rows: number[]): string {
  const cells = rows.map((r) => sheet.rows[r]?.[c]).filter((x): x is Cell => !!x && x.v !== null && x.v !== '');
  if (!cells.length) return 'empty';
  const nums = cells.filter((x) => typeof x.v === 'number');
  if (nums.length / cells.length > 0.9) {
    const fmt = wb.styles[nums[0].s]?.numFmt;
    const vals = nums.map((x) => x.v as number);
    const f = (v: number) => (fmt ? clean(formatValue(v, fmt, wb.date1904).text) : String(Number(v.toPrecision(10))));
    let min = Infinity, max = -Infinity, sum = 0;
    for (const v of vals) { if (v < min) min = v; if (v > max) max = v; sum += v; }
    if (fmt && isDateFormat(fmt)) return `dates ${f(min)}..${f(max)}`;
    const blanks = cells.length - nums.length ? `, ${cells.length - nums.length} non-numeric` : '';
    return fmt?.includes('%') ? `${f(min)}..${f(max)}, mean ${f(sum / vals.length)}${blanks}` : `${f(min)}..${f(max)}, sum ${f(sum)}, mean ${f(sum / vals.length)}${blanks}`;
  }
  const freq = new Map<string, number>();
  for (const x of cells) { const t = clean(x.text); freq.set(t, (freq.get(t) ?? 0) + 1); }
  const top = [...freq.entries()].sort((a, b) => b[1] - a[1]);
  if (top.length === cells.length) return `all distinct, e.g. ${top[0][0]}`;
  return `${top.length} values: ${top.slice(0, 6).map(([t, n]) => `${t} ${n}`).join(', ')}${top.length > 6 ? ', ...' : ''}`;
}

export function workbookToText(name: string, wb: WorkbookModel, maxRows: number, chartDigits: number, omitted: OmittedRows[]): string {
  const out: string[] = [`# ${name}`, 'Cells tab-separated; rows consecutive unless a line starts with @rowNumber.'];
  const single = wb.sheets.length === 1;
  for (const sheet of wb.sheets) {
    const [c0, c1] = usedCols(sheet);
    const rows = rowsWithContent(sheet, c0, c1);
    if (!single || sheet.hidden) out.push('', `## ${sheet.name}${sheet.hidden ? ' (hidden)' : ''}${rows.length ? (c0 > 0 ? ` (from column ${colName(c0)})` : '') : ' (empty)'}`);
    else if (c0 > 0) out.push(`(from column ${colName(c0)})`);
    if (sheet.hiddenCols.length) out.push(`hidden columns: ${sheet.hiddenCols.map(colName).join(', ')}`);
    if (rows.length > maxRows && rows.length > 6) {
      const [head, ...data] = rows;
      const from = data[3] + 1, to = data[data.length - 3] + 1;
      emitRows(sheet, [head, ...data.slice(0, 3)], c0, c1, out);
      out.push(`[${data.length - 5} rows not shown: rows ${from}-${to}; use read_rows to see them]`);
      emitRows(sheet, data.slice(-2), c0, c1, out);
      omitted.push({ sheet: sheet.name, from, to });
      out.push(`profile of ${data.length} rows:`);
      for (let c = c0; c <= c1; c++) out.push(`${cellText(sheet.rows[head]?.[c]) || colName(c)}: ${profileColumn(wb, sheet, c, data)}`);
    } else {
      emitRows(sheet, rows, c0, c1, out);
    }
    for (const d of sheet.drawings) {
      if (d.kind === 'chart' && d.chart) out.push(...chartLines(d.chart, chartDigits));
      else if (d.kind === 'image') out.push(`[image at ${colName(d.from.c)}${d.from.r + 1}]`);
      else if (d.text) out.push(`[shape: ${clean(d.text)}]`);
    }
  }
  return out.join('\n');
}

/** Rows `from`..`to` (1-based, inclusive) of one sheet, in the same format as the summary. */
export function readSheetRows(wb: WorkbookModel, sheetName: string | undefined, from: number, to: number, cap = 500): string {
  const sheet = sheetName === undefined && wb.sheets.length === 1 ? wb.sheets[0] : wb.sheets.find((s) => s.name === sheetName);
  if (!sheet) throw new Error(`No sheet named "${sheetName}". Sheets: ${wb.sheets.map((s) => s.name).join(', ')}`);
  if (!(from >= 1) || !(to >= from)) throw new Error('read_rows needs 1 <= from <= to');
  const last = Math.min(to, from + cap - 1);
  const [c0, c1] = usedCols(sheet);
  const rows = rowsWithContent(sheet, c0, c1).filter((r) => r + 1 >= from && r + 1 <= last);
  const out: string[] = [];
  emitRows(sheet, rows, c0, c1, out);
  if (last < to) out.push(`[stopped at row ${last}: at most ${cap} rows per call]`);
  return out.join('\n') || `[no rows with content in ${from}-${to}]`;
}

/** A plain table (CSV, TSV, JSON records) as a one-sheet workbook, so it shares the budget and read_rows. */
export function tableWorkbook(sheetName: string, rows: string[][]): WorkbookModel {
  const sheet: SheetModel = {
    name: sheetName, hidden: false, rowCount: rows.length, colCount: Math.max(0, ...rows.map((r) => r.length)),
    defaultColWidth: 64, defaultRowHeight: 20, colWidths: {}, hiddenCols: [], rowHeights: {}, hiddenRows: [],
    rows: {}, merges: [], frozen: { rows: 0, cols: 0 }, showGrid: true, showHeaders: true, rtl: false, zoom: 1,
    drawings: [], conditional: [], rowStyles: {}, colStyles: {},
  };
  rows.forEach((r, ri) => {
    const row: Record<number, Cell> = {};
    r.forEach((text, ci) => {
      if (text === '') return;
      const n = ri > 0 && /^-?\d+(\.\d+)?([eE][-+]?\d+)?$/.test(text.trim()) ? Number(text) : NaN;
      row[ci] = Number.isFinite(n) ? { v: n, t: 'n', text, s: 0 } : { v: text, t: 's', text, s: 0 };
    });
    sheet.rows[ri] = row;
  });
  return { sheets: [sheet], styles: [{}], date1904: false, activeSheet: 0, defaultFont: { name: 'Calibri', size: 11 }, warnings: [], engine: 'sheetjs' };
}
