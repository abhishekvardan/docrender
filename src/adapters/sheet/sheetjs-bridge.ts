// SheetJS (Community Edition, Apache-2.0) → WorkbookModel. Used for legacy binary XLS (BIFF2-8),
// ODS, and as the fallback when the native XLSX parser fails. SheetJS CE keeps values, formatted
// text, merges, column widths, row heights and hidden state, but not fonts/borders/fills
// (CE's `cellStyles` only exposes a subset), so this path reports 'structural' fidelity.
import * as XLSX from '@e965/xlsx';
import type { WorkbookModel, SheetModel, Cell, CellStyle } from './model';

export function parseWithSheetJS(bytes: Uint8Array): WorkbookModel {
  const wb = XLSX.read(bytes, { type: 'array', cellStyles: true, cellNF: true, cellDates: false, dense: false, sheetStubs: true });
  const styles: CellStyle[] = [{}];
  const styleKey = new Map<string, number>();
  const sheets: SheetModel[] = [];
  const date1904 = !!wb.Workbook?.WBProps?.date1904;
  wb.SheetNames.forEach((name, si) => {
    const ws = wb.Sheets[name];
    const sh: SheetModel = {
      name, hidden: (wb.Workbook?.Sheets?.[si]?.Hidden ?? 0) !== 0, rowCount: 0, colCount: 0, defaultColWidth: 64, defaultRowHeight: 20,
      colWidths: {}, hiddenCols: [], rowHeights: {}, hiddenRows: [], rows: {}, merges: [], frozen: { rows: 0, cols: 0 }, showGrid: true, showHeaders: true,
      rtl: false, zoom: 1, drawings: [], conditional: [], rowStyles: {}, colStyles: {},
    };
    const ref = ws['!ref'];
    if (ref) {
      const range = XLSX.utils.decode_range(ref);
      sh.rowCount = range.e.r + 1; sh.colCount = range.e.c + 1;
      for (const key of Object.keys(ws)) {
        if (key[0] === '!') continue;
        const c = ws[key] as XLSX.CellObject & { s?: { fgColor?: { rgb?: string }; patternType?: string } };
        const { r, c: col } = XLSX.utils.decode_cell(key);
        let s = 0;
        const fill = c.s?.patternType === 'solid' && c.s.fgColor?.rgb ? `#${c.s.fgColor.rgb.slice(-6)}` : undefined;
        if (fill) {
          const k = fill;
          s = styleKey.get(k) ?? (styles.push({ fill }) - 1);
          styleKey.set(k, s);
        }
        const t = c.t === 'n' ? 'n' : c.t === 'b' ? 'b' : c.t === 'e' ? 'e' : c.t === 'z' ? 'z' : 's';
        const cell: Cell = { v: (c.v as Cell['v']) ?? null, t, text: c.w ?? (c.v == null ? '' : String(c.v)), s };
        if (c.f) cell.f = c.f;
        if (c.l?.Target) cell.link = c.l.Target;
        if (c.c?.length) cell.comment = c.c.map((x) => x.t).join('\n');
        (sh.rows[r] ??= {})[col] = cell;
      }
    }
    for (const m of ws['!merges'] ?? []) sh.merges.push({ r1: m.s.r, c1: m.s.c, r2: m.e.r, c2: m.e.c });
    (ws['!cols'] ?? []).forEach((c, i) => {
      if (!c) return;
      if (c.hidden) sh.hiddenCols.push(i);
      const px = c.wpx ?? (c.wch !== undefined ? Math.round(c.wch * 7 + 5) : c.width !== undefined ? Math.round(c.width * 7 + 5) : undefined);
      if (px) sh.colWidths[i] = px;
    });
    (ws['!rows'] ?? []).forEach((r, i) => {
      if (!r) return;
      if (r.hidden) sh.hiddenRows.push(i);
      const px = r.hpx ?? (r.hpt !== undefined ? Math.round((r.hpt * 96) / 72) : undefined);
      if (px) sh.rowHeights[i] = px;
    });
    sheets.push(sh);
  });
  return { sheets, styles, date1904, activeSheet: 0, defaultFont: { name: 'Calibri', size: 11 }, warnings: ['Rendered with SheetJS: values, number formats, merges and sizes are preserved; fonts, borders and most fills are not.'], engine: 'sheetjs' };
}
