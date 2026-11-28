// Format-neutral spreadsheet model produced by the XLSX parser (native), and by the SheetJS
// bridge (XLS/ODS/fallback). Plain data — structured-clonable across the worker boundary.
import type { ChartModel } from '../ooxml/chart';

export interface CellStyle {
  font?: { name?: string; size?: number; bold?: boolean; italic?: boolean; underline?: 'single' | 'double'; strike?: boolean; color?: string; vertAlign?: 'superscript' | 'subscript' };
  fill?: string;
  /** Pattern fills other than solid render as their foreground colour blended; gradient → first stop. */
  border?: { l?: BorderSide; r?: BorderSide; t?: BorderSide; b?: BorderSide; diagUp?: BorderSide; diagDown?: BorderSide };
  align?: { h?: 'left' | 'center' | 'right' | 'justify' | 'fill' | 'centerContinuous' | 'distributed' | 'general'; v?: 'top' | 'center' | 'bottom' | 'justify' | 'distributed'; wrap?: boolean; indent?: number; rotation?: number; shrink?: boolean };
  numFmt?: string;
}
export interface BorderSide { style: string; color?: string }

export interface RichRun { text: string; font?: CellStyle['font'] }

export interface Cell {
  /** Raw value. Dates stay as serial numbers; `text` carries the display string. */
  v: string | number | boolean | null;
  t: 'n' | 's' | 'b' | 'e' | 'd' | 'z';
  /** Formatted display text. */
  text: string;
  /** Number-format colour ([Red] etc.). */
  color?: string;
  s: number;
  f?: string;
  rich?: RichRun[];
  link?: string;
  comment?: string;
}

export interface Merge { r1: number; c1: number; r2: number; c2: number }

export interface Drawing {
  kind: 'image' | 'chart' | 'shape';
  /** Anchor (0-based cell + offset in px). */
  from: { r: number; c: number; dx: number; dy: number };
  to?: { r: number; c: number; dx: number; dy: number };
  /** Absolute size in px for oneCellAnchor/absoluteAnchor. */
  ext?: { w: number; h: number };
  /** Zip path of an image part. */
  image?: string;
  chart?: ChartModel;
  text?: string;
  name?: string;
}

export interface CondRule { ref: Merge[]; type: string; dxf?: CellStyle; color?: string; colors?: string[]; op?: string; formula?: string[] }

export interface SheetModel {
  name: string;
  hidden: boolean;
  rowCount: number;
  colCount: number;
  defaultColWidth: number; // px
  defaultRowHeight: number; // px
  colWidths: Record<number, number>;
  hiddenCols: number[];
  rowHeights: Record<number, number>;
  hiddenRows: number[];
  /** rows[r][c] — sparse. */
  rows: Record<number, Record<number, Cell>>;
  merges: Merge[];
  frozen: { rows: number; cols: number };
  showGrid: boolean;
  showHeaders: boolean;
  rtl: boolean;
  zoom: number;
  tabColor?: string;
  drawings: Drawing[];
  conditional: CondRule[];
  /** Row/column default styles (`<row s>`, `<col style>`). */
  rowStyles: Record<number, number>;
  colStyles: Record<number, number>;
}

export interface WorkbookModel {
  sheets: SheetModel[];
  styles: CellStyle[];
  date1904: boolean;
  activeSheet: number;
  defaultFont: { name: string; size: number };
  warnings: string[];
  engine: 'docrender-xlsx' | 'sheetjs';
}
