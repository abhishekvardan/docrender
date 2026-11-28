// Shared helpers for the LLM export.
import { formatGeneral } from '../adapters/sheet/numfmt';
import type { ChartModel } from '../adapters/ooxml/chart';

export const clean = (s: string) => s.replace(/\s+/g, ' ').trim();

/** Chart values: whole numbers exact; fractions to `digits` significant figures. Producers store
 *  10+ digits (64.81659933) that nobody reads off a chart; exact values stay in the source cells. */
export function chartNum(v: number | null, digits: number): string {
  if (v == null) return '';
  if (Number.isInteger(v)) return String(v);
  return digits > 0 ? String(Number(v.toPrecision(digits))) : formatGeneral(v);
}

/** `Chart "title" (kind, axis)` + `categories: …` + one `series: v v v` line per series. */
export function chartLines(m: ChartModel, digits: number): string[] {
  const kinds = [...new Set(m.plots.map((p) => p.kind))].join('+');
  const out = [`Chart${m.title ? ` "${clean(m.title)}"` : ''} (${kinds}${m.axisTitles.val ? `, ${clean(m.axisTitles.val)}` : ''})${m.missingData ? ' [data not stored in file]' : ''}`];
  if (m.categories.length) out.push(`categories: ${m.categories.map(clean).join(', ')}`);
  for (const p of m.plots) for (const s of p.series) {
    const vals = s.xValues
      ? s.xValues.map((x, i) => `${chartNum(x, digits)},${chartNum(s.values[i], digits)}`).join(' ')
      : s.values.map((v) => chartNum(v, digits)).join(' ');
    out.push(`${clean(s.name) || 'series'}: ${vals}`);
  }
  return out;
}

/** Collapse runs of identical consecutive lines (logs) and 3+ blank lines; trim line ends. */
export function tidyText(text: string): string {
  const out: string[] = [];
  let prev: string | undefined;
  let repeats = 0;
  let blanks = 0;
  const flush = () => { if (repeats) out.push(`[previous line repeated ${repeats} more time${repeats === 1 ? '' : 's'}]`); repeats = 0; };
  for (const raw of text.replace(/\r\n?/g, '\n').split('\n')) {
    const line = raw.replace(/\s+$/, '');
    if (line === '') { flush(); prev = undefined; if (++blanks <= 1) out.push(''); continue; }
    blanks = 0;
    if (line === prev) { repeats++; continue; }
    flush();
    out.push(line);
    prev = line;
  }
  flush();
  return out.join('\n').trim();
}

export const isNode = () => typeof (globalThis as { process?: { versions?: { node?: string } } }).process?.versions?.node === 'string';
