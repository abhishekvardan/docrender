// Text and data formats → compact text. JSON is minified (or, for arrays of flat records, turned
// into a table with the same row budget as spreadsheets); HTML and RTF lose their markup but keep
// headings, lists and table cells; logs collapse repeated lines.
import Papa from 'papaparse';
import { decodeEntities } from '../core/xml';
import { decodeWindows1252 } from '../core/encoding';
import { tidyText } from './shared';

const isObj = (x: unknown): x is Record<string, unknown> => !!x && typeof x === 'object' && !Array.isArray(x);

const scalarArray = (x: unknown): x is unknown[] => Array.isArray(x) && x.every((y) => y === null || typeof y !== 'object');

/** One record → flat key/value pairs; nested objects become `a.b` (one level) and arrays of plain
 *  values a JSON literal (`["a","b"]`). Undefined when anything is nested deeper (arrays of objects,
 *  objects in objects in objects), so such data stays JSON instead of a lossy table. */
function flatten(r: Record<string, unknown>): Record<string, string> | undefined {
  const out: Record<string, string> = {};
  const put = (k: string, x: unknown): boolean => {
    if (scalarArray(x)) { out[k] = JSON.stringify(x); return true; }
    if (x !== null && typeof x === 'object') return false;
    out[k] = x === null || x === undefined ? '' : String(x);
    return true;
  };
  for (const [k, x] of Object.entries(r)) {
    if (isObj(x)) { for (const [k2, y] of Object.entries(x)) if (!put(`${k}.${k2}`, y)) return undefined; }
    else if (!put(k, x)) return undefined;
  }
  return out;
}

/** Records (`[{a: 1, b: "x"}, …]`) → header + rows; anything else → undefined. */
export function recordsToRows(v: unknown): string[][] | undefined {
  if (!Array.isArray(v) || v.length < 2) return undefined;
  const keys: string[] = [];
  const flat: Record<string, string>[] = [];
  for (const r of v) {
    if (!isObj(r)) return undefined;
    const f = flatten(r);
    if (!f) return undefined;
    for (const k of Object.keys(f)) if (!keys.includes(k)) keys.push(k);
    flat.push(f);
  }
  return [keys, ...flat.map((f) => keys.map((k) => (f[k] ?? '').replace(/[\t\r\n]+/g, ' ')))];
}

/** A JSON value as a table when it is (or wraps) an array of records: `{meta…, items: [ … ]}`. */
export function jsonTable(v: unknown): { rows: string[][]; key?: string; rest?: string } | undefined {
  const direct = recordsToRows(v);
  if (direct) return { rows: direct };
  if (!isObj(v)) return undefined;
  let best: { key: string; rows: string[][] } | undefined;
  for (const [k, x] of Object.entries(v)) {
    const rows = Array.isArray(x) ? recordsToRows(x) : undefined;
    if (rows && (!best || rows.length > best.rows.length)) best = { key: k, rows };
  }
  if (!best) return undefined;
  const rest = Object.fromEntries(Object.entries(v).filter(([k]) => k !== best!.key));
  return { rows: best.rows, key: best.key, rest: Object.keys(rest).length ? JSON.stringify(rest) : undefined };
}

const LEVEL = /\b(FATAL|CRITICAL|ERROR|WARN(?:ING)?|INFO|DEBUG|TRACE)\b/;

/** Long text: head + tail + a note (and, for logs, counts per level); `lines` keeps every line for read_rows. */
export function budgetText(text: string, maxLines: number): { text: string; lines: string[]; omitted?: { from: number; to: number } } {
  const lines = text.split('\n');
  if (lines.length <= maxLines) return { text, lines };
  const head = Math.max(1, Math.floor(maxLines * 0.6)), tail = Math.max(1, maxLines - head);
  const from = head + 1, to = lines.length - tail;
  const counts = new Map<string, number>();
  for (const l of lines) { const m = LEVEL.exec(l); if (m) { const k = m[1].replace('WARNING', 'WARN'); counts.set(k, (counts.get(k) ?? 0) + 1); } }
  const summary = counts.size ? `; levels in all ${lines.length.toLocaleString('en-US')} lines: ${[...counts.entries()].sort((a, b) => b[1] - a[1]).map(([k, n]) => `${k} ${n.toLocaleString('en-US')}`).join(', ')}` : '';
  return {
    text: [...lines.slice(0, head), `[lines ${from}-${to} not shown (${(to - from + 1).toLocaleString('en-US')} lines)${summary}; use read_rows to see them]`, ...lines.slice(-tail)].join('\n'),
    lines, omitted: { from, to },
  };
}

export function parseDelimited(text: string, delimiter?: string): string[][] {
  const res = Papa.parse<string[]>(text.replace(/^﻿/, ''), { delimiter, skipEmptyLines: 'greedy' });
  return res.data.map((r) => r.map((c) => (c ?? '').replace(/[\t\r\n]+/g, ' ')));
}

export function htmlToText(html: string): string {
  const s = html
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<(script|style|noscript|template|svg|head)\b[\s\S]*?<\/\1\s*>/gi, '')
    .replace(/<h([1-6])\b[^>]*>/gi, (_, n: string) => `\n${'#'.repeat(Math.min(Number(n) + 1, 6))} `) // "# " is the document name
    .replace(/<li\b[^>]*>/gi, '\n- ')
    .replace(/<(td|th)\b[^>]*>/gi, '\t')
    .replace(/<img\b[^>]*\balt\s*=\s*["']([^"']+)["'][^>]*>/gi, ' [image: $1] ')
    .replace(/<a\b[^>]*\bhref\s*=\s*["'](https?:[^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi, '[$2]($1)')
    .replace(/<\/?(p|div|br|tr|table|section|article|header|footer|ul|ol|h[1-6]|blockquote|pre|hr)\b[^>]*>/gi, '\n')
    .replace(/<[^>]+>/g, '');
  return tidyText(decodeEntities(s).split('\n').map((l) => l.replace(/^\t+/, '').replace(/[  ]+/g, ' ').replace(/ *\t */g, '\t').trim()).join('\n'));
}

// Destinations whose content is not document text.
const RTF_SKIP = new Set(['fonttbl', 'colortbl', 'stylesheet', 'info', 'pict', 'header', 'footer', 'headerl', 'headerr', 'headerf',
  'footerl', 'footerr', 'footerf', 'listtable', 'listoverridetable', 'rsidtbl', 'generator', 'themedata', 'colorschememapping',
  'latentstyles', 'datastore', 'xmlnstbl', 'fldinst', 'object', 'bkmkstart', 'bkmkend']);

/** RTF → plain text (paragraphs, tabs, table cells/rows, \uN and \'hh characters). No DOM. */
export function rtfToText(src: string): string {
  let out = '';
  const stack: { skip: boolean; uc: number }[] = [];
  let skip = false, uc = 1, pendingSkip = 0;
  let i = 0;
  const emit = (s: string) => { if (!skip) out += s; };
  while (i < src.length) {
    const ch = src[i];
    if (ch === '{') { stack.push({ skip, uc }); i++; continue; }
    if (ch === '}') { const s = stack.pop(); if (s) { skip = s.skip; uc = s.uc; } i++; continue; }
    if (ch === '\r' || ch === '\n') { i++; continue; }
    if (ch !== '\\') {
      if (pendingSkip > 0) pendingSkip--; else emit(ch);
      i++; continue;
    }
    const next = src[i + 1];
    if (next === '*') { skip = true; i += 2; continue; }
    if (next === '\'') {
      const b = parseInt(src.slice(i + 2, i + 4), 16);
      if (pendingSkip > 0) pendingSkip--; else if (!Number.isNaN(b)) emit(decodeWindows1252(new Uint8Array([b])));
      i += 4; continue;
    }
    if (next === '\\' || next === '{' || next === '}') { emit(next); i += 2; continue; }
    if (next === '~') { emit(' '); i += 2; continue; }
    if (next === '-' || next === '_') { if (next === '_') emit('-'); i += 2; continue; }
    const m = /^\\([a-zA-Z]+)(-?\d+)? ?/.exec(src.slice(i, i + 40));
    if (!m) { i++; continue; }
    i += m[0].length;
    const [, word, arg] = m;
    if (RTF_SKIP.has(word)) { skip = true; continue; }
    switch (word) {
      case 'par': case 'line': case 'sect': case 'page': emit('\n'); break;
      case 'tab': case 'cell': emit('\t'); break;
      case 'row': emit('\n'); break;
      case 'uc': uc = Number(arg ?? 1); break;
      case 'u': { let n = Number(arg); if (n < 0) n += 65536; emit(String.fromCharCode(n)); pendingSkip = uc; break; }
      case 'emdash': emit('—'); break;
      case 'endash': emit('–'); break;
      case 'bullet': emit('•'); break;
      case 'lquote': emit('‘'); break;
      case 'rquote': emit('’'); break;
      case 'ldblquote': emit('“'); break;
      case 'rdblquote': emit('”'); break;
      default: break;
    }
  }
  return tidyText(out.split('\n').map((l) => l.replace(/[  ]+/g, ' ').replace(/ *\t */g, '\t').replace(/\t+$/, '').trim()).join('\n'));
}

export function minifyJson(text: string): { value: unknown; minified: string } | undefined {
  try { const value = JSON.parse(text.replace(/^﻿/, '')); return { value, minified: JSON.stringify(value) }; } catch { return undefined; }
}
