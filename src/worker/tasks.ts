// Pure parsing tasks that may run in a Web Worker. Each takes structured-clonable input and
// returns structured-clonable output (no DOM).
import Papa from 'papaparse';
import { parseXlsx } from '../adapters/sheet/xlsx-parse';
import { decodeText } from '../core/encoding';
import type { WorkbookModel } from '../adapters/sheet/model';

export interface LineIndex { text: string; starts: Uint32Array; longest: number; encoding: string }

function indexLines(input: { bytes: Uint8Array; encoding?: string }): LineIndex {
  const text = decodeText(input.bytes, input.encoding);
  const starts: number[] = [0];
  let longest = 0, prev = 0;
  for (let i = text.indexOf('\n'); i >= 0; i = text.indexOf('\n', i + 1)) { longest = Math.max(longest, i - prev); prev = i + 1; starts.push(i + 1); }
  longest = Math.max(longest, text.length - prev);
  return { text, starts: Uint32Array.from(starts), longest, encoding: input.encoding ?? '' };
}

function parseCsv(input: { bytes: Uint8Array; delimiter?: string; maxRows?: number }): { rows: string[][]; truncated: boolean; delimiter: string; errors: string[] } {
  const text = decodeText(input.bytes);
  const max = input.maxRows ?? 2_000_000;
  const res = Papa.parse<string[]>(text, { delimiter: input.delimiter ?? '', skipEmptyLines: 'greedy', preview: max + 1 });
  const truncated = res.data.length > max;
  return { rows: truncated ? res.data.slice(0, max) : res.data, truncated, delimiter: res.meta.delimiter, errors: res.errors.slice(0, 20).map((e) => `row ${e.row}: ${e.message}`) };
}

async function sheetjs(input: { bytes: Uint8Array }): Promise<WorkbookModel> {
  const { parseWithSheetJS } = await import('../adapters/sheet/sheetjs-bridge');
  return parseWithSheetJS(input.bytes);
}

export const TASKS = {
  lines: indexLines,
  csv: parseCsv,
  xlsx: (input: { bytes: Uint8Array }) => parseXlsx(input.bytes),
  sheetjs,
  json: (input: { text: string }) => JSON.parse(input.text) as unknown,
};

export type TaskName = keyof typeof TASKS;
export type TaskInput<N extends TaskName> = Parameters<(typeof TASKS)[N]>[0];
export type TaskOutput<N extends TaskName> = Awaited<ReturnType<(typeof TASKS)[N]>>;
