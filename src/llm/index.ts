// docrender/llm: turn a document into compact, lossless text for an LLM prompt.
//
//   import { toLLM, readRowsTool } from '@abhishekvardanbotta/docrender/llm';
//   const doc = await toLLM(file);            // File | Blob | ArrayBuffer | Uint8Array | Buffer | URL | { data, name }
//   doc.text;                                 // put this in the prompt instead of the file
//   doc.readRows('Orders', 3000, 3050);       // answer the model's read_rows tool call
//
// Runs in browsers and in Node (no DOM). Spreadsheet values come out as Excel displays them,
// charts as their data, and big sheets as head + tail + a per-column profile within a row budget.
import type { DocumentInput, FormatId } from '../core/types';
import { createSource } from '../core/source';
import { detectFormat } from '../core/detect';
import { decodeText } from '../core/encoding';
import { parseXlsx } from '../adapters/sheet/xlsx-parse';
import { parseWithSheetJS } from '../adapters/sheet/sheetjs-bridge';
import type { WorkbookModel } from '../adapters/sheet/model';
import { workbookToText, readSheetRows, tableWorkbook, type OmittedRows } from './sheet';
import { pptxToText, pptToText } from './slides';
import { docxToText, docToText } from './docx';
import { pdfToText } from './pdf';
import { htmlToText, rtfToText, minifyJson, jsonTable, parseDelimited, budgetText } from './text';
import { odfToText, epubToText } from './odf';
import { tidyText } from './shared';

export interface LlmOptions {
  /** Force a format instead of detecting it from the bytes. */
  format?: FormatId;
  /** Name shown in the output header; defaults to the file name, or the format. */
  name?: string;
  /** Sheets/tables with more rows than this show head + tail + a column profile (default 60).
   *  Pass Infinity to include every row. */
  maxSheetRows?: number;
  /** Text, Markdown, YAML, XML and logs with more lines than this show head + tail (and, for logs,
   *  counts per level) (default 2000). Pass Infinity to include every line. */
  maxTextLines?: number;
  /** Significant figures for fractional chart values (default 4; 0 keeps full precision). */
  chartPrecision?: number;
  /** PDF: collapse long lines repeated verbatim into "[repeats p.N]" (default true). */
  collapseRepeats?: boolean;
  /** Hard cap on output characters; the rest is cut at a line boundary and reported (default: none). */
  maxChars?: number;
  /** PDF password. */
  password?: string;
}

export interface LlmDocument {
  /** The compact text to put in the prompt. */
  text: string;
  /** Detected (or forced) format. */
  format: FormatId;
  name: string;
  /** Rough size: characters ÷ 4. For exact numbers use your provider's token counter. */
  tokensEstimate: number;
  /** Row ranges left out by the row budget; the model can fetch them with read_rows. */
  omitted: OmittedRows[];
  /** True when maxChars cut the text. */
  truncated: boolean;
  /** Rows `from`..`to` (1-based, inclusive, at most 500 per call) of a sheet, in the same format;
   *  for long text and logs, lines. `sheet` may be omitted for one-sheet inputs and text. */
  readRows(sheet: string | undefined, from: number, to: number): string;
}

/** Formats toLLM can read. */
export const LLM_FORMATS: FormatId[] = ['pdf', 'docx', 'doc', 'odt', 'rtf', 'xlsx', 'xls', 'ods', 'csv', 'tsv', 'pptx', 'ppt', 'odp', 'epub', 'json', 'md', 'txt', 'yaml', 'xml', 'html'];

/** Tool definition for the model to fetch rows the summary left out. `input_schema` is the
 *  JSON Schema; OpenAI-style APIs call the same field `parameters`. */
export const readRowsTool = {
  name: 'read_rows',
  description: 'Read rows of a spreadsheet or table from the attached document that the summary did not show. '
    + 'Rows are 1-based and inclusive; at most 500 rows per call. Use the sheet name from the "## " heading (omit it for a single table).',
  input_schema: {
    type: 'object',
    properties: {
      sheet: { type: 'string', description: 'Sheet name as shown in the document summary.' },
      from: { type: 'integer', minimum: 1, description: 'First row number.' },
      to: { type: 'integer', minimum: 1, description: 'Last row number (inclusive).' },
    },
    required: ['from', 'to'],
    additionalProperties: false,
  },
} as const;

const noRows = (format: FormatId) => () => { throw new Error(`read_rows is not available for ${format}: the document has no tables that were shortened`); };

export async function toLLM(input: DocumentInput, options: LlmOptions = {}): Promise<LlmDocument> {
  const source = createSource(input);
  const detected = await detectFormat(source, options.format);
  const format = detected.format;
  const raw = await source.bytes();
  // A plain Uint8Array view: Node Buffers (a Uint8Array subclass) are rejected by PDF.js.
  const bytes = raw.constructor === Uint8Array ? raw : new Uint8Array(raw.buffer, raw.byteOffset, raw.byteLength);
  const name = options.name ?? source.name ?? `document.${format}`;
  const maxRows = options.maxSheetRows ?? 60;
  const digits = options.chartPrecision ?? 4;
  const omitted: OmittedRows[] = [];
  let wb: WorkbookModel | undefined;
  let lines: string[] | undefined;
  let text: string;

  const asTable = (rows: string[][], sheet: string) => { wb = tableWorkbook(sheet, rows); return workbookToText(name, wb, maxRows, digits, omitted); };
  const asText = (body: string) => {
    const b = budgetText(body, options.maxTextLines ?? 2000);
    if (b.omitted) { lines = b.lines; omitted.push({ sheet: 'lines', ...b.omitted }); }
    return `# ${name}\n${b.text}`;
  };

  switch (format) {
    case 'xlsx': wb = parseXlsx(bytes); text = workbookToText(name, wb, maxRows, digits, omitted); break;
    case 'xls': case 'ods': wb = parseWithSheetJS(bytes); text = workbookToText(name, wb, maxRows, digits, omitted); break;
    case 'csv': text = asTable(parseDelimited(decodeText(bytes)), 'data'); break;
    case 'tsv': text = asTable(parseDelimited(decodeText(bytes), '\t'), 'data'); break;
    case 'pptx': text = pptxToText(name, bytes, digits); break;
    case 'ppt': text = pptToText(name, bytes); break;
    case 'docx': text = docxToText(name, bytes, digits); break;
    case 'doc': text = docToText(name, bytes); break;
    case 'pdf': text = await pdfToText(name, bytes, { collapseRepeats: options.collapseRepeats ?? true, password: options.password }); break;
    case 'odt': case 'odp': text = odfToText(name, bytes); break;
    case 'epub': text = epubToText(name, bytes); break;
    case 'rtf': text = asText(rtfToText(decodeText(bytes))); break;
    case 'html': text = asText(htmlToText(decodeText(bytes))); break;
    case 'json': {
      const raw = decodeText(bytes);
      const j = minifyJson(raw);
      const t = j ? jsonTable(j.value) : undefined;
      if (t) {
        text = asTable(t.rows, t.key ?? 'data');
        if (t.rest || t.key) text = text.replace('\n', `\n${t.rest ? `${t.rest}\n` : ''}${t.key ? `records: "${t.key}" (${(t.rows.length - 1).toLocaleString('en-US')})\n` : ''}`);
      } else text = j ? `# ${name}\n${j.minified}` : asText(tidyText(raw));
      break;
    }
    case 'md': case 'txt': case 'yaml': case 'xml':
      text = asText(tidyText(decodeText(bytes))); break;
    default:
      throw new Error(`toLLM does not support ${format} yet (supported: ${LLM_FORMATS.join(', ')})`);
  }

  let truncated = false;
  if (options.maxChars !== undefined && text.length > options.maxChars) {
    const cut = text.lastIndexOf('\n', options.maxChars);
    const keep = cut > 0 ? cut : options.maxChars;
    text = `${text.slice(0, keep)}\n[truncated: ${(text.length - keep).toLocaleString('en-US')} more characters not shown]`;
    truncated = true;
  }

  const book = wb, all = lines;
  const readLines = (from: number, to: number) => {
    if (!(from >= 1) || !(to >= from)) throw new Error('read_rows needs 1 <= from <= to');
    const last = Math.min(to, from + 499, all!.length);
    return all!.slice(from - 1, last).join('\n') + (last < to && last < all!.length ? `\n[stopped at line ${last}: at most 500 lines per call]` : '');
  };
  return {
    text, format, name, omitted, truncated,
    tokensEstimate: Math.ceil(text.length / 4),
    readRows: book ? (sheet, from, to) => readSheetRows(book, sheet, from, to)
      : all ? (_sheet, from, to) => readLines(from, to)
      : noRows(format),
  };
}
