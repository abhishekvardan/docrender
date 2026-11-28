// Automatic format detection. Order of evidence, strongest first:
//   1. magic bytes (PDF, RTF, ZIP, CFB, images)
//   2. container inspection (ZIP: [Content_Types].xml / mimetype entry; CFB: stream names)
//   3. content sniffing for text formats (JSON, XML, YAML, CSV/TSV, Markdown, HTML)
//   4. file extension, then MIME type
// Extension/MIME are used as tie-breakers for text formats (a .md file is mostly plain text).
import type { DetectedFormat, DocumentSource, FormatId } from './types';
import { extensionOf } from './source';
import { peekLocalEntries, ZipArchive } from './zip';
import { CompoundFile } from './cfb';
import { looksLikeText, decodeText } from './encoding';

export const MIME_TYPES: Record<string, string> = {
  pdf: 'application/pdf',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  doc: 'application/msword',
  rtf: 'application/rtf',
  odt: 'application/vnd.oasis.opendocument.text',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xls: 'application/vnd.ms-excel',
  ods: 'application/vnd.oasis.opendocument.spreadsheet',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  ppt: 'application/vnd.ms-powerpoint',
  odp: 'application/vnd.oasis.opendocument.presentation',
  epub: 'application/epub+zip',
  txt: 'text/plain', md: 'text/markdown', json: 'application/json', xml: 'application/xml',
  csv: 'text/csv', tsv: 'text/tab-separated-values', yaml: 'application/yaml', html: 'text/html',
  image: 'image/*',
};

const EXT: Record<string, FormatId> = {
  pdf: 'pdf', docx: 'docx', docm: 'docx', dotx: 'docx', dotm: 'docx', doc: 'doc', dot: 'doc', rtf: 'rtf', odt: 'odt', ott: 'odt', fodt: 'odt',
  xlsx: 'xlsx', xlsm: 'xlsx', xltx: 'xlsx', xltm: 'xlsx', xls: 'xls', xlt: 'xls', ods: 'ods', ots: 'ods',
  pptx: 'pptx', pptm: 'pptx', potx: 'pptx', ppsx: 'pptx', ppt: 'ppt', pps: 'ppt', pot: 'ppt', odp: 'odp', otp: 'odp',
  epub: 'epub', txt: 'txt', text: 'txt', log: 'txt', md: 'md', markdown: 'md', mdx: 'md', json: 'json', jsonc: 'json', geojson: 'json', ipynb: 'json',
  xml: 'xml', xsd: 'xml', xsl: 'xml', xslt: 'xml', svg: 'image', rss: 'xml', atom: 'xml', plist: 'xml', csv: 'csv', tsv: 'tsv', tab: 'tsv',
  yaml: 'yaml', yml: 'yaml', html: 'html', htm: 'html', xhtml: 'html',
  png: 'image', jpg: 'image', jpeg: 'image', gif: 'image', webp: 'image', bmp: 'image', avif: 'image', ico: 'image',
};

const MIME_TO_FORMAT: Record<string, FormatId> = Object.fromEntries(
  Object.entries(MIME_TYPES).filter(([k]) => k !== 'image').map(([k, v]) => [v, k as FormatId]),
);
Object.assign(MIME_TO_FORMAT, { 'text/x-markdown': 'md', 'text/xml': 'xml', 'application/x-yaml': 'yaml', 'text/yaml': 'yaml', 'text/rtf': 'rtf', 'application/vnd.ms-word': 'doc' });

const TEXT_FORMATS = new Set<FormatId>(['txt', 'md', 'json', 'xml', 'csv', 'tsv', 'yaml', 'html']);

function startsWith(b: Uint8Array, ...sig: number[]) { return sig.every((c, i) => b[i] === c); }

const det = (format: FormatId, via: DetectedFormat['via'], confidence: number, container?: DetectedFormat['container']): DetectedFormat =>
  ({ format, via, confidence, container, mimeType: MIME_TYPES[format] ?? 'application/octet-stream' });

/** Formats a ZIP's members imply. */
export function formatFromZipNames(names: string[], contentTypes?: string, mimetype?: string): FormatId | undefined {
  const mt = mimetype?.trim();
  if (mt) {
    if (mt === 'application/epub+zip') return 'epub';
    if (mt.startsWith('application/vnd.oasis.opendocument.text')) return 'odt';
    if (mt.startsWith('application/vnd.oasis.opendocument.spreadsheet')) return 'ods';
    if (mt.startsWith('application/vnd.oasis.opendocument.presentation')) return 'odp';
  }
  if (contentTypes) {
    if (/wordprocessingml\.document\.main|ms-word\.document\.macroEnabled|wordprocessingml\.template/i.test(contentTypes)) return 'docx';
    if (/spreadsheetml\.sheet\.main|ms-excel\.sheet|spreadsheetml\.template/i.test(contentTypes)) return 'xlsx';
    if (/presentationml\.(presentation|slideshow|template)\.main|ms-powerpoint\.(presentation|slideshow)/i.test(contentTypes)) return 'pptx';
  }
  const lower = names.map((n) => n.toLowerCase());
  if (lower.some((n) => n.startsWith('word/'))) return 'docx';
  if (lower.some((n) => n.startsWith('xl/'))) return 'xlsx';
  if (lower.some((n) => n.startsWith('ppt/'))) return 'pptx';
  if (lower.includes('meta-inf/container.xml')) return 'epub';
  return undefined;
}

export function formatFromCfbStreams(names: string[]): FormatId | undefined {
  const s = new Set(names.map((n) => n.toLowerCase()));
  if (s.has('worddocument')) return 'doc';
  if (s.has('workbook') || s.has('book')) return 'xls';
  if (s.has('powerpoint document')) return 'ppt';
  if (s.has('encryptedpackage')) return 'encrypted-ooxml';
  return undefined;
}

/** Sniff text content. Returns undefined when nothing specific stands out (→ plain text). */
export function sniffText(text: string, ext?: string): { format: FormatId; confidence: number } | undefined {
  const t = text.replace(/^﻿/, '');
  const s = t.trimStart();
  if (!s) return undefined;
  if (/^\{\\rtf/.test(s)) return { format: 'rtf', confidence: 0.99 };
  if (/^<!doctype html|^<html[\s>]/i.test(s)) return { format: 'html', confidence: 0.95 };
  if (/^<svg[\s>]/i.test(s)) return { format: 'image', confidence: 0.95 };
  if (/^<\?xml|^<[A-Za-z_][\w:.-]*[\s>/]/.test(s)) {
    if (/^<\?xml[^>]*>\s*(<!--[\s\S]*?-->\s*)*<(svg)[\s>]/i.test(s)) return { format: 'image', confidence: 0.9 };
    if (/<html[\s>]/i.test(s.slice(0, 2000)) && /xhtml/i.test(s.slice(0, 2000))) return { format: 'html', confidence: 0.85 };
    return { format: 'xml', confidence: 0.9 };
  }
  if (/^[[{]/.test(s)) {
    // Whole-file JSON parse is decisive for small files; for big files check structure plausibly.
    if (t.length < 2_000_000) { try { JSON.parse(t); return { format: 'json', confidence: 0.98 }; } catch { /* JSON with comments, NDJSON, truncated window... */ } }
    if (/^[[{]\s*("|\{|\[|\]|\}|-?\d|true|false|null)/.test(s)) return { format: 'json', confidence: 0.7 };
  }
  const lines = t.split(/\r?\n/, 60).filter((l) => l.length);
  // YAML: front matter or key: value lines / list items, and no markdown headers
  const yamlish = lines.filter((l) => /^(\s*[\w"'.-][\w "'.-]*:(\s|$)|\s*- |---\s*$|#)/.test(l)).length;
  const mdish = lines.filter((l) => /^(#{1,6}\s|\s*[-*+]\s|\s*\d+\.\s|>\s|```|\|.*\|)/.test(l) || /\[[^\]]+\]\([^)]+\)|\*\*[^*]+\*\*/.test(l)).length;
  // CSV/TSV: consistent delimiter count across lines
  for (const [d, f] of [['\t', 'tsv'], [',', 'csv'], [';', 'csv']] as const) {
    if (lines.length >= 2) {
      const counts = lines.slice(0, 20).map((l) => countDelims(l, d));
      const first = counts[0];
      if (first > 0 && counts.filter((c) => c === first).length / counts.length >= 0.8) return { format: f, confidence: ext === f || (f === 'csv' && ext === 'csv') ? 0.95 : 0.75 };
    }
  }
  if (mdish >= 2 && mdish >= yamlish * 0.5 && !/^\s*[\w-]+:\s/.test(lines[0] ?? '')) return { format: 'md', confidence: 0.6 };
  if (lines.length >= 2 && yamlish / lines.length > 0.8 && /^[\w"'-][^:]*:\s|^---\s*$|^- /.test(lines[0])) return { format: 'yaml', confidence: 0.65 };
  if (mdish >= 1 && /^#{1,6}\s/.test(lines[0] ?? '')) return { format: 'md', confidence: 0.55 };
  return undefined;
}

function countDelims(line: string, d: string) {
  let n = 0, q = false;
  for (const ch of line) { if (ch === '"') q = !q; else if (ch === d && !q) n++; }
  return n;
}

export async function detectFormat(source: DocumentSource, override?: FormatId): Promise<DetectedFormat> {
  if (override) return det(override, 'override', 1);
  const head = await source.head();
  const ext = extensionOf(source.name);
  const extFormat = ext ? EXT[ext] : undefined;
  const mimeFormat = source.mimeType ? MIME_TO_FORMAT[source.mimeType] : undefined;

  // --- magic bytes ---------------------------------------------------------------------------
  // PDF header may be preceded by junk (spec allows up to 1 KiB).
  const pdfAt = indexOfAscii(head.subarray(0, 1024), '%PDF-');
  if (pdfAt >= 0) return det('pdf', 'magic', 1);
  if (startsWith(head, 0x89, 0x50, 0x4e, 0x47) || startsWith(head, 0xff, 0xd8, 0xff) || startsWith(head, 0x47, 0x49, 0x46, 0x38) ||
      (startsWith(head, 0x52, 0x49, 0x46, 0x46) && head[8] === 0x57 && head[9] === 0x45) || startsWith(head, 0x42, 0x4d) && extFormat === 'image') {
    return det('image', 'magic', 1);
  }
  if (startsWith(head, 0x50, 0x4b, 0x03, 0x04) || startsWith(head, 0x50, 0x4b, 0x05, 0x06)) {
    const local = peekLocalEntries(head);
    const mimetypeEntry = local.find((e) => e.name === 'mimetype' && e.data);
    const ct = local.find((e) => e.name === '[Content_Types].xml' && e.data);
    let f = formatFromZipNames(local.map((e) => e.name), ct?.data && decodeText(ct.data, 'utf-8'), mimetypeEntry?.data && decodeText(mimetypeEntry.data, 'utf-8'));
    if (!f) {
      // Inconclusive from the local headers: read the central directory.
      try {
        const zip = new ZipArchive(await source.bytes());
        f = formatFromZipNames(zip.names(), zip.text('[Content_Types].xml'), zip.has('mimetype') ? zip.text('mimetype') : undefined);
      } catch { /* not a valid zip */ }
    }
    if (f) return det(f, 'container', 0.99, 'zip');
    return det(extFormat ?? 'zip', extFormat ? 'extension' : 'magic', 0.4, 'zip');
  }
  if (CompoundFile.isCfb(head)) {
    let f: FormatId | undefined;
    try { f = formatFromCfbStreams(new CompoundFile(await source.bytes()).streamNames()); } catch { /* corrupt */ }
    if (f) return det(f, 'container', 0.99, 'cfb');
    return det(extFormat ?? 'cfb', extFormat ? 'extension' : 'magic', 0.4, 'cfb');
  }

  // --- text formats -------------------------------------------------------------------------
  if (looksLikeText(head)) {
    const text = decodeText(head);
    const sniff = sniffText(text, ext);
    // Precedence: decisive content (RTF/HTML magic, valid JSON) > the extension of a text format
    // (a .md whose first lines look like YAML is still Markdown; a .txt log with commas is still
    // text) > weak content sniff > MIME > plain text.
    const textExt = extFormat && (TEXT_FORMATS.has(extFormat) || extFormat === 'rtf') ? extFormat : undefined;
    if (sniff && sniff.confidence >= 0.95) return det(sniff.format, 'content', sniff.confidence);
    if (textExt) return det(textExt, 'extension', 0.9);
    if (sniff) return det(sniff.format, 'content', sniff.confidence);
    if (mimeFormat && TEXT_FORMATS.has(mimeFormat)) return det(mimeFormat, 'mime', 0.8);
    return det('txt', 'content', 0.6);
  }

  if (extFormat) return det(extFormat, 'extension', 0.5);
  if (mimeFormat) return det(mimeFormat, 'mime', 0.5);
  return det('binary', 'content', 0.1);
}

function indexOfAscii(b: Uint8Array, s: string) {
  outer: for (let i = 0; i + s.length <= b.length; i++) {
    for (let k = 0; k < s.length; k++) if (b[i + k] !== s.charCodeAt(k)) continue outer;
    return i;
  }
  return -1;
}
