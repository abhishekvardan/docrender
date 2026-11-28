// Core contracts of docrender. Everything else — adapters, viewer chrome, React bindings —
// is built on these types, so third parties can add formats without touching the core.

/** Canonical format identifiers. Adapters may register additional string ids. */
export type FormatId =
  | 'pdf'
  | 'docx' | 'doc' | 'rtf' | 'odt'
  | 'xlsx' | 'xls' | 'ods'
  | 'pptx' | 'ppt' | 'odp'
  | 'epub'
  | 'txt' | 'md' | 'json' | 'xml' | 'csv' | 'tsv' | 'yaml'
  | 'html' | 'image'
  | (string & {});

/** How faithfully an adapter reproduces the original. Reported to the host so a UI can tell
 *  users when they are looking at a reduced rendering. */
export type Fidelity =
  /** The format's reference engine (e.g. PDF.js for PDF) or an equivalent native layout. */
  | 'native'
  /** Layout, styling, images and tables reproduced from the source structure; some features
   *  (e.g. advanced typography, embedded objects) may be approximated. */
  | 'high'
  /** Document structure and basic styling preserved; layout is reflowed. */
  | 'structural'
  /** Text content only. */
  | 'text';

export const FIDELITY_RANK: Record<Fidelity, number> = { native: 3, high: 2, structural: 1, text: 0 };

/** Anything a host can hand to the renderer. */
export type DocumentInput =
  | File
  | Blob
  | ArrayBuffer
  | ArrayBufferView
  | URL
  | string // URL (absolute or relative); never treated as document content
  | { url: string | URL; init?: RequestInit; name?: string }
  | { data: ArrayBuffer | ArrayBufferView | Blob; name?: string; mimeType?: string };

export interface DetectedFormat {
  format: FormatId;
  mimeType: string;
  /** 0..1 — magic-byte/container matches are ~1, extension-only guesses are lower. */
  confidence: number;
  /** How the format was determined, for diagnostics. */
  via: 'magic' | 'container' | 'content' | 'extension' | 'mime' | 'override';
  /** Container type when relevant (zip, cfb). */
  container?: 'zip' | 'cfb';
}

/** A normalised, lazily-read document source. */
export interface DocumentSource {
  readonly name?: string;
  readonly mimeType?: string;
  /** Byte size if known (may be undefined for streamed remote resources until read). */
  readonly size?: number;
  /** Remote URL if the input was a URL — lets adapters such as PDF.js use HTTP range requests. */
  readonly url?: string;
  /** First bytes (≤ 64 KiB) — cheap; used for detection. */
  head(): Promise<Uint8Array>;
  /** Entire content (cached after first read). */
  bytes(): Promise<Uint8Array>;
  blob(): Promise<Blob>;
  text(encoding?: string): Promise<string>;
}

export interface Progress {
  phase: 'fetch' | 'detect' | 'parse' | 'render';
  loaded?: number;
  total?: number;
  message?: string;
}

export interface OutlineItem {
  title: string;
  /** 0-based page/slide/sheet/chapter index, if the item targets a page. */
  page?: number;
  /** Adapter-specific destination (anchor id, sheet name, ...). */
  dest?: unknown;
  children?: OutlineItem[];
}

export interface SearchHit {
  page?: number;
  /** Surrounding text for result lists. */
  excerpt: string;
  index: number;
}

/** What a unit of pagination means for this document — lets UIs say "Slide 3 / 12". */
export type PageUnit = 'page' | 'slide' | 'sheet' | 'chapter' | 'section';

export interface RenderOptions {
  /** Force a format instead of auto-detecting. */
  format?: FormatId;
  /** Prefer a specific adapter id when several can render the format. */
  adapter?: string;
  /** Minimum acceptable fidelity; adapters below it are not used as fallbacks. Default 'text'. */
  minFidelity?: Fidelity;
  /** Initial zoom (1 = 100 %). 'fit-width' fits paged documents to the container width. */
  zoom?: number | 'fit-width';
  /** 0-based initial page/slide/sheet. */
  page?: number;
  signal?: AbortSignal;
  onProgress?: (p: Progress) => void;
  /** Use Web Workers for parsing where adapters support it (default true when available). */
  workers?: boolean;
  /** Per-adapter options, keyed by adapter id. */
  adapterOptions?: Record<string, Record<string, unknown>>;
  /** Server-side conversion endpoint used as the last-resort fallback for formats that cannot
   *  be rendered natively in the browser (e.g. legacy .doc/.ppt) — see docs/ADAPTERS.md. */
  conversionEndpoint?: string;
  /** Called with non-fatal issues (unsupported features encountered, fallbacks taken). */
  onWarning?: (w: string) => void;
}

/** Context handed to an adapter's render(). */
export interface RenderContext {
  source: DocumentSource;
  detected: DetectedFormat;
  /** Element the adapter owns. It is empty and has class `dr-surface`. */
  container: HTMLElement;
  options: RenderOptions;
  adapterOptions: Record<string, unknown>;
  signal: AbortSignal;
  progress(p: Progress): void;
  warn(message: string): void;
  /** True when parsing may be offloaded to a Web Worker. */
  workers: boolean;
}

/** Live handle to a rendered document produced by an adapter. Only `destroy` is required;
 *  the engine supplies generic behaviour for anything an adapter leaves out. */
export interface AdapterDocument {
  pageCount?: number;
  pageUnit?: PageUnit;
  /** Page labels if the document defines them (sheet names, slide titles...). */
  pageLabels?: string[];
  outline?: OutlineItem[];
  metadata?: Record<string, unknown>;
  /** 0-based. */
  goToPage?(index: number): void | Promise<void>;
  getCurrentPage?(): number;
  /** Adapters with their own layout engine (PDF, slides) implement zoom natively; otherwise
   *  the engine applies CSS zoom to the surface. */
  setZoom?(zoom: number): void | Promise<void>;
  /** Natural width of the content at zoom 1, for fit-width. */
  contentWidth?(): number;
  /** Full-text search. When absent the engine searches the rendered DOM text. */
  search?(query: string, opts?: { caseSensitive?: boolean }): Promise<SearchHit[]>;
  /** Scroll to / highlight a search hit. */
  revealHit?(hit: SearchHit): void;
  /** Extract plain text (used for search fallback, accessibility, copy). */
  getText?(): Promise<string>;
  /** Subscribe to page changes. Returns an unsubscribe function. */
  onPageChange?(cb: (index: number) => void): () => void;
  /** Format-specific commands surfaced to hosts/viewers (e.g. `present` for slide shows). */
  actions?: Record<string, { label: string; run(): void }>;
  destroy(): void;
}

export interface RenderAdapter {
  /** Unique id, e.g. 'pdfjs', 'ooxml-presentation'. */
  id: string;
  /** Human-readable name. */
  name: string;
  formats: FormatId[];
  fidelity: Fidelity;
  /** Higher wins among adapters of equal fidelity. */
  priority?: number;
  /** Return false (or a reason string) when this adapter cannot handle this particular file or
   *  environment — the engine moves on to the next candidate. */
  canRender?(ctx: Pick<RenderContext, 'source' | 'detected' | 'options'>): boolean | string | Promise<boolean | string>;
  render(ctx: RenderContext): Promise<AdapterDocument>;
}

/** Registry entry: the adapter module is loaded only when it is needed. */
export interface AdapterRegistration {
  id: string;
  name: string;
  formats: FormatId[];
  fidelity: Fidelity;
  priority?: number;
  load(): Promise<RenderAdapter | { default: RenderAdapter }>;
}

export type DocumentEvent =
  | { type: 'progress'; progress: Progress }
  | { type: 'pagechange'; page: number }
  | { type: 'zoomchange'; zoom: number }
  | { type: 'warning'; message: string }
  | { type: 'fallback'; from: string; to: string; reason: string };

/** The public handle returned by `renderDocument`. */
export interface RenderedDocument {
  readonly format: DetectedFormat;
  readonly adapter: { id: string; name: string; fidelity: Fidelity };
  readonly pageCount: number;
  readonly pageUnit: PageUnit;
  readonly pageLabels: string[] | undefined;
  readonly outline: OutlineItem[];
  readonly metadata: Record<string, unknown>;
  readonly warnings: readonly string[];
  /** Adapters attempted before the one that succeeded. */
  readonly fallbacks: readonly { adapter: string; reason: string }[];
  readonly page: number;
  readonly zoom: number;
  /** Format-specific commands (e.g. `present` for presentations). */
  readonly actions: Readonly<Record<string, { label: string; run(): void }>>;
  goToPage(index: number): Promise<void>;
  next(): Promise<void>;
  prev(): Promise<void>;
  setZoom(zoom: number | 'fit-width'): Promise<void>;
  search(query: string, opts?: { caseSensitive?: boolean }): Promise<SearchHit[]>;
  revealHit(hit: SearchHit): void;
  getText(): Promise<string>;
  on<T extends DocumentEvent['type']>(type: T, cb: (e: Extract<DocumentEvent, { type: T }>) => void): () => void;
  destroy(): void;
}

export class DocRenderError extends Error {
  constructor(message: string, readonly code: 'UNSUPPORTED_FORMAT' | 'NO_ADAPTER' | 'RENDER_FAILED' | 'FETCH_FAILED' | 'ABORTED' | 'INVALID_INPUT', readonly causes: unknown[] = []) {
    super(message);
    this.name = 'DocRenderError';
  }
}
