// docrender — public API.
//
//   import { renderDocument } from 'docrender';
//   import 'docrender/style.css';
//   const doc = await renderDocument(element, fileOrBlobOrUrl);
//   doc.pageCount; await doc.goToPage(3); await doc.setZoom('fit-width'); await doc.search('revenue');
//
// Or with chrome (toolbar, outline, search):  createViewer(element, { source })
import './viewer/docrender.css';
import { AdapterRegistry } from './core/registry';
import { DocumentEngine } from './core/engine';
import { BUILTIN_ADAPTERS } from './adapters/index';
import { createSource } from './core/source';
import { detectFormat as detect } from './core/detect';
import type { DocumentInput, RenderOptions, RenderedDocument, DetectedFormat, FormatId } from './core/types';

export * from './core/types';
export { AdapterRegistry } from './core/registry';
export { DocumentEngine, DomSearch } from './core/engine';
export { createSource, extensionOf } from './core/source';
export { MIME_TYPES, sniffText, formatFromZipNames, formatFromCfbStreams } from './core/detect';
export { ZipArchive, UrlPool } from './core/zip';
export { CompoundFile } from './core/cfb';
export { parseXml } from './core/xml';
export { VirtualList } from './core/virtual';
export { PageTracker, LazyMount } from './core/paging';
export { formatValue as formatNumber } from './adapters/sheet/numfmt';
export { BUILTIN_ADAPTERS } from './adapters/index';
import { createViewerWith, type ViewerOptions, type Viewer } from './viewer/viewer';
export type { ViewerOptions, Viewer, ToolbarItem } from './viewer/viewer';

/** A registry pre-populated with every built-in adapter. */
export function createRegistry(opts: { builtins?: boolean } = {}): AdapterRegistry {
  const r = new AdapterRegistry();
  if (opts.builtins !== false) for (const a of BUILTIN_ADAPTERS) r.register(a);
  return r;
}

/** The shared default registry used by `renderDocument`. Register custom adapters here. */
export const registry: AdapterRegistry = createRegistry();
const engine = new DocumentEngine(registry);

/** Render any supported document into `container`. */
export function renderDocument(container: HTMLElement, input: DocumentInput, options?: RenderOptions & { registry?: AdapterRegistry }): Promise<RenderedDocument> {
  const e = options?.registry ? new DocumentEngine(options.registry) : engine;
  return e.render(container, input, options);
}

/** Detect the format of an input without rendering it. */
export function detectFormat(input: DocumentInput, override?: FormatId): Promise<DetectedFormat> {
  return detect(createSource(input), override);
}

/** Formats with a registered adapter. */
export function supportedFormats(r: AdapterRegistry = registry): FormatId[] { return r.formats(); }

/** Mount a full viewer (toolbar, outline, search) into `host`. */
export function createViewer(host: HTMLElement, options: ViewerOptions = {}): Viewer {
  return createViewerWith(host, { ...options, registry: options.registry ?? registry });
}
