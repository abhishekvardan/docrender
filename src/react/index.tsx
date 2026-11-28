// React bindings.
//   <DocumentViewer source={file} />                      full viewer chrome
//   <DocumentView source={url} onLoad={(doc) => …} />     bare surface, bring your own UI
//   const { ref, doc, error, loading } = useDocument(source, options)
import { forwardRef, useEffect, useImperativeHandle, useRef, useState, type CSSProperties } from 'react';
import { createViewer, renderDocument, type Viewer, type ViewerOptions } from '../index';
import type { DocumentInput, RenderOptions, RenderedDocument } from '../core/types';

export interface DocumentViewerProps extends Omit<ViewerOptions, 'source' | 'onLoad' | 'onError'> {
  source: DocumentInput | null | undefined;
  onLoad?(doc: RenderedDocument): void;
  onError?(err: Error): void;
  style?: CSSProperties;
  className?: string;
}

export interface DocumentViewerHandle { readonly document: RenderedDocument | undefined; readonly viewer: Viewer | undefined }

/** Full viewer with toolbar, outline sidebar and search. Re-renders when `source` changes. */
export const DocumentViewer = forwardRef<DocumentViewerHandle, DocumentViewerProps>(function DocumentViewer(props, ref) {
  const host = useRef<HTMLDivElement>(null);
  const viewer = useRef<Viewer | undefined>(undefined);
  const latest = useRef(props);
  latest.current = props;
  const { source, style, className, theme, toolbar, sidebar, labels, registry } = props;

  useImperativeHandle(ref, () => ({ get document() { return viewer.current?.document; }, get viewer() { return viewer.current; } }), []);

  useEffect(() => {
    if (!host.current) return;
    const v = createViewer(host.current, {
      theme, toolbar, sidebar, labels, registry, className,
      onPageChange: (p) => latest.current.onPageChange?.(p),
    });
    viewer.current = v;
    return () => { v.destroy(); viewer.current = undefined; };
    // Chrome options are fixed at mount; remount (key) to change them.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  useEffect(() => {
    const v = viewer.current;
    if (!v || source == null) return;
    const { format, adapter, minFidelity, zoom, page, workers, adapterOptions, conversionEndpoint } = latest.current;
    v.load(source, { format, adapter, minFidelity, zoom, page, workers, adapterOptions, conversionEndpoint, onWarning: (w) => latest.current.onWarning?.(w), onProgress: (p) => latest.current.onProgress?.(p) })
      .then((d) => latest.current.onLoad?.(d), (e: Error) => { if (e.name !== 'AbortError') latest.current.onError?.(e); });
  }, [source]);

  return <div ref={host} className="dr-react-host" style={{ height: '100%', ...style }} />;
});

export interface UseDocumentResult { ref: React.RefObject<HTMLDivElement | null>; doc: RenderedDocument | undefined; error: Error | undefined; loading: boolean; page: number }

/** Headless hook: renders into the returned ref's element and exposes the document handle. */
export function useDocument(source: DocumentInput | null | undefined, options: RenderOptions = {}): UseDocumentResult {
  const ref = useRef<HTMLDivElement>(null);
  const [doc, setDoc] = useState<RenderedDocument>();
  const [error, setError] = useState<Error>();
  const [loading, setLoading] = useState(false);
  const [page, setPage] = useState(0);
  const opts = useRef(options);
  opts.current = options;
  useEffect(() => {
    const el = ref.current;
    if (!el || source == null) return;
    let cancelled = false;
    let handle: RenderedDocument | undefined;
    const ctrl = new AbortController();
    setLoading(true); setError(undefined); setDoc(undefined);
    renderDocument(el, source, { ...opts.current, signal: ctrl.signal }).then((d) => {
      if (cancelled) { d.destroy(); return; }
      handle = d; setDoc(d); setPage(d.page); setLoading(false);
      d.on('pagechange', (e) => setPage(e.page));
    }, (e: Error) => { if (!cancelled) { setError(e); setLoading(false); } });
    return () => { cancelled = true; ctrl.abort(); handle?.destroy(); };
  }, [source]);
  return { ref, doc, error, loading, page };
}

export interface DocumentViewProps extends RenderOptions { source: DocumentInput | null | undefined; onLoad?(doc: RenderedDocument): void; onError?(e: Error): void; style?: CSSProperties; className?: string }

/** Bare rendering surface without chrome. */
export function DocumentView({ source, onLoad, onError, style, className, ...options }: DocumentViewProps) {
  const { ref, doc, error } = useDocument(source, options);
  const cb = useRef({ onLoad, onError });
  cb.current = { onLoad, onError };
  useEffect(() => { if (doc) cb.current.onLoad?.(doc); }, [doc]);
  useEffect(() => { if (error) cb.current.onError?.(error); }, [error]);
  return <div ref={ref} className={`dr-react-host ${className ?? ''}`} style={{ display: 'flex', height: '100%', ...style }} />;
}

export type { RenderedDocument, DocumentInput, RenderOptions } from '../core/types';
