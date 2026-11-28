// Streamlit custom-component bridge for docrender.
// Speaks the raw Streamlit component protocol (no streamlit-component-lib needed):
//   iframe → parent: componentReady, setFrameHeight, setComponentValue
//   parent → iframe: render { args, theme }
import { createViewer, type Viewer, type RenderedDocument } from '../../../src/index';
import '../../../src/viewer/docrender.css';

type Args = { url?: string; name?: string; height?: number; nonce?: string; theme?: 'auto' | 'light' | 'dark' };

const host = document.getElementById('host')!;
let viewer: Viewer | undefined;
let loadedKey = '';
let lastHeight = 0;

function send(type: string, data: Record<string, unknown> = {}) {
  window.parent.postMessage({ isStreamlitMessage: true, type, ...data }, '*');
}
function setHeight(h: number) {
  if (h !== lastHeight) { lastHeight = h; host.style.height = `${h}px`; send('streamlit:setFrameHeight', { height: h }); }
}

function safeMeta(meta: Record<string, unknown>) {
  const out: Record<string, string> = {};
  for (const [k, v] of Object.entries(meta ?? {})) {
    if (v == null || v === '') continue;
    const s = v instanceof Date ? v.toISOString() : typeof v === 'object' ? JSON.stringify(v) : String(v);
    out[k] = s.length > 300 ? `${s.slice(0, 300)}…` : s;
  }
  return out;
}

async function report(key: string, doc: RenderedDocument | undefined, ms: number, error?: unknown) {
  let textChars = 0, textSample = '';
  if (doc) {
    try { const t = await doc.getText(); textChars = t.length; textSample = t.slice(0, 600); } catch { /* optional */ }
  }
  const err = error as { message?: string; code?: string; causes?: unknown[] } | undefined;
  send('streamlit:setComponentValue', {
    dataType: 'json',
    value: {
      key, ms: Math.round(ms),
      ok: !!doc,
      format: doc?.format.format, mime: doc?.format.mimeType, via: doc?.format.via,
      confidence: doc?.format.confidence, container: doc?.format.container,
      adapter: doc?.adapter.name, adapterId: doc?.adapter.id, fidelity: doc?.adapter.fidelity,
      pageCount: doc?.pageCount, pageUnit: doc?.pageUnit,
      outline: doc?.outline.length ?? 0,
      actions: doc ? Object.keys(doc.actions) : [],
      warnings: doc ? [...doc.warnings] : [],
      fallbacks: doc ? doc.fallbacks.map((f) => ({ ...f })) : [],
      metadata: doc ? safeMeta(doc.metadata) : {},
      textChars, textSample,
      error: err ? `${err.code ? `${err.code}: ` : ''}${err.message ?? String(error)}` : undefined,
      causes: err?.causes?.map((c) => String((c as Error)?.message ?? c)) ?? [],
    },
  });
}

async function render(args: Args, streamlitTheme?: { base?: string }) {
  setHeight(args.height ?? 820);
  const theme = args.theme && args.theme !== 'auto' ? args.theme : streamlitTheme?.base === 'dark' ? 'dark' : 'light';
  const key = `${args.url ?? ''}|${args.nonce ?? ''}|${theme}`;
  if (!args.url || key === loadedKey) return;
  loadedKey = key;
  viewer?.destroy();
  host.textContent = '';
  const t0 = performance.now();
  viewer = createViewer(host, { theme, sidebar: true });
  try {
    // {url, name}: detection uses bytes first; the original file name is only a last-resort hint.
    const doc = await viewer.load({ url: new URL(args.url, location.href).href, name: args.name });
    const ms = performance.now() - t0;
    if (key !== loadedKey) return;
    await report(key, doc, ms);
    // Adapters render lazily (slides, pages, chapters) and may report losses later: re-send them.
    let pending: ReturnType<typeof setTimeout> | undefined;
    doc.on('warning', () => {
      clearTimeout(pending);
      pending = setTimeout(() => { if (key === loadedKey) void report(key, doc, ms); }, 400);
    });
  } catch (e) {
    if (key === loadedKey) await report(key, undefined, performance.now() - t0, e);
  }
}

window.addEventListener('message', (ev: MessageEvent) => {
  if (ev.data?.type === 'streamlit:render') void render(ev.data.args ?? {}, ev.data.theme);
});
send('streamlit:componentReady', { apiVersion: 1 });
