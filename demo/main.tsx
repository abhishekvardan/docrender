import { useEffect, useMemo, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { DocumentViewer } from '../src/react/index';
import { supportedFormats, type DocumentInput, type RenderedDocument } from '../src/index';
import './playground.css';

const SAMPLES: { file: string; label: string; group: string }[] = [
  { file: 'sample.docx', label: 'Word (DOCX)', group: 'Office' },
  { file: 'sample.doc', label: 'Word 97 (DOC)', group: 'Office' },
  { file: 'sample.xlsx', label: 'Excel (XLSX) · 50k rows', group: 'Office' },
  { file: 'sample.xls', label: 'Excel 97 (XLS)', group: 'Office' },
  { file: 'sample.pptx', label: 'PowerPoint (PPTX)', group: 'Office' },
  { file: 'sample.ppt', label: 'PowerPoint 97 (PPT)', group: 'Office' },
  { file: 'sample.odt', label: 'OpenDocument Text', group: 'OpenDocument' },
  { file: 'sample.odp', label: 'OpenDocument Presentation', group: 'OpenDocument' },
  { file: 'sample.ods', label: 'OpenDocument Spreadsheet', group: 'OpenDocument' },
  { file: 'sample.pdf', label: 'PDF report', group: 'Documents' },
  { file: 'large-300-pages.pdf', label: 'PDF · 300 pages', group: 'Documents' },
  { file: 'sample.rtf', label: 'Rich Text (RTF)', group: 'Documents' },
  { file: 'sample.epub', label: 'EPUB 3 book', group: 'Documents' },
  { file: 'sample.md', label: 'Markdown', group: 'Text & data' },
  { file: 'sample.json', label: 'JSON', group: 'Text & data' },
  { file: 'large.json', label: 'JSON · 100k rows', group: 'Text & data' },
  { file: 'sample.yaml', label: 'YAML', group: 'Text & data' },
  { file: 'sample.xml', label: 'XML', group: 'Text & data' },
  { file: 'sample.csv', label: 'CSV', group: 'Text & data' },
  { file: 'sample.tsv', label: 'TSV', group: 'Text & data' },
  { file: 'sample.txt', label: 'Plain text', group: 'Text & data' },
  { file: 'large.log', label: 'Log · 200k lines', group: 'Text & data' },
  { file: 'sample.html', label: 'HTML (sandboxed)', group: 'Other' },
  { file: 'sample.svg', label: 'SVG', group: 'Other' },
  { file: 'sample.png', label: 'PNG', group: 'Other' },
  { file: 'unknown.bin', label: 'Unknown binary', group: 'Other' },
];

const initial = new URLSearchParams(location.search).get('file') ?? 'sample.pptx';

function App() {
  const [source, setSource] = useState<DocumentInput | null>(`/${initial}`);
  const [active, setActive] = useState(initial);
  const [doc, setDoc] = useState<RenderedDocument>();
  const [url, setUrl] = useState('');
  const [theme, setTheme] = useState<'auto' | 'light' | 'dark'>('auto');
  const [drag, setDrag] = useState(false);
  const groups = useMemo(() => [...new Set(SAMPLES.map((s) => s.group))], []);
  useEffect(() => { document.documentElement.dataset.theme = theme; }, [theme]);
  const open = (file: string) => { setActive(file); setSource(`/${file}`); history.replaceState(null, '', `?file=${encodeURIComponent(file)}`); };
  const onFile = (f?: File | null) => { if (f) { setActive(f.name); setSource(f); } };
  return (
    <div className="pg" onDragOver={(e) => { e.preventDefault(); setDrag(true); }} onDragLeave={() => setDrag(false)} onDrop={(e) => { e.preventDefault(); setDrag(false); onFile(e.dataTransfer.files[0]); }}>
      <aside className="pg-side">
        <header className="pg-brand"><span className="pg-logo">◧</span> docrender <small>playground</small></header>
        <label className="pg-open">Open or drop a file<input type="file" onChange={(e) => onFile(e.target.files?.[0])} /></label>
        <form className="pg-url" onSubmit={(e) => { e.preventDefault(); if (url) { setActive(url); setSource(url); } }}>
          <input placeholder="…or paste a URL" value={url} onChange={(e) => setUrl(e.target.value)} aria-label="Document URL" />
          <button type="submit">Load</button>
        </form>
        {groups.map((g) => (
          <section key={g}>
            <h3>{g}</h3>
            {SAMPLES.filter((s) => s.group === g).map((s) => (
              <button key={s.file} type="button" className={`pg-item ${active === s.file ? 'pg-active' : ''}`} onClick={() => open(s.file)}>
                <span>{s.label}</span><code>{s.file.split('.').pop()}</code>
              </button>
            ))}
          </section>
        ))}
        <footer className="pg-foot">
          <div>{supportedFormats().length} formats registered</div>
          <select value={theme} onChange={(e) => setTheme(e.target.value as 'auto' | 'light' | 'dark')} aria-label="Theme">
            <option value="auto">Auto theme</option><option value="light">Light</option><option value="dark">Dark</option>
          </select>
          {doc && <div className="pg-meta">{doc.adapter.name}<br />{doc.pageCount} {doc.pageUnit}{doc.pageCount === 1 ? '' : 's'} · {doc.adapter.fidelity} fidelity</div>}
        </footer>
      </aside>
      <main className="pg-main">
        <DocumentViewer key={theme} source={source} theme={theme} sidebar onLoad={setDoc} onError={() => setDoc(undefined)} />
      </main>
      {drag && <div className="pg-dropzone">Drop to render</div>}
    </div>
  );
}

createRoot(document.getElementById('app')!).render(<App />);
