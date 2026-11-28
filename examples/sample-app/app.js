import { createViewer, detectFormat } from '../../dist/index.js';
import { toLLM } from '../../dist/llm/index.js';
import '../../dist/docrender.css';

// Compact text for an LLM prompt, made from the same document (docrender/llm).
let llmText = '';
let llmSeq = 0;
async function updateLLM(item) {
  const seq = ++llmSeq;
  llmText = '';
  $('llm').hidden = false;
  $('llm-copy').disabled = true;
  $('llm-info').textContent = 'Preparing LLM text…';
  try {
    const d = await toLLM(item.source, { name: item.name });
    if (seq !== llmSeq) return;
    llmText = d.text;
    const kb = item.size ? ` from ${size(item.size)}` : '';
    $('llm-info').textContent = `≈ ${d.tokensEstimate.toLocaleString()} tokens${kb}${d.omitted.length ? ' (big tables summarised)' : ''}`;
    $('llm-copy').disabled = false;
  } catch (e) {
    if (seq === llmSeq) $('llm-info').textContent = `No LLM text: ${e.message.split('(')[0].trim()}`;
  }
}

// Files served from ../../fixtures (see vite.config.js).
const SAMPLES = [
  'py/board-deck.pptx',
  'py/fy2025-workbook.xlsx',
  'py/annual-review.docx',
  'py/fy2025-report.pdf',
  'sample.ppt',
  'sample.xls',
  'sample.doc',
  'py/handbook.odt',
  'py/inventory.ods',
  'sample.odp',
  'py/coastal-stories.epub',
  'py/field-report.rtf',
  'sample.md',
  'py/orders.csv',
  'py/config.yaml',
  'py/notes.txt',
];

const COLORS = {
  pdf: '#e5484d', docx: '#3e63dd', doc: '#3e63dd', odt: '#3e63dd', rtf: '#3e63dd',
  xlsx: '#30a46c', xls: '#30a46c', ods: '#30a46c', csv: '#30a46c', tsv: '#30a46c',
  pptx: '#f76b15', ppt: '#f76b15', odp: '#f76b15', epub: '#8e4ec6',
};

const $ = (id) => document.getElementById(id);
const docs = [];      // { id, name, size, source, format }
let activeId = null;
let seq = 0;

const viewer = createViewer($('viewer'), {
  sidebar: true,
  theme: 'auto',
  onLoad: (doc) => {
    const item = docs.find((d) => d.id === activeId);
    if (item) { item.format = doc.format.format; renderList(); }
    $('meta').innerHTML =
      `<b>${esc(doc.adapter.name)}</b><span>${doc.pageCount} ${doc.pageUnit}${doc.pageCount === 1 ? '' : 's'} · ${doc.adapter.fidelity} fidelity</span>`;
  },
  onError: (err) => { $('meta').innerHTML = `<b class="err">Could not render</b><span>${esc(err.message)}</span>`; },
});

function esc(s) { return String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c])); }
function ext(name) { return (name.split('.').pop() || '').toLowerCase(); }
function size(n) { return n == null ? '' : n < 1024 ? `${n} B` : n < 1048576 ? `${(n / 1024).toFixed(0)} KB` : `${(n / 1048576).toFixed(1)} MB`; }

function add(name, source, bytes) {
  const item = { id: ++seq, name, size: bytes, source, format: null };
  docs.push(item);
  // Detect from bytes so the badge is right even when the extension lies.
  detectFormat(source).then((f) => { item.format = f.format; renderList(); }).catch(() => {});
  return item;
}

function open(id) {
  const item = docs.find((d) => d.id === id);
  if (!item) return;
  activeId = id;
  $('welcome').hidden = true;
  $('meta').innerHTML = '<span>Rendering…</span>';
  renderList();
  viewer.load(item.source).catch(() => {});
  updateLLM(item);
}

$('llm-copy').addEventListener('click', async () => {
  if (!llmText) return;
  try { await navigator.clipboard.writeText(llmText); $('llm-copy').textContent = 'Copied'; }
  catch { $('llm-copy').textContent = 'Copy failed'; }
  setTimeout(() => { $('llm-copy').textContent = 'Copy for LLM'; }, 1500);
});

function remove(id) {
  const i = docs.findIndex((d) => d.id === id);
  if (i < 0) return;
  docs.splice(i, 1);
  if (activeId === id) {
    activeId = null;
    if (docs.length) open(docs[Math.min(i, docs.length - 1)].id);
    else { $('welcome').hidden = false; $('meta').innerHTML = ''; $('llm').hidden = true; llmSeq++; } // welcome screen covers the old render
  }
  renderList();
}

function renderList() {
  $('count').textContent = docs.length;
  $('empty').hidden = docs.length > 0;
  $('list').innerHTML = docs.map((d) => {
    const fmt = d.format || ext(d.name);
    const c = COLORS[fmt] || '#6f6e77';
    return `<li class="item${d.id === activeId ? ' active' : ''}" data-id="${d.id}">
      <span class="chip" style="--c:${c}">${esc(fmt.toUpperCase().slice(0, 4))}</span>
      <span class="name" title="${esc(d.name)}">${esc(d.name)}<small>${size(d.size)}</small></span>
      <button class="x" type="button" data-remove="${d.id}" aria-label="Remove ${esc(d.name)}">×</button>
    </li>`;
  }).join('');
}

function addFiles(files) {
  const added = [...files].map((f) => add(f.name, f, f.size));
  if (added.length) open(added[0].id);
}

$('list').addEventListener('click', (e) => {
  const rm = e.target.closest('[data-remove]');
  if (rm) { remove(Number(rm.dataset.remove)); return; }
  const li = e.target.closest('.item');
  if (li) open(Number(li.dataset.id));
});

$('picker').addEventListener('change', (e) => { addFiles(e.target.files); e.target.value = ''; });

$('samples').addEventListener('click', async () => {
  const fresh = SAMPLES.filter((p) => !docs.some((d) => d.source === `/${p}`));
  // Add in list order right away, then fill in sizes as the HEAD requests come back.
  const items = fresh.map((p) => add(p.split('/').pop(), `/${p}`, null));
  renderList();
  if (items.length && activeId == null) open(items[0].id);
  await Promise.all(items.map(async (item) => {
    const head = await fetch(item.source, { method: 'HEAD' }).catch(() => null);
    const len = head?.headers.get('content-length');
    if (len) item.size = Number(len);
  }));
  renderList();
});

// Drag and drop anywhere on the page.
let depth = 0;
addEventListener('dragenter', (e) => { e.preventDefault(); if (++depth === 1) $('drop').classList.add('on'); });
addEventListener('dragleave', () => { if (--depth === 0) $('drop').classList.remove('on'); });
addEventListener('dragover', (e) => e.preventDefault());
addEventListener('drop', (e) => { e.preventDefault(); depth = 0; $('drop').classList.remove('on'); addFiles(e.dataTransfer.files); });

renderList();
if (new URLSearchParams(location.search).has('samples')) $('samples').click();
