// LLM-extraction benchmark: quick script vs MarkItDown vs docrender toLLM (prototype).
//
//   python bench/truth.py            # ground truth from openpyxl / python-pptx / pypdf
//   npx tsx bench/run.ts             # writes bench/out/** and bench/RESULTS.md
//
// MarkItDown runs from the Python in $MARKITDOWN_PY (a venv with markitdown[all] installed).
// Token counts: exact via Claude's count_tokens when ANTHROPIC_API_KEY is set and
// @anthropic-ai/sdk is installed; otherwise an estimate of characters / 4, labelled as such.
import { readFileSync, writeFileSync, mkdirSync, existsSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import path from 'node:path';
import { quickExtract } from './quick';
import { toLLM } from '../src/llm/index';

const here = path.dirname(fileURLToPath(import.meta.url));
const FX = path.join(here, '..', 'fixtures', 'py');
const OUT = path.join(here, 'out');
const FILES = ['fy2025-workbook.xlsx', 'board-deck.pptx', 'fy2025-report.pdf'];
const TOOLS = ['quick', 'markitdown', 'docrenderFull', 'docrender'] as const;
type Tool = (typeof TOOLS)[number];
const LABEL: Record<Tool, string> = {
  quick: 'Quick script', markitdown: 'MarkItDown 0.1.9',
  docrenderFull: 'docrender (all rows)', docrender: 'docrender (budget: big sheets profiled)',
};

interface Fact { id: string; desc: string; tokens: string[]; kind?: 'series'; series?: string; categories?: string[]; values?: number[] }
const truth = JSON.parse(readFileSync(path.join(here, 'truth.json'), 'utf8')) as Record<string, Fact[]> & { _meta: { pdfPages: number } };

// ---- fact check: every token on ONE line, in order, as a whole value (not inside a longer number/word)
const esc = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
function lineHas(line: string, tokens: string[]): boolean {
  let from = 0;
  for (const t of tokens) {
    const re = new RegExp(`(?<![\\w.])${esc(t)}(?![\\w]|\\.\\d)`, 'g');
    re.lastIndex = from;
    const m = re.exec(line);
    if (!m) return false;
    from = m.index + t.length;
  }
  return true;
}
// Chart series: as a row ("North: 26, 29, 28, 11") or as a table column (rows = categories),
// numbers compared by value so 26 and 26.0 are the same.
const numsIn = (s: string) => [...s.matchAll(/-?\d[\d,]*\.?\d*/g)].map((m) => Number(m[0].replace(/,/g, '')));
const cellsOf = (line: string) => line.split('|').map((c) => c.trim()).filter((c, i, a) => !(c === '' && (i === 0 || i === a.length - 1)));
function seriesPresent(lines: string[], f: Fact): boolean {
  const vals = f.values!;
  const asRow = lines.some((l) => {
    const i = l.indexOf(f.series!);
    if (i < 0) return false;
    const ns = numsIn(l.slice(i + f.series!.length));
    for (let s = 0; s + vals.length <= ns.length; s++) if (vals.every((v, k) => Math.abs(ns[s + k] - v) < 1e-9)) return true;
    return false;
  });
  if (asRow) return true;
  for (let h = 0; h < lines.length; h++) {
    const head = cellsOf(lines[h]);
    const col = head.indexOf(f.series!);
    if (col < 0) continue;
    const ok = f.categories!.every((cat, k) => lines.slice(h + 1).some((l) => {
      const cells = cellsOf(l);
      return cells[0] === cat && Number(cells[col]) === vals[k];
    }));
    if (ok) return true;
  }
  return false;
}
const check = (text: string, f: Fact) => {
  const lines = text.split('\n');
  return f.kind === 'series' ? seriesPresent(lines, f) : lines.some((l) => lineHas(l, f.tokens));
};

// ---- tokens
let counter: ((content: unknown) => Promise<number>) | undefined;
let tokenMode = 'estimate (characters ÷ 4)';
if (process.env.ANTHROPIC_API_KEY) {
  try {
    const { default: Anthropic } = await import('@anthropic-ai/sdk');
    const client = new Anthropic();
    counter = async (content) => (await client.messages.countTokens({ model: 'claude-opus-5-5', messages: [{ role: 'user', content: content as any }] })).input_tokens;
    tokenMode = 'exact (Claude count_tokens, claude-opus-5-5)';
  } catch { /* SDK not installed: stay on the estimate */ }
}
const tokens = async (text: string) => (counter ? counter(text) : Math.ceil(text.length / 4));

// ---- run
mkdirSync(OUT, { recursive: true });
const outputs: Record<Tool, Record<string, string>> = { quick: {}, markitdown: {}, docrenderFull: {}, docrender: {} };
const ms: Record<Tool, Record<string, number>> = { quick: {}, markitdown: {}, docrenderFull: {}, docrender: {} };
const runners: [Tool, (n: string, b: Uint8Array) => Promise<string>][] = [
  ['quick', quickExtract],
  ['docrenderFull', async (n, b) => (await toLLM({ data: b, name: n }, { maxSheetRows: Infinity })).text],
  ['docrender', async (n, b) => (await toLLM({ data: b, name: n })).text],
];

for (const f of FILES) {
  const bytes = new Uint8Array(readFileSync(path.join(FX, f)));
  for (const [tool, fn] of runners) {
    const t0 = performance.now();
    try { outputs[tool][f] = await fn(f, bytes); } catch (e) { outputs[tool][f] = `[error: ${(e as Error).message}]`; }
    ms[tool][f] = performance.now() - t0;
  }
}

const py = process.env.MARKITDOWN_PY;
let mdNote = '';
if (py && existsSync(py)) {
  const r = spawnSync(py, [path.join(here, 'markitdown_run.py'), path.join(OUT, 'markitdown'), ...FILES.map((f) => path.join(FX, f))], { encoding: 'utf8' });
  if (r.status !== 0) mdNote = `MarkItDown failed: ${r.stderr.slice(-400)}`;
  for (const line of r.stdout.trim().split('\n')) { const [n, t] = line.split('\t'); if (n) ms.markitdown[n] = Number(t); }
  for (const f of FILES) { const p = path.join(OUT, 'markitdown', `${f}.md`); if (existsSync(p)) outputs.markitdown[f] = readFileSync(p, 'utf8'); }
} else mdNote = 'MarkItDown skipped: set MARKITDOWN_PY to a Python with markitdown installed.';

for (const tool of ['quick', 'docrenderFull', 'docrender'] as const) {
  mkdirSync(path.join(OUT, tool), { recursive: true });
  for (const f of FILES) writeFileSync(path.join(OUT, tool, `${f}.md`), outputs[tool][f] ?? '');
}

// ---- score
interface Row { tool: Tool; file: string; tokens: number; pass: number; total: number; failed: Fact[]; ms: number }
const rows: Row[] = [];
for (const f of FILES) for (const tool of TOOLS) {
  const text = outputs[tool][f];
  if (text === undefined) continue;
  const facts = truth[f];
  const failed = facts.filter((x) => !check(text, x));
  rows.push({ tool, file: f, tokens: await tokens(text), pass: facts.length - failed.length, total: facts.length, failed, ms: ms[tool][f] ?? NaN });
}

// Native PDF attachment (what the API bills when you attach the PDF itself).
let nativePdf = '';
const pdfBytes = readFileSync(path.join(FX, 'fy2025-report.pdf'));
if (counter) {
  const n = await counter([{ type: 'document', source: { type: 'base64', media_type: 'application/pdf', data: pdfBytes.toString('base64') } }]);
  nativePdf = `${n.toLocaleString()} tokens (exact)`;
} else {
  const pages = truth._meta.pdfPages;
  const quickTok = rows.find((r) => r.tool === 'quick' && r.file === 'fy2025-report.pdf')!.tokens;
  nativePdf = `≈ ${(quickTok + pages * 1568).toLocaleString()} tokens (estimate: extracted text + up to 1,568 image tokens × ${pages} pages, per the PDF support docs)`;
}

// ---- report
const fmt = (n: number) => n.toLocaleString('en-US');
const L: string[] = [];
L.push('# LLM extraction benchmark', '');
L.push(`Generated ${new Date().toISOString().slice(0, 10)} · tokens: **${tokenMode}** · facts: bench/truth.json (openpyxl, python-pptx, pypdf).`, '');
L.push('A fact passes when all of its values appear on one line, in order, as displayed by Excel/PowerPoint (for example `$66M`, `-3.6%`, `2025-01-01`), so the LLM can read them without guessing.', '');
L.push('## Summary', '', `| File | ${TOOLS.map((t) => LABEL[t]).join(' | ')} |`, `|---|${TOOLS.map(() => '---').join('|')}|`);
for (const f of FILES) {
  const cells = TOOLS.map((t) => { const r = rows.find((x) => x.tool === t && x.file === f); return r ? `${r.pass}/${r.total} facts · ${fmt(r.tokens)} tok` : 'n/a'; });
  L.push(`| ${f} | ${cells.join(' | ')} |`);
}
const tot = (t: Tool) => { const rs = rows.filter((r) => r.tool === t); return rs.length ? `${rs.reduce((a, r) => a + r.pass, 0)}/${rs.reduce((a, r) => a + r.total, 0)} facts · ${fmt(rs.reduce((a, r) => a + r.tokens, 0))} tok` : 'n/a'; };
L.push(`| **All three** | ${TOOLS.map((t) => `**${tot(t)}**`).join(' | ')} |`, '');
L.push(`Attaching the PDF itself instead: ${nativePdf}.`, '');
if (mdNote) L.push(`> ${mdNote}`, '');
L.push('## Failed facts', '');
for (const r of rows) {
  if (!r.failed.length) continue;
  L.push(`**${LABEL[r.tool]} · ${r.file}** (${r.failed.length} failed)`, '');
  for (const f of r.failed) L.push(`- ${f.desc}: expected ${f.tokens.map((t) => `\`${t}\``).join(' ')}`);
  L.push('');
}
L.push('## Timing (ms, single run, this machine)', '', `| File | ${TOOLS.map((t) => LABEL[t]).join(' | ')} |`, `|---|${TOOLS.map(() => '---').join('|')}|`);
for (const f of FILES) L.push(`| ${f} | ${TOOLS.map((t) => { const v = ms[t][f]; return v === undefined || Number.isNaN(v) ? 'n/a' : fmt(Math.round(v)); }).join(' | ')} |`);
L.push('', 'MarkItDown time includes its own Python start-up per file only after the first; quick script and docrender run in one Node process.', '');
L.push('Outputs: `bench/out/<tool>/<file>.md`. Reproduce: `python bench/truth.py`, then `MARKITDOWN_PY=<venv python> npx tsx bench/run.ts`.');
writeFileSync(path.join(here, 'RESULTS.md'), L.join('\n'));
writeFileSync(path.join(OUT, 'results.json'), JSON.stringify({ tokenMode, nativePdf, rows: rows.map(({ failed, ...r }) => ({ ...r, failed: failed.map((f) => f.id) })) }, null, 2));
console.log(L.slice(0, 16).join('\n'));
