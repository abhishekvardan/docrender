// Fidelity benchmark against a reference application.
//
// For each office/ODF/RTF fixture: the reference application (LibreOffice, headless) converts it
// to PDF; that PDF is rasterised with PDF.js, docrender's native rendering is screenshotted, both
// are cropped to the first page/slide, normalised to the same width, and compared with pixelmatch.
// The report (artifacts/reference/report.md + side-by-side PNGs) gives a per-format similarity
// score so regressions in fidelity — not just in pixels — are visible over time.
//
//   npm run test:reference                    # needs LibreOffice (soffice) on PATH or $SOFFICE
//   npm run test:reference -- --require       # fail instead of skipping when soffice is missing
//   npm run test:reference -- --min=0.85      # fail if any format scores below the threshold
//
// Notes: scores compare page geometry and ink coverage, so missing fonts on the machine affect
// both sides similarly. LibreOffice is itself an approximation of MS Office; for a true MS Office
// reference, export PDFs from Office into fixtures/_reference/<name>.pdf and run with --no-convert.
import { chromium, type Page } from '@playwright/test';
import { execFileSync, spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, writeFileSync, copyFileSync, readFileSync } from 'node:fs';
import { join, basename } from 'node:path';
import { tmpdir } from 'node:os';
import { PNG } from 'pngjs';
import pixelmatch from 'pixelmatch';

const args = Object.fromEntries(process.argv.slice(2).map((a) => { const [k, v] = a.replace(/^--/, '').split('='); return [k, v ?? 'true']; }));
const BASE = args.base ?? 'http://localhost:5288';
const OUT = 'artifacts/reference';
const REF_DIR = join('fixtures', '_reference');
const FILES = (args.only ?? 'sample.docx,sample.xlsx,sample.pptx,sample.odt,sample.odp,sample.rtf,sample.doc,sample.ppt,sample.xls').split(',');
mkdirSync(OUT, { recursive: true });
mkdirSync(REF_DIR, { recursive: true });

function findSoffice(): string | undefined {
  const candidates = [process.env.SOFFICE, 'soffice', 'libreoffice', 'C:/Program Files/LibreOffice/program/soffice.exe', '/Applications/LibreOffice.app/Contents/MacOS/soffice', '/usr/bin/soffice'].filter(Boolean) as string[];
  for (const c of candidates) { const r = spawnSync(c, ['--version'], { encoding: 'utf8' }); if (r.status === 0) return c; }
  return undefined;
}

const soffice = args['no-convert'] ? undefined : findSoffice();
if (!soffice && !args['no-convert']) {
  const msg = 'Reference comparison skipped: LibreOffice (soffice) not found. Install it or set $SOFFICE; or export reference PDFs to fixtures/_reference/ and pass --no-convert.';
  console.warn(msg);
  writeFileSync(join(OUT, 'report.md'), `# Reference comparison\n\n${msg}\n`);
  process.exit(args.require ? 1 : 0);
}

if (soffice) {
  const tmp = join(tmpdir(), `docrender-ref-${Date.now()}`);
  mkdirSync(tmp, { recursive: true });
  for (const f of FILES) {
    console.log(`converting ${f} with ${basename(soffice)}…`);
    execFileSync(soffice, ['--headless', '--norestore', '--convert-to', 'pdf', '--outdir', tmp, join('fixtures', f)], { stdio: 'ignore', timeout: 120_000 });
    const pdf = join(tmp, f.replace(/\.[^.]+$/, '.pdf'));
    if (existsSync(pdf)) copyFileSync(pdf, join(REF_DIR, `${f}.pdf`));
  }
}

async function shot(page: Page, url: string, selector: string, path: string) {
  await page.goto(url);
  await page.waitForFunction(() => (window as unknown as { __result?: unknown }).__result, null, { timeout: 60_000 });
  const el = page.locator(selector).first();
  await el.waitFor({ timeout: 15_000 });
  await el.screenshot({ path });
}

function resize(src: PNG, width: number): PNG {
  const h = Math.round((src.height * width) / src.width);
  const dst = new PNG({ width, height: h });
  for (let y = 0; y < h; y++) for (let x = 0; x < width; x++) {
    const sx = Math.min(src.width - 1, Math.floor((x * src.width) / width)), sy = Math.min(src.height - 1, Math.floor((y * src.height) / h));
    const si = (sy * src.width + sx) * 4, di = (y * width + x) * 4;
    dst.data[di] = src.data[si]; dst.data[di + 1] = src.data[si + 1]; dst.data[di + 2] = src.data[si + 2]; dst.data[di + 3] = 255;
  }
  return dst;
}

function crop(src: PNG, h: number): PNG {
  const out = new PNG({ width: src.width, height: h });
  src.data.copy(out.data, 0, 0, src.width * h * 4);
  return out;
}

const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 1400, height: 1100 }, deviceScaleFactor: 1 });
const rows: { file: string; score: number; note: string }[] = [];
const W = 800;
for (const f of FILES) {
  const ref = join(REF_DIR, `${f}.pdf`);
  if (!existsSync(ref)) { rows.push({ file: f, score: NaN, note: 'no reference PDF' }); continue; }
  const ours = join(OUT, `${f}.ours.png`), theirs = join(OUT, `${f}.reference.png`);
  try {
    await shot(page, `${BASE}/harness.html?file=${encodeURIComponent(f)}`, '.dr-page .dr-slide, .dr-slide-holder, section.docx, .dr-sheet-grid, .dr-page', ours);
    await shot(page, `${BASE}/harness.html?file=${encodeURIComponent(`_reference/${f}.pdf`)}`, '.dr-pdf-page', theirs);
  } catch (e) { rows.push({ file: f, score: NaN, note: `render failed: ${(e as Error).message.split('\n')[0]}` }); continue; }
  const a = resize(PNG.sync.read(readFileSync(ours)), W), b = resize(PNG.sync.read(readFileSync(theirs)), W);
  const h = Math.min(a.height, b.height);
  const A = crop(a, h), B = crop(b, h);
  const diff = new PNG({ width: W, height: h });
  const bad = pixelmatch(A.data, B.data, diff.data, W, h, { threshold: 0.15, includeAA: false });
  writeFileSync(join(OUT, `${f}.diff.png`), PNG.sync.write(diff));
  const score = 1 - bad / (W * h);
  const aspect = Math.abs(a.height / a.width - b.height / b.width) > 0.05 ? ' · page aspect differs' : '';
  rows.push({ file: f, score, note: `${bad.toLocaleString()} px differ${aspect}` });
  console.log(`${f.padEnd(14)} similarity ${(score * 100).toFixed(1)}%`);
}
await browser.close();

const min = args.min ? Number(args.min) : undefined;
const md = ['# Reference comparison', '', `Reference: ${soffice ? `LibreOffice (\`${basename(soffice)}\`) → PDF → PDF.js` : 'user-supplied PDFs in fixtures/_reference'}; first page/slide/sheet, normalised to ${W}px width, pixelmatch threshold 0.15.`, '', '| Fixture | Similarity | Notes |', '|---|---:|---|',
  ...rows.map((r) => `| ${r.file} | ${Number.isNaN(r.score) ? '—' : `${(r.score * 100).toFixed(1)}%`} | ${r.note} |`), ''];
writeFileSync(join(OUT, 'report.md'), md.join('\n'));
console.log(`report → ${join(OUT, 'report.md')}`);
if (min !== undefined && rows.some((r) => !Number.isNaN(r.score) && r.score < min)) process.exit(1);
