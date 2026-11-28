// Renders every fixture in headless Chromium through demo/harness.html and saves a screenshot +
// a JSON summary (adapter, fidelity, page count, warnings, errors, console errors).
//   npx tsx scripts/capture.ts [--base=http://localhost:5288] [--out=artifacts/capture] [--only=sample.pptx,...]
import { chromium } from '@playwright/test';
import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

const args = Object.fromEntries(process.argv.slice(2).map((a) => { const [k, v] = a.replace(/^--/, '').split('='); return [k, v ?? 'true']; }));
const base = args.base ?? 'http://localhost:5288';
const out = args.out ?? 'artifacts/capture';
mkdirSync(out, { recursive: true });
export const FILES = ['sample.pdf', 'large-300-pages.pdf', 'sample.docx', 'sample.doc', 'sample.xlsx', 'sample.xls', 'sample.ods', 'sample.pptx', 'sample.ppt', 'sample.odt', 'sample.odp', 'sample.rtf', 'sample.epub', 'sample.md', 'sample.json', 'large.json', 'sample.yaml', 'sample.xml', 'sample.csv', 'sample.tsv', 'sample.txt', 'large.log', 'sample.html', 'sample.svg', 'sample.png', 'unknown.bin'];
const files = args.only ? args.only.split(',') : FILES;

const browser = await chromium.launch();
const ctx = await browser.newContext({ viewport: { width: 1100, height: 820 }, deviceScaleFactor: 1 });
const summary: Record<string, unknown>[] = [];
for (const f of files) {
  const page = await ctx.newPage();
  const errors: string[] = [];
  page.on('pageerror', (e) => errors.push(`pageerror: ${e.message}`));
  page.on('console', (m) => { if (m.type() === 'error') errors.push(`console: ${m.text()}`); });
  const t0 = Date.now();
  await page.goto(`${base}/harness.html?file=${encodeURIComponent(f)}${args.page ? `&page=${args.page}` : ''}`);
  try { await page.waitForFunction(() => (window as unknown as { __result?: unknown }).__result, null, { timeout: 60000 }); }
  catch { errors.push('timeout waiting for render'); }
  const result = await page.evaluate(() => (window as unknown as { __result?: Record<string, unknown> }).__result ?? {});
  const ms = Date.now() - t0;
  await page.screenshot({ path: join(out, `${f}.png`) });
  summary.push({ file: f, ms, ...result, errors });
  console.log(`${result.ok ? '✓' : '✗'} ${f.padEnd(22)} ${String(result.adapter ?? '').padEnd(18)} ${String(result.fidelity ?? '').padEnd(10)} pages=${result.pageCount ?? '-'} ${ms}ms${result.error ? ` ERROR ${result.error}` : ''}${(result.warnings as string[] | undefined)?.length ? ` warnings=${(result.warnings as string[]).length}` : ''}${errors.length ? ` jsErrors=${errors.length}` : ''}`);
  await page.close();
}
writeFileSync(join(out, 'summary.json'), JSON.stringify(summary, null, 2));
await browser.close();
