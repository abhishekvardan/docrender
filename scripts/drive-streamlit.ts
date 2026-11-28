// Drives the Streamlit demo in Chromium: renders every generated sample, prints the diagnostics the
// component reported, and saves a screenshot per sample.  npx tsx scripts/drive-streamlit.ts [outDir]
import { chromium } from 'playwright';
import { readFileSync } from 'node:fs';

const out = process.argv[2] ?? 'artifacts/streamlit';
const BASE = process.env.DEMO_URL ?? 'http://localhost:8501';
const index: { file: string; title: string; size: number }[] = JSON.parse(readFileSync('apps/streamlit/static/samples/_index.json', 'utf8'));

const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 1680, height: 1100 } });
const errors: string[] = [];
page.on('console', (m) => { if (m.type() === 'error') errors.push(m.text()); });
await page.goto(BASE);
await page.getByText('docrender demo', { exact: false }).first().waitFor();
for (const s of index.filter((x) => x.size)) {
  errors.length = 0;
  const t0 = Date.now();
  await page.locator('section[data-testid="stSidebar"] button', { hasText: s.title }).first().click();
  // Wait for this file's heading, then for its diagnostics.
  await page.locator('h4', { hasText: s.file }).waitFor({ timeout: 30000 });
  const diag = page.locator('text=/Render time|Render failed/').first();
  try { await diag.waitFor({ timeout: 90000 }); } catch { console.log(`${s.file}: TIMEOUT`); continue; }
  await page.waitForTimeout(1500);
  const panel = await page.locator('[data-testid="stColumn"]').nth(3).innerText().catch(() => '');
  await page.screenshot({ path: `${out}/${s.file}.png` });
  console.log(`\n=== ${s.file} (${Date.now() - t0} ms wall)\n${panel.replace(/\n+/g, ' | ').slice(0, 900)}${errors.length ? `\n  console errors: ${errors.slice(0, 3).join(' || ')}` : ''}`);
}
await browser.close();
