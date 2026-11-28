// Screenshot the playground UI (viewer chrome) for a few files, light + dark, plus a search interaction.
import { chromium } from '@playwright/test';
import { mkdirSync } from 'node:fs';
const base = process.argv[2] ?? 'http://localhost:5288';
mkdirSync('artifacts/ui', { recursive: true });
const b = await chromium.launch();
for (const scheme of ['light', 'dark'] as const) {
  const ctx = await b.newContext({ viewport: { width: 1360, height: 860 }, colorScheme: scheme });
  const p = await ctx.newPage();
  const errs: string[] = [];
  p.on('pageerror', (e) => errs.push(e.message));
  await p.goto(`${base}/?file=sample.pdf`);
  await p.waitForSelector('.dr-badge:not(:empty)', { timeout: 30000 });
  await p.fill('.dr-search-input', 'needle');
  await p.waitForFunction(() => /\/\d+/.test(document.querySelector('.dr-search-count')?.textContent ?? ''), null, { timeout: 15000 });
  await p.waitForTimeout(800);
  await p.screenshot({ path: `artifacts/ui/pdf-search-${scheme}.png` });
  await p.goto(`${base}/?file=sample.xlsx`);
  await p.waitForSelector('.dr-badge:not(:empty)', { timeout: 30000 });
  await p.waitForTimeout(600);
  await p.screenshot({ path: `artifacts/ui/xlsx-${scheme}.png` });
  console.log(scheme, 'errors:', errs, 'page scrollY:', await p.evaluate(() => scrollY));
  await ctx.close();
}
await b.close();
