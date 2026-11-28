// Visual regression + behavioural checks in real Chromium.
import { test, expect, type Page } from '@playwright/test';

interface Result { ok: boolean; adapter?: string; fidelity?: string; pageCount?: number; error?: string; warnings?: string[] }

async function render(page: Page, file: string, extra = ''): Promise<Result> {
  const errors: string[] = [];
  page.on('pageerror', (e) => errors.push(e.message));
  await page.goto(`/harness.html?file=${encodeURIComponent(file)}${extra}`);
  await page.waitForFunction(() => (window as unknown as { __result?: unknown }).__result, null, { timeout: 60_000 });
  const r = await page.evaluate(() => (window as unknown as { __result: Result }).__result);
  expect(errors, `uncaught page errors for ${file}`).toEqual([]);
  return r;
}

// [fixture, expected adapter, expected fidelity, expected page count, extra pages to snapshot]
const MATRIX: [string, string, string, number, number[]][] = [
  ['sample.pdf', 'pdfjs', 'native', 5, [2]],
  ['sample.docx', 'docx-preview', 'high', 2, []],
  ['sample.xlsx', 'docrender-xlsx', 'high', 2, [1]],
  ['sample.xls', 'sheetjs', 'structural', 2, []],
  ['sample.ods', 'sheetjs', 'structural', 2, []],
  ['sample.pptx', 'docrender-pptx', 'high', 4, [1, 2, 3]],
  ['sample.odt', 'docrender-odt', 'high', 3, []],
  ['sample.odp', 'docrender-odp', 'high', 3, [1, 2]],
  ['sample.rtf', 'docrender-rtf', 'high', 2, []],
  ['sample.epub', 'docrender-epub', 'native', 3, []],
  ['sample.doc', 'legacy-doc-text', 'text', 2, []],
  ['sample.ppt', 'legacy-ppt-text', 'text', 3, []],
  ['sample.md', 'markdown-it', 'native', 1, []],
  ['sample.json', 'json-tree', 'native', 1, []],
  ['sample.yaml', 'yaml-tree', 'native', 1, []],
  ['sample.xml', 'xml-tree', 'native', 1, []],
  ['sample.csv', 'csv-grid', 'native', 1, []],
  ['sample.txt', 'text', 'native', 1, []],
  ['sample.html', 'html-sandbox', 'native', 1, []],
  ['sample.svg', 'image', 'native', 1, []],
  ['sample.png', 'image', 'native', 1, []],
];

for (const [file, adapter, fidelity, pages, extra] of MATRIX) {
  test(`${file} renders with ${adapter}`, async ({ page }) => {
    const r = await render(page, file);
    expect(r.ok, r.error).toBe(true);
    expect(r.adapter).toBe(adapter);
    expect(r.fidelity).toBe(fidelity);
    expect(r.pageCount).toBe(pages);
    await expect(page).toHaveScreenshot(`${file}.png`);
    for (const p of extra) {
      await page.evaluate((i) => (window as unknown as { __doc: { goToPage(i: number): Promise<void> } }).__doc.goToPage(i), p);
      await page.waitForTimeout(500);
      await expect(page).toHaveScreenshot(`${file}-p${p + 1}.png`);
    }
  });
}

test('HTML scripts never execute (sandbox + sanitiser)', async ({ page }) => {
  await render(page, 'sample.html');
  const frame = page.frameLocator('iframe.dr-html-frame');
  await expect(frame.locator('h1')).toHaveText('HTML fixture');
  await expect(frame.locator('body')).not.toContainText('SCRIPT RAN');
});

test('Markdown raw HTML is sanitised in a real browser', async ({ page }) => {
  await render(page, 'sample.md');
  expect(await page.locator('.dr-md script').count()).toBe(0);
  expect(await page.locator('.dr-md [onerror]').count()).toBe(0);
  await expect(page.locator('.dr-md table')).toBeVisible();
});

test('PDF virtualises a 300-page document', async ({ page }) => {
  const r = await render(page, 'large-300-pages.pdf');
  expect(r.pageCount).toBe(300);
  const canvases = await page.locator('canvas.dr-pdf-canvas').count();
  expect(canvases).toBeLessThanOrEqual(14);
  await page.evaluate(() => (window as unknown as { __doc: { goToPage(i: number): Promise<void> } }).__doc.goToPage(250));
  await expect(page.locator('[data-page-index="250"] canvas')).toHaveCount(1, { timeout: 15_000 });
  expect(await page.locator('canvas.dr-pdf-canvas').count()).toBeLessThanOrEqual(14);
});

test('200k-line log keeps the DOM small and finds deep matches', async ({ page }) => {
  await render(page, 'large.log');
  expect(await page.locator('.dr-line').count()).toBeLessThan(150);
  const hits = await page.evaluate(async () => { const d = (window as unknown as { __doc: { search(q: string): Promise<{ excerpt: string }[]>; revealHit(h: unknown): void } }).__doc; const h = await d.search('needle-at-150000'); d.revealHit(h[0]); return h.length; });
  expect(hits).toBe(1);
  await expect(page.locator('.dr-row-hit')).toContainText('needle-at-150000');
});

test('XLSX: 50k-row sheet is virtualised and frozen panes stay put', async ({ page }) => {
  await render(page, 'sample.xlsx');
  await page.evaluate(() => (window as unknown as { __doc: { goToPage(i: number): Promise<void> } }).__doc.goToPage(1));
  const grid = page.locator('.dr-sheet-grid');
  await grid.evaluate((g) => { g.scrollTop = 400_000; });
  await page.waitForTimeout(300);
  expect(await page.locator('.dr-cell').count()).toBeLessThan(800);
  await expect(page.locator('.dr-sheet-top .dr-cell').first()).toBeVisible(); // frozen header row
  await expect(page.locator('.dr-sheet-top')).toContainText('Name');
});

test('PPTX presentation mode plays transitions and builds', async ({ page }) => {
  await render(page, 'sample.pptx');
  await page.evaluate(() => (window as unknown as { __doc: { actions: Record<string, { run(): void }> } }).__doc.actions.present.run());
  await expect(page.locator('.dr-show')).toBeVisible();
  await page.keyboard.press('ArrowRight'); // → slide 2 (bullets hidden until clicked)
  await page.waitForTimeout(900);
  const hidden = await page.locator('.dr-show-slide .dr-p[style*="visibility: hidden"]').count();
  expect(hidden).toBe(4);
  await page.keyboard.press('ArrowRight'); // first build
  await page.waitForTimeout(700);
  expect(await page.locator('.dr-show-slide .dr-p[style*="visibility: hidden"]').count()).toBe(3);
  await page.keyboard.press('Escape');
  await expect(page.locator('.dr-show')).toHaveCount(0);
});
