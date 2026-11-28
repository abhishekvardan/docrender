import { defineConfig, devices } from '@playwright/test';

// Visual regression: every fixture is rendered in real Chromium through demo/harness.html and
// compared with a committed baseline (test/visual/__screenshots__). Baselines are produced with
// `npm run test:visual:update` and reviewed like code.
export default defineConfig({
  testDir: 'test/visual',
  snapshotPathTemplate: '{testDir}/__screenshots__/{arg}{ext}',
  timeout: 90_000,
  fullyParallel: true,
  workers: process.env.CI ? 2 : 4,
  reporter: [['list'], ['html', { open: 'never', outputFolder: 'artifacts/playwright-report' }]],
  expect: { toHaveScreenshot: { maxDiffPixelRatio: 0.01, threshold: 0.2, animations: 'disabled' } },
  use: { ...devices['Desktop Chrome'], viewport: { width: 1100, height: 820 }, deviceScaleFactor: 1, baseURL: 'http://localhost:5288' },
  webServer: { command: 'npx vite --port 5288 --strictPort', url: 'http://localhost:5288/harness.html', reuseExistingServer: true, timeout: 60_000 },
});
