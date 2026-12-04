import { defineConfig } from '@playwright/test'

/**
 * End-to-end suite over the browser builds (see helpers.ts).
 *
 * Every launch is its own Chromium profile showing one editor page, so tests
 * run in parallel. Build first: `npm run build`; then `npm run test:e2e`.
 * E2E_CHROMIUM names a Chromium binary when the installed Playwright's own
 * browser is not downloaded (`npx playwright install chromium`).
 */
export default defineConfig({
  testDir: '.',
  testMatch: '*.spec.ts',
  outputDir: './test-results',
  timeout: 90_000,
  fullyParallel: true,
  workers: process.env.E2E_WORKERS ? Number(process.env.E2E_WORKERS) : undefined,
  retries: 0,
  // flat, platform-suffix-free names: baselines are Linux-only, and {arg} already names the doc
  snapshotPathTemplate: '{testDir}/visual-baselines/{arg}{ext}',
  expect: { timeout: 15_000 },
  // specs that use Playwright's own browser fixture get the same Chromium as launchShell
  use: process.env.E2E_CHROMIUM
    ? { launchOptions: { executablePath: process.env.E2E_CHROMIUM } }
    : {},
  reporter: [['list'], ['html', { outputFolder: './playwright-report', open: 'never' }]],
})
