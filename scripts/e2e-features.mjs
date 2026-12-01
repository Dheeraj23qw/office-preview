/**
 * Extended E2E feature, interaction, responsive mobile, tab, and history tests.
 * Runs against `vite preview` in Microsoft Edge.
 */
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { chromium } from 'playwright-core';

const root = path.resolve(import.meta.dirname, '..');
const shotDir = path.join(root, 'docs', 'test-results', 'screenshots');
fs.mkdirSync(shotDir, { recursive: true });

const URL_BASE = 'http://localhost:4173/';

async function startPreview() {
  try {
    if ((await fetch(URL_BASE)).ok) return null;
  } catch { /* start it */ }
  const proc = spawn(process.platform === 'win32' ? 'npx.cmd' : 'npx', ['vite', 'preview'], {
    cwd: root,
    shell: process.platform === 'win32',
    stdio: 'ignore',
  });
  for (let i = 0; i < 60; i++) {
    await new Promise((r) => setTimeout(r, 500));
    try { if ((await fetch(URL_BASE)).ok) return proc; } catch { /* retry */ }
  }
  throw new Error('vite preview did not start');
}

const server = await startPreview();
const browser = await chromium.launch({ channel: 'msedge' });

try {
  // 1. Frozen columns, DOCX page nav + fit-width, PPTX zoom + fit + toggle-thumbs
  {
    const context = await browser.newContext({ viewport: { width: 1440, height: 900 } });
    const page = await context.newPage();
    await page.goto(URL_BASE);

    // DOCX multi-page nav & fit-width
    await page.setInputFiles('[data-testid=file-input]', path.join(root, 'samples/generated/demo-business-multipage.docx'));
    await page.waitForSelector('[data-testid=docx-viewer]');
    await page.waitForFunction(() => window.__previewMetrics?.status === 'ready');
    assert.match((await page.textContent('[data-testid=page-counter]')).trim(), /^Page 1 \/ 4$/);
    await page.click('[data-testid=next-page]');
    await page.waitForTimeout(250);
    assert.match((await page.textContent('[data-testid=page-counter]')).trim(), /^Page 2 \/ 4$/);
    await page.click('[data-testid=prev-page]');
    await page.waitForTimeout(250);
    await page.click('[data-testid=fit-width]');
    const fitZoom = (await page.textContent('[data-testid=zoom-value]')).trim();
    assert.ok(fitZoom.endsWith('%') && fitZoom !== '100%', `Expected fit-width zoom != 100%, got ${fitZoom}`);
    console.log(`✓ DOCX multi-page nav & fit-width (${fitZoom})`);

    // PPTX zoom-in, zoom-out, fit, toggle-thumbs
    await page.setInputFiles('[data-testid=open-another] input[type=file]', path.join(root, 'samples/generated/demo-deck-3slides.pptx'));
    await page.waitForSelector('[data-testid=pptx-viewer]');
    await page.waitForFunction(() => window.__previewMetrics?.status === 'ready');
    const pptxPane = page.locator('.tab-pane:not(.inactive)');
    await pptxPane.locator('[data-testid=zoom-in]').click();
    assert.notEqual((await pptxPane.locator('[data-testid=zoom-value]').textContent()).trim(), 'Fit');
    await pptxPane.locator('[data-testid=zoom-out]').click();
    await pptxPane.locator('[data-testid=fit]').click();
    assert.equal((await pptxPane.locator('[data-testid=zoom-value]').textContent()).trim(), 'Fit');
    assert.equal(await pptxPane.locator('[data-testid=thumbnails]').count(), 1);
    await pptxPane.locator('[data-testid=toggle-thumbs]').click();
    assert.equal(await pptxPane.locator('[data-testid=thumbnails]').count(), 0);
    await pptxPane.locator('[data-testid=toggle-thumbs]').click();
    console.log('✓ PPTX zoom-in/out/fit & toggle-thumbs');

    // XLSX frozen columns (xSplit > 0)
    await page.setInputFiles('[data-testid=open-another] input[type=file]', path.join(root, 'samples/generated/demo-financial-frozen.xlsx'));
    await page.waitForSelector('[data-testid=xlsx-viewer]');
    await page.waitForFunction(() => window.__previewMetrics?.status === 'ready');
    const xlsxPane = page.locator('.tab-pane:not(.inactive)');
    const frozenCells = await xlsxPane.locator('.xg-sticky-left .xg-cell').count();
    const freezeLineV = await xlsxPane.locator('.xg-freeze-line.v').count();
    assert.ok(frozenCells > 0, 'Expected frozen column cells in .xg-sticky-left');
    assert.equal(freezeLineV, 1, 'Expected vertical freeze line');
    console.log(`✓ XLSX frozen columns (${frozenCells} sticky-left cells)`);

    // Chrome-style tabs state preservation & close actions
    const docTabs = page.locator('.doc-tab');
    assert.equal(await docTabs.count(), 3);
    await pptxPane.evaluate(() => {}); // no-op
    await docTabs.nth(1).click(); // back to PPTX
    await page.locator('.tab-pane:not(.inactive) [data-testid=next-slide]').click();
    await page.waitForTimeout(150);
    await docTabs.nth(0).click(); // back to DOCX
    assert.equal((await page.locator('.tab-pane:not(.inactive) [data-testid=zoom-value]').textContent()).trim(), fitZoom);
    await docTabs.nth(1).click(); // back to PPTX -> still Slide 2
    assert.equal((await page.locator('.tab-pane:not(.inactive) [data-testid=slide-counter]').textContent()).trim(), 'Slide 2 / 3');
    await docTabs.nth(0).click({ button: 'right' });
    await page.click('[data-testid=menu-close-others]');
    assert.equal(await docTabs.count(), 1);
    await page.click('[data-testid=close-doc]');
    await page.waitForSelector('[data-testid=history-panel]');
    console.log('✓ Chrome-style tabs state preservation & context menu');

    // History persistence, search, filter, reopen, remove, clear
    await page.reload();
    await page.waitForSelector('[data-testid=history-panel]');
    assert.equal(await page.locator('[data-testid=history-item]').count(), 3);
    await page.fill('[data-testid=history-search]', 'financial');
    assert.equal(await page.locator('[data-testid=history-item]').count(), 1);
    await page.fill('[data-testid=history-search]', '');
    await page.click('[data-testid=history-filter-docx]');
    assert.equal(await page.locator('[data-testid=history-item]').count(), 1);
    await page.click('[data-testid=history-reopen]');
    await page.waitForSelector('[data-testid=docx-viewer]');
    await page.click('[data-testid=close-doc]');
    await page.waitForSelector('[data-testid=history-panel]');
    await page.click('[data-testid=history-clear]');
    await page.waitForFunction(() => !document.querySelector('[data-testid=history-panel]'));
    console.log('✓ IndexedDB history search, filter, reopen, clear');

    // MACRO_FORMAT (.xlsm) rejection in browser UI
    await page.setInputFiles('[data-testid=file-input]', {
      name: 'macro-test.xlsm',
      mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12',
      buffer: Buffer.from('PK\x03\x04'),
    });
    await page.waitForSelector('[data-testid=error-panel]');
    assert.equal(await page.getAttribute('[data-testid=error-panel]', 'data-error-code'), 'MACRO_FORMAT');
    await page.click('[data-testid=try-another]');
    console.log('✓ Browser UI MACRO_FORMAT rejection');

    await context.close();
  }

  // 1b. RENDER_TIMEOUT (90s) test via stalled lazy viewer chunk + Playwright clock
  {
    const context = await browser.newContext({ viewport: { width: 1440, height: 900 } });
    const page = await context.newPage();
    await page.clock.install();
    await page.route('**/assets/DocxViewer-*.js', () => { /* intentionally stall to trigger 90s render timeout */ });
    await page.goto(URL_BASE);
    await page.setInputFiles('[data-testid=file-input]', path.join(root, 'samples/generated/demo-business-simple.docx'));
    await page.waitForSelector('[data-testid=rendering]');
    await page.clock.fastForward(91_000);
    await page.waitForSelector('[data-testid=error-panel]');
    assert.equal(await page.getAttribute('[data-testid=error-panel]', 'data-error-code'), 'RENDER_TIMEOUT');
    console.log('✓ Browser UI RENDER_TIMEOUT (90s) handling');
    await context.close();
  }

  // 2. Mobile responsive viewport (375x812) for DOCX, PPTX, XLSX
  {
    const mobileSamples = [
      { kind: 'docx', file: path.join(root, 'samples/generated/demo-business-simple.docx') },
      { kind: 'pptx', file: path.join(root, 'samples/generated/demo-deck-3slides.pptx') },
      { kind: 'xlsx', file: path.join(root, 'samples/generated/demo-financial-frozen.xlsx') },
    ];
    for (const m of mobileSamples) {
      const context = await browser.newContext({ viewport: { width: 375, height: 812 } });
      const page = await context.newPage();
      await page.goto(URL_BASE);
      await page.setInputFiles('[data-testid=file-input]', m.file);
      await page.waitForFunction(() => window.__previewMetrics?.status === 'ready');
      await page.waitForTimeout(300);
      const overflow = await page.evaluate(() => document.documentElement.scrollWidth > window.innerWidth);
      assert.equal(overflow, false, `Mobile horizontal page overflow detected on ${m.kind}`);
      await page.screenshot({ path: path.join(shotDir, `mobile__${m.kind}.png`) });
      await context.close();
    }
    console.log('✓ Mobile responsive (375x812) DOCX, PPTX, XLSX verified & screenshotted');
  }
} finally {
  await browser.close();
  server?.kill();
}
