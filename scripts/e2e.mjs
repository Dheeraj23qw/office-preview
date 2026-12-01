/**
 * End-to-end test + performance run against the production build (vite preview).
 *
 *   npm run build && npm run test:e2e            (all samples)
 *   node scripts/e2e.mjs --only pptx-mixed        (filter by file name)
 *
 * Uses the locally installed Microsoft Edge (or Chrome with --browser chrome) through
 * playwright-core, so no browser download is needed. For every sample it uploads the file
 * through the real <input type=file>, waits for the viewer to report ready/error, records
 * render time and main-thread JS heap (CDP), exercises navigation, checks that no script
 * from the document ran, and saves a screenshot.
 */
import { chromium } from 'playwright-core';
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';

const root = path.resolve(import.meta.dirname, '..');
const args = process.argv.slice(2);
const only = args.includes('--only') ? args[args.indexOf('--only') + 1] : null;
const channel = args.includes('--browser') ? args[args.indexOf('--browser') + 1] : 'msedge';
const outDir = path.join(root, 'docs', 'test-results');
const shotDir = path.join(outDir, 'screenshots');
fs.mkdirSync(shotDir, { recursive: true });

const URL_BASE = 'http://localhost:4173/';

/** Expected outcome per invalid sample (error code shown in the error panel). */
const EXPECT_ERROR = {
  'truncated.docx': 'CORRUPTED_ARCHIVE',
  'random-bytes.xlsx': 'NOT_A_ZIP',
  'plain-text-renamed.pptx': 'NOT_A_ZIP',
  'empty.docx': 'EMPTY_FILE',
  'docx-renamed-as.xlsx': 'TYPE_MISMATCH',
  'legacy-or-encrypted.docx': 'ENCRYPTED_OR_LEGACY',
  'notes.txt': 'UNSUPPORTED_TYPE',
  'manual.pdf': 'UNSUPPORTED_TYPE',
  'missing-main-part.docx': 'MISSING_MAIN_PART',
  'zip-bomb.xlsx': 'ARCHIVE_LIMIT',
  'malformed-xml.xlsx': null, // must not crash; may render partially or show an error
  'clusterfuzz-testcase-minimized-POIXWPFFuzzer-5564805011079168.docx': null,
  'clusterfuzz-testcase-minimized-POIXSSFFuzzer-5089447305609216.xlsx': null,
  'crash-9bf3cd4bd6f50a8a9339d363c2c7af14b536865c.xlsx': null,
  'clusterfuzz-testcase-minimized-POIXSLFFuzzer-4838644450394112.pptx': null,
  'deep-table-cell.docx': null, // 5,000 nested tables overflow docx-preview call stack; must fail gracefully
};

const EXPECT_WARNINGS = {
  'docx-with-vba-part.docx': ['MACROS_PRESENT'],
};

const FORBID_WARNINGS = {
  'pptx-mixed-content.pptx': ['EMBEDDED_OBJECTS'],
  'bar-chart.pptx': ['EMBEDDED_OBJECTS'],
  'pie-chart.pptx': ['EMBEDDED_OBJECTS'],
  'chart-picture-bg.pptx': ['EMBEDDED_OBJECTS'],
  'chartex.docx': ['EMBEDDED_OBJECTS'],
};

function samples() {
  const dirs = ['samples/generated', 'samples/real-world', 'samples/invalid'];
  return dirs.flatMap((d) => fs.readdirSync(path.join(root, d)).map((f) => ({ group: d.split('/')[1], file: path.join(root, d, f), name: f })))
    .filter((s) => !only || s.name.includes(only));
}

async function startPreview() {
  try {
    const r = await fetch(URL_BASE);
    if (r.ok) return null; // already running
  } catch { /* start it */ }
  const proc = spawn(process.platform === 'win32' ? 'npx.cmd' : 'npx', ['vite', 'preview'], { cwd: root, shell: process.platform === 'win32', stdio: 'ignore' });
  for (let i = 0; i < 60; i++) {
    await new Promise((r) => setTimeout(r, 500));
    try { if ((await fetch(URL_BASE)).ok) return proc; } catch { /* retry */ }
  }
  throw new Error('vite preview did not start');
}

const server = await startPreview();
const browser = await chromium.launch({ channel, args: ['--js-flags=--expose-gc'] });
const results = [];

for (const s of samples()) {
  const context = await browser.newContext({ viewport: { width: 1440, height: 900 } });
  const page = await context.newPage();
  const cdp = await context.newCDPSession(page);
  await cdp.send('Performance.enable');
  const pageErrors = [];
  const dialogs = [];
  const externalRequests = [];
  page.on('pageerror', (e) => pageErrors.push(e.message));
  page.on('dialog', (d) => { dialogs.push(d.message()); void d.dismiss(); });
  page.on('request', (r) => { if (!r.url().startsWith(URL_BASE) && !r.url().startsWith('blob:') && !r.url().startsWith('data:')) externalRequests.push(r.url()); });

  await page.goto(URL_BASE);
  await page.waitForSelector('[data-testid=file-input]', { state: 'attached' });
  const heapBefore = (await cdp.send('Performance.getMetrics')).metrics.find((m) => m.name === 'JSHeapUsedSize').value;
  const t0 = Date.now();
  await page.setInputFiles('[data-testid=file-input]', s.file);
  let metrics = null;
  try {
    await page.waitForFunction(() => window.__previewMetrics && (window.__previewMetrics.status === 'ready' || window.__previewMetrics.status === 'error'), null, { timeout: 120_000 });
    metrics = await page.evaluate(() => window.__previewMetrics);
  } catch {
    metrics = { status: 'timeout' };
  }
  const wallMs = Date.now() - t0;
  await page.waitForTimeout(400); // let late async work (thumbnails, images) settle
  const perf = (await cdp.send('Performance.getMetrics')).metrics;
  const heap = perf.find((m) => m.name === 'JSHeapUsedSize').value;
  const nodes = perf.find((m) => m.name === 'Nodes')?.value;
  const errorCode = await page.locator('[data-testid=error-panel]').getAttribute('data-error-code').catch(() => null);

  // Interaction checks
  const checks = [];
  const pwned = await page.evaluate(() => Boolean(window.__pwned));
  if (metrics.status === 'ready') {
    if (s.name.endsWith('.pptx')) {
      const counter = page.locator('[data-testid=slide-counter]');
      const before = await counter.textContent();
      if (!/\/ 1$/.test(before)) {
        await page.click('[data-testid=next-slide]');
        await page.waitForTimeout(300);
        const after = await counter.textContent();
        checks.push(`next-slide: ${before.trim()} -> ${after.trim()}`);
      }
      const shapes = await page.locator('[data-testid=slide-stage] svg, [data-testid=slide-stage] img, [data-testid=slide-stage] canvas').count();
      checks.push(`slide visual elements: ${shapes}`);
      if (!/\/ 1$/.test(before)) {
        await page.keyboard.press('End');
        await page.waitForTimeout(300);
        checks.push(`End key -> ${(await counter.textContent()).trim()}`);
        await page.keyboard.press('Home');
        await page.waitForTimeout(300);
      }
      checks.push(`thumbnails: ${await page.locator('.thumb').count()}`);
    } else if (s.name.endsWith('.xlsx')) {
      const tabs = page.locator('.sheet-tab');
      const n = await tabs.count();
      checks.push(`sheet tabs: ${n}`);
      checks.push(`visible cells in DOM: ${await page.locator('.xg-cell').count()}`);
      if (n > 1) {
        const t1 = Date.now();
        await tabs.nth(1).click();
        await page.waitForFunction(() => !document.querySelector('[data-testid=sheet-loading]'), null, { timeout: 60_000 });
        checks.push(`switch to sheet 2: ${Date.now() - t1} ms`);
        await tabs.nth(0).click();
        await page.waitForFunction(() => !document.querySelector('[data-testid=sheet-loading]'), null, { timeout: 60_000 });
      }
      // scroll stress: jump to the bottom of the sheet and back
      const t2 = Date.now();
      await page.evaluate(() => { const el = document.querySelector('[data-testid=sheet-grid]'); el.scrollTop = el.scrollHeight; });
      await page.waitForTimeout(150);
      checks.push(`scroll to end: ${Date.now() - t2 - 150} ms extra, cells in DOM: ${await page.locator('.xg-cell').count()}`);
      await page.evaluate(() => { const el = document.querySelector('[data-testid=sheet-grid]'); el.scrollTop = 0; });
      await page.click('[data-testid=zoom-in]');
      checks.push(`zoom: ${(await page.textContent('[data-testid=zoom-value]')).trim()}`);
      await page.click('[data-testid=zoom-value]');
    } else if (s.name.endsWith('.docx')) {
      checks.push(`page counter: ${(await page.textContent('[data-testid=page-counter]')).trim()}`);
      checks.push(`images: ${await page.locator('.docx-host img').count()}, tables: ${await page.locator('.docx-host table').count()}`);
      await page.click('[data-testid=zoom-in]');
      checks.push(`zoom: ${(await page.textContent('[data-testid=zoom-value]')).trim()}`);
      await page.click('[data-testid=zoom-value]');
      const unsafe = await page.evaluate(() => [...document.querySelectorAll('.docx-host a[href]')].filter((a) => !/^(https?:|mailto:|#)/i.test(a.getAttribute('href'))).length);
      checks.push(`unsafe links left: ${unsafe}`);
      checks.push(`iframes: ${await page.locator('.docx-host iframe').count()}`);
    }
    for (const w of EXPECT_WARNINGS[s.name] ?? []) {
      const present = await page.locator(`[data-testid=warning-${w}]`).count();
      if (!present) checks.push(`MISSING_WARNING:${w}`);
      else checks.push(`warning ${w}: present`);
    }
    for (const w of FORBID_WARNINGS[s.name] ?? []) {
      const present = await page.locator(`[data-testid=warning-${w}]`).count();
      if (present) checks.push(`UNEXPECTED_WARNING:${w}`);
      else checks.push(`warning ${w}: absent`);
    }
  }
  await page.waitForTimeout(250);
  const shot = path.join(shotDir, `${s.group}__${s.name}.png`);
  await page.screenshot({ path: shot });

  // Close and verify cleanup: blob URLs revoked, DOM released.
  let leakCheck = '';
  if (metrics.status === 'ready') {
    await page.click('[data-testid=close-doc]');
    await page.waitForTimeout(300);
    await page.evaluate(() => globalThis.gc?.());
    const after = (await cdp.send('Performance.getMetrics')).metrics;
    leakCheck = `after close: heap ${(after.find((m) => m.name === 'JSHeapUsedSize').value / 1e6).toFixed(1)} MB, nodes ${after.find((m) => m.name === 'Nodes')?.value}`;
  }

  const expected = EXPECT_ERROR[s.name];
  let verdict;
  if (s.group === 'invalid' || expected !== undefined) {
    if (expected) verdict = errorCode === expected ? 'PASS' : `FAIL (expected ${expected}, got ${errorCode ?? metrics.status})`;
    else verdict = metrics.status === 'timeout' || pageErrors.length ? 'FAIL (crash/timeout)' : `PASS (graceful: ${metrics.status}${errorCode ? ' ' + errorCode : ''})`;
  } else {
    verdict = metrics.status === 'ready' ? 'PASS' : `FAIL (${metrics.status}${errorCode ? ' ' + errorCode : ''}: ${metrics.error ?? ''})`;
  }
  if (pwned || dialogs.length) verdict = 'FAIL (script executed from document!)';
  if (externalRequests.length) verdict += ` [external requests: ${externalRequests.length}]`;
  const missingWarn = checks.find((c) => c.startsWith('MISSING_WARNING:') || c.startsWith('UNEXPECTED_WARNING:'));
  if (missingWarn) verdict = `FAIL (${missingWarn})`;

  const row = {
    group: s.group,
    file: s.name,
    sizeKB: Math.round(fs.statSync(s.file).size / 1024),
    status: metrics.status,
    errorCode,
    summary: metrics.summary ?? '',
    validationMs: metrics.validationMs != null ? Math.round(metrics.validationMs) : null,
    renderMs: metrics.renderMs > 0 ? Math.round(metrics.renderMs) : null,
    wallMs,
    heapMB: +(heap / 1e6).toFixed(1),
    heapDeltaMB: +((heap - heapBefore) / 1e6).toFixed(1),
    domNodes: nodes,
    checks,
    leakCheck,
    pageErrors,
    externalRequests,
    scriptExecuted: pwned || dialogs.length > 0,
    verdict,
  };
  results.push(row);
  console.log(`${verdict.startsWith('PASS') ? '✓' : '✗'} ${s.group}/${s.name} | ${row.status}${errorCode ? ' ' + errorCode : ''} | ${row.summary} | render ${row.renderMs ?? '-'} ms | heap ${row.heapMB} MB | ${checks.join('; ')}${pageErrors.length ? ' | pageerrors: ' + pageErrors.join(' / ').slice(0, 200) : ''}`);
  await context.close();
}

await browser.close();
server?.kill();
fs.writeFileSync(path.join(outDir, only ? `results-${only}.json` : 'results.json'), JSON.stringify({ date: new Date().toISOString(), browser: channel, results }, null, 2));
const failed = results.filter((r) => !r.verdict.startsWith('PASS'));
console.log(`\n${results.length - failed.length}/${results.length} passed`);
process.exit(failed.length ? 1 : 0);
