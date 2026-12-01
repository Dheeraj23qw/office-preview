import assert from 'node:assert/strict';
import fs from 'node:fs';
import { stripTypeScriptTypes } from 'node:module';
import path from 'node:path';
import { chromium } from 'playwright-core';

const root = path.resolve(import.meta.dirname, '..');
const src = fs.readFileSync(path.join(root, 'src', 'core', 'sanitize.ts'), 'utf8');
const js = stripTypeScriptTypes(src).replace(/export /g, '');

const browser = await chromium.launch({ channel: 'msedge' });
try {
  const page = await browser.newPage();
  await page.setContent('<!doctype html><html><body><div id="root"></div></body></html>');
  await page.addScriptTag({ content: js });

  const res = await page.evaluate(() => {
    const rootEl = document.getElementById('root');
    rootEl.innerHTML = `
      <style>
        @import url("https://evil.example/leak.css");
        .x { background: url(https://evil.example/bg.png); }
        .ok { background: url(blob:http://localhost/123); }
        .expr { width: expression(alert(1)); }
      </style>
      <iframe srcdoc="<script>window.__pwned=1</script>"></iframe>
      <script>window.__pwned=1</script>
      <img src="blob:http://localhost/ok" srcset="blob:http://localhost/1x 1x, https://evil.example/2x.png 2x" onerror="alert(1)">
      <svg>
        <animate attributeName="href" to="javascript:alert(1)" />
        <set attributeName="onclick" to="alert(1)" />
        <use href="#icon-1" />
      </svg>
      <a id="bad-link" href="javascript:alert(1)">Bad</a>
      <a id="good-link" href="https://example.com">Good</a>
      <div id="inline-style" style="background-image: url('https://evil.example/track.gif')"></div>
    `;
    const removed = sanitizeRenderedDom(rootEl);
    return {
      removed,
      iframes: rootEl.querySelectorAll('iframe').length,
      scripts: rootEl.querySelectorAll('script').length,
      animates: rootEl.querySelectorAll('animate, set').length,
      styleText: rootEl.querySelector('style')?.textContent ?? '',
      imgHasOnerror: rootEl.querySelector('img')?.hasAttribute('onerror'),
      imgHasSrcset: rootEl.querySelector('img')?.hasAttribute('srcset'),
      imgHasSrc: rootEl.querySelector('img')?.hasAttribute('src'),
      svgUseHref: rootEl.querySelector('use')?.getAttribute('href'),
      badLinkHref: rootEl.querySelector('#bad-link')?.getAttribute('href'),
      goodLinkRel: rootEl.querySelector('#good-link')?.getAttribute('rel'),
      inlineStyle: rootEl.querySelector('#inline-style')?.getAttribute('style') ?? '',
    };
  });

  assert.ok(res.removed >= 8, `Expected >= 8 removed items, got ${res.removed}`);
  assert.equal(res.iframes, 0);
  assert.equal(res.scripts, 0);
  assert.equal(res.animates, 0);
  assert.ok(!res.styleText.includes('@import'), 'CSS @import should be stripped');
  assert.ok(!res.styleText.includes('evil.example'), 'External CSS url() should be stripped');
  assert.ok(res.styleText.includes('blob:http://localhost/123'), 'Safe blob: CSS url() should remain');
  assert.ok(!res.styleText.includes('expression('), 'CSS expression() should be stripped');
  assert.equal(res.imgHasOnerror, false);
  assert.equal(res.imgHasSrcset, false, 'Mixed safe+unsafe srcset should be stripped');
  assert.equal(res.imgHasSrc, true, 'Safe blob: src should remain');
  assert.equal(res.svgUseHref, '#icon-1', 'Internal SVG #fragment should remain');
  assert.equal(res.badLinkHref, null, 'javascript: href should be stripped');
  assert.equal(res.goodLinkRel, 'noopener noreferrer nofollow');
  assert.ok(!res.inlineStyle.includes('evil.example'), 'External inline style url() should be stripped');

  console.log('✓ sanitizeRenderedDom browser security tests passed (all assertions green)');
} finally {
  await browser.close();
}
