import { chromium } from 'playwright-core';
const cases = [
  ...['aiden0z', 'pptx-preview', 'pptxviewjs'].flatMap((lib) => [
    ['pptx-mixed-content.pptx', 2], ['pptx-mixed-content.pptx', 5], ['SampleShow.pptx', 0], ['bar-chart.pptx', 0], ['SmartArt.pptx', 0], ['table-with-theme.pptx', 0],
  ].map(([file, slide]) => ({ lib, file, slide }))),
  { lib: 'docx-preview', file: 'docx-formatting.docx' }, { lib: 'mammoth', file: 'docx-formatting.docx' },
];
const browser = await chromium.launch({ channel: 'msedge' });
const page = await browser.newPage({ viewport: { width: 1000, height: 700 } });
const errs = [];
page.on('pageerror', (e) => errs.push(e.message));
for (const c of cases) {
  errs.length = 0;
  await page.goto(`http://localhost:5190/?lib=${c.lib}&file=${c.file}&slide=${c.slide ?? 0}`);
  await page.waitForFunction(() => /done|error/.test(document.getElementById('status').textContent), null, { timeout: 30000 }).catch(() => {});
  await page.waitForTimeout(1200);
  const st = await page.textContent('#status');
  const name = `shots/${c.lib}__${c.file.replace(/\W/g, '_')}__${c.slide ?? 0}.png`;
  await page.locator('#out').screenshot({ path: name }).catch((e) => console.log('shot fail', e.message));
  console.log(name, '|', st, errs.length ? '| pageerror: ' + errs.join('; ').slice(0, 160) : '');
}
await browser.close();
