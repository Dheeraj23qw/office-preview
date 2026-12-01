/**
 * XLSX reader correctness + robustness against the sample corpus.
 * Cross-checks every displayed cell value with SheetJS CE (formatted text `w`), which is
 * the reference implementation for values, and checks styles on a known file.
 *
 * Run: npm run test:parser   (needs research/bakeoff deps for the SheetJS reference)
 */
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { WorkbookParser } from '../src/viewers/xlsx/parser/workbook.ts';
import { formatCell } from '../src/viewers/xlsx/format.ts';
import { parseRef } from '../src/viewers/xlsx/parser/sheet.ts';
import { parseStyles } from '../src/viewers/xlsx/parser/styles.ts';
import { ZipReader, ZipError } from '../src/viewers/xlsx/parser/zip.ts';
import { zipSync } from 'fflate';

const root = path.resolve(import.meta.dirname, '..');
const require = createRequire(path.join(root, 'research/bakeoff/package.json'));
const XLSX = require('xlsx');
const LIMITS = { maxEntries: 20000, maxEntryBytes: 400 << 20, maxTotalBytes: 800 << 20, maxCellsPerSheet: 6_000_000 };

const files = ['samples/generated', 'samples/real-world']
  .flatMap((d) => fs.readdirSync(path.join(root, d)).filter((f) => f.endsWith('.xlsx') && !f.includes('large')).map((f) => path.join(root, d, f)));

const isFuzz = (f: string) => /clusterfuzz|crash-/.test(f);

for (const file of files) {
  test(`parse ${path.basename(file)}`, () => {
    const bytes = new Uint8Array(fs.readFileSync(file));
    if (isFuzz(file)) {
      // Malformed fuzz cases must fail with an ordinary Error, never hang or crash the process.
      try {
        const p = new WorkbookParser(bytes, LIMITS);
        const info = p.open();
        info.sheets.forEach((_, i) => p.parseSheet(i));
      } catch (e) {
        assert.ok(e instanceof Error);
      }
      return;
    }
    const p = new WorkbookParser(bytes, LIMITS);
    const info = p.open();
    const ref = XLSX.read(bytes, { cellNF: true, cellDates: false });
    let compared = 0, equal = 0;
    const diffs: string[] = [];
    info.sheets.forEach((meta, si) => {
      const sheet = p.parseSheet(si);
      const ws = ref.Sheets[meta.name];
      if (!ws || meta.kind !== 'worksheet') return;
      for (let r = 0; r < sheet.rowCount; r++) {
        for (let i = sheet.rowPtr[r]; i < sheet.rowPtr[r + 1]; i++) {
          const c = sheet.col[i];
          const addr = XLSX.utils.encode_cell({ r, c });
          const refCell = ws[addr];
          const mine = formatCell(sheet, i, info.styles, info.sharedStrings, info.date1904);
          if (mine.isFormula) continue; // no cached value: SheetJS shows nothing, we show the formula
          const expected = refCell ? String(refCell.w ?? refCell.v ?? '') : '';
          if (!refCell && mine.text === '') continue;
          compared++;
          if (normalize(mine.text) === normalize(expected)) equal++;
          else if (diffs.length < 8) diffs.push(`${meta.name}!${addr}: mine=${JSON.stringify(mine.text)} sheetjs=${JSON.stringify(expected)}`);
        }
      }
    });
    const rate = compared ? equal / compared : 1;
    console.log(`  ${path.basename(file)}: ${equal}/${compared} cells match SheetJS (${(rate * 100).toFixed(1)}%)${diffs.length ? '\n    ' + diffs.join('\n    ') : ''}`);
    assert.ok(rate >= 0.9, `value agreement too low: ${(rate * 100).toFixed(1)}%`);
  });
}

// Excel pads/aligns some formats with spaces (`_)`) and SheetJS/numfmt differ in such
// whitespace and in General-format digit counts; compare on visible characters.
function normalize(s: string) {
  return s.replace(/\s+/g, ' ').trim();
}

test('styles, merges, frozen panes and drawings on the formatted sample', () => {
  const bytes = new Uint8Array(fs.readFileSync(path.join(root, 'samples/generated/xlsx-formatted-multisheet.xlsx')));
  const p = new WorkbookParser(bytes, LIMITS);
  const info = p.open();
  assert.deepEqual(info.sheets.map((s) => s.name), ['Summary', 'Sales Data', 'Chart', 'Image', 'Wide', 'HiddenSheet']);
  assert.equal(info.sheets[5].state, 'hidden');
  assert.equal(info.sheets[1].tabColor, '#2E7D32');
  const s = p.parseSheet(0);
  const cellIdx = (ref: string) => {
    const { row, col } = parseRef(ref)!;
    for (let i = s.rowPtr[row]; i < s.rowPtr[row + 1]; i++) if (s.col[i] === col) return i;
    return -1;
  };
  const a1 = info.styles[s.style[cellIdx('A1')]];
  assert.equal(a1.fill, '#1F4E79');
  assert.equal(a1.color, '#FFFFFF');
  assert.equal(a1.bold, true);
  assert.equal(a1.hAlign, 'center');
  const b2 = info.styles[s.style[cellIdx('B2')]];
  assert.equal(b2.borderTop?.css, '2px solid');
  assert.equal(b2.borderLeft?.css, '1px solid');
  assert.ok(s.merges.some((m) => m.r1 === 0 && m.c1 === 0 && m.r2 === 0 && m.c2 === 5));
  assert.ok(s.merges.some((m) => m.r1 === 9 && m.c1 === 0 && m.r2 === 11 && m.c2 === 1));
  assert.equal(s.frozenRows, 2);
  const d11 = formatCell(s, cellIdx('D11'), info.styles, info.sharedStrings, false);
  assert.equal(d11.text, '-1,234.50');
  assert.equal(d11.color, '#FF0000');
  assert.equal(formatCell(s, cellIdx('B3'), info.styles, info.sharedStrings, false).text, '$1,250,000.50');
  assert.equal(formatCell(s, cellIdx('E3'), info.styles, info.sharedStrings, false).text, '2026-01-15');
  assert.equal(formatCell(s, cellIdx('B8'), info.styles, info.sharedStrings, false).isFormula, true);
  // Injection strings stay plain text
  assert.equal(formatCell(s, cellIdx('D12'), info.styles, info.sharedStrings, false).text, "<script>window.__pwned=true;alert('xlsx')</script>");
  const chart = p.parseSheet(2);
  assert.deepEqual(chart.drawings.map((d) => d.kind), ['chart', 'chart']);
  assert.equal(chart.drawings[0].chartType, 'bar');
  const img = p.parseSheet(3);
  assert.equal(img.drawings[0].kind, 'image');
  assert.equal(img.media[0].mime, 'image/png');
});

test('zip bomb is rejected by the reader limits', () => {
  const bytes = new Uint8Array(fs.readFileSync(path.join(root, 'samples/invalid/zip-bomb.xlsx')));
  assert.throws(() => new WorkbookParser(bytes, { ...LIMITS, maxEntryBytes: 400 << 20 }).open());
});

test('ZipReader enforces limits on ZIP64 fallback and bounds-checks local headers', () => {
  const enc = new TextEncoder();
  const raw = zipSync({ 'xl/workbook.xml': enc.encode('<workbook/>'), 'xl/sheet1.xml': enc.encode('<worksheet/>') });
  // Trigger ZIP64 fallback by setting EOCD entry count to 0xFFFF.
  const zip64 = raw.slice();
  const eocd = zip64.length - 22;
  zip64[eocd + 10] = 0xff;
  zip64[eocd + 11] = 0xff;
  assert.throws(() => new ZipReader(zip64, { maxEntries: 1, maxEntryBytes: 1024, maxTotalBytes: 4096 }), ZipError);
  assert.throws(() => new ZipReader(zip64, { maxEntries: 10, maxEntryBytes: 10, maxTotalBytes: 4096 }), ZipError);

  // Corrupt local header offset out of bounds -> ZipError (not RangeError).
  const badOffset = raw.slice();
  const cdOff = new DataView(badOffset.buffer).getUint32(eocd + 16, true);
  new DataView(badOffset.buffer).setUint32(cdOff + 42, badOffset.length + 100, true);
  const zr = new ZipReader(badOffset, LIMITS);
  assert.throws(() => zr.read('xl/workbook.xml'), ZipError);
});

test('parseStyles ignores prototype keys on border style names', () => {
  const xml =
    '<styleSheet><borders count="1"><border><left style="toString"><color rgb="FF0000"/></left></border></borders>' +
    '<cellXfs count="1"><xf borderId="0"/></cellXfs></styleSheet>';
  const { styles } = parseStyles(xml, ['FFFFFF', '000000']);
  assert.equal(styles[0].borderLeft?.css, '1px solid');
});
