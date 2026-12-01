import fs from 'node:fs';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
const S = '../../samples/generated/';
const f = fs.readFileSync(S + 'xlsx-formatted-multisheet.xlsx');
// --- SheetJS CE
const wb = XLSX.read(f, { cellStyles: true, cellNF: true, cellDates: false });
const ws = wb.Sheets['Summary'];
console.log('SheetJS CE  A1 style:', JSON.stringify(ws.A1.s), '| B3 formatted:', ws.B3.w, '| D11:', ws.D11.w, '| merges:', ws['!merges']?.length, '| B2 border info:', JSON.stringify(ws.B2.s?.border ?? null), '| font info:', JSON.stringify(ws.A1.s?.font ?? null));
// --- ExcelJS
const ex = new ExcelJS.Workbook(); await ex.xlsx.load(f);
const s = ex.getWorksheet('Summary');
const a1 = s.getCell('A1'), b2 = s.getCell('B2');
console.log('ExcelJS     A1 fill:', JSON.stringify(a1.fill), '| font:', JSON.stringify(a1.font), '| B2 border:', JSON.stringify(b2.border), '| B3 numFmt:', s.getCell('B3').numFmt, 'value', s.getCell('B3').value, '| merges:', Object.keys(s._merges).length, '| col F width:', s.getColumn(6).width, '| images on Image sheet:', ex.getWorksheet('Image').getImages().length, '| B8 formula:', JSON.stringify(s.getCell('B8').value));
// --- perf on large files
for (const name of ['xlsx-large-100k-rows.xlsx', 'xlsx-large-300k-rows.xlsx']) {
  const buf = fs.readFileSync(S + name);
  let t = performance.now(); const w1 = XLSX.read(buf, { dense: true }); const tS = performance.now() - t;
  const heapS = process.memoryUsage().heapUsed;
  t = performance.now(); const w2 = new ExcelJS.Workbook(); await w2.xlsx.load(buf); const tE = performance.now() - t;
  console.log(`${name}: SheetJS(dense) ${tS.toFixed(0)}ms | ExcelJS ${tE.toFixed(0)}ms | rows ${w2.worksheets[0].rowCount} | heap after both ${(process.memoryUsage().heapUsed / 1e6).toFixed(0)}MB`);
}
