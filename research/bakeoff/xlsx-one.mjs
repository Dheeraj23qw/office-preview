import fs from 'node:fs';
const [lib, file] = process.argv.slice(2);
const buf = fs.readFileSync(file); const t = performance.now(); let res = 'ok';
try {
  if (lib === 'sheetjs') { const X = await import('xlsx'); X.read(buf, { cellStyles: true }); }
  else { const E = (await import('exceljs')).default; const w = new E.Workbook(); await w.xlsx.load(buf); }
} catch (e) { res = 'FAIL ' + e.message.slice(0, 70); }
console.log(`${lib.padEnd(8)} ${(performance.now() - t).toFixed(0).padStart(6)}ms ${res}`);
