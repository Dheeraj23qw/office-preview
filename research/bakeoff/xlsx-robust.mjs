import fs from 'node:fs';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
for (const dir of ['../../samples/generated/', '../../samples/real-world/']) for (const n of fs.readdirSync(dir).filter((x) => x.endsWith('.xlsx') && !x.includes('large'))) {
  const buf = fs.readFileSync(dir + n); let a = 'ok', b = 'ok';
  try { XLSX.read(buf, { cellStyles: true }); } catch (e) { a = 'FAIL ' + e.message.slice(0, 50); }
  try { const w = new ExcelJS.Workbook(); await w.xlsx.load(buf); } catch (e) { b = 'FAIL ' + e.message.slice(0, 60); }
  console.log(n.padEnd(70), '| SheetJS', a.padEnd(10), '| ExcelJS', b);
}
