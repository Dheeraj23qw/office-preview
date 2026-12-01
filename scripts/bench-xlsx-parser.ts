import fs from 'node:fs';
import { WorkbookParser } from '../src/viewers/xlsx/parser/workbook.ts';
const LIMITS = { maxEntries: 20000, maxEntryBytes: 400 << 20, maxTotalBytes: 800 << 20, maxCellsPerSheet: 6_000_000 };
for (const f of ['xlsx-large-100k-rows.xlsx', 'xlsx-large-300k-rows.xlsx']) {
  const bytes = new Uint8Array(fs.readFileSync(new URL('../samples/generated/' + f, import.meta.url)));
  global.gc?.(); const h0 = process.memoryUsage().heapUsed;
  const t0 = performance.now(); const p = new WorkbookParser(bytes, LIMITS); const info = p.open(); const t1 = performance.now();
  const s = p.parseSheet(0); const t2 = performance.now();
  console.log(f, `open ${(t1-t0).toFixed(0)}ms (${info.sharedStrings.length} shared strings) | sheet ${(t2-t1).toFixed(0)}ms, ${s.cellCount} cells, ${s.rowCount} rows | heapΔ ${((process.memoryUsage().heapUsed-h0)/1e6).toFixed(0)}MB rss ${(process.memoryUsage().rss/1e6).toFixed(0)}MB`);
}
