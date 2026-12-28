// Usage: node tests/years.mjs "path/to/Budget.xlsx"  -  prints yearly report totals as JSON and checks they add up.
import { readFileSync } from 'node:fs';
import { readXlsx } from '../xlsx.js';
import { importSheets, computeAll, monthIds, yearReport, r2 } from '../model.js';
const b = readFileSync(process.argv[2]);
const { db } = importSheets(await readXlsx(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)));
const all = computeAll(db), out = {};
for (const y of new Set(monthIds(db).map(i => i.slice(0, 4)))) {
  const r = yearReport(db, all, monthIds(db).filter(i => i.startsWith(y)));
  const flows = Object.values(r.flow).reduce((a, c) => a + c, 0);
  if (Math.abs(flows - r.net) > .01 || Math.abs(r.open + r.net + r.adjust - r.close) > .01) throw new Error(`${y} does not add up`);
  for (const s in r.items) if (Math.abs(Object.values(r.items[s]).reduce((a, c) => a + c, 0) - r.flow[s]) > .01) throw new Error(`${y} ${s} items do not add up`);
  out[y] = { ...r.flow, close: r.close, adjust: r2(r.adjust), n: r.ids.length };
}
console.log(JSON.stringify(out));
