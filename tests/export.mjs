// Usage: node tests/export.mjs "path/to/Budget.xlsx" out.xlsx  -  import, change a few things, export, verify.
import { readFileSync, writeFileSync } from 'node:fs';
import { readXlsx } from '../xlsx.js';
import { importSheets, monthIds, rollMonth, blankMonth, onlyYear, fromMonth, mergeMonths, computeAll } from '../model.js';
import { toWorkbook } from '../export.js';
const b = readFileSync(process.argv[2]);
const { db } = importSheets(await readXlsx(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)));
writeFileSync(process.argv[3], Buffer.from(await (await toWorkbook(db)).arrayBuffer()));
console.log('workbook round trip ok,', monthIds(db).length, 'months');
const x = structuredClone(db), last = monthIds(x).at(-1), m = x.months[last];
for (let i = 0; i < 20; i++) m.cash.push({ id: 'c' + i, desc: `Item <${i}> & "co"`, amount: i + .25 });
for (let i = 0; i < 9; i++) { m.payThis.push({ id: 'p' + i, desc: '', a: i + 1, b: 0 }); m.payNext.push({ id: 'n' + i, desc: 'Next', a: 0, b: 5 }); }
for (let i = 0; i < 25; i++) m.rows.push({ id: 'r' + i, section: 'Expenses', label: ['Total', 'Savings', 'Gym 16-31', 'Ñandú', 'Water'][i % 5], amount: -i, posts: i % 2 ? { [m.accounts[i % 4]]: -i } : {}, account: m.accounts[0] });
m.rows.push({ id: 't', section: 'Savings', label: 'Transfer', amount: 0, posts: { [m.accounts[0]]: -500, [m.accounts[1]]: 500 } });
x.months['2027-02'] = rollMonth(m);
await toWorkbook(x); console.log('edited budget ok');
const one = { v: 1, people: ['A', 'B'], months: { '2026-12': { ...blankMonth(['Cash'], ['A', 'B']), openOverride: { Cash: -5 } } } };
await toWorkbook(one); console.log('empty budget ok');
const odd = structuredClone(one); odd.months['2026-12'].cash.push({ id: 'q', desc: 'Total', amount: 9 }, { id: 'w', desc: 'After', amount: 1 });
await toWorkbook(odd); console.log('entry named Total ok');
odd.months['2026-12'].cash.push({ id: 'z', desc: 'Payables Next Month', amount: 3 });
let caught = ''; try { await toWorkbook(odd); } catch (e) { caught = e.message; } console.log('unreadable file refused:', caught || 'NO');
// One-year backups: right months, right balances, and restoring one leaves the other years alone.
const same = (p, q) => JSON.stringify(p) === JSON.stringify(q), all = computeAll(db);
for (const y of new Set(monthIds(db).map(i => i.slice(0, 4)))) {
  const part = onlyYear(db, y), c = computeAll(part);
  if (!monthIds(part).every(i => i.startsWith(y) && same(c[i], all[i]))) throw new Error(y + ' differs');
  const back = importSheets(await readXlsx(await (await toWorkbook(part)).arrayBuffer())).db, merged = mergeMonths(db, back);
  if (!same(computeAll(merged), all)) throw new Error(y + ' restore changed balances');
  const f = monthIds(back)[0]; if (y === '2024' && merged.months[f].openOverride) throw new Error('opening not linked again');
}
console.log('one-year backups ok');
// Import from a chosen month: right months, same balances, on its own or merged into the full budget.
for (const start of monthIds(db)) {
  const part = fromMonth(db, start), c = computeAll(part), ids = monthIds(part);
  if (ids[0] !== start || ids.length !== monthIds(db).filter(i => i >= start).length) throw new Error(start + ' has the wrong months');
  if (!ids.every(i => same(c[i], all[i])) || !same(computeAll(mergeMonths(db, part)), all)) throw new Error(start + ' changed balances');
}
console.log('import from any month ok');
