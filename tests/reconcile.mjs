// Usage: node tests/reconcile.mjs "path/to/Budget.xlsx"  -  compares every month's closing balance with the workbook.
import { readFileSync } from 'node:fs';
import { readXlsx } from '../xlsx.js';
import { importSheets, computeAll, monthIds } from '../model.js';
const b = readFileSync(process.argv[2]);
const { db, diffs, skipped } = importSheets(await readXlsx(b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength)));
const all = computeAll(db), ids = monthIds(db);
console.log(ids.length, 'months', ids[0], '-', ids.at(-1), '| skipped', skipped, '| diffs', diffs);
console.log('opening overrides:', ids.filter(i => db.months[i].openOverride).map(i => i + ' ' + JSON.stringify(db.months[i].openOverride) + ' prev ' + JSON.stringify(all[ids[ids.indexOf(i) - 1]]?.close)));
const unl = {}; for (const i of ids) for (const r of db.months[i].rows) if (!r.link && (/^cash transactions$/i.test(r.label) || r.section === 'Payables')) (unl[i] ??= []).push(r.label + ' ' + JSON.stringify(r.posts) + ' amt ' + r.amount);
console.log('unlinked', unl);
for (const i of ['2026-12', '2027-01']) console.log(i, all[i], JSON.stringify(db.months[i].rows.map(r => [r.section, r.label, r.amount, r.posts, r.link])));
const labels = {}; for (const i of ids) for (const r of db.months[i].rows) labels[r.section + '/' + r.label] = (labels[r.section + '/' + r.label] || 0) + 1;
console.log(Object.entries(labels).sort((a, b) => b[1] - a[1]).slice(0, 45).map(x => x.join(' ')).join('; '));
