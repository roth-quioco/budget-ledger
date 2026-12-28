// Budget rules, mirroring the workbook. No DOM access here.
export const r2 = n => Math.round((n + Number.EPSILON) * 100) / 100;
const sum = a => r2(a.reduce((t, x) => t + (+x || 0), 0));
export const uid = () => Math.random().toString(36).slice(2, 10);
const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
export const monthName = id => `${MON[+id.slice(5) - 1]} ${id.slice(0, 4)}`;
export const shiftMonth = (id, by) => {
  const n = +id.slice(0, 4) * 12 + +id.slice(5) - 1 + by;
  return `${Math.floor(n / 12)}-${String(n % 12 + 1).padStart(2, '0')}`;
};
export const SECTIONS = ['Income', 'Savings', 'Payables', 'Expenses'];
export const monthIds = db => Object.keys(db.months).sort();

/** Amount of a row before it is posted. Linked rows follow the cash or payables list. */
export function rowAmount(m, row) {
  if (row.link === 'cash') return -sum(m.cash.map(x => x.amount)) || 0;
  if (row.link === 'p0') return sum(m.payThis.map(x => x.a));
  if (row.link === 'p1') return sum(m.payThis.map(x => x.b));
  return row.amount;
}
/** What the row adds to each account. Empty = planned only, not yet posted. */
export function rowPosts(m, row) {
  if (!row.link) return row.posts;
  const v = rowAmount(m, row);
  return v ? { [row.account]: v } : {};
}
export const isPending = (m, row) => !row.link && !!row.amount && !Object.keys(row.posts).length;

/** Opening, closing and pending totals for every month, in order. */
export function computeAll(db) {
  const out = {};
  let prev = {};
  for (const id of monthIds(db)) {
    const m = db.months[id], open = {}, close = {};
    for (const a of m.accounts) {
      open[a] = m.openOverride?.[a] ?? prev[a] ?? 0;
      close[a] = sum([open[a], ...m.rows.map(r => rowPosts(m, r)[a])]);
    }
    const flow = {};
    for (const s of SECTIONS) flow[s] = sum(m.rows.filter(r => r.section === s).flatMap(r => Object.values(rowPosts(m, r))));
    const openTotal = sum(Object.values(open)), closeTotal = sum(Object.values(close));
    out[id] = {
      open, close, openTotal, closeTotal, flow,
      net: r2(closeTotal - openTotal),
      pending: sum(m.rows.filter(r => isPending(m, r)).map(r => r.amount)),
    };
    prev = close;
  }
  return out;
}

export const blankMonth = (accounts, people) => ({
  accounts: [...accounts], openOverride: null, payThis: [], payNext: [], cash: [],
  rows: [
    { id: uid(), section: 'Payables', label: people[0], link: 'p0', account: accounts[0] },
    { id: uid(), section: 'Payables', label: people[1], link: 'p1', account: accounts[0] },
    { id: uid(), section: 'Expenses', label: 'Cash Transactions', link: 'cash', account: accounts[0] },
  ],
});

/** How a row carries into a new month: same amount, blank amount, or not at all. */
export const defaultRepeat = r => /13th|bonus|encash|bond/i.test(r.label) ? 'once' : /credit card/i.test(r.label) ? 'blank' : 'same';

/** New month: nothing is posted yet, and the cash and payables lists start empty. */
export function rollMonth(prev) {
  return {
    accounts: [...prev.accounts], openOverride: null, cash: [], payNext: [],
    payThis: [],
    rows: prev.rows.filter(r => r.link || r.repeat !== 'once').map(r => r.link
      ? { ...r, id: uid() }
      : { ...r, id: uid(), posts: {}, amount: r.repeat === 'blank' ? 0 : r.amount }),
  };
}

const HEAD = { salary: 'Income', savings: 'Savings', payables: 'Payables', expenses: 'Expenses', 'other expenses': 'Expenses' };
const clean = v => typeof v === 'string' ? v.trim().replace(/\s+/g, ' ') : '';
const num = v => typeof v === 'number' ? r2(v) : 0;

const TABLES = ['Payables This Month', 'Payables Next Month', 'Cash Transactions'];
function parseSheet(sheet) {
  const at = (r, c) => sheet.rows.get(r)?.get(c);
  const last = Math.max(...sheet.rows.keys());
  const accounts = [];
  let c = 4;
  for (; c < 20 && clean(at(1, c)) && clean(at(1, c)) !== 'Total'; c++) accounts.push(clean(at(1, c)));
  const totalCol = c;
  let end = 2;
  while (end <= last && clean(at(end, 1)).toUpperCase() !== 'TOTAL') end++;
  if (!accounts.length || end > last) return null;

  const open = {};
  accounts.forEach((a, i) => { open[a] = num(at(2, 4 + i)); });

  // Side tables sit to the right of the Total column.
  let side = 0;
  for (let k = totalCol + 1; k < totalCol + 4; k++) if (clean(at(3, k)) === 'Payables This Month') side = k;
  const table = (title, pick) => {
    const items = [];
    if (!side) return items;
    let r = 3;
    while (r <= last && clean(at(r, side)) !== title) r++;
    // The table ends at the last "Total" before the next table, in case an entry is itself called "Total".
    let stop = 0;
    for (let q = r + 2; q <= last && !TABLES.includes(clean(at(q, side))); q++) if (clean(at(q, side)) === 'Total') stop = q;
    for (r += 2; r < stop; r++) { const x = pick(r); if (x) items.push({ id: uid(), ...x }); }
    return items;
  };
  const pay = r => {
    const a = num(at(r, side + 1)), b = num(at(r, side + 2)), desc = clean(at(r, side));
    return a || b || desc ? { desc, a, b } : null;
  };
  const people = side ? [clean(at(4, side + 1)), clean(at(4, side + 2))] : [];
  const m = {
    accounts, openOverride: null, rows: [],
    payThis: table('Payables This Month', pay),
    payNext: table('Payables Next Month', pay),
    cash: table('Cash Transactions', r => {
      const amount = num(at(r, side + 2)) || num(at(r, side + 1)), desc = clean(at(r, side));
      return amount || desc ? { desc, amount } : null;
    }),
  };

  let section = 'Income', group = '';
  for (let r = 3; r < end; r++) {
    const a = clean(at(r, 1)), b = clean(at(r, 2));
    if (a) {
      const key = a.toLowerCase();
      if (HEAD[key]) { section = HEAD[key]; group = ''; } else group = a;
    } else if (!b) group = '';
    const posts = {};
    accounts.forEach((name, i) => { const v = num(at(r, 4 + i)); if (v) posts[name] = v; });
    const amount = num(at(r, 3)), has = Object.keys(posts).length;
    const label = [group, b].filter(Boolean).join(' ');
    if (!label && !amount && !has) continue;
    const row = { id: uid(), section, label: label || 'No description', amount: amount || sum(Object.values(posts)), posts };
    const link = section === 'Payables' ? (b && ['p0', 'p1'][people.indexOf(b)]) : b.toLowerCase() === 'cash transactions' ? 'cash' : null;
    if (link) {
      // Keep the link only if the sheet's posted figure really equals the list; old sheets sometimes differ.
      const linked = { ...row, link, account: Object.keys(posts)[0] || accounts[0] };
      if (has <= 1 && Math.abs(rowAmount(m, linked) - sum(Object.values(posts))) < 0.005) {
        m.rows.push({ id: row.id, section, label: row.label, link, account: linked.account });
        continue;
      }
    }
    m.rows.push(row);
  }
  const sheetClose = {};
  accounts.forEach((a, i) => { sheetClose[a] = num(at(end, 4 + i)); });
  return { month: m, open, sheetClose, people };
}

/** Turns workbook sheets named like "Dec 2026" into months. `diffs` lists closings that do not match the sheet. */
export function importSheets(sheets) {
  const parsed = [], skipped = [];
  for (const s of sheets) {
    const k = s.name.trim().match(/^([A-Za-z]{3})[a-z]*\s+(\d{4})$/);
    const mi = k ? MON.findIndex(x => x.toLowerCase() === k[1].toLowerCase()) : -1;
    const p = mi >= 0 ? parseSheet(s) : null;
    if (p) parsed.push({ id: `${k[2]}-${String(mi + 1).padStart(2, '0')}`, ...p }); else skipped.push(s.name);
  }
  parsed.sort((a, b) => a.id < b.id ? -1 : 1);
  const people = parsed.at(-1)?.people;
  const db = { v: 1, people: people?.[0] && people[1] ? people : ['Person 1', 'Person 2'], months: {} }, diffs = [];
  const usual = new Map(); // row label -> account it was last posted to
  let prev = null;
  for (const p of parsed) {
    // Balances chain from the previous month; keep the sheet's own opening only where it differs.
    const ov = {};
    for (const a of p.month.accounts) if (Math.abs((prev?.[a] ?? 0) - p.open[a]) >= 0.005) ov[a] = p.open[a];
    if (Object.keys(ov).length) p.month.openOverride = ov;
    db.months[p.id] = p.month;
    for (const r of p.month.rows) {
      if (r.link) continue;
      const k = r.section + r.label, a = Object.keys(r.posts)[0];
      if (a) usual.set(k, a);
      r.account = a || (p.month.accounts.includes(usual.get(k)) ? usual.get(k) : p.month.accounts[0]);
      r.repeat = defaultRepeat(r);
    }
    const close = {};
    for (const a of p.month.accounts) {
      close[a] = sum([p.open[a], ...p.month.rows.map(r => rowPosts(p.month, r)[a])]);
      if (Math.abs(close[a] - p.sheetClose[a]) >= 0.005) diffs.push({ id: p.id, account: a, sheet: p.sheetClose[a], app: close[a] });
    }
    prev = close;
  }
  return { db, diffs, skipped };
}

/** "Allowance 1-15" and "Allowance 16-31" are one item over a year; so are both halves of a salary. */
export const itemName = label => label.replace(/ (1-15|16-31|15th|30th|1st half|2nd half)$/i, '');

/** Totals for a set of months (ids in order). `all` comes from computeAll. */
export function yearReport(db, all, ids) {
  const items = {}, flow = {};
  for (const s of SECTIONS) { items[s] = {}; flow[s] = sum(ids.map(i => all[i].flow[s])); }
  for (const id of ids) for (const r of db.months[id].rows) {
    const v = sum(Object.values(rowPosts(db.months[id], r))), k = itemName(r.label);
    if (v) items[r.section][k] = r2((items[r.section][k] || 0) + v);
  }
  const open = all[ids[0]].openTotal, close = all[ids.at(-1)].closeTotal, net = sum(ids.map(i => all[i].net));
  return {
    ids, items, flow, open, close, net,
    adjust: r2(close - open - net), // accounts added or opening balances corrected during the period
    accounts: { ...all[ids.at(-1)].close },
    rate: flow.Income > 0 ? net / flow.Income * 100 : null,
  };
}

/** A budget holding only the given year. Its first month keeps the balances carried in from the year before. */
export const onlyYear = (db, year) => onlyMonths(db, i => i.startsWith(year));
/** Everything from one month onwards. */
export const fromMonth = (db, start) => onlyMonths(db, i => i >= start);
function onlyMonths(db, keep) {
  const ids = monthIds(db).filter(keep), all = computeAll(db);
  const out = structuredClone({ ...db, months: Object.fromEntries(ids.map(i => [i, db.months[i]])) });
  if (ids.length) out.months[ids[0]].openOverride = { ...all[ids[0]].open };
  return out;
}

/** Puts the months of `file` into `db`; months that are not in the file stay as they are. */
export function mergeMonths(db, file) {
  const out = structuredClone({ ...db, people: file.people, months: { ...db.months, ...file.months } });
  for (const m of Object.values(out.months)) for (const r of m.rows) { if (r.link === 'p0') r.label = file.people[0]; if (r.link === 'p1') r.label = file.people[1]; }
  // Where a month opens exactly at the previous closing, link it again so later edits carry through.
  const all = computeAll(out), ids = monthIds(out);
  ids.forEach((id, i) => {
    const m = out.months[id], prev = all[ids[i - 1]]?.close;
    if (!prev || !m.openOverride) return;
    for (const a of Object.keys(m.openOverride)) if (Math.abs((prev[a] ?? 0) - m.openOverride[a]) < 0.005) delete m.openOverride[a];
    if (!Object.keys(m.openOverride).length) m.openOverride = null;
  });
  return out;
}
