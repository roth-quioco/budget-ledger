// Writes the budget as an .xlsx in the same layout as the original workbook: one sheet per month,
// newest first, with live formulas. importSheets() can read the result back.
import { r2, SECTIONS, monthIds, monthName, rowAmount, rowPosts, isPending, computeAll, importSheets } from './model.js';
import { readXlsx } from './xlsx.js';

const te = new TextEncoder();
const xml = s => String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/[<>&"]/g, c => `&#${c.charCodeAt(0)};`);
export const L = n => (n > 26 ? String.fromCharCode(64 + Math.floor((n - 1) / 26)) : '') + String.fromCharCode(65 + (n - 1) % 26);
const HALF = /^(.+) (1-15|16-31)$/;
const HEADING = /^(salary|savings|payables|expenses|other expenses|total)$/i;

/** Collects the distinct cell styles used and writes styles.xml. */
function styleBook() {
  const borders = [''], xfs = [], find = (list, k) => { let i = list.indexOf(k); if (i < 0) i = list.push(k) - 1; return i; };
  const id = (o = '', b = '') => find(xfs, `${o}|${find(borders, b)}`);
  id();
  return {
    id,
    xml() {
      const side = (b, k, n) => b.includes(k) ? `<${n} style="thin"><color rgb="FF000000"/></${n}>` : `<${n}/>`;
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00;(#,##0.00)"/></numFmts><fonts count="2"><font><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="${borders.length}">${borders.map(b => `<border>${side(b, 'L', 'left')}${side(b, 'R', 'right')}${side(b, 'T', 'top')}${side(b, 'B', 'bottom')}<diagonal/></border>`).join('')}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.map(x => {
        const [o, b] = x.split('|');
        return `<xf numFmtId="${o.includes('n') ? 164 : 0}" fontId="${o.includes('b') ? 1 : 0}" fillId="0" borderId="${b}" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1"${/[cr]/.test(o) ? ` applyAlignment="1"><alignment horizontal="${o.includes('c') ? 'center' : 'right'}"/></xf>` : '/>'}`;
      }).join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
    },
  };
}

/** Every cell of a month's sheet: value, style, borders, formula, and which entry it belongs to.
    The Excel file and the on-screen Excel view are both drawn from this. */
export function layout(db, all, id, prevId) {
  const m = db.months[id], c = all[id], n = m.accounts.length, tot = 4 + n, side = tot + 2;
  const cells = new Map(), merges = [];
  // d says what the app should open to change the cell. Style letters: b bold, n number, c centred, r right. Borders: L R T B.
  const put = (row, col, v, o = '', b = '', f, d) => { if (!cells.has(row)) cells.set(row, new Map()); cells.get(row).set(col, { v, o, b, f, d }); };

  /* side tables: payables, cash. The old "next month" list is written only if a month has one, so no record is lost. */
  const box = (row, title, heads, merged) => {
    put(row, side, title, 'bc', 'LTB'); put(row, side + 1, null, '', 'TB'); put(row, side + 2, null, '', 'RTB'); merges.push([row, side, side + 2]);
    heads.forEach((h, i) => put(row + 1, side + i, h, 'bc', 'LRTB'));
    if (merged) merges.push([row + 1, side, side + 1]);
  };
  const payTable = (top, title, key, min) => {
    const list = m[key];
    box(top, title, ['Description', ...db.people]);
    const from = top + 2, end = from + Math.max(min, list.length);
    for (let r = from; r < end; r++) { const x = list[r - from], d = { act: 'payable', key, id: x?.id }; put(r, side, x?.desc || null, '', 'LR', undefined, d); put(r, side + 1, x?.a || null, 'n', 'LR', undefined, d); put(r, side + 2, x?.b || null, 'n', 'LR', undefined, d); }
    put(end, side, 'Total', 'b', 'LRTB');
    ['a', 'b'].forEach((k, i) => { const l = L(side + 1 + i); put(end, side + 1 + i, r2(list.reduce((t, x) => t + x[k], 0)), 'bn', 'LRTB', `SUM(${l}${from}:${l}${end - 1})`); });
    return end;
  };
  const payEnd = payTable(3, 'Payables This Month', 'payThis', 5);
  const cashTop = (m.payNext.length ? payTable(payEnd + 2, 'Payables Next Month', 'payNext', 6) : payEnd) + 2;

  /* ledger */
  const lines = [], line = (a, b, r, add) => lines.push({ a, b, r, add });
  for (const s of SECTIONS) {
    const rows = m.rows.filter(r => r.section === s);
    if (s === 'Savings' && !rows.length) continue;
    if (lines.length) line();
    if (s === 'Savings' || s === 'Payables') {
      rows.forEach((r, i) => line(i ? null : s, r.label, r));
      if (!rows.length) line(s, null, undefined, s === 'Savings' ? s : undefined);
    } else if (s === 'Income') { line('Salary', null, undefined, s); rows.forEach(r => line(null, r.label, r)); }
    else {
      line('Expenses', null, undefined, s);
      let group = null, other = false;
      for (const r of rows) {
        const h = r.label.match(HALF);
        if (r.link || other || HEADING.test(r.label) || /^cash transactions$/i.test(r.label)) {
          if (!other) { line(); line('Other Expenses', null, undefined, s); other = true; }
          line(null, r.label, r);
        } else if (h && !HEADING.test(h[1])) {
          if (h[1] !== group && lines.at(-1).r) line();
          line(h[1] === group ? null : h[1], h[2], r); group = h[1];
        } else { if (lines.at(-1).r) line(); line(r.label, null, r); group = null; }
      }
    }
  }
  const T = Math.max(36, 3 + lines.length + 1, cashTop + 2 + Math.max(12, m.cash.length));
  const last = L(3 + n);
  ['', 'Description', 'Amount', ...m.accounts, 'Total'].forEach((h, i) => put(1, i + 1, h || null, i > 2 ? 'bc' : 'b', 'LRTB', undefined, m.accounts[i - 3] === undefined ? undefined : { act: 'acct', i: i - 3 }));
  put(2, 1, 'Forwarded Balance', '', 'LRTB'); put(2, 2, null, '', 'LRTB'); put(2, 3, null, 'n', 'LRTB');
  m.accounts.forEach((a, i) => {
    const p = prevId && db.months[prevId].accounts.indexOf(a), chained = prevId && p >= 0 && !(m.openOverride && a in m.openOverride);
    put(2, 4 + i, c.open[a], 'bn', 'LRTB', chained ? `'${monthName(prevId)}'!${L(4 + p)}@${prevId}` : undefined, { act: 'acct', i });
  });
  put(2, tot, c.openTotal, 'bn', 'LRTB', `SUM(D2:${last}2)`);
  let amountSum = 0;
  for (let r = 3; r < T; r++) {
    const { a, b, r: x, add } = lines[r - 3] || {}, d = x ? { act: 'row', id: x.id, wait: isPending(m, x) } : add && { act: 'row', section: add }, top = a && !x || r === 3 || HEADING.test(a || '') ? 'LRT' : 'LR';
    put(r, 1, a || null, x && a && !HEADING.test(a) ? 'r' : '', top, undefined, d); put(r, 2, b || null, '', top, undefined, d);
    for (let k = 3; k <= tot; k++) put(r, k, null, 'n', top, undefined, d);
    if (!x) continue;
    const v = rowAmount(m, x) || 0; amountSum += v;
    if (x.link) {
      put(r, 3, v, 'n', top, x.link === 'cash' ? `-${L(side + 2)}${T}` : `${L(side + (x.link === 'p0' ? 1 : 2))}${payEnd}`, d);
      put(r, 4 + m.accounts.indexOf(x.account), v, 'n', top, `C${r}`, d);
    } else {
      put(r, 3, v || null, 'n', top, undefined, d);
      for (const [acc, w] of Object.entries(x.posts)) put(r, 4 + m.accounts.indexOf(acc), w, 'n', top, w === v ? `C${r}` : undefined, d);
    }
  }
  put(T, 1, 'TOTAL', 'b', 'LRTB'); put(T, 2, null, 'b', 'LRTB');
  put(T, 3, r2(amountSum), 'bn', 'LRTB', `SUM(C2:C${T - 1})`);
  m.accounts.forEach((a, i) => put(T, 4 + i, c.close[a], 'bn', 'LRTB', `SUM(${L(4 + i)}2:${L(4 + i)}${T - 1})`));
  put(T, tot, c.closeTotal, 'bn', 'LRTB', `SUM(D${T}:${last}${T})`);

  box(cashTop, 'Cash Transactions', ['Description', null, 'Amount'], true);
  for (let r = cashTop + 2; r < T; r++) {
    const x = m.cash[r - cashTop - 2], d = { act: 'cash', id: x?.id };
    put(r, side, x?.desc || null, '', 'L', undefined, d); put(r, side + 1, null, '', 'R', undefined, d); put(r, side + 2, x?.amount || null, 'n', 'LR', undefined, d); merges.push([r, side, side + 1]);
  }
  put(T, side, 'Total', 'b', 'LTB'); put(T, side + 1, null, 'b', 'TB');
  put(T, side + 2, r2(m.cash.reduce((t, x) => t + x.amount, 0)), 'bn', 'LRTB', `SUM(${L(side + 2)}${cashTop + 2}:${L(side + 2)}${T - 1})`);

  return { T, cells, merges, widths: [22, 24, 13, ...m.accounts.map(() => 14), 15.7, 9.3, 28, 15.7, 16.7] };
}

function sheetXml(db, all, id, prevId, st) {
  const { T, cells, merges, widths } = layout(db, all, id, prevId);
  const cell = (r, k, { v, o, b, f }) => {
    const head = `<c r="${L(k)}${r}" s="${st.id(o, b)}"`;
    if (v == null) return head + '/>';
    if (typeof v === 'string') return `${head} t="inlineStr"><is><t xml:space="preserve">${xml(v)}</t></is></c>`;
    return `${head}>${f ? `<f>${xml(f)}</f>` : ''}<v>${v || 0}</v></c>`;
  };
  const body = [...cells].sort((p, q) => p[0] - q[0]).map(([r, cs]) => `<row r="${r}">${[...cs].sort((p, q) => p[0] - q[0]).map(([k, x]) => cell(r, k, x)).join('')}</row>`).join('');
  return {
    T,
    xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetFormatPr defaultRowHeight="15"/><cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${body}</sheetData><mergeCells count="${merges.length}">${merges.map(([r, a, b]) => `<mergeCell ref="${L(a)}${r}:${L(b)}${r}"/>`).join('')}</mergeCells></worksheet>`,
  };
}

const CRC = Uint32Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
async function zip(files) {
  const parts = [], dir = [];
  let at = 0;
  for (const [name, text] of files) {
    const raw = te.encode(text), nm = te.encode(name);
    let crc = ~0; for (const b of raw) crc = CRC[(crc ^ b) & 255] ^ (crc >>> 8); crc = ~crc >>> 0;
    const data = new Uint8Array(await new Response(new Blob([raw]).stream().pipeThrough(new CompressionStream('deflate-raw'))).arrayBuffer());
    const head = central => {
      const o = central ? 4 : 0, d = new DataView(new ArrayBuffer(central ? 46 : 30));
      d.setUint32(0, central ? 0x02014b50 : 0x04034b50, true); if (central) d.setUint16(4, 20, true);
      const p = central ? 6 : 4;
      d.setUint16(p, 20, true); d.setUint16(p + 4, 8, true); d.setUint16(p + 8, 0x21, true);
      d.setUint32(p + 10, crc, true); d.setUint32(p + 14, data.length, true); d.setUint32(p + 18, raw.length, true); d.setUint16(p + 22, nm.length, true);
      if (o) d.setUint32(42, at, true);
      return new Uint8Array(d.buffer);
    };
    dir.push(head(true), nm); parts.push(head(false), nm, data); at += 30 + nm.length + data.length;
  }
  const size = dir.reduce((t, x) => t + x.length, 0), e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true); e.setUint32(12, size, true); e.setUint32(16, at, true);
  return new Blob([...parts, ...dir, new Uint8Array(e.buffer)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

/** Everything a backup must preserve, as text that can be compared. */
function fingerprint(db) {
  const all = computeAll(db), t = s => String(s || '').trim().replace(/\s+/g, ' ');
  const pay = l => l.map(x => [t(x.desc), x.a, x.b]);
  return JSON.stringify([db.people.map(t), monthIds(db).map(id => {
    const m = db.months[id];
    return [id, m.accounts.map(a => [t(a), all[id].open[a], all[id].close[a]]), pay(m.payThis), pay(m.payNext), m.cash.map(x => [t(x.desc), x.amount]),
      SECTIONS.map(s => m.rows.filter(r => r.section === s).map(r => [t(r.label), rowAmount(m, r) || 0, Object.entries(rowPosts(m, r)).filter(x => x[1]).map(([a, v]) => [t(a), v]).sort()]))];
  })]);
}

/** Builds the workbook, then reads it back and refuses to return a file that lost anything. */
export async function toWorkbook(db) {
  const ids = monthIds(db), all = computeAll(db), st = styleBook(), built = {};
  ids.forEach((id, i) => { built[id] = sheetXml(db, all, id, ids[i - 1], st); });
  // Opening balances point at the previous sheet's TOTAL row, known only once every sheet is laid out.
  const order = [...ids].reverse(), sheets = order.map(id => built[id].xml.replace(/@(\d{4}-\d\d)<\/f>/g, (_, p) => built[p].T + '</f>'));
  const ns = 'http://schemas.openxmlformats.org', X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const blob = await zip([
    ['[Content_Types].xml', `${X}<Types xmlns="${ns}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${order.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`],
    ['_rels/.rels', `${X}<Relationships xmlns="${ns}/package/2006/relationships"><Relationship Id="rId1" Type="${ns}/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`],
    ['xl/workbook.xml', `${X}<workbook xmlns="${ns}/spreadsheetml/2006/main" xmlns:r="${ns}/officeDocument/2006/relationships"><sheets>${order.map((id, i) => `<sheet name="${monthName(id)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`],
    ['xl/_rels/workbook.xml.rels', `${X}<Relationships xmlns="${ns}/package/2006/relationships">${order.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${ns}/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${order.length + 1}" Type="${ns}/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`],
    ['xl/styles.xml', st.xml()],
    ...sheets.map((x, i) => [`xl/worksheets/sheet${i + 1}.xml`, x]),
  ]);
  const back = importSheets(await readXlsx(await blob.arrayBuffer()));
  if (back.diffs.length || fingerprint(back.db) !== fingerprint(db)) throw new Error('the Excel file did not match the app when checked');
  return blob;
}
