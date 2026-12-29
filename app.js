import { readXlsx } from './xlsx.js';
import { toWorkbook } from './export.js';
import { sheetHtml, select as selectCell, move as moveCell, current as currentCell } from './sheet.js';
import { syncOnce, checkRepo, makeCode, openCode } from './sync.js';
import { r2, uid, monthName, shiftMonth, SECTIONS, monthIds, rowAmount, rowPosts, isPending, computeAll, blankMonth, rollMonth, defaultRepeat, importSheets, itemName, yearReport, onlyYear, fromMonth, mergeMonths } from './model.js';

const KEY = 'budget-ledger', SYNC = KEY + '-sync', $ = s => document.querySelector(s);
const main = $('#main'), dlg = $('#dlg'), toast = $('#toast');
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
const fmt = new Intl.NumberFormat('en-PH', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const peso = n => (n < 0 ? '−' : '') + '₱' + fmt.format(Math.abs(n));
const plus = n => (n > 0 ? '+' : '') + peso(n);
/** Ledger figure: no currency sign, so columns of numbers stay easy to scan. */
const bare = n => n ? (n < 0 ? '−' : '') + fmt.format(Math.abs(n)) : '–';
const tone = n => n > 0 ? 'in' : n ? '' : 'nil';
const ADD = '<svg viewBox="0 0 16 16" aria-hidden="true"><path d="M8 3v10M3 8h10"/></svg>Add';
const today = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`; };

/* ---------- state ---------- */
const syncMeta = () => { try { return JSON.parse(localStorage.getItem(SYNC)); } catch { return null; } };
const load = () => { try { return JSON.parse(localStorage.getItem(KEY)); } catch { return null; } };
let db = load(), all = {}, view = 'month', cur = null, range = 12, asTable = false, report = 'trends', year = null, versus = null, filter = 'all', undo = null, undoMonth = null, toastTimer;

function pickMonth() {
  const ids = monthIds(db);
  if (!ids.includes(cur)) cur = ids.filter(i => i <= today()).at(-1) || ids.at(-1);
}
function say(msg, canUndo) {
  clearTimeout(toastTimer);
  toast.innerHTML = `<span>${esc(msg)}</span>${canUndo ? '<button data-act="undo">Undo</button>' : ''}`;
  toastTimer = setTimeout(() => { toast.textContent = ''; }, 7000);
}
/** Runs a change, saves it, and keeps the previous state for Undo. */
function commit(msg, change) {
  const before = localStorage.getItem(KEY), wasOn = cur;
  change();
  try { localStorage.setItem(KEY, JSON.stringify(db)); }
  catch { db = load(); render(); say('Could not save: this device is out of storage.'); return false; }
  undo = before; undoMonth = wasOn;
  queueSync();
  render();
  say(msg, before !== null);
  return true;
}

/* ---------- views ---------- */
const ICON = {
  month: '<path d="M5 4h14v16H5zM5 9h14M9 13h2M9 16.5h2M14 13h2M14 16.5h2"/>',
  sheet: '<path d="M3 5h18v14H3zM3 10h18M3 14.5h18M9 5v14M15 5v14"/>',
  cash: '<path d="M3 7h18v10H3z"/><circle cx="12" cy="12" r="2.5"/><path d="M6 10v4M18 10v4"/>',
  pay: '<path d="M6 3h12v18l-3-2-3 2-3-2-3 2zM9 8h6M9 12h6"/>',
  trends: '<path d="M4 4v16h16M8 15l4-5 3 3 5-7"/>',
  in: '<path d="M17 7 7 17M8 8v9h9"/>',
  out: '<path d="M7 17 17 7M7 7h10v10"/>',
  net: '<path d="M7 4v16M3.5 7.5 7 4l3.5 3.5M17 20V4M13.5 16.5 17 20l3.5-3.5"/>',
  wait: '<circle cx="12" cy="12" r="8.5"/><path d="M12 7.5V12l3 2"/>',
  bank: '<path d="M4 9.5 12 5l8 4.5zM6 10v7M10 10v7M14 10v7M18 10v7M4 19.5h16"/>',
  save: '<path d="M4 8h16v11H4zM4 8l11-3.5V8M15.5 13.5h1"/>',
  people: '<circle cx="9" cy="9" r="3"/><path d="M3.5 19c.5-3.5 2.5-5 5.5-5s5 1.5 5.5 5M15.5 6.5a3 3 0 0 1 0 5M17 14.5c2 .5 3.2 2 3.5 4.5"/>',
  more: '<path d="M4 7h9M17 7h3M4 17h3M11 17h9"/><circle cx="15" cy="7" r="2"/><circle cx="9" cy="17" r="2"/>',
};
const ic = k => `<span class="ic"><svg viewBox="0 0 24 24" aria-hidden="true">${ICON[k]}</svg></span>`;
const SECTION_ICON = { Income: 'in', Savings: 'save', Payables: 'people', Expenses: 'pay' };
const CHEV = d => `<svg viewBox="0 0 16 16" aria-hidden="true"><path d="${d < 0 ? 'M10 3 5 8l5 5' : 'M6 3l5 5-5 5'}"/></svg>`;
const TABS = [['month', 'Overview'], ['sheet', 'Excel view'], ['cash', 'Cash'], ['pay', 'Payables'], ['trends', 'Reports'], ['more', 'Settings']];

/** The Excel view needs a wide window and a mouse, so phones and tablets never see it. */
const roomy = matchMedia('(min-width: 960px) and (hover: hover) and (pointer: fine)');
const isPC = () => roomy.matches && !isIOS() && !/Android/.test(navigator.userAgent);
roomy.addEventListener('change', () => { if (db && !dlg.open) render(); });

const picker = () => {
  const ids = monthIds(db), i = ids.indexOf(cur);
  return `<div class="picker"><button data-act="step" data-by="-1" aria-label="Previous month" ${i ? '' : 'disabled'}>${CHEV(-1)}</button>
  <select id="monthSel" aria-label="Month">${[...ids].reverse().map(x => `<option value="${x}" ${x === cur ? 'selected' : ''}>${monthName(x)}</option>`).join('')}</select>
  <button data-act="step" data-by="1" aria-label="Next month" ${i < ids.length - 1 ? '' : 'disabled'}>${CHEV(1)}</button></div>`;
};

function ledgerRow(m, r) {
  const all = rowPosts(m, r), posts = Object.entries(all), wait = isPending(m, r);
  const net = posts.length ? r2(posts.reduce((t, [, v]) => t + v, 0)) : rowAmount(m, r);
  const from = r.link === 'cash' ? `Cash list, ${m.cash.length} item${m.cash.length === 1 ? '' : 's'}` : r.link ? 'From payables' : '';
  const sub = wait ? 'Not posted yet'
    : posts.length > 1 ? posts.map(([a, v]) => `${a} ${bare(v)}`).join(', ')
    : [from, posts[0]?.[0]].filter(Boolean).join(', ') || 'No amount yet';
  // On wide screens each account gets its own column, like the workbook.
  const cells = m.accounts.map(a => { const v = wait ? (a === r.account ? r.amount : 0) : all[a] || 0; return `<span class="num cell ${tone(v)}">${bare(v)}</span>`; }).join('');
  return `<div class="row ${wait ? 'wait' : ''}"><button class="open" data-act="row" data-id="${r.id}"><span class="lab">${esc(r.label)}</span><span class="num amt ${tone(net)}">${bare(net)}</span><span class="sub">${esc(sub)}</span>${from || wait ? `<span class="tag">${wait ? 'Not posted yet' : esc(from)}</span>` : ''}${cells}</button>
  ${wait ? `<button class="btn sm post" data-act="post" data-id="${r.id}" aria-label="Post ${esc(r.label)}">Post</button>` : ''}</div>`;
}
/** Small 12-month balance line for the summary. The Trends tab has the readable version. */
function spark() {
  const ids = monthIds(db).filter(i => i <= cur).slice(-12), v = ids.map(i => all[i].closeTotal);
  if (v.length < 3) return '';
  const lo = Math.min(...v), span = Math.max(...v) - lo || 1, pt = (n, i) => [6 + i * 308 / (v.length - 1), 66 - (n - lo) / span * 58];
  const [ex, ey] = pt(v.at(-1), v.length - 1), line = v.map((n, i) => (i ? 'L' : 'M') + pt(n, i).join(' ')).join('');
  return `<div class="spark"><svg viewBox="0 0 320 76" aria-hidden="true"><path class="ar" d="${line}V76H6Z"/><path class="ln" d="${line}"/><circle cx="${ex}" cy="${ey}" r="4.5"/></svg><span>${plus(r2(v.at(-1) - v[0]))} since ${monthName(ids[0])}</span></div>`;
}
/** Money in and out of a month. Transfers between accounts cancel out inside a row, so they count as neither. */
function inOut(id) {
  const m = db.months[id], nets = m.rows.map(r => Object.values(rowPosts(m, r)).reduce((a, b) => a + b, 0));
  const flow = k => r2(nets.filter(n => n * k > 0).reduce((a, b) => a + b, 0));
  return [flow(1), r2(-flow(-1))];
}
/** "↑ 4% from Nov", green when the change is good for the budget. */
function versusLast(now, before, moreIsGood) {
  const id = shiftMonth(cur, -1), name = monthName(id).slice(0, 3);
  // An unfinished month against a full one would look like a big drop.
  if (cur > today() || db.months[cur].rows.some(r => isPending(db.months[cur], r))) return 'Posted so far';
  if (!db.months[id]) return 'First month';
  if (!before) return `None in ${name}`;
  const p = Math.round((now - before) / before * 100);
  if (!p) return `Same as ${name}`;
  return `<span class="chg ${p > 0 === moreIsGood ? 'up' : 'down'}"><svg viewBox="0 0 12 12" role="img" aria-label="${p > 0 ? 'Up' : 'Down'}"><path d="${p > 0 ? 'M6 10.5v-9M2.5 5 6 1.5 9.5 5' : 'M6 1.5v9M2.5 7 6 10.5 9.5 7'}"/></svg>${whole.format(Math.abs(p))}%</span> from ${name}`;
}
const tile = (icon, title, value, note) => `<section class="tile"><header>${ic(icon)}<span>${title}</span></header><div><b class="num">${value}</b><p>${note}</p></div></section>`;
const greeting = () => { const h = new Date().getHours(); return `Good ${h < 12 ? 'morning' : h < 18 ? 'afternoon' : 'evening'}`; };
const cashSheet = m => `<section class="sheet"><header>${ic('cash')}<h2>Cash transactions</h2><button class="btn sm" data-act="cash" aria-label="Add cash transaction">${ADD}</button></header>
  ${m.cash.map(x => `<div class="row"><button class="open" data-act="cash" data-id="${x.id}"><span class="lab">${esc(x.desc || 'No description')}</span><span class="num">${bare(x.amount)}</span></button></div>`).join('') || '<p class="empty">No cash spending this month.</p>'}
  <div class="sum"><span>Total</span><span class="num">${bare(r2(m.cash.reduce((t, x) => t + x.amount, 0)))}</span></div></section>`;
const paySheet = (m, key, title) => {
  const t = k => bare(r2(m[key].reduce((s, x) => s + x[k], 0)));
  return `<section class="sheet"><header>${ic('people')}<h2>${title}</h2><button class="btn sm" data-act="payable" data-key="${key}" aria-label="Add to ${title}">${ADD}</button></header>
  <div class="pay head"><span>Description</span><span>${esc(db.people[0])}</span><span>${esc(db.people[1])}</span></div>
  ${m[key].map(x => `<div class="row"><button class="open pay" data-act="payable" data-key="${key}" data-id="${x.id}"><span class="lab">${esc(x.desc || 'No description')}</span><span class="num">${bare(x.a)}</span><span class="num">${bare(x.b)}</span></button></div>`).join('') || '<p class="empty">Nothing listed.</p>'}
  <div class="sum pay"><span>Total</span><span class="num">${t('a')}</span><span class="num">${t('b')}</span></div></section>`;
};

/** Future months are plans, not results, so reports leave them out. */
const pastIds = () => { const ids = monthIds(db), past = ids.filter(i => i <= today()); return past.length ? past : ids; };
const THEMES = [['light', 'Light'], ['original', 'Original'], ['dark', 'Dark']];
const themePicker = () => `<section class="sheet"><header><h2>Appearance</h2></header><fieldset class="themes" aria-label="Theme">${THEMES.map(([k, t]) => `<label><input type="radio" name="theme" value="${k}" ${k === budgetTheme.get() ? 'checked' : ''}><span class="pv" data-theme="${k}" aria-hidden="true"><span class="pv-side"><i></i><i></i><i></i></span><span class="pv-main"><span class="pv-hero" style="display:block"><i></i><i></i></span><span class="pv-card" style="display:block"><b><i></i><i></i></b><b><i></i><i></i></b><b><i></i><i></i></b></span></span></span><span><svg viewBox="0 0 16 16" aria-hidden="true"><path d="m3 8.5 3.5 3.5L13 5"/></svg>${t}</span></label>`).join('')}</fieldset></section>`;
/* Installing: Android and desktop browsers can offer a button; Apple only allows it from the Share menu. */
let installPrompt = null;
const isIOS = () => /iPhone|iPad|iPod/.test(navigator.userAgent) || (/Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints > 1);
const isInstalled = () => matchMedia('(display-mode: standalone)').matches || navigator.standalone === true;
addEventListener('beforeinstallprompt', e => { e.preventDefault(); installPrompt = e; if (!dlg.open) render(); });
addEventListener('appinstalled', () => { installPrompt = null; if (!dlg.open) render(); say('Budget Ledger is installed'); });
const installSheet = () => {
  const [note, btn] = isInstalled() ? ['Installed. You are using it as an app now.', '']
    : installPrompt ? ['Opens from its own icon, without the browser bars.', 'Install app']
    : isIOS() ? ['Opens from its own icon, without the Safari bars.', 'Show steps']
    : ['Opens from its own icon, without the browser bars.', 'Show steps'];
  return `<section class="sheet"><div class="set"><img class="appicon" src="icons/icon-192.png" alt=""><div><b>${isIOS() ? 'Add to Home Screen' : 'Install as an app'}</b><br><span class="small muted">${note}</span></div>${btn ? `<button class="btn pri" data-act="install">${btn}</button>` : ''}</div></section>`;
};
const reportTop = () => `<header class="top"><h1>Reports</h1><div class="switch" role="group" aria-label="Report">${[['trends', 'Trends'], ['year', 'Yearly']].map(([k, t]) => `<button data-act="report" data-report="${k}" aria-pressed="${k === report}">${t}</button>`).join('')}</div></header>`;

/* Yearly report: whole pesos, because the point is comparison rather than bookkeeping. */
const whole = new Intl.NumberFormat('en-PH', { maximumFractionDigits: 0 });
const w0 = n => { const v = Math.round(n); return v ? (v < 0 ? '−' : '') + whole.format(Math.abs(v)) : '–'; };
const diff = n => (Math.round(n) > 0 ? '+' : '') + w0(n);
const span = ids => ids.length > 1 ? `${monthName(ids[0]).slice(0, 3)} to ${monthName(ids.at(-1))}` : monthName(ids[0]);
function yearData() {
  const past = pastIds(), years = [...new Set(past.map(i => i.slice(0, 4)))].reverse();
  if (!years.includes(year)) year = years[0];
  const others = years.filter(y => y !== year);
  if (versus !== '' && !others.includes(versus)) versus = others.find(y => y < year) || others[0] || '';
  const ids = past.filter(i => i.startsWith(year));
  // An unfinished year is compared with the same months of the other year.
  const vsIds = versus ? past.filter(i => i.startsWith(versus) && ids.some(x => x.slice(5) === i.slice(5))) : [];
  return { years, others, a: yearReport(db, all, ids), b: vsIds.length ? yearReport(db, all, vsIds) : null };
}
function yearView() {
  const { years, others, a, b } = yearData();
  const opts = (list, v) => list.map(y => `<option value="${y}" ${y === v ? 'selected' : ''}>${y}</option>`).join('');
  const head = first => `<thead><tr><th>${first}</th><th>${year}</th>${b ? `<th>${versus}</th><th>Difference</th>` : ''}</tr></thead>`;
  const line = (label, x, y, cls = '') => `<tr class="${cls}"><td>${esc(label)}</td><td class="num">${w0(x)}</td>${b ? `<td class="num">${w0(y)}</td><td class="num">${diff(x - y)}</td>` : ''}</tr>`;
  const table = (title, first, body) => `<section class="sheet"><header><h2>${title}</h2></header><table class="rep">${head(first)}<tbody>${body}</tbody></table></section>`;
  // Expenses are shown as positive amounts in their own table.
  const list = (sec, k) => {
    const x = a.items[sec], y = b?.items[sec] || {};
    return [...new Set([...Object.keys(x), ...Object.keys(y)])].map(n => [n, (x[n] || 0) * k, (y[n] || 0) * k]).sort((p, q) => q[1] - p[1] || q[2] - p[2]);
  };
  const spend = list('Expenses', -1), earn = list('Income', 1);
  const rows = l => l.map(([n, x, y]) => line(n, x, y)).join('');
  const maybe = (label, x, y) => x || y ? line(label, x, y || 0) : '';
  const pct = (x, y) => y ? `${x >= y ? 'up' : 'down'} ${Math.abs((x - y) / Math.abs(y) * 100).toFixed(0)}% from ${versus}` : `none in ${versus}`;
  const figs = [
    ['Net change', plus(a.net), b && `${versus}: ${plus(b.net)}`],
    ['Expenses', peso(-a.flow.Expenses), b && pct(-a.flow.Expenses, -b.flow.Expenses)],
    ['Kept from income', a.rate === null ? '–' : a.rate.toFixed(1) + '%', b && (b.rate === null ? `no income in ${versus}` : `${versus}: ${b.rate.toFixed(1)}%`)],
  ];
  const moved = b ? spend.map(([n, x, y]) => [n, x - y]).sort((p, q) => q[1] - p[1]) : [], up = moved[0], down = moved.at(-1);
  const notes = [up?.[1] >= 1 && `<b>Biggest increase:</b> ${esc(up[0])}, ${diff(up[1])}.`, down?.[1] <= -1 && `<b>Biggest decrease:</b> ${esc(down[0])}, ${diff(down[1])}.`].filter(Boolean).join(' ');
  const accts = [...new Set([...Object.keys(a.accounts), ...Object.keys(b?.accounts || {})])];
  return `${reportTop()}
    <div class="toolbar"><label>Year <select id="yearSel">${opts(years, year)}</select></label>
      ${others.length ? `<label>Compare with <select id="versusSel">${opts(others, versus)}<option value="" ${versus ? '' : 'selected'}>Nothing</option></select></label>` : ''}
      <button class="btn pri" data-act="print">Print or save as PDF</button></div>
    <div class="cover"><h2>Budget report ${year}</h2><p class="muted">${span(a.ids)}${b ? `, compared with ${span(b.ids)}` : ''}. Amounts in the tables are rounded to the nearest peso.</p></div>
    <dl class="figs">${figs.map(([t, v, n]) => `<div><dt>${t}</dt><dd class="num">${v}${n ? `<small>${n}</small>` : ''}</dd></div>`).join('')}</dl>
    <div class="two even">
    ${table('Balance summary', 'Item', line('Opening balance', a.open, b?.open) + line('Income', a.flow.Income, b?.flow.Income) + maybe('Payables paid in', a.flow.Payables, b?.flow.Payables) + maybe('Savings', a.flow.Savings, b?.flow.Savings) + line('Expenses', a.flow.Expenses, b?.flow.Expenses) + line('Net change', a.net, b?.net, 'strong') + maybe('Accounts added or corrected', a.adjust, b?.adjust) + line('Closing balance', a.close, b?.close, 'strong'))}
    ${table('Accounts at the end', 'Account', accts.map(n => line(n, a.accounts[n] || 0, b?.accounts[n] || 0)).join('') + line('Total', a.close, b?.close, 'strong'))}
    </div>
    <section class="sheet"><header><h2>Expenses by month</h2>${b ? `<div class="key"><span><i style="background:var(--s1)"></i>${year}</span><span><i style="background:var(--prev)"></i>${versus}</span></div>` : ''}</header><div class="chart" data-chart="pairs"></div></section>
    ${table('Expenses by item', 'Item', rows(spend) + line('Total expenses', -a.flow.Expenses, b ? -b.flow.Expenses : 0, 'strong')).replace('</header>', `</header>${notes ? `<p class="lead-note">${notes}</p>` : ''}`)}
    <div class="two even">
    ${table('Income by source', 'Source', rows(earn) + line('Total income', a.flow.Income, b?.flow.Income, 'strong'))}
    <section class="sheet"><header><h2>Month by month, ${year}</h2></header><table class="rep"><thead><tr><th>Month</th><th>Income</th><th>Expenses</th><th>Net</th><th>Closing</th></tr></thead><tbody>${a.ids.map(i => `<tr><td>${monthName(i).slice(0, 3)}</td><td class="num">${w0(all[i].flow.Income)}</td><td class="num">${w0(-all[i].flow.Expenses)}</td><td class="num">${w0(all[i].net)}</td><td class="num">${w0(all[i].closeTotal)}</td></tr>`).join('')}</tbody></table></section>
    </div>`;
}

const trendIds = () => {
  const use = pastIds();
  return range ? use.slice(-range) : use;
};

const VIEWS = {
  month() {
    const m = db.months[cur], c = all[cur], isLast = cur === monthIds(db).at(-1);
    const [inn, out] = inOut(cur), last = db.months[shiftMonth(cur, -1)] ? inOut(shiftMonth(cur, -1)) : [0, 0];
    const waiting = m.rows.filter(r => isPending(m, r)).length;
    const colSum = (rows, a) => r2(rows.reduce((t, r) => t + (rowPosts(m, r)[a] || 0), 0));
    const count = s => m.rows.filter(r => r.section === s).length, held = m.accounts.reduce((t, a) => t + Math.max(0, c.close[a]), 0);
    const chips = [['all', 'All'], ...SECTIONS.filter(s => s !== 'Savings' || count(s)).map(s => [s, s, count(s)]), ...(waiting ? [['wait', 'Not posted', waiting]] : [])];
    if (!chips.some(x => x[0] === filter)) filter = 'all';
    return `<header class="top"><div><p class="hi">${greeting()}</p><h1>Overview</h1></div>${picker()}</header>
      <div id="syncNote">${syncNote()}</div>
      <div class="dash"><section class="hero" aria-label="Total balance"><div><p>Total balance</p><div class="total num">${peso(c.closeTotal)}</div></div>${spark()}</section>
      <div class="tiles">${tile('in', 'Money in', bare(inn), versusLast(inn, last[0], true))}${tile('out', 'Money out', bare(out), versusLast(out, last[1], false))}
        ${tile('net', 'Net change', (c.net > 0 ? '+' : '') + bare(c.net), `Opened at <span class="num">${bare(c.openTotal)}</span>`)}
        ${tile('wait', 'Not posted', waiting, waiting ? `<span class="num">${plus(c.pending)}</span> once posted` : 'Everything is posted')}</div></div>
      <h2 class="h">Accounts</h2>
      <section class="accts" aria-label="Accounts">${m.accounts.map(a => {
        const d = r2(c.close[a] - c.open[a]), share = held ? Math.max(0, c.close[a]) / held * 100 : 0;
        return `<div class="acct">${ic('bank')}<span>${esc(a)}</span><b class="num">${bare(c.close[a])}</b><div class="bar" aria-hidden="true"><i style="width:${share}%"></i></div><span class="d num ${tone(d)}">${d ? `${d > 0 ? '+' : ''}${bare(d)}` : 'No change'}</span><small>${share && share < 1 ? 'Under 1' : Math.round(share)}% of total</small></div>`;
      }).join('')}</section>
      <h2 class="h">Entries</h2>
      <div class="chips" role="group" aria-label="Show entries">${chips.map(([k, t, n]) => `<button data-act="filter" data-filter="${k}" aria-pressed="${k === filter}">${n === undefined ? '' : `<span>${n}</span>`}${t}</button>`).join('')}</div>
      <div class="cols"><div class="${m.accounts.length < 5 ? 'grid' : ''}" style="--n:${m.accounts.length}">
      ${SECTIONS.map(s => {
        const only = filter === 'wait', rows = m.rows.filter(r => r.section === s && (!only || isPending(m, r)));
        if ((s === 'Savings' || only) && !rows.length || !['all', 'wait', s].includes(filter)) return '';
        return `<section class="sheet"><header>${ic(SECTION_ICON[s])}<h2>${s}</h2>${s === 'Payables' || only ? '' : `<button class="btn sm" data-act="row" data-section="${s}" aria-label="Add to ${s}">${ADD}</button>`}</header>
        ${rows.length ? `<div class="colhead" aria-hidden="true"><span>Description</span>${m.accounts.map(a => `<span>${esc(a)}</span>`).join('')}</div>` : ''}
        ${rows.map(r => ledgerRow(m, r)).join('') || '<p class="empty">Nothing here yet.</p>'}
        ${only ? '' : `<div class="sum"><span>Total ${s.toLowerCase()}</span><span class="num amt">${bare(c.flow[s])}</span>${m.accounts.map(a => `<span class="num cell">${bare(colSum(rows, a))}</span>`).join('')}</div>`}</section>`;
      }).join('')}
      ${isLast ? `<button class="btn pri" data-act="newmonth">Start ${monthName(shiftMonth(cur, 1))}</button>` : ''}
      </div><div class="wide">${cashSheet(m)}${paySheet(m, 'payThis', 'Payables this month')}</div></div>`;
  },
  sheet: () => `<header class="top"><h1>Excel view</h1><span class="small muted hint">Double-click a cell to edit it</span>${picker()}</header>${sheetHtml(db, all, cur)}`,
  cash: () => `<header class="top"><h1>Cash</h1>${picker()}</header><div class="mid">${cashSheet(db.months[cur])}</div>`,
  pay: () => `<header class="top"><h1>Payables</h1>${picker()}</header><div class="mid">${paySheet(db.months[cur], 'payThis', 'Payables this month')}</div>`,
  trends() {
    if (report === 'year') return yearView();
    const ids = trendIds(), first = all[ids[0]], last = all[ids.at(-1)], tot = {};
    for (const id of ids) for (const r of db.months[id].rows) if (r.section === 'Expenses') {
      const label = itemName(r.label);
      tot[label] = (tot[label] || 0) - Object.values(rowPosts(db.months[id], r)).reduce((a, b) => a + b, 0);
    }
    const top = Object.entries(tot).filter(x => x[1] > 0).sort((a, b) => b[1] - a[1]).slice(0, 10);
    const avg = f => r2(ids.reduce((t, i) => t + f(all[i]), 0) / ids.length);
    const figs = [['Balance change', plus(r2(last.closeTotal - first.openTotal))], ['Average change per month', plus(avg(c => c.net))], ['Average expenses per month', peso(-avg(c => c.flow.Expenses))]];
    const ranges = [[12, 'Last 12 months'], [36, 'Last 3 years'], [0, 'All months']];
    return `${reportTop()}<div class="toolbar"><label>Period <select id="rangeSel">${ranges.map(([v, t]) => `<option value="${v}" ${v === range ? 'selected' : ''}>${t}</option>`).join('')}</select></label>
      <button class="btn" data-act="table">${asTable ? 'Show charts' : 'Show table'}</button></div>
      <dl class="figs">${figs.map(([t, v]) => `<div><dt>${t}</dt><dd class="num">${v}</dd></div>`).join('')}</dl>
      ${asTable
        ? `<section class="sheet"><div class="scroll" tabindex="0"><table><thead><tr><th>Month</th><th>Balance</th><th>Change</th><th>Expenses</th></tr></thead><tbody>${[...ids].reverse().map(i => `<tr><td>${monthName(i)}</td><td class="num">${peso(all[i].closeTotal)}</td><td class="num">${plus(all[i].net)}</td><td class="num">${peso(-all[i].flow.Expenses)}</td></tr>`).join('')}</tbody></table></div></section>`
        : `<div class="two"><section class="sheet"><header><h2>Total balance</h2><span class="small muted">${monthName(ids[0])} to ${monthName(ids.at(-1))}</span></header><div class="chart" data-chart="line"></div></section>
      <section class="sheet"><header><h2>Change per month</h2><div class="key"><span><i style="background:var(--s1)"></i>Up</span><span><i style="background:var(--neg)"></i>Down</span></div></header><div class="chart" data-chart="bars"></div></section></div>`}
      <section class="sheet"><header><h2>Biggest expenses</h2></header>${top.length ? `<ol class="bars">${top.map(([l, v]) => `<li><div><span>${esc(l)}</span><span class="num">${peso(r2(v))}</span></div><i style="width:${v / top[0][1] * 100}%"></i></li>`).join('')}</ol>` : '<p class="empty">No expenses posted yet.</p>'}</section>`;
  },
  more() {
    const m = db.months[cur], c = all[cur], b = localStorage.getItem(KEY + '-backup');
    const item = (title, note, btn) => `<div class="set"><div><b>${title}</b><br><span class="small muted">${note}</span></div>${btn}</div>`;
    return `<header class="top"><h1>Settings</h1></header><div class="narrow">${installSheet()}${syncSheet()}${themePicker()}
    <section class="sheet"><header><h2>Backup</h2></header>
      ${item(`Save a ${backupYear()} backup`, `${syncMeta() ? 'Your budget is on this device and shared through GitHub.' : 'Your budget is stored only on this device.'} ${b ? `Last backup: ${esc(b)}.` : 'No backup yet.'}`, '<button class="btn pri" data-act="backup">Save backup</button>')}
      ${item('Restore a backup', 'Updates the months in the file. Other months stay.', '<button class="btn" data-act="restore">Choose file</button>')}
      ${item('Import from Excel', 'Choose the month and year to start from. Other months stay.', '<button class="btn" data-act="import">Choose file</button>')}
      ${item(`Save ${backupYear()} as Excel`, 'One sheet per month with formulas, laid out like your workbook.', '<button class="btn" data-act="excel">Save Excel file</button>')}
      ${otherMonths().length ? item('Save all years as Excel', `Every month from ${monthName(monthIds(db)[0])} to ${monthName(monthIds(db).at(-1))}. Use this to move to another device.`, '<button class="btn" data-act="excelAll">Save all years</button>') : ''}</section>
    <section class="sheet"><header><h2>Accounts in ${monthName(cur)}</h2><button class="btn sm" data-act="acct" aria-label="Add account">${ADD}</button></header>
      ${m.accounts.map((a, i) => `<div class="row"><button class="open" data-act="acct" data-i="${i}"><span class="lab">${esc(a)}</span><span class="num">${peso(c.close[a])}</span><span class="sub">Opened the month at ${peso(c.open[a])}</span></button></div>`).join('')}</section>
    <section class="sheet"><header><h2>People</h2><button class="btn sm" data-act="people">Edit</button></header><p class="empty">${esc(db.people.join(' and '))}, used in Payables.</p></section>
    <section class="sheet">${item('Erase everything', `Saves a ${backupYear()} Excel backup first, then asks before removing all years from this device.`, '<button class="btn bad" data-act="erase">Erase</button>')}</section>
    <p class="small muted">App version <span id="ver"></span></p></div>`;
  },
};

function render() {
  if (!db) {
    $('#nav').innerHTML = '';
    main.innerHTML = `<div class="start"><img src="icons/icon-192.png" alt=""><h1>Your budget workbook, as an app</h1>
      <p>Choose your Excel file, then the month to start from. If your budget is already shared, enter a setup code from the other device instead.</p>
      <button class="btn pri" data-act="import">Import from Excel</button><button class="btn" data-act="join">Enter a setup code</button><button class="btn" data-act="restore">Restore a backup</button><button class="btn" data-act="fresh">Start empty</button>
      ${isIOS() && !isInstalled() ? '<div class="warn"><p><b>On iPhone or iPad, add the app to your Home Screen first.</b> The Home Screen app keeps its own data, so import your budget or enter your setup code there.</p><button class="btn" data-act="install">Show steps</button></div>' : ''}</div>`;
    return;
  }
  pickMonth();
  all = computeAll(db);
  if (view === 'sheet' && !isPC()) view = 'month';
  const was = $('.xl-grid'), spot = was && [was.scrollLeft, was.scrollTop];
  $('#nav').innerHTML = '<div class="brand"><img src="icons/icon-192.png" alt="">Budget Ledger</div>' + TABS.filter(([k]) => k !== 'sheet' || isPC()).map(([k, t]) => `<button data-act="tab" data-tab="${k}" ${k === view ? 'aria-current="page"' : ''}><svg viewBox="0 0 24 24" aria-hidden="true">${ICON[k]}</svg><span>${t}</span></button>`).join('');
  main.innerHTML = VIEWS[view]();
  document.body.classList.toggle('sheeting', view === 'sheet');
  if (view === 'sheet') {
    selectCell(main);
    if (spot) $('.xl-grid').scrollTo(...spot);
    const tab = $('.xl-tabs [aria-current]'), strip = $('.xl-tabs');
    strip.scrollLeft = tab.offsetLeft - (strip.clientWidth - tab.offsetWidth) / 2;
  }
  main.querySelectorAll('[data-chart]').forEach(drawChart);
  if (view === 'more') globalThis.caches?.keys().then(k => { const v = $('#ver'); if (v) v.textContent = k.filter(x => x.startsWith('budget-v')).at(-1)?.slice(8) || 'not installed'; });
}

/* ---------- charts ---------- */
const compact = n => { const a = Math.abs(n); return (n < 0 ? '−' : '') + (a >= 1e6 ? +(a / 1e6).toFixed(2) + 'M' : a >= 1e3 ? +(a / 1e3).toFixed(1) + 'K' : a); };
function ticks(lo, hi) {
  const raw = (hi - lo || 1) / 4, p = 10 ** Math.floor(Math.log10(raw)), step = [1, 2, 5, 10].find(k => k * p >= raw) * p, out = [];
  let v = Math.floor(lo / step) * step;
  do { out.push(v); v += step; } while (out.at(-1) < hi || out.length < 2);
  return out;
}
/** Crosshair and tooltip, by pointer or arrow keys. */
function hover(el, { n, x, band, L, W, T, bottom, html }) {
  const svg = el.firstChild, hair = svg.querySelector('.hair'), tip = el.querySelector('.tip');
  let at = n - 1;
  const show = i => {
    at = Math.max(0, Math.min(n - 1, i));
    hair.setAttribute('x1', x(at)); hair.setAttribute('x2', x(at)); hair.setAttribute('visibility', 'visible');
    tip.hidden = false; tip.innerHTML = html(at);
    const px = 16 + x(at) * svg.clientWidth / W;
    tip.style.left = Math.max(4, px > el.clientWidth / 2 ? px - tip.offsetWidth - 10 : px + 10) + 'px';
  };
  const hide = () => { tip.hidden = true; hair.setAttribute('visibility', 'hidden'); };
  const move = e => { const b = svg.getBoundingClientRect(); show(Math.floor(((e.clientX - b.left) * W / b.width - L) / band)); };
  hair.setAttribute('y1', T); hair.setAttribute('y2', bottom);
  svg.onpointermove = move; svg.onpointerdown = move; svg.onpointerleave = hide; svg.onblur = hide;
  svg.onfocus = () => show(at);
  svg.onkeydown = e => { const k = { ArrowLeft: -1, ArrowRight: 1 }[e.key]; if (k) { e.preventDefault(); show(at + k); } };
}
const chartHtml = (W, H, label, marks) => `<svg viewBox="0 0 ${W} ${H}" tabindex="0" role="img" aria-label="${label}">${marks}<line class="hair" stroke="var(--ink2)" visibility="hidden"/></svg><div class="tip" hidden></div>`;
/** Column with a rounded data end, growing up or down from the zero line. */
const column = (a, w, y0, yv, fill) => {
  const h = Math.abs(yv - y0), q = Math.min(4, w / 2, h), k = yv <= y0 ? -1 : 1;
  return h < .1 ? '' : `<path d="M${a} ${y0}V${yv - k * q}Q${a} ${yv} ${a + q} ${yv}H${a + w - q}Q${a + w} ${yv} ${a + w} ${yv - k * q}V${y0}Z" fill="var(${fill})"/>`;
};
function drawPairs(el) {
  const { a, b } = yearData(), cost = (y, i) => { const id = `${y}-${a.ids[i].slice(5)}`; return all[id] && y ? -all[id].flow.Expenses : 0; };
  const n = a.ids.length, W = Math.max(260, el.clientWidth - 32), H = 240, L = 52, Rt = 8, T = 12, B = 26;
  const va = a.ids.map((_, i) => cost(year, i)), vb = b ? a.ids.map((_, i) => cost(versus, i)) : [];
  const tk = ticks(Math.min(0, ...va, ...vb), Math.max(0, ...va, ...vb)), lo = tk[0], hi = tk.at(-1);
  const band = (W - L - Rt) / n, x = i => L + band * (i + .5), y = v => T + (hi - v) / (hi - lo) * (H - T - B);
  const w = Math.min(24, band * (b ? .36 : .6));
  const marks = tk.map(v => `<line x1="${L}" x2="${W - Rt}" y1="${y(v)}" y2="${y(v)}" stroke="var(--grid)"/><text x="${L - 8}" y="${y(v) + 4}" text-anchor="end">${compact(v)}</text>`).join('')
    + a.ids.map((id, i) => (b ? column(x(i) - w - 1, w, y(0), y(vb[i]), '--prev') + column(x(i) + 1, w, y(0), y(va[i]), '--s1') : column(x(i) - w / 2, w, y(0), y(va[i]), '--s1'))
      + `<text x="${x(i)}" y="${H - 6}" text-anchor="middle">${monthName(id).slice(0, band < 30 ? 1 : 3)}</text>`).join('');
  el.innerHTML = chartHtml(W, H, `Expenses by month, ${year}${b ? ` and ${versus}` : ''}. Use left and right arrow keys to read values.`, marks);
  hover(el, { n, x, band, L, W, T, bottom: H - B, html: i => `${monthName(a.ids[i]).slice(0, 3)}<b class="num">${peso(r2(va[i]))}</b>${year}${b ? `<b class="num">${peso(r2(vb[i]))}</b>${versus}` : ''}` });
}
function drawChart(el) {
  if (el.dataset.chart === 'pairs') return drawPairs(el);
  const line = el.dataset.chart === 'line', ids = trendIds(), vals = ids.map(i => line ? all[i].closeTotal : all[i].net);
  const W = Math.max(260, el.clientWidth - 32), H = 240, L = 52, R = 24, T = 12, B = 26, n = ids.length;
  const tk = ticks(Math.min(...vals, line ? Infinity : 0), Math.max(...vals, line ? -Infinity : 0)), lo = tk[0], hi = tk.at(-1);
  const band = (W - L - R) / n, x = i => L + band * (i + .5), y = v => T + (hi - v) / (hi - lo) * (H - T - B);
  const every = Math.ceil(n / Math.max(2, Math.floor((W - L) / 72)));
  let s = tk.map(v => `<line x1="${L}" x2="${W - R}" y1="${y(v)}" y2="${y(v)}" stroke="var(--grid)"/><text x="${L - 8}" y="${y(v) + 4}" text-anchor="end">${compact(v)}</text>`).join('');
  s += ids.map((id, i) => (n - 1 - i) % every ? '' : `<text x="${Math.min(x(i), W - 26)}" y="${H - 6}" text-anchor="middle">${monthName(id).replace(' 20', " '")}</text>`).join('');
  if (line) {
    const d = vals.map((v, i) => `${i ? 'L' : 'M'}${x(i)} ${y(v)}`).join('');
    s += `<path d="${d}V${H - B}H${x(0)}Z" fill="var(--s1)" opacity=".1"/><path d="${d}" fill="none" stroke="var(--s1)" stroke-width="2" stroke-linejoin="round" stroke-linecap="round"/>
      <circle cx="${x(n - 1)}" cy="${y(vals[n - 1])}" r="5" fill="var(--s1)" stroke="var(--surface)" stroke-width="2"/>`;
  } else {
    const w = Math.max(1, Math.min(24, band - 2)), y0 = y(0);
    s += vals.map((v, i) => column(x(i) - w / 2, w, y0, y(v), v >= 0 ? '--s1' : '--neg')).join('');
  }
  el.innerHTML = chartHtml(W, H, `${line ? 'Total balance' : 'Change'} by month, ${monthName(ids[0])} to ${monthName(ids.at(-1))}. Use left and right arrow keys to read values, or Show table.`, s);
  hover(el, { n, x, band, L, W, T, bottom: H - B, html: i => `<b class="num">${line ? peso(vals[i]) : plus(vals[i])}</b>${monthName(ids[i])}` });
}
let lastW = innerWidth;
addEventListener('resize', () => { if (innerWidth !== lastW) { lastW = innerWidth; main.querySelectorAll('[data-chart]').forEach(drawChart); } });

/* ---------- dialogs ---------- */
const field = (label, name, value = '', extra = '') => `<label class="f"><span>${esc(label)}</span><input name="${name}" value="${esc(value)}" autocomplete="off" ${extra}></label>`;
const money = (label, name, v) => field(label, name, v ? Math.abs(v) : '', 'inputmode="decimal" placeholder="0.00"');
const select = (label, name, opts, v) => `<label class="f"><span>${esc(label)}</span><select name="${name}">${opts.map(o => { const [k, t] = Array.isArray(o) ? o : [o, o]; return `<option value="${esc(k)}" ${k === v ? 'selected' : ''}>${esc(t)}</option>`; }).join('')}</select></label>`;
const seg = (legend, name, opts, v) => `<fieldset><legend>${legend}</legend><div class="seg">${opts.map(([k, t]) => `<label><input type="radio" name="${name}" value="${k}" ${k === v ? 'checked' : ''}><span>${t}</span></label>`).join('')}</div></fieldset>`;
/** Accepts "1,500.50", "₱1500" and simple sums such as "1200+350". */
function amount(text) {
  const t = String(text).replace(/[₱,\s]/g, '');
  if (!t) return 0;
  if (!/^(\d+\.?\d*|\.\d+)([+-](\d+\.?\d*|\.\d+))*$/.test(t)) throw new Error(`"${text}" is not an amount. Use numbers only, for example 1500.50.`);
  const n = r2(t.match(/[+-]?[\d.]+/g).reduce((s, x) => s + +x, 0));
  if (n < 0) throw new Error('The amount cannot be below zero.');
  return n;
}
function openForm({ title, body, save = 'Save', onSave, onDelete, danger, setup, info }) {
  dlg.innerHTML = `<form novalidate><h2>${esc(title)}</h2>${body}<p class="err" role="alert" hidden></p><div class="acts">${onDelete ? '<button type="button" class="btn bad" data-del>Delete</button>' : ''}
    ${info ? '' : '<button type="button" class="btn" data-close>Cancel</button>'}<button class="btn ${danger ? 'bad' : 'pri'}">${save}</button></div></form>`;
  const form = dlg.firstChild;
  form.onsubmit = e => {
    e.preventDefault();
    const go = form.querySelector('.acts .btn:last-child'), label = go.textContent;
    const failed = x => { const p = form.querySelector('.err'); p.textContent = x.message; p.hidden = false; p.scrollIntoView({ block: 'nearest' }); };
    let r;
    try { r = onSave(Object.fromEntries(new FormData(form))); } catch (x) { return failed(x); }
    if (!r?.then) return dlg.close();
    go.disabled = true; go.textContent = 'Please wait…';
    r.then(() => { if (form.isConnected) dlg.close(); }, failed).finally(() => { go.disabled = false; go.textContent = label; });
  };
  if (!info) form.querySelector('[data-close]').onclick = () => dlg.close();
  if (onDelete) form.querySelector('[data-del]').onclick = () => { dlg.close(); onDelete(); };
  setup?.(form);
  dlg.showModal();
}

const FORMS = {
  row({ id, section }) {
    const m = db.months[cur], r = m.rows.find(x => x.id === id);
    if (r?.link) {
      return openForm({
        title: r.label, body: `<p>${peso(rowAmount(m, r))}, added up from the ${r.link === 'cash' ? 'cash' : 'payables'} list.</p>${select('Account', 'account', m.accounts, r.account)}`,
        onSave: f => commit('Saved', () => { r.account = f.account; }),
      });
    }
    const posts = Object.entries(r?.posts || {}), split = posts.length > 1;
    const v = r ? (posts.length === 1 ? posts[0][1] : r.amount) : 0;
    const dir = v > 0 || (!v && (r?.section || section) === 'Income') ? 'in' : 'out';
    const splitRow = (a, i) => {
      const p = r?.posts?.[a] || 0;
      return `<div class="split"><span>${esc(a)}</span><select name="d${i}" aria-label="${esc(a)} type"><option value="in">In</option><option value="out" ${p < 0 || (!p && dir === 'out') ? 'selected' : ''}>Out</option></select><input name="s${i}" inputmode="decimal" placeholder="0.00" aria-label="${esc(a)} amount" value="${p ? Math.abs(p) : ''}"></div>`;
    };
    openForm({
      title: r ? 'Edit entry' : `Add to ${section}`,
      body: field('Description', 'label', r?.label) +
        seg('Goes to', 'mode', [['one', 'One account'], ['split', 'Several accounts']], split ? 'split' : 'one') +
        `<div data-one>${seg('Type', 'dir', [['in', 'Money in'], ['out', 'Money out']], dir)}${money('Amount', 'amount', v)}
        ${select('Account', 'account', m.accounts, posts[0]?.[0] || r?.account)}${seg('Status', 'status', [['yes', 'Posted'], ['no', 'Not posted yet']], r && !posts.length && r.amount ? 'no' : 'yes')}</div>
        <fieldset data-split><legend>Amount per account</legend>${m.accounts.map(splitRow).join('')}</fieldset>` +
        select('When starting a new month', 'repeat', [['same', 'Repeat with the same amount'], ['blank', 'Repeat with a blank amount'], ['once', 'Do not repeat']], r?.repeat || 'once'),
      setup: form => {
        const sync = () => { const s = form.elements.mode.value === 'split'; form.querySelector('[data-one]').hidden = s; form.querySelector('[data-split]').hidden = !s; };
        form.addEventListener('change', sync); sync();
      },
      onSave: f => {
        const label = f.label.trim();
        if (!label) throw new Error('Enter a description.');
        const next = { label, repeat: f.repeat, posts: {}, account: f.account };
        if (f.mode === 'split') {
          m.accounts.forEach((a, i) => { const n = amount(f['s' + i]); if (n) next.posts[a] = f['d' + i] === 'out' ? -n : n; });
          if (!Object.keys(next.posts).length) throw new Error('Enter an amount for at least one account.');
          next.amount = r2(Object.values(next.posts).reduce((a, b) => a + b, 0));
          next.account = Object.keys(next.posts)[0];
        } else {
          const n = amount(f.amount); next.amount = f.dir === 'out' ? -n || 0 : n;
          if (f.status === 'yes' && n) next.posts[f.account] = next.amount;
        }
        commit(r ? 'Entry saved' : 'Entry added', () => { if (r) Object.assign(r, next); else m.rows.push({ id: uid(), section, ...next }); });
      },
      onDelete: r && (() => commit('Entry deleted', () => { m.rows = m.rows.filter(x => x !== r); })),
    });
  },
  cash({ id }) {
    const m = db.months[cur], x = m.cash.find(y => y.id === id);
    openForm({
      title: x ? 'Edit cash transaction' : 'Add cash transaction', body: field('Description', 'desc', x?.desc) + money('Amount', 'amount', x?.amount),
      onSave: f => {
        const n = { desc: f.desc.trim(), amount: amount(f.amount) };
        if (!n.amount) throw new Error('Enter an amount.');
        commit(x ? 'Cash transaction saved' : 'Cash transaction added', () => x ? Object.assign(x, n) : m.cash.push({ id: uid(), ...n }));
      },
      onDelete: x && (() => commit('Cash transaction deleted', () => { m.cash = m.cash.filter(y => y !== x); })),
    });
  },
  payable({ id, key }) {
    const m = db.months[cur], x = m[key].find(y => y.id === id);
    openForm({
      title: x ? 'Edit payable' : 'Add payable', body: field('Description', 'desc', x?.desc) + money(`${db.people[0]} pays`, 'a', x?.a) + money(`${db.people[1]} pays`, 'b', x?.b),
      onSave: f => {
        const n = { desc: f.desc.trim(), a: amount(f.a), b: amount(f.b) };
        if (!n.a && !n.b) throw new Error('Enter an amount for at least one person.');
        commit(x ? 'Payable saved' : 'Payable added', () => x ? Object.assign(x, n) : m[key].push({ id: uid(), ...n }));
      },
      onDelete: x && (() => commit('Payable deleted', () => { m[key] = m[key].filter(y => y !== x); })),
    });
  },
  acct({ i }) {
    const m = db.months[cur], old = m.accounts[i], open = old ? all[cur].open[old] : 0;
    openForm({
      title: old ? 'Edit account' : 'Add account',
      body: field('Name', 'name', old) + seg('Opening balance is', 'sign', [['pos', 'Positive'], ['neg', 'Negative']], open < 0 ? 'neg' : 'pos') + money(`Opening balance, ${monthName(cur)}`, 'open', open) + '<p class="small muted">Later months follow from this balance.</p>',
      onSave: f => {
        const name = f.name.trim(), bal = amount(f.open) * (f.sign === 'neg' ? -1 : 1) || 0;
        if (!name) throw new Error('Enter an account name.');
        if (name !== old && Object.values(db.months).some(x => x.accounts.includes(name))) throw new Error('An account with that name already exists.');
        commit(old ? 'Account saved' : 'Account added', () => {
          if (!old) for (const id of monthIds(db)) { if (id >= cur) db.months[id].accounts.push(name); }
          else if (name !== old) for (const x of Object.values(db.months)) {
            x.accounts = x.accounts.map(a => a === old ? name : a);
            for (const o of [x.openOverride, ...x.rows.map(r => r.posts)]) if (o && old in o) { o[name] = o[old]; delete o[old]; }
            for (const r of x.rows) if (r.account === old) r.account = name;
          }
          if (bal !== open) (m.openOverride ??= {})[name] = bal;
        });
      },
    });
  },
  people() {
    openForm({
      title: 'People', body: field('First person', 'a', db.people[0]) + field('Second person', 'b', db.people[1]),
      onSave: f => {
        const p = [f.a.trim(), f.b.trim()];
        if (!p[0] || !p[1]) throw new Error('Enter both names.');
        commit('Names saved', () => {
          db.people = p;
          for (const m of Object.values(db.months)) for (const r of m.rows) { if (r.link === 'p0') r.label = p[0]; if (r.link === 'p1') r.label = p[1]; }
        });
      },
    });
  },
  fresh() {
    openForm({
      title: 'Start empty', save: 'Create budget', body: field('First account', 'name', '', 'placeholder="Joint savings"') + money('Balance now', 'bal'),
      onSave: f => {
        const name = f.name.trim(), bal = amount(f.bal);
        if (!name) throw new Error('Enter an account name.');
        const people = ['Person 1', 'Person 2'], m = blankMonth([name], people);
        m.openOverride = { [name]: bal };
        commit('Budget created', () => { db = { v: 1, people, months: { [today()]: m } }; });
      },
    });
  },
  async install() {
    if (installPrompt) {
      const p = installPrompt; installPrompt = null; // a prompt can be used only once
      await p.prompt(); await p.userChoice; render();
      return;
    }
    const share = '<svg class="share" viewBox="0 0 16 16" role="img" aria-label="Share icon"><path d="M8 10V1.5M5 4l3-2.5L11 4M5 7H3.5v7.5h9V7H11"/></svg>';
    const ios = isIOS(), steps = ios ? [
      `Tap <b>Share</b> ${share}. In newer versions of Safari, tap the <b>•••</b> button first.`,
      'Scroll down and tap <b>Add to Home Screen</b>. If it is not there, tap <b>View More</b>.',
      'If you see <b>Open as Web App</b>, keep it on. Then tap <b>Add</b>.',
      'Open <b>Budget</b> from your Home Screen.',
    ] : /Android/.test(navigator.userAgent) ? [
      'Open the browser menu <b>⋮</b>.', 'Tap <b>Add to Home screen</b> or <b>Install app</b>, then confirm.', 'Open <b>Budget</b> from your apps.',
    ] : [
      'In Chrome or Edge, use the install icon at the end of the address bar, or look for <b>Install</b> in the browser menu.', 'In Safari on a Mac, choose <b>File</b>, then <b>Add to Dock</b>.', 'Firefox may not offer this. Use one of the browsers above.',
    ];
    openForm({
      title: ios ? 'Add to Home Screen' : 'Install as an app', save: 'Done', info: true, onSave: () => {},
      body: `<ol class="steps">${steps.map(x => `<li><span>${x}</span></li>`).join('')}</ol>${ios && db ? '<div class="warn"><p><b>Your budget does not move by itself.</b> The Home Screen app keeps its own data. Save all years first, then import that file in the Home Screen app. If your budget is shared, enter a setup code there instead.</p><button type="button" class="btn" data-act="excelAll">Save all years</button></div>' : ''}${ios ? '<p class="small muted">If this page opened inside Messenger or Facebook, open it in Safari first.</p>' : ''}`,
    });
  },
  async erase() {
    // Nothing is erased until the backup file exists and has been read back successfully.
    const name = await saveWorkbook();
    if (!name) return;
    const kept = localStorage.getItem(KEY);
    const y = backupYear(), rest = otherMonths();
    openForm({
      title: 'Excel backup saved', danger: true, save: rest.length ? 'Erase all years' : 'Erase now',
      body: `<p><b>${esc(name)}</b> has your ${y} months, in the same layout as your workbook. Check that it is in your Downloads folder.</p>
        ${rest.length ? `<div class="warn"><p><b>Not in this backup: ${rest.length} months from ${yearList(rest)}.</b> Erasing removes them too, and only a file that has them can bring them back.</p><button type="button" class="btn" data-all>Save all years as well</button></div>` : ''}
        <p>Erasing removes the whole budget from this device and cannot be undone.${syncMeta() ? ' This device will also be disconnected. The shared budget on GitHub and your other devices are not erased.' : ''}</p>`,
      setup: form => {
        const b = form.querySelector('[data-all]');
        if (b) b.onclick = async () => { b.disabled = true; const n = await saveWorkbook(true); b.textContent = n ? `Saved ${n}` : 'Could not save. Try again'; b.disabled = !!n; };
      },
      onSave: () => {
        if (localStorage.getItem(KEY) !== kept) throw new Error('The budget changed after this backup. Cancel, then choose Erase again to save a new one.');
        localStorage.removeItem(SYNC); localStorage.removeItem(KEY); localStorage.removeItem(KEY + '-backup');
        db = undo = cur = null; view = 'month'; render(); say(`Budget erased. Backup: ${name}`);
      },
    });
  },
};

/* ---------- files ---------- */
function download(name, data, type) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(data instanceof Blob ? data : new Blob([data], { type })); a.download = name; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 10000);
}
const stamp = () => `${today()}-${String(new Date().getDate()).padStart(2, '0')}`;
const backedUp = () => localStorage.setItem(KEY + '-backup', stamp());
/** Backups cover the current year; if it has no months yet, the latest year that does. */
const backupYear = () => { const ids = monthIds(db), y = today().slice(0, 4); return ids.some(i => i.startsWith(y)) ? y : ids.at(-1).slice(0, 4); };
const otherMonths = () => monthIds(db).filter(i => !i.startsWith(backupYear()));
/** "2020 to 2025, 2027" */
const yearList = ids => {
  const runs = [];
  for (const y of new Set(ids.map(i => +i.slice(0, 4)))) { const r = runs.at(-1); if (r && r[1] === y - 1) r[1] = y; else runs.push([y, y]); }
  return runs.map(([a, b]) => a === b ? a : `${a} to ${b}`).join(', ');
};
/** Downloads the budget as an Excel workbook. Returns the file name, or null if it could not be made. */
async function saveWorkbook(everything) {
  say('Making the Excel file…');
  try {
    const y = backupYear(), blob = await toWorkbook(everything ? db : onlyYear(db, y));
    const name = `Budget ${everything ? 'all years' : y} backup ${stamp()}.xlsx`;
    download(name, blob); backedUp(); render(); say(`Saved ${name}`);
    dlg.querySelectorAll('[data-act=excelAll]').forEach(b => { b.textContent = `Saved ${name}`; b.disabled = true; });
    return name;
  } catch (x) { say(`No Excel file was saved and nothing was changed: ${x.message}.`); return null; }
}
const MONTHS = new Intl.DateTimeFormat('en', { month: 'long' });
/** Puts imported months in the app. Months that are not in the file stay. */
function putMonths(next, summary) {
  const stay = db && monthIds(db).some(i => !next.months[i]);
  if (commit(summary, () => { db = stay ? mergeMonths(db, next) : next; cur = null; view = 'month'; })) navigator.storage?.persist?.();
}
function confirmReplace(next, summary) {
  const stay = db ? monthIds(db).filter(i => !next.months[i]) : [];
  const go = () => putMonths(next, summary);
  if (!db) return go();
  const what = stay.length ? ` These months will replace the same months in the app. The other ${stay.length} (${yearList(stay)}) stay as they are.` : ' They will replace everything in the app.';
  openForm({ title: 'Update the budget in the app?', save: 'Update', body: `<p>${esc(summary)}.${what}</p>`, onSave: go });
}
/** Excel import: choose the first month to bring in. Its opening balances carry over what came before. */
function importFrom(file, diffs) {
  const ids = monthIds(file), years = [...new Set(ids.map(i => i.slice(0, 4)))], open = computeAll(file);
  const months = y => ids.filter(i => i.startsWith(y)).map(i => [i.slice(5), MONTHS.format(new Date(+y, +i.slice(5) - 1))]);
  const startOf = f => `${f.year}-${f.month}`, count = n => `${n} month${n === 1 ? '' : 's'}`;
  openForm({
    title: 'Import from Excel', save: 'Import',
    body: `<fieldset><legend>Start from</legend><div class="pair">${select('Month', 'month', months(years[0]), ids[0].slice(5))}${select('Year', 'year', years, years[0])}</div></fieldset><div id="impNote" aria-live="polite"></div>`,
    setup: form => {
      const el = form.elements, note = () => {
        const start = startOf({ year: el.year.value, month: el.month.value }), use = ids.filter(i => i >= start), stay = db ? monthIds(db).filter(i => !use.includes(i)) : [], off = diffs.filter(d => d.id >= start);
        form.querySelector('#impNote').innerHTML = `<p><b>${count(use.length)}, ${use.length > 1 ? `${monthName(start)} to ${monthName(use.at(-1))}` : monthName(start)}.</b> ${start === ids[0] ? 'This is everything in the file.' : `${count(ids.length - use.length)} before that will be skipped. ${monthName(start)} opens with ${peso(open[start].openTotal)}, carried over from the earlier months.`}</p>
          ${db ? `<p>${stay.length ? `These replace the same months in the app. The other ${count(stay.length)} already in the app (${yearList(stay)}) stay as they are.` : 'These replace everything in the app.'}</p>` : ''}
          ${off.length ? `<p><b>Closing balances that do not match the sheet: ${off.length}</b><br>${off.slice(0, 5).map(d => esc(`${monthName(d.id)}, ${d.account}: sheet ${peso(d.sheet)}, app ${peso(d.app)}`)).join('<br>')}</p>` : ''}`;
      };
      el.year.onchange = el.month.onchange = e => {
        if (e.target === el.year) {
          const list = months(el.year.value), was = el.month.value;
          el.month.innerHTML = list.map(([k, t]) => `<option value="${k}">${t}</option>`).join('');
          el.month.value = list.some(x => x[0] === was) ? was : list[0][0];
        }
        note();
      };
      note();
    },
    onSave: f => { const next = fromMonth(file, startOf(f)); putMonths(next, `${count(monthIds(next).length)} from Excel`); },
  });
}
$('#xlsx').onchange = async e => {
  const file = e.target.files[0];
  if (!file) return;
  say('Reading the workbook…');
  try {
    const { db: next, diffs } = importSheets(await readXlsx(await file.arrayBuffer()));
    if (!monthIds(next).length) throw new Error('No monthly sheets found. Sheets should be named like "Dec 2026".');
    toast.textContent = '';
    importFrom(next, diffs);
  } catch (x) { say(`Could not import: ${x.message}`); }
  e.target.value = '';
};
/** Rebuilds a backup from known fields only, so a damaged file cannot break the app. */
function checkBackup(d) {
  const bad = () => { throw new Error('This file is not a Budget Ledger backup.'); };
  const N = v => Number.isFinite(v) ? v : 0, S = v => String(v ?? '').slice(0, 300), A = v => Array.isArray(v) ? v : [];
  if (d?.v !== 1 || !d.months || typeof d.months !== 'object') bad();
  const out = { v: 1, people: [S(d.people?.[0]) || 'Person 1', S(d.people?.[1]) || 'Person 2'], months: {} };
  for (const [id, m] of Object.entries(d.months)) {
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(id) || !A(m?.accounts).length) bad();
    const accounts = m.accounts.map(S), only = o => Object.fromEntries(accounts.filter(a => Number.isFinite(o?.[a])).map(a => [a, o[a]]));
    const pay = l => A(l).map(x => ({ id: uid(), desc: S(x.desc), a: N(x.a), b: N(x.b) }));
    out.months[id] = {
      accounts, openOverride: m.openOverride ? only(m.openOverride) : null, payThis: pay(m.payThis), payNext: pay(m.payNext),
      cash: A(m.cash).map(x => ({ id: uid(), desc: S(x.desc), amount: N(x.amount) })),
      rows: A(m.rows).map(r => {
        const b = { id: uid(), section: SECTIONS.includes(r.section) ? r.section : 'Expenses', label: S(r.label), account: accounts.includes(r.account) ? r.account : accounts[0] };
        return ['p0', 'p1', 'cash'].includes(r.link) ? { ...b, link: r.link } : { ...b, amount: N(r.amount), posts: only(r.posts), repeat: ['same', 'blank', 'once'].includes(r.repeat) ? r.repeat : defaultRepeat(b) };
      }),
    };
  }
  if (!Object.keys(out.months).length) bad();
  return out;
}
$('#json').onchange = async e => {
  const file = e.target.files[0];
  if (!file) return;
  try {
    let d; try { d = JSON.parse(await file.text()); } catch { /* reported by checkBackup */ }
    const next = checkBackup(d);
    confirmReplace(next, `${monthIds(next).length} months from the backup`);
  } catch (x) { say(`Could not restore: ${x.message}`); }
  e.target.value = '';
};

/* ---------- shared budget ---------- */
let syncing = null, syncAgain = false, syncTimer, skipped = '', syncState = { s: '' };
const syncText = () => {
  const m = syncMeta();
  return { busy: 'Syncing…', offline: 'Offline. Changes are kept here and sent later.', conflict: 'Waiting for you to choose which version to keep.', empty: 'The shared budget is still empty. It fills when a device with your budget syncs.' }[syncState.s]
    || (syncState.s === 'error' ? esc(syncState.msg) : m?.at ? `Last synced ${new Date(m.at).toLocaleString('en', { month: 'short', day: 'numeric', hour: 'numeric', minute: '2-digit' })}.` : 'Not synced yet.');
};
const syncNote = () => syncMeta() && ['error', 'conflict'].includes(syncState.s) ? `<div class="note"><b>${syncState.s === 'error' ? 'Your changes are not being shared.' : 'Two devices changed the same month.'}</b> ${syncText()} <button class="btn sm" data-act="${syncState.s === 'error' && syncState.kind === 'key' ? 'connect' : 'syncnow'}">${syncState.s === 'error' ? syncState.kind === 'key' ? 'Reconnect' : 'Try again' : 'Choose'}</button></div>` : '';
function showSync(next) {
  syncState = next;
  const a = $('#syncState'), b = $('#syncNote');
  if (a) a.innerHTML = syncText();
  if (b) b.innerHTML = syncNote();
}
const syncSheet = () => {
  const m = syncMeta(), item = (t, note, btn) => `<div class="set"><div><b>${t}</b><br><span class="small muted">${note}</span></div>${btn}</div>`;
  return `<section class="sheet"><header><h2>Shared budget</h2></header>${m
    ? item('Shared through GitHub', `<span id="syncState" role="status">${syncText()}</span><br>${esc(m.repo)}`, '<button class="btn" data-act="syncnow">Sync now</button>')
      + item('Add a device', 'Makes a setup code for a new phone or computer.', '<button class="btn pri" data-act="adddevice">Setup code</button>')
      + item('Change PIN', 'Used for setup codes you make from now on.', '<button class="btn" data-act="pin">Change</button>')
      + item('Access key', 'Replace it when it expires, then add your other devices again.', '<button class="btn" data-act="connect">Replace</button>')
      + item('Disconnect this device', 'The budget stays here but stops syncing.', '<button class="btn bad" data-act="disconnect">Disconnect</button>')
    : item('Use one budget on all your devices', 'First device: connect it to a private GitHub repository.', '<button class="btn pri" data-act="connect">Connect</button>')
      + item('Already shared?', 'Enter the setup code from a connected device.', '<button class="btn" data-act="join">Enter code</button>')}</section>`;
};
const syncHost = manual => ({
  fetch: (...a) => fetch(...a), meta: syncMeta, saveMeta: p => { const m = syncMeta(); if (m) localStorage.setItem(SYNC, JSON.stringify({ ...m, ...p })); },
  getDb: () => db, check: checkBackup, busy: () => dlg.open,
  setDb: next => {
    localStorage.setItem(KEY, JSON.stringify(next));
    const first = !db; db = next; undo = null; // undoing past this point would remove the other device's changes
    if (first) { view = 'month'; navigator.storage?.persist?.(); }
    render();
    if (!first) say('Updated from another device');
  },
  choose: (list, mine, theirs) => new Promise(done => {
    const id = JSON.stringify(list);
    if (!manual && skipped === id) return done(null);
    const A = computeAll(mine), B = computeAll(theirs), months = list.filter(c => c.id !== 'people').map(c => c.id).sort(), names = list.length > months.length;
    let use = null;
    openForm({
      title: 'Which version do you want to keep?', save: 'Keep this version',
      body: `<p>This device and another one both changed ${months.length > 3 ? `${months.length} months` : [...months.map(monthName), ...(names ? ['the names in Payables'] : [])].join(' and ')}. Everything else is combined for you.</p>
        ${months.length ? `<table class="rep vs"><thead><tr><th>Closing balance</th><th>This device</th><th>Shared</th></tr></thead><tbody>${months.slice(-6).map(i => `<tr><td>${monthName(i)}</td><td class="num">${bare(A[i].closeTotal)}</td><td class="num">${bare(B[i].closeTotal)}</td></tr>`).join('')}</tbody></table>` : ''}
        ${seg('Keep', 'use', [['mine', 'This device'], ['theirs', 'Shared']])}<p class="small muted">Changes in the other version of ${months.length === 1 ? 'that month' : 'those months'} will be replaced on every device.</p>`,
      onSave: f => { if (!f.use) throw new Error('Choose which version to keep.'); use = f.use; },
    });
    dlg.addEventListener('close', () => { skipped = use ? '' : id; done(use); }, { once: true });
  }),
});
function queueSync(ms = 1500) { clearTimeout(syncTimer); if (syncMeta()) syncTimer = setTimeout(runSync, ms); }
async function runSync(manual) {
  if (!syncMeta()) return;
  if (syncing) { syncAgain = true; return syncing; }
  clearTimeout(syncTimer);
  if (manual === true || syncState.s === '') showSync({ s: 'busy' });
  syncing = syncOnce(syncHost(manual === true)).then(r => {
    if (r === 'ok') syncHost().saveMeta({ at: Date.now() });
    showSync({ s: r === 'later' ? 'busy' : r });
    if (r === 'later') syncAgain = true;
  }, e => showSync(e.kind === 'offline' ? { s: 'offline' } : { s: 'error', kind: e.kind, msg: e.kind ? e.message : 'Something went wrong while syncing. Your changes are safe on this device.' }));
  await syncing; syncing = null;
  if (syncAgain) { syncAgain = false; queueSync(dlg.open ? 5000 : 1500); }
}
const pinOf = v => { const p = v.trim(); if (!/^\d{6,12}$/.test(p)) throw new Error('Enter a PIN of at least 6 digits.'); return p; };
const secret = (label, name, extra = '') => field(label, name, '', `type="password" autocapitalize="off" spellcheck="false" ${extra}`);
const pinField = label => field(label, 'pin', '', 'inputmode="numeric" maxlength="12"');
Object.assign(FORMS, {
  connect() {
    const old = syncMeta(), link = (href, t) => `<a href="${href}" target="_blank" rel="noopener">${t}</a>`;
    openForm({
      title: old ? 'Replace the access key' : 'Connect to GitHub', save: 'Connect',
      body: `<ol class="steps">${old ? '' : `<li><span>${link('https://github.com/new?name=budget-data&visibility=private', 'Create a repository')} named <b>budget-data</b>. Set it to <b>Private</b>.</span></li>`}
        <li><span>${link('https://github.com/settings/personal-access-tokens/new?name=Budget+Ledger&contents=write', 'Create an access key')}. Choose an expiration date. Under Repository access, pick <b>Only select repositories</b> and choose ${old ? `<b>${esc(old.repo.split('/')[1])}</b>` : 'the new one'}. Under Permissions, set <b>Contents</b> to <b>Read and write</b>.</span></li>
        <li><span>Copy the key and paste it below.</span></li></ol>
        ${field('Repository', 'repo', old?.repo, 'placeholder="your-github-name/budget-data" autocapitalize="off" spellcheck="false"')}${secret('Access key', 'token', 'placeholder="github_pat_…"')}${old ? '' : pinField('PIN for adding devices')}`,
      onSave: async f => {
        const repo = f.repo.trim().replace(/^https?:\/\/github\.com\//i, '').replace(/(\.git)?\/*$/, ''), token = f.token.trim();
        if (!/^[\w.-]+\/[\w.-]+$/.test(repo)) throw new Error('Enter the repository as name/repository, for example your-github-name/budget-data.');
        if (/^gh[a-z]_/.test(token)) throw new Error('That key can open all your repositories. Create a fine-grained one, limited to this repository. It starts with github_pat_.');
        if (!/^github_pat_\w{20,}$/.test(token)) throw new Error('Paste the whole access key. It starts with github_pat_.');
        const pin = old ? old.pin : pinOf(f.pin);
        await checkRepo(syncHost(), { repo, token });
        const keep = old?.repo === repo ? old : { base: {}, seen: [] };
        localStorage.setItem(SYNC, JSON.stringify({ ...keep, repo, token, pin, etag: null }));
        showSync({ s: '' }); setTimeout(() => { render(); runSync(true); });
      },
    });
  },
  join() {
    openForm({
      title: 'Enter a setup code', save: 'Open budget',
      body: `<p>On a connected device, go to <b>Settings</b>, then <b>Add a device</b>, to get the code.</p><label class="f"><span>Setup code</span><textarea name="code" rows="4" autocomplete="off" autocapitalize="off" spellcheck="false" placeholder="BL1-…"></textarea></label>${pinField('PIN')}${db ? '<p class="small muted">This device already has a budget. It will be combined with the shared one, and you will be asked about months that differ.</p>' : ''}`,
      onSave: async f => {
        const pin = pinOf(f.pin), { repo, token } = await openCode(f.code, pin);
        await checkRepo(syncHost(), { repo, token });
        localStorage.setItem(SYNC, JSON.stringify({ repo, token, pin, base: {}, seen: [] }));
        showSync({ s: '' }); say('Opening the shared budget…');
        setTimeout(async () => { render(); await runSync(true); if (!db) say(syncText()); else say('This device is connected'); });
      },
    });
  },
  async adddevice() {
    const m = syncMeta(); say('Making the setup code…');
    const code = await makeCode(m, m.pin); toast.textContent = '';
    openForm({
      title: 'Add a device', save: 'Done', info: true, onSave: () => {},
      body: `<ol class="steps"><li><span>Send this code to the other device.</span></li><li><span>Open the app there and tap <b>Enter a setup code</b>. On iPhone, add the app to the Home Screen first and do it there.</span></li><li><span>Paste the code and enter your PIN.</span></li></ol>
        <label class="f"><span>Setup code</span><textarea rows="4" readonly>${esc(code)}</textarea></label><p><button type="button" class="btn" data-copy>Copy code</button></p>
        <div class="warn"><p><b>Send it only to people you share the budget with.</b> Send the PIN separately, and delete the message once the device is connected.</p></div>`,
      setup: form => {
        const b = form.querySelector('[data-copy]'), t = form.querySelector('textarea');
        t.onfocus = () => t.select();
        b.onclick = async () => { try { await navigator.clipboard.writeText(code); b.textContent = 'Copied'; } catch { t.focus(); b.textContent = 'Press and hold the code to copy it'; } };
      },
    });
  },
  pin() {
    openForm({ title: 'Change PIN', body: `${pinField('New PIN')}<p class="small muted">Devices that are already connected are not affected. Codes you made earlier still use the old PIN.</p>`, onSave: f => { syncHost().saveMeta({ pin: pinOf(f.pin) }); say('PIN changed'); } });
  },
  disconnect() {
    openForm({ title: 'Disconnect this device?', danger: true, save: 'Disconnect', body: '<p>The budget stays on this device, but changes will no longer be sent or received. To connect again, you will need a setup code or an access key.</p>', onSave: () => { localStorage.removeItem(SYNC); showSync({ s: '' }); render(); say('This device is disconnected'); } });
  },
});

/* ---------- events ---------- */
const ACTS = {
  ...FORMS,
  tab: d => { view = d.tab; render(); scrollTo(0, 0); },
  step: d => { const ids = monthIds(db); cur = ids[ids.indexOf(cur) + +d.by] || cur; render(); },
  post: d => {
    const m = db.months[cur], r = m.rows.find(x => x.id === d.id), a = m.accounts.includes(r.account) ? r.account : m.accounts[0];
    commit(`${r.label} posted to ${a}`, () => { r.posts = { [a]: r.amount }; });
  },
  newmonth: () => { const id = shiftMonth(cur, 1); commit(`${monthName(id)} started`, () => { db.months[id] = rollMonth(db.months[cur]); cur = id; }); scrollTo(0, 0); },
  sheettab: d => { cur = d.id; render(); },
  addsheet: () => { cur = monthIds(db).at(-1); ACTS.newmonth(); },
  undo: () => { if (!undo) return; localStorage.setItem(KEY, undo); db = load(); undo = null; cur = undoMonth; render(); say('Undone'); queueSync(); },
  filter: d => { const x = $('.chips').scrollLeft; filter = d.filter; render(); $('.chips').scrollLeft = x; },
  report: d => { report = d.report; render(); scrollTo(0, 0); },
  print: () => print(),
  table: () => { asTable = !asTable; render(); },
  import: () => $('#xlsx').click(),
  restore: () => $('#json').click(),
  backup: () => { const y = backupYear(); download(`budget-backup-${y}-${stamp()}.json`, JSON.stringify(onlyYear(db, y)), 'application/json'); backedUp(); render(); },
  syncnow: () => runSync(true),
  excel: () => saveWorkbook(),
  excelAll: () => saveWorkbook(true),
};
document.addEventListener('click', e => {
  const b = e.target.closest('[data-act]');
  if (!b || b.disabled) return;
  const { act, by } = b.dataset;
  ACTS[act](b.dataset);
  // render() replaces the button that was pressed; keep keyboard focus on its replacement.
  if (!b.isConnected && !dlg.open) document.querySelector(`[data-act="${act}"]${by ? `[data-by="${by}"]` : ''}${act === 'tab' ? '[aria-current]' : act === 'report' || act === 'filter' ? '[aria-pressed=true]' : act === 'sheettab' ? '[aria-current]' : ''}`)?.focus({ preventScroll: true });
});
/* Excel view: select with the mouse or arrow keys; double-click, Enter or F2 opens the entry. */
const editCell = () => { const d = currentCell(); if (d) ACTS[d.act](d); else say('Nothing to edit in this cell. Totals are worked out for you.'); };
main.addEventListener('mousedown', e => { const td = e.target.closest('.xl td'); if (td) { e.preventDefault(); selectCell(main, +td.dataset.r, +td.dataset.c, true); } });
main.addEventListener('dblclick', e => { if (e.target.closest('.xl td')) editCell(); });
main.addEventListener('keydown', e => {
  if (!e.target.closest('.xl td')) return;
  if (e.key === 'Enter' || e.key === 'F2') { e.preventDefault(); editCell(); } else if (moveCell(main, e)) e.preventDefault();
});
dlg.addEventListener('close', () => { if (db && view === 'sheet') selectCell(main, undefined, undefined, true); });
document.addEventListener('change', e => {
  if (e.target.name === 'theme') return budgetTheme.set(e.target.value);
  const id = e.target.id;
  if (id === 'monthSel') cur = e.target.value; else if (id === 'rangeSel') range = +e.target.value; else if (id === 'yearSel') { year = e.target.value; versus = versus === '' ? '' : null; } else if (id === 'versusSel') versus = e.target.value; else return;
  render(); $('#' + id).focus({ preventScroll: true });
});
// The PDF takes its file name from the page title.
addEventListener('beforeprint', () => { if (db && view === 'trends' && report === 'year') document.title = `Budget report ${year}`; });
addEventListener('afterprint', () => { document.title = 'Budget Ledger'; });
addEventListener('storage', e => { if (e.key === KEY) { db = load(); undo = null; render(); } });

/* Sync on opening, on coming back, when online again, and once a minute while the app is on screen. */
const wake = () => { if (!document.hidden) queueSync(200); };
document.addEventListener('visibilitychange', () => { if (document.hidden) { if (syncTimer) runSync(); } else wake(); });
addEventListener('online', wake);
addEventListener('offline', () => { if (syncMeta()) showSync({ s: 'offline' }); });
setInterval(wake, 60000);

render();
wake();
if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost')) {
  // Look for a new version on opening and on returning to the app. sw.js reloads the page once it is installed.
  navigator.serviceWorker.register('sw.js').then(r => {
    document.addEventListener('visibilitychange', () => { if (!document.hidden && !dlg.open) r.update().catch(() => {}); });
  });
}
