// Draws one month as a worksheet, from the same layout the Excel export writes.
import { layout, L } from './export.js';
import { monthIds, monthName, shiftMonth } from './model.js';

const esc = s => String(s ?? '').replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
const two = new Intl.NumberFormat('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const shown = v => v == null ? '' : typeof v === 'number' ? (v < 0 ? `(${two.format(-v)})` : two.format(v || 0)) : esc(v);
const SPARE = 4; // empty columns and rows after the content, as in a real sheet

let grid = null, at = { r: 1, c: 1 }; // the month on screen, and the selected cell

export function sheetHtml(db, all, id) {
  const ids = monthIds(db), prev = ids[ids.indexOf(id) - 1], lay = layout(db, all, id, prev);
  const cols = lay.widths.length + SPARE, rows = lay.T + SPARE, prevT = prev && layout(db, all, prev).T;
  const wide = new Map(), hidden = new Set();
  for (const [r, a, b] of lay.merges) { wide.set(`${r},${a}`, b - a + 1); for (let c = a + 1; c <= b; c++) hidden.add(`${r},${c}`); }
  const get = (r, c) => lay.cells.get(r)?.get(c);
  grid = { get, hidden, cols, rows, formula: f => f.replace(/@\d{4}-\d\d$/, prevT) };
  if (!has(at.r, at.c)) at = { r: 1, c: 1 };
  const line = (r, c) => {
    const x = get(r, c), end = c + (wide.get(`${r},${c}`) || 1) - 1, o = x?.o || '';
    const cls = [o.includes('b') && 'b', o.includes('c') ? 'c' : (o.includes('r') || o.includes('n')) && 'r',
      (get(r, end)?.b.includes('R') || get(r, end + 1)?.b.includes('L')) && 'br', (x?.b.includes('B') || get(r + 1, c)?.b.includes('T')) && 'bb'].filter(Boolean).join(' ');
    return `<td role="gridcell" data-r="${r}" data-c="${c}" tabindex="-1"${cls ? ` class="${cls}"` : ''}${end > c ? ` colspan="${end - c + 1}"` : ''}>${shown(x?.v)}</td>`;
  };
  const range = n => Array.from({ length: n }, (_, i) => i + 1);
  const px = i => Math.round((lay.widths[i] ?? 10) * 7 + 5), total = 44 + range(cols).reduce((t, c) => t + px(c - 1), 0);
  return `<div class="xl">
    <div class="xl-bar"><output id="xlRef" aria-label="Selected cell"></output><span class="fx" aria-hidden="true">fx</span><output id="xlVal" aria-label="Contents"></output><span id="xlDo"></span></div>
    <div class="xl-grid"><table role="grid" aria-label="${monthName(id)} sheet" style="width:${total}px"><colgroup><col style="width:44px">${range(cols).map(c => `<col style="width:${px(c - 1)}px">`).join('')}</colgroup>
    <thead><tr><th></th>${range(cols).map(c => `<th scope="col" data-col="${c}">${L(c)}</th>`).join('')}</tr></thead>
    <tbody>${range(rows).map(r => `<tr><th scope="row" data-row="${r}">${r}</th>${range(cols).filter(c => !hidden.has(`${r},${c}`)).map(c => line(r, c)).join('')}</tr>`).join('')}</tbody></table></div>
    <div class="xl-tabs" role="group" aria-label="Sheets"><button class="add" data-act="addsheet" title="Start ${monthName(shiftMonth(ids.at(-1), 1))}" aria-label="Start ${monthName(shiftMonth(ids.at(-1), 1))}">+</button>${[...ids].reverse().map(x => `<button data-act="sheettab" data-id="${x}"${x === id ? ' aria-current="true"' : ''}>${monthName(x)}</button>`).join('')}</div></div>`;
}
const has = (r, c) => r >= 1 && c >= 1 && r <= grid.rows && c <= grid.cols && !grid.hidden.has(`${r},${c}`);

/** Marks a cell as selected and shows its contents in the formula bar. */
export function select(root, r = at.r, c = at.c, focus) {
  root.querySelectorAll('.xl .on').forEach(x => { x.classList.remove('on'); if (x.tagName === 'TD') { x.tabIndex = -1; x.removeAttribute('aria-selected'); } });
  at = { r, c };
  const td = root.querySelector(`td[data-r="${r}"][data-c="${c}"]`), x = grid.get(r, c), d = x?.d;
  td.classList.add('on'); td.tabIndex = 0; td.setAttribute('aria-selected', 'true');
  root.querySelector(`th[data-col="${c}"]`).classList.add('on'); root.querySelector(`th[data-row="${r}"]`).classList.add('on');
  root.querySelector('#xlRef').textContent = L(c) + r;
  root.querySelector('#xlVal').textContent = x?.f ? '=' + grid.formula(x.f) : x?.v ?? '';
  const btn = (act, label) => `<button class="btn sm${act === 'post' ? ' pri' : ''}" data-act="${act}"${Object.entries(d).filter(([k, v]) => k !== 'act' && k !== 'wait' && v != null).map(([k, v]) => ` data-${k}="${esc(v)}"`).join('')}>${label}</button>`;
  root.querySelector('#xlDo').innerHTML = d ? (d.wait ? btn('post', 'Post') : '') + btn(d.act, d.id != null || d.i != null ? 'Edit' : 'Add') : '';
  if (focus) { td.focus({ preventScroll: true }); td.scrollIntoView({ block: 'nearest', inline: 'nearest' }); }
}
export const current = () => grid?.get(at.r, at.c)?.d;

const STEP = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
/** Arrow keys, Home and End. Returns true when the key was used. */
export function move(root, e) {
  let { r, c } = at;
  if (STEP[e.key] && !e.ctrlKey && !e.altKey && !e.metaKey) {
    const [y, x] = STEP[e.key];
    r += y; c += x;
    while (grid.hidden.has(`${r},${c}`)) c += x || -1; // step over, or up to the start of, a merged cell
  } else if (e.key === 'Home') { c = 1; if (e.ctrlKey) r = 1; }
  else if (e.key === 'End' && e.ctrlKey) { r = grid.rows - SPARE; c = grid.cols - SPARE; }
  else return false;
  if (has(r, c)) select(root, r, c, true);
  return true;
}
