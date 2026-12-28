// Two pretend devices and a pretend GitHub. No network, no real data.
import { syncOnce, hashes, makeCode, openCode, checkRepo } from '../sync.js';
import { blankMonth } from '../model.js';
const ok = (c, m) => { if (!c) throw new Error('FAILED: ' + m); console.log('ok', m); };
const clone = x => structuredClone(x);
function hub() {
  const g = { file: null, old: null, n: 0, puts: 0, private: true, down: false, key: 'k', big: false, before: null, stale: 0 };
  const res = (status, body, etag) => new Response(status === 304 ? null : JSON.stringify(body), { status, headers: etag ? { etag } : {} });
  g.fetch = async (u, o) => {
    if (g.down) throw new TypeError('offline');
    if (o.headers.Authorization !== 'Bearer ' + g.key) return res(401, {});
    if (!u.includes('/contents/') && !u.includes('/git/blobs/')) return res(200, { private: g.private });
    if (u.includes('/git/blobs/')) return res(200, { content: g.file.content });
    if (o.method === 'PUT') {
      const hook = g.before; g.before = null; await hook?.();
      const b = JSON.parse(o.body);
      if ((g.file?.sha || undefined) !== b.sha) return res(g.file && !b.sha ? 422 : 409, {});
      g.old = g.file; g.file = { sha: 's' + ++g.n, content: b.content }; g.puts++;
      return res(200, { content: { sha: g.file.sha } });
    }
    const f = g.stale-- > 0 ? g.old : g.file;
    if (!f) return res(404, {});
    if (o.headers['If-None-Match'] === f.sha) return res(304);
    return res(200, g.big ? { sha: f.sha, encoding: 'none', content: '' } : { sha: f.sha, encoding: 'base64', content: f.content }, f.sha);
  };
  return g;
}
const device = (g, db = null) => {
  const d = { db: clone(db), m: { repo: 'a/b', token: 'k', base: {}, seen: [] }, asked: 0, pick: null, open: false };
  d.h = { fetch: g.fetch, pause: 0, meta: () => d.m, saveMeta: p => { if (d.m) Object.assign(d.m, p); }, getDb: () => d.db, setDb: x => { d.db = x; }, check: x => { if (!x.months) throw 0; return { v: 1, people: x.people, months: x.months }; }, busy: () => d.open, choose: async () => { d.asked++; return d.pick; } };
  d.sync = () => syncOnce(d.h); return d;
};
const same = (a, b) => JSON.stringify(Object.entries(hashes(a.db)).sort()) === JSON.stringify(Object.entries(hashes(b.db)).sort());
const row = (label, amount) => ({ id: Math.random() + '', section: 'Expenses', label, amount, posts: { Bank: amount }, account: 'Bank', repeat: 'same' });
const start = { v: 1, people: ['One', 'Two'], months: { '2026-11': blankMonth(['Bank'], ['One', 'Two']), '2026-12': blankMonth(['Bank'], ['One', 'Two']) } };
const labels = (d, m) => d.db.months[m].rows.filter(r => !r.link).map(r => r.label).join();

let g = hub(), a = device(g, start), b = device(g);
ok(await b.sync() === 'empty', 'empty shared budget is reported');
ok(await a.sync() === 'ok' && await b.sync() === 'ok' && same(a, b), 'second device receives the budget');
let n = g.puts; await a.sync(); await b.sync(); ok(g.puts === n, 'nothing is uploaded when nothing changed');
a.db.months['2026-11'].rows.push(row('Ñandú ₱', -5)); b.db.months['2026-12'].rows.push(row('B', -7));
await a.sync(); await b.sync(); await a.sync(); ok(same(a, b) && labels(b, '2026-11') === 'Ñandú ₱' && labels(a, '2026-12') === 'B' && !b.asked, 'changes to different months combine, accents kept');
a.db.months['2026-12'].rows.push(row('A2', -1)); b.db.months['2026-12'].rows.push(row('B2', -2));
await a.sync(); ok(await b.sync() === 'conflict' && b.asked === 1 && labels(b, '2026-12') === 'B,B2' && labels(a, '2026-12') === 'B,A2', 'same month on both: asks, and changes nothing until answered');
b.pick = 'theirs'; await b.sync(); ok(same(a, b) && labels(b, '2026-12') === 'B,A2', 'choosing the shared version');
a.db.months['2026-12'].rows.push(row('A3', -1)); b.db.months['2026-12'].rows.push(row('B3', -2)); b.pick = 'mine';
await a.sync(); await b.sync(); await a.sync(); ok(same(a, b) && labels(a, '2026-12') === 'B,A2,B3', 'choosing this device');
a.db.months['2026-11'].rows.push(row('race1', -1)); b.db.months['2026-12'].rows.push(row('race2', -1)); g.before = () => b.sync();
await a.sync(); await b.sync(); ok(same(a, b) && /race1/.test(labels(b, '2026-11')) && /race2/.test(labels(a, '2026-12')), 'both saving at the same moment loses nothing');
a.db.months['2026-12'].rows.push(row('fresh', -1)); await a.sync(); g.stale = 1; await a.sync(); ok(/fresh/.test(labels(a, '2026-12')), 'an outdated copy from GitHub does not undo a save');
await b.sync(); g.before = () => { a.db.months['2026-12'].rows.push(row('typed during save', -1)); }; a.db.months['2026-11'].rows.push(row('x', -1)); await a.sync(); await b.sync(); ok(same(a, b) && /typed during/.test(labels(b, '2026-12')), 'an edit made during a save is sent too');
g.down = true; a.db.months['2026-12'].rows.push(row('offline', -1)); let e = await a.sync().catch(x => x); ok(e.kind === 'offline' && /offline/.test(labels(a, '2026-12')), 'offline edit stays on the device');
g.down = false; await a.sync(); await b.sync(); ok(/offline/.test(labels(b, '2026-12')), 'and is sent once back online');
b.open = true; a.db.people = ['Uno', 'Two']; await a.sync(); ok(await b.sync() === 'later' && b.db.people[0] === 'One', 'nothing changes under an open form');
b.open = false; await b.sync(); ok(b.db.people[0] === 'Uno' && b.db.months['2026-12'].rows.find(r => r.link === 'p0').label === 'Uno', 'renamed people carry over');
a.db.months['2027-01'] = blankMonth(['Bank'], a.db.people); await a.sync(); await b.sync(); ok(b.db.months['2027-01'], 'new month appears'); delete a.db.months['2027-01']; await a.sync(); await b.sync(); ok(!b.db.months['2027-01'], 'undone month disappears');
b.db = null; await b.sync(); ok(same(a, b), 'a device that lost its copy gets it back and erases nothing');
g.big = true; a.db.months['2026-11'].rows.push(row('big', -1)); await a.sync(); await b.sync(); ok(same(a, b), 'large file');
g.big = false; const good = g.file; g.file = { sha: 'bad', content: btoa('nonsense') }; e = await a.sync().catch(x => x); ok(e.kind === 'data' && a.db.months['2026-12'], 'damaged shared file changes nothing'); g.file = good;
const c = device(g, clone(a.db)); for (const m of Object.values(c.db.months)) for (const r of m.rows) r.id = 'other' + Math.random(); await c.sync(); ok(!c.asked, 'a device that imported the same budget is not asked anything');
g.key = 'new'; e = await a.sync().catch(x => x); ok(e.kind === 'key', 'expired key is reported');
a.m.token = 'new'; g.private = false; e = await a.sync().catch(x => x); ok(/public/.test(e.message), 'public repository is refused');
const code = await makeCode({ repo: 'a/b', token: 'secret-token' }, '123456'); ok(!code.includes('secret') && (await openCode(' ' + code.slice(0, 50) + '\n' + code.slice(50), '123456')).token === 'secret-token', `setup code opens with the PIN (${code.length} characters)`);
ok(/PIN/.test((await openCode(code, '123457').catch(x => x)).message), 'wrong PIN is refused'); ok(/complete/.test((await openCode('BL1-abc', '123456').catch(x => x)).message), 'cut-off code is refused');
