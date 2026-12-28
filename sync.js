// Shared budget: one file, budget.json, in a private GitHub repository. No DOM access here.
const API = 'https://api.github.com', FILE = 'budget.json';
const fail = (kind, msg) => Object.assign(new Error(msg), { kind });
const te = new TextEncoder(), td = new TextDecoder();
const b64 = bytes => { let s = ''; for (let i = 0; i < bytes.length; i += 8192) s += String.fromCharCode(...bytes.subarray(i, i + 8192)); return btoa(s); };
const unb64 = s => Uint8Array.from(atob(s.replace(/\s/g, '')), c => c.charCodeAt(0));

/* ---------- comparing and merging ---------- */
const hash = s => { // cyrb53
  let a = 0xdeadbeef, b = 0x41c6ce57;
  for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); a = Math.imul(a ^ c, 2654435761); b = Math.imul(b ^ c, 1597334677); }
  a = Math.imul(a ^ (a >>> 16), 2246822507) ^ Math.imul(b ^ (b >>> 13), 3266489909); b = Math.imul(b ^ (b >>> 16), 2246822507) ^ Math.imul(a ^ (a >>> 13), 3266489909);
  return (4294967296 * (2097151 & b) + (a >>> 0)).toString(36);
};
const pairs = o => Object.entries(o || {}).sort((p, q) => p[0] < q[0] ? -1 : 1);
const pay = l => (l || []).map(x => [x.desc, x.a, x.b]);
/** Fingerprint of each month, ignoring internal ids, so the same content always compares equal. */
export function hashes(db) {
  const out = {};
  if (!db) return out;
  out.people = hash(JSON.stringify(db.people));
  for (const [id, m] of Object.entries(db.months)) out[id] = hash(JSON.stringify([m.accounts, pairs(m.openOverride), pay(m.payThis), pay(m.payNext), m.cash.map(x => [x.desc, x.amount]),
    m.rows.map(r => r.link ? [r.section, r.link, r.account] : [r.section, r.label, r.amount || 0, pairs(r.posts), r.account, r.repeat])]));
  return out;
}
const sameHashes = (a, b) => JSON.stringify(pairs(a)) === JSON.stringify(pairs(b));

/** Three-way merge by month. base = fingerprints at the last sync. A month changed on both sides is a conflict,
    settled by keep[month] = { mine, theirs, use } for exactly those two versions. */
export function merge(local, remote, base = {}, keep = {}) {
  const L = hashes(local), R = hashes(remote), months = {}, conflicts = [];
  let people, pull = false, push = false;
  for (const k of new Set([...Object.keys(L), ...Object.keys(R)])) {
    const l = L[k] || '', r = R[k] || '', b = base[k] || '';
    let useMine = true;
    if (l === r || b === r) useMine = true;
    else if (b === l) useMine = false;
    else if (!l || !r) useMine = !!l; // deleted on one side but edited on the other: keep the edit
    else if (keep[k]?.mine === l && keep[k].theirs === r) useMine = keep[k].use === 'mine';
    else conflicts.push({ id: k, mine: l, theirs: r });
    if (l !== r) { if (useMine) push = true; else pull = true; }
    const from = useMine ? local : remote;
    if (k === 'people') people = from.people; else if (from?.months[k]) months[k] = from.months[k];
  }
  const db = structuredClone({ v: 1, people, months });
  for (const m of Object.values(db.months)) for (const r of m.rows) { if (r.link === 'p0') r.label = people[0]; if (r.link === 'p1') r.label = people[1]; }
  return { db, conflicts, pull, push };
}

/* ---------- GitHub ---------- */
async function call(h, M, path, { method = 'GET', body, etag } = {}) {
  let r;
  try {
    r = await h.fetch(API + path, {
      method, cache: 'no-store', signal: AbortSignal.timeout(25000), body: body && JSON.stringify(body),
      headers: { Accept: 'application/vnd.github+json', Authorization: `Bearer ${M.token}`, 'X-GitHub-Api-Version': '2022-11-28', ...(etag ? { 'If-None-Match': etag } : {}) },
    });
  } catch { throw fail('offline', 'No connection to GitHub.'); }
  if (r.status === 401) throw fail('key', 'GitHub no longer accepts the access key. It may have expired or been deleted.');
  if (r.status === 429 || (r.status === 403 && r.headers.get('x-ratelimit-remaining') === '0') || r.status >= 500) throw fail('offline', 'GitHub is busy.');
  return r;
}
/** The budget must never go to a repository that other people can read. */
export async function checkRepo(h, M) {
  const r = await call(h, M, `/repos/${M.repo}`);
  if (!r.ok) throw fail('key', 'The access key cannot open that repository. Check the name, and that the key was given access to it.');
  if ((await r.json()).private !== true) throw fail('key', 'That repository is public, so anyone could read your budget. Make it private first.');
}
async function pull(h, M) {
  const r = await call(h, M, `/repos/${M.repo}/contents/${FILE}`, { etag: M.etag });
  if (r.status === 304) return { same: true };
  if (r.status === 404) return { sha: null, data: null };
  if (!r.ok) throw fail('key', 'The access key cannot read the shared budget.');
  const f = await r.json();
  if (f.sha === M.sha || M.seen?.includes(f.sha)) return { same: true, etag: f.sha === M.sha ? r.headers.get('etag') : null }; // GitHub can briefly serve an older copy after a save
  let text = f.content;
  if (f.encoding !== 'base64') { // files over 1 MB come separately
    const b = await call(h, M, `/repos/${M.repo}/git/blobs/${f.sha}`);
    if (!b.ok) throw fail('offline', 'Could not download the shared budget.');
    text = (await b.json()).content;
  }
  try { return { sha: f.sha, etag: r.headers.get('etag'), data: h.check(JSON.parse(td.decode(unb64(text)))) }; }
  catch { throw fail('data', 'The shared budget file on GitHub is damaged. Nothing on this device was changed.'); }
}
async function push(h, M, db, sha) {
  // rev makes every saved copy unique, so an older copy can always be told apart from a newer one.
  const content = b64(te.encode(JSON.stringify({ ...db, rev: `${Date.now()}-${Math.random().toString(36).slice(2)}` })));
  const r = await call(h, M, `/repos/${M.repo}/contents/${FILE}`, { method: 'PUT', body: { message: 'Budget update', content, ...(sha ? { sha } : {}) } });
  if (r.status === 409 || r.status === 422) return null; // someone else saved first
  if (!r.ok) throw fail('key', 'The access key can read the shared budget but not save to it. Give it "Contents: Read and write".');
  return (await r.json()).content.sha;
}

const checked = new Set();
/** Brings this device and the shared file into step.
    h: fetch, meta(), saveMeta(patch), getDb(), setDb(db), check(data), busy(), choose(conflicts, local, remote).
    Returns ok, off, empty, later or conflict. Throws an error with .kind for anything else. */
export async function syncOnce(h) {
  const keep = {};
  for (let i = 0; i < 6; i++) {
    let M = h.meta();
    if (!M) return 'off';
    if (!checked.has(M.repo + M.token)) { await checkRepo(h, M); checked.add(M.repo + M.token); }
    if (!h.getDb() && M.sha) { h.saveMeta({ base: {}, sha: null, etag: null, seen: [] }); M = h.meta(); } // this device lost its copy: fetch it all again
    const got = await pull(h, M);
    // Everything from here to the next await uses the budget as it is right now.
    M = h.meta(); if (!M) return 'off';
    if (h.busy()) return 'later';
    const local = h.getDb();
    let body = local, sha = M.sha;
    if (got.same) {
      if (got.etag) h.saveMeta({ etag: got.etag });
      if (!local || sameHashes(hashes(local), M.base)) return 'ok';
    } else if (!got.data) {
      if (!local) return 'empty';
      sha = null;
    } else {
      const m = merge(local, got.data, M.base, keep);
      if (m.conflicts.length) {
        const use = await h.choose(m.conflicts, local, got.data);
        if (!use) return 'conflict';
        for (const c of m.conflicts) keep[c.id] = { ...c, use };
        continue; // look again: either side may have changed while the question was open
      }
      if (m.pull) h.setDb(m.db);
      h.saveMeta({ base: hashes(got.data), sha: got.sha, etag: got.etag, seen: [...(M.seen || []), got.sha].slice(-60) });
      if (!m.push) return 'ok';
      body = m.db; sha = got.sha;
    }
    const saved = hashes(body), next = await push(h, M, body, sha);
    if (!next) { h.saveMeta({ etag: null }); await new Promise(r => setTimeout(r, h.pause ?? 400 + Math.random() * 800)); continue; }
    h.saveMeta({ base: saved, sha: next, etag: null, seen: [...(h.meta()?.seen || []), next].slice(-60) });
    if (sameHashes(hashes(h.getDb()), saved)) return 'ok';
  }
  return 'later';
}

/* ---------- setup code: repository and access key, locked with the PIN ---------- */
const lock = async (pin, salt) => crypto.subtle.deriveKey({ name: 'PBKDF2', hash: 'SHA-256', salt, iterations: 600000 },
  await crypto.subtle.importKey('raw', te.encode(pin), 'PBKDF2', false, ['deriveKey']), { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt']);
const url = s => s.replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
export async function makeCode({ repo, token }, pin) {
  const salt = crypto.getRandomValues(new Uint8Array(16)), iv = crypto.getRandomValues(new Uint8Array(12));
  const box = new Uint8Array(await crypto.subtle.encrypt({ name: 'AES-GCM', iv }, await lock(pin, salt), te.encode(JSON.stringify({ repo, token }))));
  return 'BL1-' + url(b64(Uint8Array.from([...salt, ...iv, ...box])));
}
export async function openCode(code, pin) {
  const text = code.replace(/\s/g, '').match(/BL1-([\w-]{60,})/)?.[1];
  if (!text) throw new Error('That is not a complete setup code. Copy the whole code and paste it again.');
  try {
    const b = unb64(text.replace(/-/g, '+').replace(/_/g, '/'));
    const { repo, token } = JSON.parse(td.decode(await crypto.subtle.decrypt({ name: 'AES-GCM', iv: b.subarray(16, 28) }, await lock(pin, b.subarray(0, 16)), b.subarray(28))));
    return { repo, token };
  } catch { throw new Error('The PIN does not match this setup code.'); }
}
