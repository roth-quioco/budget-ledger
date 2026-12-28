// Minimal .xlsx reader: cached cell values only, no dependencies, runs fully on the device.
const td = new TextDecoder();

async function inflate(bytes) {
  const s = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  return new Uint8Array(await new Response(s).arrayBuffer());
}

function zipIndex(buf) {
  const dv = new DataView(buf);
  let e = buf.byteLength - 22;
  while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error('This is not a valid .xlsx file.');
  const count = dv.getUint16(e + 10, true);
  let p = dv.getUint32(e + 16, true);
  const files = new Map();
  for (let i = 0; i < count; i++) {
    const nameLen = dv.getUint16(p + 28, true);
    files.set(td.decode(new Uint8Array(buf, p + 46, nameLen)), {
      method: dv.getUint16(p + 10, true),
      size: dv.getUint32(p + 20, true),
      offset: dv.getUint32(p + 42, true),
    });
    p += 46 + nameLen + dv.getUint16(p + 30, true) + dv.getUint16(p + 32, true);
  }
  return async name => {
    const f = files.get(name);
    if (!f) return null;
    const start = f.offset + 30 + dv.getUint16(f.offset + 26, true) + dv.getUint16(f.offset + 28, true);
    const raw = new Uint8Array(buf, start, f.size);
    return td.decode(f.method === 8 ? await inflate(raw) : raw);
  };
}

const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const unxml = s => s.replace(/&(#x[\da-f]+|#\d+|\w+);/gi, (m, k) =>
  k[0] === '#' ? String.fromCodePoint(k[1].toLowerCase() === 'x' ? parseInt(k.slice(2), 16) : +k.slice(1)) : ENT[k] ?? m);
const attr = (s, n) => { const m = s.match(new RegExp('(?:^|\\s)' + n + '="([^"]*)"')); return m ? unxml(m[1]) : null; };
const texts = s => [...s.replace(/<rPh[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(m => unxml(m[1])).join('');
const colNo = ref => { let n = 0; for (const c of ref) { const k = c.charCodeAt(0) - 64; if (k < 1 || k > 26) break; n = n * 26 + k; } return n; };

/** @returns {Promise<{name:string, rows:Map<number, Map<number, string|number>>}[]>} */
export async function readXlsx(buf) {
  const read = zipIndex(buf);
  const book = await read('xl/workbook.xml');
  const rels = await read('xl/_rels/workbook.xml.rels');
  if (!book || !rels) throw new Error('This is not a valid Excel workbook.');
  const target = new Map([...rels.matchAll(/<Relationship\s([^>]*)>/g)].map(m => [attr(m[1], 'Id'), attr(m[1], 'Target')]));
  const shared = [...((await read('xl/sharedStrings.xml')) || '').matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)].map(m => texts(m[1] || ''));
  const sheets = [];
  for (const m of book.matchAll(/<sheet\s([^>]*)>/g)) {
    const t = target.get(attr(m[1], 'r:id'));
    const xml = await read(t.startsWith('/') ? t.slice(1) : 'xl/' + t);
    const rows = new Map();
    for (const c of (xml || '').matchAll(/<c\s([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      if (!c[2]) continue;
      const type = attr(c[1], 't');
      const v = c[2].match(/<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/);
      let val;
      if (type === 'inlineStr') val = texts(c[2]);
      else if (!v) continue;
      else if (type === 's') val = shared[+v[1]];
      else if (type === 'str') val = unxml(v[1]);
      else if (type === 'e' || type === 'b') continue;
      else val = +v[1];
      if (val === '' || val == null) continue;
      const ref = attr(c[1], 'r'), row = +ref.replace(/\D/g, '');
      if (!rows.has(row)) rows.set(row, new Map());
      rows.get(row).set(colNo(ref), val);
    }
    sheets.push({ name: attr(m[1], 'name'), rows });
  }
  return sheets;
}
