// Conteneur « Compound File » (MS-CFB) : l'enveloppe des fichiers Office protégés par mot de passe.
// SPDX-License-Identifier: MPL-2.0

const SIGN = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const FREE = 0xffffffff, END = 0xfffffffe, FATSECT = 0xfffffffd, DIFSECT = 0xfffffffc;

export const isCfb = (b: Uint8Array): boolean => SIGN.every((v, i) => b[i] === v);

/** Lit tous les flux ; la clé est le chemin (« EncryptionInfo », « \x06DataSpaces/Version »…). */
export function readCfb(bytes: Uint8Array): Map<string, Uint8Array> {
  if (!isCfb(bytes)) throw new Error('CFB');
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const size = 1 << v.getUint16(30, true), mini = 1 << v.getUint16(32, true), cutoff = v.getUint32(56, true);
  const count = Math.ceil(bytes.length / size);
  const at = (s: number) => (s + 1) * size;
  const u32 = (o: number) => (o + 4 <= bytes.length ? v.getUint32(o, true) : FREE);
  const fatSectors: number[] = [];
  for (let i = 0; i < 109; i++) { const s = v.getUint32(76 + i * 4, true); if (s < DIFSECT) fatSectors.push(s); }
  for (let s = v.getUint32(68, true), n = 0; s < DIFSECT && n < count; n++) {
    for (let i = 0; i < size / 4 - 1; i++) { const f = u32(at(s) + i * 4); if (f < DIFSECT) fatSectors.push(f); }
    s = u32(at(s) + size - 4);
  }
  const fat = (s: number) => { const f = fatSectors[Math.floor(s / (size / 4))]; return f === undefined ? END : u32(at(f) + (s % (size / 4)) * 4); };
  const chain = (start: number): Uint8Array => {
    const parts: number[] = [];
    for (let s = start; s < DIFSECT && parts.length <= count; s = fat(s)) parts.push(s);
    const out = new Uint8Array(parts.length * size);
    parts.forEach((s, i) => out.set(bytes.subarray(at(s), Math.min(at(s) + size, bytes.length)), i * size));
    return out;
  };
  const dir = chain(v.getUint32(48, true)), dv = new DataView(dir.buffer);
  const miniFat = chain(v.getUint32(60, true)), mv = new DataView(miniFat.buffer);
  const entry = (i: number) => {
    const o = i * 128, len = dv.getUint16(o + 64, true);
    let name = '';
    for (let k = 0; k < len / 2 - 1; k++) name += String.fromCharCode(dv.getUint16(o + k * 2, true));
    return { name, type: dir[o + 66], left: dv.getUint32(o + 68, true), right: dv.getUint32(o + 72, true), child: dv.getUint32(o + 76, true), start: dv.getUint32(o + 116, true), size: dv.getUint32(o + 120, true) };
  };
  const total = dir.length / 128, root = entry(0), miniStream = chain(root.start);
  const read = (start: number, len: number): Uint8Array => {
    if (len >= cutoff) return chain(start).slice(0, len);
    const out = new Uint8Array(len);
    for (let s = start, o = 0; o < len && s < DIFSECT; o += mini) {
      out.set(miniStream.subarray(s * mini, s * mini + Math.min(mini, len - o)), o);
      s = s * 4 + 4 <= miniFat.length ? mv.getUint32(s * 4, true) : END;
    }
    return out;
  };
  const out = new Map<string, Uint8Array>(), seen = new Set<number>();
  const walk = (i: number, path: string) => {
    if (i >= total || seen.has(i)) return;
    seen.add(i);
    const e = entry(i);
    walk(e.left, path);
    if (e.type === 2) out.set(path + e.name, read(e.start, e.size));
    else if (e.type === 1) walk(e.child, `${path}${e.name}/`);
    walk(e.right, path);
  };
  walk(root.child, '');
  return out;
}

interface Node { name: string; data?: Uint8Array; kids: Node[]; id: number; left: number; right: number; child: number; start: number }
/** Écrit un conteneur version 3 (secteurs de 512 octets) à partir de chemins et de contenus. */
export function writeCfb(files: Map<string, Uint8Array>): Uint8Array {
  const S = 512, M = 64, CUT = 4096;
  const make = (name: string, data?: Uint8Array): Node => ({ name, data, kids: [], id: 0, left: FREE, right: FREE, child: FREE, start: data?.length ? 0 : END });
  const root = make('Root Entry');
  for (const [path, data] of files) {
    const parts = path.split('/');
    let at = root;
    parts.forEach((p, i) => {
      let n = at.kids.find((k) => k.name === p);
      if (!n) at.kids.push(n = make(p, i === parts.length - 1 ? data : undefined));
      at = n;
    });
  }
  const nodes: Node[] = [root];
  // Les entrées d'un dossier forment un arbre trié par longueur de nom, puis par nom en capitales.
  const tree = (n: Node) => {
    n.kids.sort((a, b) => a.name.length - b.name.length || (a.name.toUpperCase() < b.name.toUpperCase() ? -1 : 1));
    for (const k of n.kids) { k.id = nodes.length; nodes.push(k); }
    const build = (lo: number, hi: number): number => {
      if (lo > hi) return FREE;
      const m = (lo + hi) >> 1, k = n.kids[m];
      k.left = build(lo, m - 1); k.right = build(m + 1, hi);
      return k.id;
    };
    n.child = build(0, n.kids.length - 1);
    n.kids.forEach(tree);
  };
  tree(root);
  const streams = nodes.filter((n) => n.data?.length), small = streams.filter((n) => n.data!.length < CUT), big = streams.filter((n) => n.data!.length >= CUT);
  const sec = (n: number) => Math.ceil(n / S);
  // Petits flux regroupés, puis table des secteurs.
  const miniFat: number[] = [];
  for (const n of small) { n.start = miniFat.length; const c = Math.ceil(n.data!.length / M); for (let i = 0; i < c; i++) miniFat.push(i === c - 1 ? END : miniFat.length + 1); }
  const miniStream = new Uint8Array(miniFat.length * M);
  for (const n of small) miniStream.set(n.data!, n.start * M);
  const dirSec = Math.ceil(nodes.length / 4), mfSec = sec(miniFat.length * 4), msSec = sec(miniStream.length);
  const body = dirSec + mfSec + msSec + big.reduce((a, n) => a + sec(n.data!.length), 0);
  let fatSec = 0, difSec = 0;
  for (;;) {
    const f = Math.ceil((body + fatSec + difSec) / 128), d = f > 109 ? Math.ceil((f - 109) / 127) : 0;
    if (f === fatSec && d === difSec) break;
    fatSec = f; difSec = d;
  }
  const out = new Uint8Array(S * (1 + body + fatSec + difSec)), v = new DataView(out.buffer);
  const fat = new Uint32Array(fatSec * 128).fill(FREE);
  const at = (s: number) => (s + 1) * S;
  let next = 0;
  const alloc = (n: number, mark?: number): number => {
    if (!n) return END;
    const s = next;
    for (let i = 0; i < n; i++) fat[s + i] = mark ?? (i === n - 1 ? END : s + i + 1);
    next += n;
    return s;
  };
  const difAt = alloc(difSec, DIFSECT), fatAt = alloc(fatSec, FATSECT), dirAt = alloc(dirSec), mfAt = alloc(mfSec), msAt = alloc(msSec);
  for (const n of big) { n.start = alloc(sec(n.data!.length)); out.set(n.data!, at(n.start)); }
  out.set(miniStream, at(msAt === END ? 0 : msAt));
  if (mfSec) for (let i = 0; i < mfSec * 128; i++) v.setUint32(at(mfAt) + i * 4, miniFat[i] ?? FREE, true);
  root.start = msAt;
  for (let i = 0; i < dirSec * 4; i++) {
    const o = at(dirAt) + i * 128, n = nodes[i];
    for (const k of [68, 72, 76]) v.setUint32(o + k, FREE, true);
    if (!n) continue;
    [...n.name].forEach((c, k) => v.setUint16(o + k * 2, c.charCodeAt(0), true));
    v.setUint16(o + 64, n.name.length * 2 + 2, true);
    out[o + 66] = i === 0 ? 5 : n.data ? 2 : 1;
    out[o + 67] = 1;
    v.setUint32(o + 68, n.left, true); v.setUint32(o + 72, n.right, true); v.setUint32(o + 76, n.child, true);
    v.setUint32(o + 116, i === 0 ? n.start : n.data ? n.start : 0, true);
    v.setUint32(o + 120, i === 0 ? miniStream.length : n.data?.length ?? 0, true);
  }
  fat.forEach((x, i) => v.setUint32(at(fatAt) + i * 4, x, true));
  // En-tête.
  out.set(SIGN);
  v.setUint16(24, 0x3e, true); v.setUint16(26, 3, true); v.setUint16(28, 0xfffe, true); v.setUint16(30, 9, true); v.setUint16(32, 6, true);
  v.setUint32(44, fatSec, true); v.setUint32(48, dirAt, true); v.setUint32(56, CUT, true);
  v.setUint32(60, mfAt, true); v.setUint32(64, mfSec, true); v.setUint32(68, difAt, true); v.setUint32(72, difSec, true);
  for (let i = 0; i < 109; i++) v.setUint32(76 + i * 4, i < fatSec ? fatAt + i : FREE, true);
  for (let d = 0; d < difSec; d++) {
    for (let i = 0; i < 127; i++) { const k = 109 + d * 127 + i; v.setUint32(at(difAt + d) + i * 4, k < fatSec ? fatAt + k : FREE, true); }
    v.setUint32(at(difAt + d) + 508, d === difSec - 1 ? END : difAt + d + 1, true);
  }
  return out;
}
