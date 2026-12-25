// Fichiers protégés par mot de passe, lus et écrits sur l'appareil.
// Office : MS-OFFCRYPTO (chiffrement « agile » AES-256 en écriture ; « agile » et « standard » en lecture).
// OpenDocument : AES-256-CBC et PBKDF2 (ODF 1.2) en écriture ; aussi AES-GCM et Argon2id (LibreOffice récent) en lecture.
// SPDX-License-Identifier: MPL-2.0
import JSZip from 'jszip';
import pako from 'pako';
import { cbc, ecb, gcm } from '@noble/ciphers/aes.js';
import { argon2id } from '@noble/hashes/argon2.js';
import { hmac } from '@noble/hashes/hmac.js';
import { sha1 } from '@noble/hashes/legacy.js';
import { pbkdf2 } from '@noble/hashes/pbkdf2.js';
import { sha256, sha384, sha512 } from '@noble/hashes/sha2.js';
import { concatBytes, randomBytes } from '@noble/hashes/utils.js';
import { isCfb, readCfb, writeCfb } from './cfb';

/** Mot de passe refusé. */
export class WrongPassword extends Error {}
/** Protection d'un type que l'on ne sait pas lire. */
export class UnknownProtection extends Error {}

type Bytes = Uint8Array;
const HASHES = { SHA1: sha1, 'SHA-1': sha1, SHA256: sha256, 'SHA-256': sha256, SHA384: sha384, 'SHA-384': sha384, SHA512: sha512, 'SHA-512': sha512 } as const;
type HashFn = ((m: Bytes) => Bytes) & { outputLen: number };
const hashOf = (name: string | null): HashFn => { const f = HASHES[(name ?? '') as keyof typeof HASHES]; if (!f) throw new UnknownProtection(name ?? ''); return f; };
const utf16 = (s: string): Bytes => { const b = new Uint8Array(s.length * 2); for (let i = 0; i < s.length; i++) { b[i * 2] = s.charCodeAt(i) & 255; b[i * 2 + 1] = s.charCodeAt(i) >> 8; } return b; };
const utf8 = (s: string): Bytes => new TextEncoder().encode(s);
const le32 = (n: number): Bytes => new Uint8Array([n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255]);
const b64 = (b: Bytes): string => { let s = ''; for (const x of b) s += String.fromCharCode(x); return btoa(s); };
const unb64 = (s: string | null): Bytes => Uint8Array.from(atob((s ?? '').replace(/\s/g, '')), (c) => c.charCodeAt(0));
const fit = (b: Bytes, n: number, pad = 0x36): Bytes => { if (b.length >= n) return b.slice(0, n); const o = new Uint8Array(n).fill(pad); o.set(b); return o; };
const pad16 = (b: Bytes): Bytes => (b.length % 16 ? fit(b, Math.ceil(b.length / 16) * 16, 0) : b);
const same = (a: Bytes, b: Bytes): boolean => a.length === b.length && a.every((x, i) => x === b[i]);
const RAW = { disablePadding: true };
const enc = (key: Bytes, iv: Bytes, d: Bytes): Bytes => cbc(key, iv, RAW).encrypt(pad16(d));
const dec = (key: Bytes, iv: Bytes, d: Bytes): Bytes => cbc(key, iv, RAW).decrypt(d.subarray(0, d.length - (d.length % 16)));

/** Répète l'empreinte `spin` fois : c'est ce qui rend les essais de mots de passe coûteux. */
function stretch(hash: HashFn, salt: Bytes, password: string, spin: number): Bytes {
  let h = hash(concatBytes(salt, utf16(password)));
  const buf = new Uint8Array(4 + h.length), v = new DataView(buf.buffer);
  for (let i = 0; i < spin; i++) { v.setUint32(0, i, true); buf.set(h, 4); h = hash(buf); }
  return h;
}

// ---------- Office, chiffrement « agile » (Office 2010 et suivants) ----------
const BLOCK = {
  input: [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79], value: [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e], key: [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6],
  hmacKey: [0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6], hmacValue: [0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33],
};
const SEG = 4096;
function segments(data: Bytes, hash: HashFn, salt: Bytes, block: number, run: (iv: Bytes, part: Bytes) => Bytes): Bytes {
  const out = new Uint8Array(Math.ceil(data.length / 16) * 16);
  for (let i = 0, o = 0; o < data.length; i++, o += SEG) out.set(run(fit(hash(concatBytes(salt, le32(i))), block), data.subarray(o, Math.min(o + SEG, data.length))), o);
  return out;
}

// La dérivation du mot de passe est gardée en mémoire le temps de la session : Ctrl+S reste rapide.
const derived = new Map<string, { salt: Bytes; h: Bytes }>();
const SPIN = 100000;

function encryptOoxml(data: Bytes, password: string): Bytes {
  let d = derived.get(password);
  if (!d) { const salt = randomBytes(16); derived.set(password, d = { salt, h: stretch(sha512, salt, password, SPIN) }); }
  const pw = (b: number[]) => fit(sha512(concatBytes(d.h, new Uint8Array(b))), 32);
  const keySalt = randomBytes(16), key = randomBytes(32), verifier = randomBytes(16), mac = randomBytes(64);
  const iv = (b: number[]) => fit(sha512(concatBytes(keySalt, new Uint8Array(b))), 16);
  const size = new Uint8Array(8);
  new DataView(size.buffer).setUint32(0, data.length, true);
  const pack = concatBytes(size, segments(data, sha512, keySalt, 16, (v, p) => enc(key, v, p)));
  const attrs = (salt: Bytes) => `saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="${b64(salt)}"`;
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">' +
    `<keyData ${attrs(keySalt)}/>` +
    `<dataIntegrity encryptedHmacKey="${b64(enc(key, iv(BLOCK.hmacKey), mac))}" encryptedHmacValue="${b64(enc(key, iv(BLOCK.hmacValue), hmac(sha512, mac, pack)))}"/>` +
    `<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><p:encryptedKey spinCount="${SPIN}" ${attrs(d.salt)} ` +
    `encryptedVerifierHashInput="${b64(enc(pw(BLOCK.input), d.salt, verifier))}" encryptedVerifierHashValue="${b64(enc(pw(BLOCK.value), d.salt, sha512(verifier)))}" encryptedKeyValue="${b64(enc(pw(BLOCK.key), d.salt, key))}"/></keyEncryptor></keyEncryptors></encryption>`;
  // « DataSpaces » : description attendue par Office de ce qui est chiffré et comment.
  const str = (s: string) => { const b = utf16(s); return concatBytes(le32(b.length), fit(b, Math.ceil(b.length / 4) * 4, 0)); };
  const ver = concatBytes(le32(1), le32(1), le32(1));
  const entry = concatBytes(le32(1), le32(0), str('EncryptedPackage'), str('StrongEncryptionDataSpace'));
  const id = str('{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}');
  return writeCfb(new Map<string, Bytes>([
    ['\x06DataSpaces/Version', concatBytes(str('Microsoft.Container.DataSpaces'), ver)],
    ['\x06DataSpaces/DataSpaceMap', concatBytes(le32(8), le32(1), le32(entry.length + 4), entry)],
    ['\x06DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace', concatBytes(le32(8), le32(1), str('StrongEncryptionTransform'))],
    ['\x06DataSpaces/TransformInfo/StrongEncryptionTransform/\x06Primary', concatBytes(le32(8 + id.length), le32(1), id, str('Microsoft.Container.EncryptionTransform'), ver, le32(0), le32(0), le32(0), le32(4))],
    ['EncryptionInfo', concatBytes(new Uint8Array([4, 0, 4, 0]), le32(0x40), utf8(xml))],
    ['EncryptedPackage', pack],
  ]));
}

const parse = (b: Bytes): Document => new DOMParser().parseFromString(new TextDecoder().decode(b), 'application/xml');
const all = (d: Document | Element, name: string): Element[] => [...d.getElementsByTagName('*')].filter((e) => e.localName === name);

function decryptOoxml(files: Map<string, Bytes>, password: string): Bytes {
  const info = files.get('EncryptionInfo')!, pack = files.get('EncryptedPackage');
  if (!pack) throw new UnknownProtection('EncryptedPackage');
  const v = new DataView(info.buffer, info.byteOffset, info.byteLength);
  const total = new DataView(pack.buffer, pack.byteOffset, pack.byteLength).getUint32(0, true), body = pack.subarray(8);
  const major = v.getUint16(0, true), minor = v.getUint16(2, true);
  if (major === 4 && minor === 4) {
    const xml = parse(info.subarray(8)), kd = all(xml, 'keyData')[0], ek = all(xml, 'encryptedKey')[0];
    if (!kd || !ek || kd.getAttribute('cipherAlgorithm') !== 'AES' || !/CBC$/.test(kd.getAttribute('cipherChaining') ?? '')) throw new UnknownProtection('agile');
    const hash = hashOf(ek.getAttribute('hashAlgorithm')), salt = unb64(ek.getAttribute('saltValue')), len = Number(ek.getAttribute('keyBits')) / 8;
    const iv = fit(salt, Number(ek.getAttribute('blockSize')));
    const h = stretch(hash, salt, password, Math.min(10_000_000, Number(ek.getAttribute('spinCount'))));
    const open = (b: number[], attr: string) => dec(fit(hash(concatBytes(h, new Uint8Array(b))), len), iv, unb64(ek.getAttribute(attr)));
    const size = hash.outputLen;
    if (!same(hash(open(BLOCK.input, 'encryptedVerifierHashInput').slice(0, Number(ek.getAttribute('saltSize')))), open(BLOCK.value, 'encryptedVerifierHashValue').slice(0, size))) throw new WrongPassword();
    const key = open(BLOCK.key, 'encryptedKeyValue').slice(0, Number(kd.getAttribute('keyBits')) / 8);
    return segments(pad16(body), hashOf(kd.getAttribute('hashAlgorithm')), unb64(kd.getAttribute('saltValue')), Number(kd.getAttribute('blockSize')), (x, p) => dec(key, x, p)).slice(0, total);
  }
  if (minor === 2 && major >= 2 && major <= 4) {
    // « Standard » (Office 2007) : AES en ECB, empreinte SHA-1 répétée 50 000 fois.
    const head = v.getUint32(8, true), alg = v.getUint32(12 + 8, true), bits = v.getUint32(12 + 16, true) || 128;
    if (alg && (alg < 0x660e || alg > 0x6610)) throw new UnknownProtection('standard');
    let o = 12 + head;
    const take = (n: number) => info.slice(o, o += n);
    o += 4;
    const salt = take(16), verifier = take(16);
    o += 4;
    const value = take(32);
    const h = sha1(concatBytes(stretch(sha1, salt, password, 50000), le32(0)));
    const x = (n: number) => sha1(new Uint8Array(64).fill(n).map((b, i) => b ^ (h[i] ?? 0)));
    const key = concatBytes(x(0x36), x(0x5c)).slice(0, bits / 8), aes = (d: Bytes) => ecb(key, RAW).decrypt(d);
    if (!same(sha1(aes(verifier)), aes(value).slice(0, 20))) throw new WrongPassword();
    return aes(body.subarray(0, body.length - (body.length % 16))).slice(0, total);
  }
  throw new UnknownProtection(`${major}.${minor}`);
}

// ---------- OpenDocument ----------
const MANIFEST = 'META-INF/manifest.xml';
async function deriveOdf(start: Bytes, salt: Bytes, iterations: number, dkLen: number): Promise<Bytes> {
  const subtle = globalThis.crypto?.subtle;
  if (subtle) {
    try {
      const k = await subtle.importKey('raw', start as BufferSource, 'PBKDF2', false, ['deriveBits']);
      return new Uint8Array(await subtle.deriveBits({ name: 'PBKDF2', hash: 'SHA-1', salt: salt as BufferSource, iterations }, k, dkLen * 8));
    } catch { /* on calcule nous-mêmes */ }
  }
  return pbkdf2(sha1, start, salt, { c: iterations, dkLen });
}

async function encryptOdf(data: Bytes, password: string): Promise<Bytes> {
  const zip = await JSZip.loadAsync(data), out = new JSZip();
  const mime = await zip.file('mimetype')!.async('uint8array');
  out.file('mimetype', mime, { compression: 'STORE' });
  const start = sha256(utf8(password)), salt = randomBytes(16), iterations = 100000;
  // Un seul sel pour tout le document : la clé n'est calculée qu'une fois ; chaque fichier a son propre vecteur initial.
  const key = await deriveOdf(start, salt, iterations, 32);
  const info = new Map<string, { size: number; iv: Bytes; sum: Bytes }>();
  for (const [path, f] of Object.entries(zip.files)) {
    if (f.dir || path === 'mimetype' || path.startsWith('META-INF/')) continue;
    const plain = await f.async('uint8array'), packed = pako.deflateRaw(plain), iv = randomBytes(16);
    out.file(path, cbc(key, iv).encrypt(packed), { compression: 'STORE' });
    info.set(path, { size: plain.length, iv, sum: sha256(packed.subarray(0, 1024)) });
  }
  const xml = parse(await zip.file(MANIFEST)!.async('uint8array')), root = xml.documentElement, ns = root.namespaceURI!;
  const attr = (e: Element, k: string, v: string) => e.setAttributeNS(ns, `manifest:${k}`, v);
  const listed = new Map(all(root, 'file-entry').map((e) => [e.getAttributeNS(ns, 'full-path')!, e]));
  for (const [path, i] of info) {
    let e = listed.get(path);
    if (!e) { e = xml.createElementNS(ns, 'manifest:file-entry'); attr(e, 'full-path', path); attr(e, 'media-type', ''); root.append(e); }
    attr(e, 'size', String(i.size));
    const add = (parent: Element, name: string, a: Record<string, string>) => { const c = xml.createElementNS(ns, `manifest:${name}`); for (const [k, v] of Object.entries(a)) attr(c, k, v); parent.append(c); return c; };
    const d = add(e, 'encryption-data', { 'checksum-type': 'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0#sha256-1k', checksum: b64(i.sum) });
    add(d, 'algorithm', { 'algorithm-name': 'http://www.w3.org/2001/04/xmlenc#aes256-cbc', 'initialisation-vector': b64(i.iv) });
    add(d, 'key-derivation', { 'key-derivation-name': 'PBKDF2', 'key-size': '32', 'iteration-count': String(iterations), salt: b64(salt) });
    add(d, 'start-key-generation', { 'start-key-generation-name': 'http://www.w3.org/2000/09/xmldsig#sha256', 'key-size': '32' });
  }
  out.file(MANIFEST, `<?xml version="1.0" encoding="UTF-8"?>\n${new XMLSerializer().serializeToString(root)}`);
  return out.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

async function decryptOdf(zip: JSZip, manifest: Document, password: string): Promise<Bytes> {
  const keys = new Map<string, Promise<Bytes>>(), out = new JSZip();
  const get = (e: Element | undefined, k: string) => [...(e?.attributes ?? [])].find((a) => a.localName === k)?.value ?? null;
  const entries = all(manifest, 'file-entry');
  let whole: Bytes | undefined;
  for (const [path, f] of Object.entries(zip.files)) {
    if (f.dir || path === MANIFEST) continue;
    const raw = await f.async('uint8array');
    const data = all(entries.find((e) => get(e, 'full-path') === path) ?? manifest.createElement('x'), 'encryption-data')[0];
    if (!data) { out.file(path, raw, path === 'mimetype' ? { compression: 'STORE' } : {}); continue; }
    const alg = all(data, 'algorithm')[0], kd = all(data, 'key-derivation')[0], sk = all(data, 'start-key-generation')[0];
    const name = get(alg, 'algorithm-name') ?? '', iv = unb64(get(alg, 'initialisation-vector')), salt = unb64(get(kd, 'salt')), size = Number(get(kd, 'key-size') ?? 16);
    if (!/aes(128|192|256)-(cbc|gcm)$/.test(name)) throw new UnknownProtection(name);
    const start = (/sha256$/i.test(get(sk, 'start-key-generation-name') ?? '') ? sha256 : sha1)(utf8(password)), kdName = get(kd, 'key-derivation-name') ?? '';
    const id = `${kdName}|${b64(salt)}|${size}|${get(kd, 'iteration-count')}`;
    if (!keys.has(id)) keys.set(id, /argon2id/i.test(kdName)
      ? Promise.resolve().then(() => argon2id(start, salt, { t: Number(get(kd, 'argon2-iterations')), m: Number(get(kd, 'argon2-memory')), p: Number(get(kd, 'argon2-lanes')), dkLen: size }))
      : deriveOdf(start, salt, Number(get(kd, 'iteration-count') ?? 1024), size));
    const key = await keys.get(id)!;
    let packed: Bytes;
    try {
      if (/gcm$/.test(name)) packed = gcm(key, iv).decrypt(same(raw.subarray(0, iv.length), iv) ? raw.subarray(iv.length) : raw);
      else { const p = dec(key, iv, raw); packed = p.subarray(0, p.length - Math.min(16, p[p.length - 1] || 0)); }
    } catch { throw new WrongPassword(); }
    const sum = get(data, 'checksum');
    if (sum && !same(unb64(sum), (/sha256/i.test(get(data, 'checksum-type') ?? '') ? sha256 : sha1)(packed.subarray(0, 1024)))) throw new WrongPassword();
    let plain: Bytes;
    if (packed[0] === 0x50 && packed[1] === 0x4b) plain = packed;
    else { try { plain = pako.inflateRaw(packed); } catch { throw new WrongPassword(); } if (!plain) throw new WrongPassword(); }
    if (path === 'encrypted-package') whole = plain; else out.file(path, plain);
  }
  if (whole) return whole;
  for (const e of all(manifest, 'encryption-data')) e.remove();
  out.file(MANIFEST, new XMLSerializer().serializeToString(manifest));
  return out.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

// ---------- Ce que les applications utilisent ----------
const isZip = (b: Bytes) => b[0] === 0x50 && b[1] === 0x4b;
/** Le fichier demande-t-il un mot de passe pour être ouvert ? */
export async function isProtected(data: ArrayBuffer): Promise<boolean> {
  const b = new Uint8Array(data);
  try {
    if (isCfb(b)) return readCfb(b).has('EncryptionInfo');
    if (!isZip(b)) return false;
    const m = (await JSZip.loadAsync(b)).file(MANIFEST);
    return !!m && /encryption-data/.test(await m.async('string'));
  } catch { return false; }
}
/** Ouvre un fichier protégé. Lève `WrongPassword` ou `UnknownProtection`. */
export async function unprotect(data: ArrayBuffer, password: string): Promise<ArrayBuffer> {
  const b = new Uint8Array(data);
  let r: Bytes;
  if (isCfb(b)) r = decryptOoxml(readCfb(b), password);
  else { const zip = await JSZip.loadAsync(b); r = await decryptOdf(zip, parse(await zip.file(MANIFEST)!.async('uint8array')), password); }
  if (!isZip(r)) throw new WrongPassword();
  return r.slice().buffer;
}
/** Protège un fichier Office (.docx, .xlsx, .pptx) ou OpenDocument (.odt, .ods, .odp). */
export async function protect(data: ArrayBuffer, password: string): Promise<ArrayBuffer> {
  const b = new Uint8Array(data);
  const odf = !!(await JSZip.loadAsync(b)).file(MANIFEST);
  return (odf ? await encryptOdf(b, password) : encryptOoxml(b, password)).slice().buffer;
}

// ---------- Brouillons des documents protégés ----------
/** Chiffre un brouillon (récupération après une fermeture inattendue), pour ne rien laisser en clair sur l'appareil. */
const draftKeys = new Map<string, { salt: Bytes; key: Bytes }>();
export interface Sealed { salt: Bytes; iv: Bytes; data: Bytes }
export async function seal(value: unknown, password: string): Promise<Sealed> {
  let k = draftKeys.get(password);
  if (!k) { const salt = randomBytes(16); draftKeys.set(password, k = { salt, key: await deriveOdf(utf8(password), salt, 100000, 32) }); }
  const iv = randomBytes(12);
  return { salt: k.salt, iv, data: gcm(k.key, iv).encrypt(pako.deflate(utf8(JSON.stringify(value)))) };
}
export async function unseal<T>(s: Sealed, password: string): Promise<T> {
  const key = await deriveOdf(utf8(password), s.salt, 100000, 32);
  let raw: Bytes;
  try { raw = gcm(key, s.iv).decrypt(s.data); } catch { throw new WrongPassword(); }
  return JSON.parse(new TextDecoder().decode(pako.inflate(raw))) as T;
}
