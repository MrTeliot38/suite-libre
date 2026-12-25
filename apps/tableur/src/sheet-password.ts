// Mot de passe de protection d'une feuille : empreintes d'Excel (récente et ancienne) et de LibreOffice.
// SPDX-License-Identifier: MPL-2.0
import { sha512, sha384, sha256 } from '@noble/hashes/sha2.js';
import { sha1 } from '@noble/hashes/legacy.js';
import type { Protection } from './model';

const utf16 = (t: string) => { const b = new Uint8Array(t.length * 2); for (let i = 0; i < t.length; i++) { b[2 * i] = t.charCodeAt(i) & 255; b[2 * i + 1] = t.charCodeAt(i) >> 8; } return b; };
const b64 = (b: Uint8Array) => btoa(String.fromCharCode(...b));
const unb64 = (t: string) => Uint8Array.from(atob(t), (c) => c.charCodeAt(0));
const HASHES: Record<string, (b: Uint8Array) => Uint8Array> = { 'SHA-512': sha512, 'SHA-384': sha384, 'SHA-256': sha256, 'SHA-1': sha1 };

/** Empreinte d'Excel : sel + mot de passe, puis des milliers de tours pour ralentir les essais. */
function excelHash(alg: string, password: string, salt: string, spin: number): string | null {
  const fn = HASHES[alg];
  if (!fn) return null;
  const s = unb64(salt), p = utf16(password), first = new Uint8Array(s.length + p.length);
  first.set(s); first.set(p, s.length);
  let h = fn(first);
  const buf = new Uint8Array(h.length + 4), dv = new DataView(buf.buffer);
  for (let i = 0; i < spin; i++) { buf.set(h); dv.setUint32(h.length, i, true); h = fn(buf); }
  return b64(h);
}
/** Ancienne empreinte sur 16 bits (Excel 97 à 2010). */
export function legacyHash(password: string): string {
  let h = 0;
  for (let i = password.length - 1; i >= 0; i--) { h = ((h >> 14) & 1) | ((h << 1) & 0x7fff); h ^= password.charCodeAt(i) & 0xff; }
  h = ((h >> 14) & 1) | ((h << 1) & 0x7fff);
  return ((h ^ password.length ^ 0xce4b) & 0xffff).toString(16).toUpperCase().padStart(4, '0');
}
const odfKey = (password: string) => b64(sha256(new TextEncoder().encode(password)));

/** Empreintes d'un nouveau mot de passe, lisibles par Excel et par LibreOffice. */
export function protectWith(password: string): Pick<Protection, 'hash' | 'odf'> {
  if (!password) return {};
  const salt = b64(crypto.getRandomValues(new Uint8Array(16)));
  return { hash: { alg: 'SHA-512', salt, spin: 100_000, hash: excelHash('SHA-512', password, salt, 100_000)! }, odf: odfKey(password) };
}
export const hasPassword = (p: Protection) => !!(p.hash || p.odf);
/** Le mot de passe est-il le bon ? */
export function checkPassword(p: Protection, password: string): boolean {
  if (!hasPassword(p)) return true;
  if (p.hash) {
    if (p.hash.alg === 'legacy') { if (legacyHash(password) === p.hash.hash.toUpperCase().padStart(4, '0')) return true; }
    else if (excelHash(p.hash.alg, password, p.hash.salt ?? '', Math.min(p.hash.spin ?? 0, 10_000_000)) === p.hash.hash) return true;
  }
  return !!p.odf && (odfKey(password) === p.odf || b64(sha1(new TextEncoder().encode(password))) === p.odf);
}
