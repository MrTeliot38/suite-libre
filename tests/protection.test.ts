// Fichiers protégés par mot de passe.
// SPDX-License-Identifier: MPL-2.0
import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { isProtected, protect, seal, unprotect, unseal, WrongPassword } from '../packages/platform/src/crypt';
import { readCfb, writeCfb } from '../packages/platform/src/cfb';
import { writeXlsx } from '../apps/tableur/src/xlsx';
import { writeOds } from '../apps/tableur/src/ods';
import { bytes, wellFormed } from './util';
import { put, richBook } from './samples.test';

const list = async (b: ArrayBuffer) => { const z = await JSZip.loadAsync(b); const o: Record<string, string> = {}; for (const [k, f] of Object.entries(z.files)) if (!f.dir && !k.startsWith('META-INF')) o[k] = await f.async('string'); return o; };

describe('Mots de passe', () => {
  it('conteneur : petits et grands flux', () => {
    const files = new Map<string, Uint8Array>([['A', new Uint8Array(10).fill(1)], ['\x06D/x/y', new Uint8Array(70).fill(2)], ['Grand', new Uint8Array(9_000_000).fill(3)], ['Moyen', new Uint8Array(4096).fill(4)]]);
    const back = readCfb(writeCfb(files));
    expect([...back.keys()].sort()).toEqual([...files.keys()].sort());
    for (const [k, v] of files) { const b = back.get(k)!; expect(b.length).toBe(v.length); expect(Buffer.compare(Buffer.from(b), Buffer.from(v))).toBe(0); }
  });
  for (const [ext, write] of [['xlsx', writeXlsx], ['ods', writeOds]] as const) it(`.${ext} : aller-retour, mauvais mot de passe refusé`, async () => {
    const plain = (await bytes(await write(richBook().wb))) as ArrayBuffer, locked = await protect(plain, 'été 2026 €');
    expect(await isProtected(plain)).toBe(false);
    expect(await isProtected(locked)).toBe(true);
    await expect(unprotect(locked, 'autre')).rejects.toBeInstanceOf(WrongPassword);
    expect(await list(await unprotect(locked, 'été 2026 €'))).toEqual(await list(plain));
    if (ext === 'ods') expect(await wellFormed(new Blob([await unprotect(locked, 'été 2026 €')]))).toEqual([]);
    if (process.env.SAMPLES) await put(`protege.${ext}`, new Blob([locked]));
  });
  it('brouillon chiffré', async () => {
    const s = await seal({ a: 'é' }, 'x');
    expect(await unseal(s, 'x')).toEqual({ a: 'é' });
    await expect(unseal(s, 'y')).rejects.toBeInstanceOf(WrongPassword);
  });
});
