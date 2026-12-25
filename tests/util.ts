// SPDX-License-Identifier: MPL-2.0
import JSZip from 'jszip';
/** Contenu d'un Blob, y compris quand le faux navigateur n'a pas arrayBuffer(). */
export const bytes = (b: Blob): Promise<ArrayBuffer> => new Promise((ok, ko) => { const r = new FileReader(); r.onload = () => ok(r.result as ArrayBuffer); r.onerror = () => ko(r.error); r.readAsArrayBuffer(b); });
/** Texte d'un fichier contenu dans un document .docx, .xlsx, .odt… */
export async function part(b: Blob, path: string): Promise<string> {
  const f = (await JSZip.loadAsync(await bytes(b))).file(path);
  if (!f) throw new Error(`Fichier absent : ${path}`);
  return f.async('string');
}
/** Vérifie que chaque morceau XML du document est bien formé. */
export async function wellFormed(b: Blob): Promise<string[]> {
  const zip = await JSZip.loadAsync(await bytes(b)), bad: string[] = [];
  for (const name of Object.keys(zip.files)) {
    if (!/\.(xml|rels)$/.test(name)) continue;
    const doc = new DOMParser().parseFromString(await zip.file(name)!.async('string'), 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) bad.push(name);
  }
  return bad;
}
