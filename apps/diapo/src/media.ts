// Images : choix d'un fichier, réduction des très grandes photos, conversion en PNG des formats peu lus.
// SPDX-License-Identifier: MPL-2.0
import { h } from '@suite/ui';

export function pickImage(): Promise<File | null> {
  return new Promise((resolve) => {
    const input = h('input', { type: 'file', accept: 'image/png,image/jpeg,image/gif,image/webp,image/svg+xml', style: 'display:none' }) as HTMLInputElement;
    input.addEventListener('change', () => { resolve(input.files?.[0] ?? null); input.remove(); });
    input.addEventListener('cancel', () => { resolve(null); input.remove(); });
    document.body.append(input);
    input.click();
  });
}
export const readAsDataUrl = (b: Blob) => new Promise<string>((ok, ko) => { const r = new FileReader(); r.onload = () => ok(String(r.result)); r.onerror = () => ko(r.error); r.readAsDataURL(b); });

/** Image prête à poser : les très grandes photos sont réduites (2400 px au plus) pour garder des présentations légères. */
export async function loadPicture(file: Blob): Promise<{ src: string; w: number; h: number }> {
  let src = await readAsDataUrl(file);
  const img = new Image();
  img.src = src;
  await img.decode();
  let w = img.naturalWidth || 400, hh = img.naturalHeight || 300;
  const max = 2400;
  const vector = file.type === 'image/svg+xml', webp = file.type === 'image/webp';
  if (vector || webp || (file.type !== 'image/gif' && Math.max(w, hh) > max)) {
    const k = Math.min(vector ? 2 : 1, max / Math.max(w, hh));
    const cv = h('canvas', { width: String(Math.round(w * k)), height: String(Math.round(hh * k)) }) as HTMLCanvasElement;
    cv.getContext('2d')!.drawImage(img, 0, 0, cv.width, cv.height);
    src = cv.toDataURL(file.type === 'image/jpeg' ? 'image/jpeg' : 'image/png', 0.88);
    if (!vector) { w = cv.width; hh = cv.height; }
  }
  return { src, w, h: hh };
}

/** Données binaires d'une image en data URL. */
export function dataUrlBytes(src: string): { bytes: Uint8Array; mime: string; ext: string } | null {
  const m = /^data:([^;,]+)(;base64)?,(.*)$/s.exec(src);
  if (!m) return null;
  const mime = m[1];
  let bytes: Uint8Array;
  if (m[2]) {
    const bin = atob(m[3]);
    bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  } else bytes = new TextEncoder().encode(decodeURIComponent(m[3]));
  const ext = ({ 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/svg+xml': 'svg', 'image/webp': 'webp', 'image/bmp': 'bmp' } as Record<string, string>)[mime] ?? 'png';
  return { bytes, mime, ext };
}
export function bytesToDataUrl(bytes: Uint8Array, mime: string): string {
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return `data:${mime};base64,${btoa(bin)}`;
}
export const mimeOf = (path: string) => ({ png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', svg: 'image/svg+xml', webp: 'image/webp', bmp: 'image/bmp', emf: 'image/emf', wmf: 'image/wmf' } as Record<string, string>)[path.split('.').pop()!.toLowerCase()] ?? 'image/png';
