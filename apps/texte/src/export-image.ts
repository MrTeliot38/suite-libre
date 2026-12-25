// Export des pages en images (PNG ou JPEG). Plusieurs pages : une archive .zip.
// SPDX-License-Identifier: MPL-2.0
import { toCanvas } from 'html-to-image';
import JSZip from 'jszip';
import type { PageBox } from './pagination';

export async function pagesToImages(pageEl: HTMLElement, boxes: PageBox[],
  format: 'png' | 'jpeg', scale = 2): Promise<{ blob: Blob; ext: string; multiple: boolean }> {
  pageEl.classList.add('exporting');
  const canvas = await toCanvas(pageEl, {
    pixelRatio: scale,
    backgroundColor: '#ffffff',
    // On n'exporte ni les poignées de redimensionnement, ni les repères d'édition.
    filter: (n) => !(n instanceof HTMLElement && (n.matches('[data-resize-handle], .ink-resize, .pg-note-measure, .ProseMirror-gapcursor, .ProseMirror-separator')
      || (n instanceof HTMLImageElement && !n.getAttribute('src')))),
    style: { zoom: '1' },
  }).finally(() => pageEl.classList.remove('exporting'));
  const mime = format === 'png' ? 'image/png' : 'image/jpeg';
  const pages = boxes.length;
  const crop = (k: number) => new Promise<Blob>((resolve) => {
    const { px, py, g: { pageW, pageH } } = boxes[k];
    const c = document.createElement('canvas');
    c.width = Math.round(pageW * scale);
    c.height = Math.round(pageH * scale);
    const ctx = c.getContext('2d')!;
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, c.width, c.height);
    ctx.drawImage(canvas, Math.round(px * scale), Math.round(py * scale), c.width, c.height, 0, 0, c.width, c.height);
    c.toBlob((b) => resolve(b!), mime, 0.92);
  });
  if (pages === 1) return { blob: await crop(0), ext: format === 'png' ? 'png' : 'jpg', multiple: false };
  const zip = new JSZip();
  for (let k = 0; k < pages; k++) zip.file(`page-${String(k + 1).padStart(2, '0')}.${format === 'png' ? 'png' : 'jpg'}`, await crop(k));
  return { blob: await zip.generateAsync({ type: 'blob' }), ext: 'zip', multiple: true };
}
