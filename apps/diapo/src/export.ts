// Impression et PDF (diapositives, pages de notes, documents à 3 ou 6 par page) et export en images.
// SPDX-License-Identifier: MPL-2.0
import { h } from '@suite/ui';
import { toBlob } from 'html-to-image';
import JSZip from 'jszip';
import { SIZES, type Presentation } from './model';
import { fitTexts, renderSlide } from './render';
import { slideBg, themeOf } from './design';

export type PrintMode = 'slides' | 'notes' | 'handout3' | 'handout6';

/** Construit les pages à imprimer ; renvoie la fonction qui les retire. */
export function buildPrint(pres: Presentation, mode: PrintMode, hidden: boolean, a4 = false): () => void {
  const { w, h: hh } = SIZES[pres.size];
  const list = pres.slides.map((s, i) => ({ s, n: i + 1 })).filter((x) => hidden || !x.s.hidden);
  const root = h('div', { id: 'print-root', class: `print-${mode}` });
  const scaled = (s: (typeof list)[number], width: number) => {
    const v = renderSlide(s.s, pres, { number: s.n });
    v.style.transform = `scale(${width / w})`;
    v.style.transformOrigin = '0 0';
    return h('div', { class: 'print-slide', style: `width:${width}px;height:${(hh * width) / w}px` }, v);
  };
  if (mode === 'slides') {
    // Une diapositive par page, à la taille de la page (13,33 × 7,5 pouces en 16:9) ; sur Android, la page est une feuille A4 en paysage.
    const width = a4 ? Math.min(1120, (790 * w) / hh) : w;
    for (const s of list) root.append(h('div', { class: 'print-page slide-page' }, scaled(s, width)));
  } else if (mode === 'notes') {
    for (const s of list) root.append(h('div', { class: 'print-page notes-page' }, scaled(s, 620), h('div', { class: 'print-notes' }, s.s.notes)));
  } else {
    const per = mode === 'handout3' ? 3 : 6;
    for (let i = 0; i < list.length; i += per) {
      const page = h('div', { class: `print-page handout-page per-${per}` });
      for (const s of list.slice(i, i + per)) page.append(h('div', { class: 'handout-cell' }, scaled(s, per === 3 ? 330 : 320), per === 3 ? h('div', { class: 'handout-lines' }) : ''));
      root.append(page);
    }
  }
  const pageCss = mode === 'slides' ? `@page { size: ${w / 96}in ${hh / 96}in; margin: 0; }` : '@page { size: A4 portrait; margin: 12mm; }';
  const style = h('style', {}, pageCss);
  document.body.append(root, style);
  document.documentElement.classList.add('printing');
  requestAnimationFrame(() => fitTexts(root));
  return () => { root.remove(); style.remove(); document.documentElement.classList.remove('printing'); };
}

/** Chaque diapositive en image (PNG ou JPEG) ; plusieurs : une archive .zip. */
export async function slidesToImages(pres: Presentation, format: 'png' | 'jpeg', only?: number, scale = 1.5): Promise<{ blob: Blob; ext: string }> {
  const { w, h: hh } = SIZES[pres.size];
  const host = h('div', { style: `position:fixed;left:-20000px;top:0;width:${w}px;height:${hh}px;overflow:hidden` });
  document.body.append(host);
  const ext = format === 'png' ? 'png' : 'jpg';
  const shot = async (i: number) => {
    const v = renderSlide(pres.slides[i], pres, { number: i + 1 });
    host.replaceChildren(v);
    await document.fonts?.ready;
    await Promise.all([...v.querySelectorAll('img')].map((im) => (im.complete ? null : im.decode().catch(() => null))));
    fitTexts(v);
    // Couleur de fond de la diapositive elle-même (l'option remplace celle du nœud copié).
    const b = slideBg(pres.slides[i], themeOf(pres));
    const backgroundColor = b.type === 'color' ? b.color : b.type === 'gradient' ? b.from : '#ffffff';
    return (await toBlob(v, { pixelRatio: scale, width: w, height: hh, type: format === 'png' ? 'image/png' : 'image/jpeg', quality: 0.92, backgroundColor }))!;
  };
  try {
    if (only !== undefined) return { blob: await shot(only), ext };
    const zip = new JSZip();
    for (let i = 0; i < pres.slides.length; i++) zip.file(`diapositive-${String(i + 1).padStart(2, '0')}.${ext}`, await shot(i));
    return { blob: await zip.generateAsync({ type: 'blob' }), ext: 'zip' };
  } finally { host.remove(); }
}
