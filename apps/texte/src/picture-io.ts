// Images dans les fichiers : effets « cuits » dans les pixels pour Word et LibreOffice,
// réglages et image d'origine gardés à part pour que Texte puisse tout rouvrir et modifier.
// SPDX-License-Identifier: MPL-2.0
import type { JSONContent } from '@tiptap/core';
import { bakePicture, displayPicture, flipFx, hasFx, rotateFx, type PicFx } from '@suite/ui';

/** Préfixe du titre de l'image (docPr title en .docx, svg:title en .odt). */
export const PIC_MARK = 'texte-img:';

export interface PicMeta {
  wrap?: string; align?: string; x?: number; y?: number; fx?: PicFx | null;
  /** Largeur affichée (px), hors ombre. */
  w?: number;
  /** Nom du fichier de l'image d'origine (dans word/media ou Pictures). */
  orig?: string;
}

export interface PreparedPicture {
  /** Image à écrire dans le fichier (effets appliqués). */
  url: string; w: number; h: number;
  /** Largeur et hauteur de l'image sans l'ombre, pour la position. */
  boxW: number; boxH: number;
  attrs: Record<string, unknown>;
  /** Réglages à enregistrer, ou null si l'image n'a rien de particulier. */
  meta: PicMeta | null;
  /** Image d'origine à joindre au fichier, si les effets changent les pixels. */
  original: string | null;
}

/** Prépare une image du document pour l'enregistrement. */
export async function preparePicture(attrs: Record<string, unknown>, maxW: number): Promise<PreparedPicture> {
  const src = attrs.src as string;
  const fx = (attrs.fx as PicFx | null) ?? null;
  const shown = await displayPicture(src, fx);
  const floating = attrs.wrap === 'behind' || attrs.wrap === 'front';
  const w = Math.max(1, Math.min(Number(attrs.width) || shown.w, floating ? maxW * 1.5 : maxW));
  const h = (w * shown.h) / shown.w;
  const baked = hasFx(fx) ? await bakePicture(src, fx, w, h) : { url: src, w, h };
  const wrap = (attrs.wrap as string) ?? 'inline';
  const plain = wrap === 'inline' && (attrs.align ?? 'left') === 'left' && !hasFx(fx);
  const meta: PicMeta | null = plain ? null : {
    wrap, align: (attrs.align as string) ?? 'left', x: Number(attrs.x) || 0, y: Number(attrs.y) || 0, fx, w: Math.round(w),
  };
  return { url: baked.url, w: baked.w, h: baked.h, boxW: w, boxH: h, attrs, meta, original: hasFx(fx) ? src : null };
}

/** Lit les réglages enregistrés par Texte. */
export function readMeta(title: string | null | undefined): PicMeta | null {
  if (!title?.startsWith(PIC_MARK)) return null;
  try { return JSON.parse(title.slice(PIC_MARK.length)) as PicMeta; } catch { return null; }
}

/** Attributs de l'image à partir des réglages : l'image d'origine si elle est là, sinon l'image enregistrée. */
export function attrsFromMeta(meta: PicMeta, saved: string, original: string | null, alt: string, width?: number): Record<string, unknown> {
  const base = { alt, wrap: meta.wrap ?? 'inline', align: meta.align ?? 'left', x: meta.x ?? 0, y: meta.y ?? 0 };
  if (original) return { ...base, src: original, fx: meta.fx ?? null, width: meta.w ?? width };
  // L'image d'origine manque (fichier retouché ailleurs) : on garde l'image telle qu'enregistrée.
  return { ...base, src: saved, width };
}

/** Réglages Word (rognage, rotation, miroir, couleurs, contour, ombre) d'une image en DrawingML. */
export function drawingMlFx(el: Element): PicFx | null {
  const get = (tag: string) => el.getElementsByTagName(tag)[0] as Element | undefined;
  let fx: PicFx = {};
  const src = get('a:srcRect');
  if (src) {
    const v = (k: string) => (Number(src.getAttribute(k)) || 0) / 100000;
    const l = v('l'), t = v('t'), r = v('r'), b = v('b');
    if (l || t || r || b) fx.crop = { x: Math.max(0, l), y: Math.max(0, t), w: Math.min(1, 1 - l - r), h: Math.min(1, 1 - t - b) };
  }
  const xfrm = get('a:xfrm');
  if (xfrm?.getAttribute('flipH') === '1') fx = flipFx(fx, true);
  if (xfrm?.getAttribute('flipV') === '1') fx = flipFx(fx, false);
  const turns = ((Math.round((Number(xfrm?.getAttribute('rot')) || 0) / 60000 / 90) % 4) + 4) % 4;
  for (let i = 0; i < turns; i++) fx = rotateFx(fx, true);
  if (get('a:grayscl')) fx.color = 'gray';
  if (get('a:biLevel')) fx.color = 'bw';
  const lum = get('a:lum');
  if (lum) {
    const br = Math.round((Number(lum.getAttribute('bright')) || 0) / 1000), ct = Math.round((Number(lum.getAttribute('contrast')) || 0) / 1000);
    if (br) fx.bright = Math.max(-100, Math.min(100, br));
    if (ct) fx.contrast = Math.max(-100, Math.min(100, ct));
  }
  const ln = Array.from(el.getElementsByTagName('a:ln')).find((n) => n.parentElement?.localName === 'spPr');
  if (ln && !ln.getElementsByTagName('a:noFill')[0]) {
    const c = ln.getElementsByTagName('a:srgbClr')[0]?.getAttribute('val');
    const wd = Math.round((Number(ln.getAttribute('w')) || 9525) / 9525);
    if (c || ln.getElementsByTagName('a:solidFill')[0]) fx.border = { color: `#${c ?? '000000'}`, width: Math.max(1, wd) };
  }
  if (get('a:outerShdw')) fx.shadow = true;
  const geom = get('a:prstGeom');
  if (geom?.getAttribute('prst') === 'roundRect') {
    const adj = geom.getElementsByTagName('a:gd')[0]?.getAttribute('fmla');
    const n = adj ? Number(/val\s+(\d+)/.exec(adj)?.[1]) : 16667;
    fx.radius = Math.min(0.5, (n || 16667) / 100000);
  }
  return Object.keys(fx).length ? fx : null;
}

/** Habillage Word d'une image ancrée (wp:anchor). */
export function anchorWrap(anchor: Element): { wrap: string; align: string; x: number; y: number } {
  const kid = (n: string) => Array.from(anchor.children).find((c) => c.localName === n);
  const posH = kid('positionH'), posV = kid('positionV');
  const hAlign = posH?.getElementsByTagName('wp:align')[0]?.textContent ?? '';
  const x = Math.round((Number(posH?.getElementsByTagName('wp:posOffset')[0]?.textContent) || 0) / 9525);
  const y = Math.round((Number(posV?.getElementsByTagName('wp:posOffset')[0]?.textContent) || 0) / 9525);
  const align = hAlign === 'center' ? 'center' : hAlign === 'right' || hAlign === 'outside' ? 'right' : 'left';
  if (kid('wrapNone')) return { wrap: anchor.getAttribute('behindDoc') === '1' ? 'behind' : 'front', align, x, y };
  if (kid('wrapTopAndBottom')) return { wrap: 'top', align, x, y };
  // Encadré, rapproché ou au travers : l'image flotte du côté où elle est placée.
  const side = hAlign ? align : x > 200 ? 'right' : 'left';
  return { wrap: side === 'right' ? 'right' : 'left', align: side, x, y };
}

/** Copie du document où les effets d'image sont appliqués aux pixels (HTML, RTF). */
export async function flattenDocImages(doc: JSONContent, maxW: number): Promise<JSONContent> {
  const walk = async (n: JSONContent): Promise<JSONContent> => {
    if (n.type === 'image' && n.attrs && hasFx(n.attrs.fx as PicFx)) {
      const p = await preparePicture(n.attrs, maxW);
      return { ...n, attrs: { ...n.attrs, src: p.url, width: Math.round(p.w), height: Math.round(p.h), fx: null } };
    }
    return n.content ? { ...n, content: await Promise.all(n.content.map(walk)) } : n;
  };
  return walk(doc);
}
