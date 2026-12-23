// Retouches d'image partagées par Texte, Tableur et Diapo : rotation, miroir, rognage, couleur,
// bordure, coins arrondis, ombre, compression. Tout se fait sur l'appareil (canvas), sans réseau.
// L'image d'origine est gardée : les réglages ne sont « cuits » dans les pixels qu'à l'enregistrement.
// SPDX-License-Identifier: MPL-2.0
import { $L } from './i18n';
import { h } from './dom';
import { openDialog } from './dialog';

/** Rognage en fractions (0 à 1) de l'image déjà tournée et retournée. */
export interface Crop { x: number; y: number; w: number; h: number }
export type ColorMode = 'normal' | 'gray' | 'bw';
export interface PicFx {
  rot?: 0 | 90 | 180 | 270;
  flipH?: boolean;
  flipV?: boolean;
  crop?: Crop;
  color?: ColorMode;
  /** Luminosité et contraste, de -100 à 100. */
  bright?: number;
  contrast?: number;
  /** Bordure : couleur et épaisseur en pixels d'écran (à la taille affichée). */
  border?: { color: string; width: number };
  /** Coins arrondis, en fraction du plus petit côté (0 à 0,5). */
  radius?: number;
  shadow?: boolean;
}

const clean = (fx: PicFx | null | undefined): PicFx => fx ?? {};
/** Réglages qui modifient les pixels (rotation, rognage, couleur). */
export const changesPixels = (fx?: PicFx | null): boolean => {
  const f = clean(fx);
  return !!(f.rot || f.flipH || f.flipV || (f.crop && (f.crop.x > 0 || f.crop.y > 0 || f.crop.w < 1 || f.crop.h < 1))
    || (f.color && f.color !== 'normal') || f.bright || f.contrast);
};
/** Réglages de style (bordure, coins, ombre). */
export const hasStyle = (fx?: PicFx | null): boolean => { const f = clean(fx); return !!((f.border && f.border.width > 0) || f.radius || f.shadow); };
export const hasFx = (fx?: PicFx | null): boolean => changesPixels(fx) || hasStyle(fx);

export function loadImage(src: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error($L('image illisible')));
    img.src = src;
  });
}
const canvas = (w: number, h: number) => { const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(w)); c.height = Math.max(1, Math.round(h)); return c; };

/** Image tournée et retournée (sans rognage). */
function oriented(img: HTMLImageElement, fx: PicFx): HTMLCanvasElement {
  const rot = fx.rot ?? 0, side = rot === 90 || rot === 270;
  const w = img.naturalWidth || 1, hh = img.naturalHeight || 1;
  const c = canvas(side ? hh : w, side ? w : hh);
  const ctx = c.getContext('2d')!;
  ctx.translate(c.width / 2, c.height / 2);
  ctx.rotate((rot * Math.PI) / 180);
  ctx.scale(fx.flipH ? -1 : 1, fx.flipV ? -1 : 1);
  ctx.drawImage(img, -w / 2, -hh / 2);
  return c;
}

function adjustColors(c: HTMLCanvasElement, fx: PicFx): void {
  const mode = fx.color ?? 'normal', b = (fx.bright ?? 0) * 2.55, k = Math.max(0, (100 + (fx.contrast ?? 0)) / 100);
  if (mode === 'normal' && !b && k === 1) return;
  const ctx = c.getContext('2d')!;
  const d = ctx.getImageData(0, 0, c.width, c.height), p = d.data;
  const f = (v: number) => (v - 128) * k + 128 + b;
  for (let i = 0; i < p.length; i += 4) {
    let r = p[i], g = p[i + 1], bl = p[i + 2];
    if (mode !== 'normal') { const y = 0.299 * r + 0.587 * g + 0.114 * bl; r = g = bl = y; }
    r = f(r); g = f(g); bl = f(bl);
    if (mode === 'bw') { const v = r >= 128 ? 255 : 0; r = g = bl = v; }
    p[i] = r; p[i + 1] = g; p[i + 2] = bl;
  }
  ctx.putImageData(d, 0, 0);
}

/** Tourne, retourne, rogne et ajuste les couleurs ; renvoie un canvas à la résolution d'origine. */
async function process(src: string, fx: PicFx): Promise<HTMLCanvasElement> {
  const img = await loadImage(src);
  const o = oriented(img, fx);
  const cr = fx.crop ?? { x: 0, y: 0, w: 1, h: 1 };
  const sx = Math.round(cr.x * o.width), sy = Math.round(cr.y * o.height);
  const sw = Math.max(1, Math.round(cr.w * o.width)), sh = Math.max(1, Math.round(cr.h * o.height));
  const c = canvas(sw, sh);
  c.getContext('2d')!.drawImage(o, sx, sy, sw, sh, 0, 0, sw, sh);
  adjustColors(c, fx);
  return c;
}

const isJpeg = (src: string) => /^data:image\/jpe?g/i.test(src);
const cache = new Map<string, Promise<{ url: string; w: number; h: number }>>();
const keyOf = (src: string, fx: PicFx, extra = '') => `${src.length}:${src.slice(-64)}:${JSON.stringify(fx)}:${extra}`;

/**
 * Image affichée à l'écran : rotation, miroir, rognage et couleur appliqués.
 * La bordure, les coins et l'ombre sont dessinés par CSS (voir `pictureStyle`).
 */
export function displayPicture(src: string, fx?: PicFx | null): Promise<{ url: string; w: number; h: number }> {
  const f = clean(fx);
  if (!changesPixels(f)) return loadImage(src).then((i) => ({ url: src, w: i.naturalWidth || 1, h: i.naturalHeight || 1 }), () => ({ url: src, w: 300, h: 200 }));
  const key = keyOf(src, f);
  let p = cache.get(key);
  if (!p) {
    p = process(src, f).then((c) => ({ url: c.toDataURL(isJpeg(src) ? 'image/jpeg' : 'image/png', 0.92), w: c.width, h: c.height }));
    cache.set(key, p);
    if (cache.size > 40) cache.delete(cache.keys().next().value!);
  }
  return p;
}

/** Proportions (largeur / hauteur) de l'image une fois tournée et rognée, sans la charger deux fois. */
export async function pictureRatio(src: string, fx?: PicFx | null): Promise<number> {
  const r = await displayPicture(src, fx);
  return r.w / r.h;
}

/** Bordure, coins arrondis et ombre à l'écran, pour une image affichée en `w` pixels de large. */
export function pictureStyle(fx: PicFx | null | undefined, w: number, hgt: number): Partial<CSSStyleDeclaration> {
  const f = clean(fx);
  return {
    border: f.border && f.border.width > 0 ? `${f.border.width}px solid ${f.border.color}` : '',
    borderRadius: f.radius ? `${Math.round(f.radius * Math.min(w, hgt))}px` : '',
    boxShadow: f.shadow ? '3px 4px 10px rgba(0,0,0,.35)' : '',
    boxSizing: 'border-box',
  };
}

/**
 * Image définitive pour l'enregistrement (Word, OpenDocument, Excel, RTF, HTML…) : tous les réglages
 * sont appliqués, y compris la bordure, les coins et l'ombre. `w` × `h` : taille affichée en pixels.
 * Renvoie l'image et la taille à donner au cadre (l'ombre ajoute une marge à droite et en bas).
 */
export async function bakePicture(src: string, fx: PicFx | null | undefined, w: number, hgt: number): Promise<{ url: string; w: number; h: number }> {
  const f = clean(fx);
  if (!hasFx(f)) return { url: src, w, h: hgt };
  const base = await process(src, f);
  // Résolution : celle de l'image rognée, sans dépasser deux fois la taille affichée.
  const scale = Math.max(1, Math.min(base.width / w, 2));
  const W = Math.round(w * scale), H = Math.round(hgt * scale);
  const pad = f.shadow ? Math.round(12 * scale) : 0;
  const c = canvas(W + pad, H + pad);
  const ctx = c.getContext('2d')!;
  const r = f.radius ? f.radius * Math.min(W, H) : 0;
  const path = () => { ctx.beginPath(); ctx.roundRect ? ctx.roundRect(0, 0, W, H, r) : ctx.rect(0, 0, W, H); };
  if (f.shadow) {
    ctx.save(); ctx.shadowColor = 'rgba(0,0,0,.35)'; ctx.shadowBlur = 10 * scale; ctx.shadowOffsetX = 3 * scale; ctx.shadowOffsetY = 4 * scale;
    path(); ctx.fillStyle = '#fff'; ctx.fill(); ctx.restore();
  }
  ctx.save(); path(); ctx.clip(); ctx.drawImage(base, 0, 0, W, H); ctx.restore();
  if (f.border && f.border.width > 0) {
    const bw = f.border.width * scale;
    ctx.save(); ctx.lineWidth = bw; ctx.strokeStyle = f.border.color;
    ctx.beginPath();
    ctx.roundRect ? ctx.roundRect(bw / 2, bw / 2, W - bw, H - bw, Math.max(0, r - bw / 2)) : ctx.rect(bw / 2, bw / 2, W - bw, H - bw);
    ctx.stroke(); ctx.restore();
  }
  const opaque = !r && !pad && isJpeg(src);
  return { url: c.toDataURL(opaque ? 'image/jpeg' : 'image/png', 0.9), w: w + pad / scale, h: hgt + pad / scale };
}

// ---------- Rotation et miroir (le rognage suit) ----------
export function rotateFx(fx: PicFx | null | undefined, clockwise: boolean): PicFx {
  const f = { ...clean(fx) };
  const rot = (((f.rot ?? 0) + (clockwise ? 90 : 270)) % 360) as PicFx['rot'];
  f.rot = rot;
  if (f.crop) { const c = f.crop; f.crop = clockwise ? { x: 1 - c.y - c.h, y: c.x, w: c.h, h: c.w } : { x: c.y, y: 1 - c.x - c.w, w: c.h, h: c.w }; }
  return f;
}
export function flipFx(fx: PicFx | null | undefined, horizontal: boolean): PicFx {
  const f = { ...clean(fx) };
  // Miroir appliqué après la rotation : à 90° ou 270°, retourner à l'écran revient à retourner l'autre axe de l'original.
  const side = f.rot === 90 || f.rot === 270;
  if (horizontal !== side) f.flipH = !f.flipH; else f.flipV = !f.flipV;
  if (f.crop) { const c = f.crop; f.crop = horizontal ? { ...c, x: 1 - c.x - c.w } : { ...c, y: 1 - c.y - c.h }; }
  return f;
}

// ---------- Compression ----------
const hasAlpha = (c: HTMLCanvasElement) => {
  const d = c.getContext('2d')!.getImageData(0, 0, c.width, c.height).data;
  for (let i = 3; i < d.length; i += 16) if (d[i] < 250) return true;
  return false;
};
/**
 * Image allégée : côté le plus long limité à `maxSide` pixels, JPEG si l'image n'a pas de transparence.
 * Renvoie l'image d'origine si la compression ne fait rien gagner.
 */
export async function compressPicture(src: string, maxSide = 1600, quality = 0.82): Promise<string> {
  if (/^data:image\/svg/i.test(src)) return src;
  const img = await loadImage(src);
  const k = Math.min(1, maxSide / Math.max(img.naturalWidth, img.naturalHeight));
  const c = canvas(img.naturalWidth * k, img.naturalHeight * k);
  const ctx = c.getContext('2d')!;
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(img, 0, 0, c.width, c.height);
  const out = hasAlpha(c) ? c.toDataURL('image/png') : c.toDataURL('image/jpeg', quality);
  return out.length < src.length * 0.95 ? out : src;
}
/** Applique définitivement rotation, miroir, rognage et couleur (« Supprimer les zones rognées »). */
export async function flattenPicture(src: string, fx: PicFx | null | undefined): Promise<{ src: string; fx: PicFx }> {
  const f = clean(fx);
  if (!changesPixels(f)) return { src, fx: f };
  const c = await process(src, f);
  const { border, radius, shadow } = f;
  return { src: c.toDataURL(isJpeg(src) && !hasAlpha(c) ? 'image/jpeg' : 'image/png', 0.92), fx: { border, radius, shadow } };
}

// ---------- Boîte « Rogner » ----------
const RATIOS: [string, number][] = [[$L('Libre'), 0], [$L('Carré 1:1'), 1], ['4:3', 4 / 3], ['3:4', 3 / 4], ['16:9', 16 / 9], ['9:16', 9 / 16]];
/** Rogner : rectangle à poignées sur l'image tournée ; renvoie le nouveau rognage, ou `null` si annulé. */
export async function cropDialog(src: string, fx: PicFx | null | undefined): Promise<Crop | null> {
  const f = clean(fx);
  const base = await displayPicture(src, { ...f, crop: undefined });
  const maxW = Math.min(560, innerWidth - 80), maxH = Math.min(420, innerHeight - 260);
  const k = Math.min(maxW / base.w, maxH / base.h, 1);
  const W = Math.round(base.w * k), H = Math.round(base.h * k);
  let c: Crop = { ...(f.crop ?? { x: 0, y: 0, w: 1, h: 1 }) };
  let ratio = 0;
  const box = h('div', { class: 'crop-box' });
  const handles = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].map((d) => h('span', { class: `crop-h crop-${d}`, 'data-d': d }));
  box.append(...handles);
  const stage = h('div', { class: 'crop-stage', style: `width:${W}px;height:${H}px` }, h('img', { src: base.url, draggable: 'false', alt: '' }), box);
  const draw = () => Object.assign(box.style, { left: `${c.x * W}px`, top: `${c.y * H}px`, width: `${c.w * W}px`, height: `${c.h * H}px` });
  const fitRatio = () => {
    if (!ratio) return;
    // Plus grand rectangle de ces proportions, centré sur le rognage actuel.
    const r = ratio * (H / W); // en fractions
    let w = c.w, hh = w / r;
    if (hh > 1) { hh = 1; w = hh * r; }
    if (hh > c.h && c.h * r <= 1) { hh = c.h; w = hh * r; }
    const cx = c.x + c.w / 2, cy = c.y + c.h / 2;
    c = { x: Math.min(Math.max(0, cx - w / 2), 1 - w), y: Math.min(Math.max(0, cy - hh / 2), 1 - hh), w, h: hh };
  };
  const ratioBtns = RATIOS.map(([label, v]) => {
    const b = h('button', { class: `ui-button crop-ratio ${v === 0 ? 'active' : ''}`, onclick: () => {
      ratio = v; for (const x of ratioBtns) x.classList.toggle('active', x === b); fitRatio(); draw();
    } }, label);
    return b;
  });
  const reset = h('button', { class: 'ui-button', onclick: () => { c = { x: 0, y: 0, w: 1, h: 1 }; fitRatio(); draw(); } }, $L('Tout afficher'));
  draw();

  let drag: { d: string; px: number; py: number; c0: Crop } | null = null;
  const MIN = 0.03;
  stage.addEventListener('pointerdown', (e) => {
    const t = e.target as HTMLElement;
    const d = t.dataset.d ?? (box.contains(t) ? 'move' : '');
    if (!d) return;
    e.preventDefault();
    try { stage.setPointerCapture(e.pointerId); } catch { /* ignore */ }
    drag = { d, px: e.clientX, py: e.clientY, c0: { ...c } };
  });
  stage.addEventListener('pointermove', (e) => {
    if (!drag) return;
    const dx = (e.clientX - drag.px) / W, dy = (e.clientY - drag.py) / H, o = drag.c0;
    if (drag.d === 'move') { c = { ...o, x: Math.min(Math.max(0, o.x + dx), 1 - o.w), y: Math.min(Math.max(0, o.y + dy), 1 - o.h) }; draw(); return; }
    let x1 = o.x, y1 = o.y, x2 = o.x + o.w, y2 = o.y + o.h;
    if (drag.d.includes('w')) x1 = Math.min(Math.max(0, x1 + dx), x2 - MIN);
    if (drag.d.includes('e')) x2 = Math.max(Math.min(1, x2 + dx), x1 + MIN);
    if (drag.d.includes('n')) y1 = Math.min(Math.max(0, y1 + dy), y2 - MIN);
    if (drag.d.includes('s')) y2 = Math.max(Math.min(1, y2 + dy), y1 + MIN);
    if (ratio) {
      const r = ratio * (H / W);
      // Le côté tiré décide ; l'autre suit pour garder les proportions.
      if (drag.d === 'n' || drag.d === 's') { const w = (y2 - y1) * r; x2 = Math.min(1, x1 + w); x1 = x2 - w; }
      else { const hh = (x2 - x1) / r; if (drag.d.includes('n')) y1 = Math.max(0, y2 - hh); else y2 = Math.min(1, y1 + hh); }
      if (x1 < 0 || y1 < 0 || x2 > 1 || y2 > 1) return;
    }
    c = { x: x1, y: y1, w: x2 - x1, h: y2 - y1 };
    draw();
  });
  const end = () => { drag = null; };
  stage.addEventListener('pointerup', end);
  stage.addEventListener('pointercancel', end);

  return new Promise((resolve) => {
    let done = false;
    openDialog($L('Rogner l’image'), h('div', { class: 'crop-dlg' },
      h('p', { class: 'crop-help' }, $L('Faites glisser les poignées pour choisir la partie à garder. L’image d’origine est conservée : vous pourrez revenir en arrière.')),
      stage, h('div', { class: 'crop-ratios' }, ...ratioBtns, reset)), [
      { label: $L('Annuler') },
      { label: $L('Rogner'), primary: true, action: () => {
        done = true;
        const r = (v: number) => Math.round(v * 10000) / 10000;
        const full = c.x < 0.001 && c.y < 0.001 && c.w > 0.999 && c.h > 0.999;
        resolve(full ? { x: 0, y: 0, w: 1, h: 1 } : { x: r(c.x), y: r(c.y), w: r(c.w), h: r(c.h) });
      } },
    ], () => { if (!done) resolve(null); });
  });
}

// ---------- Boîte « Format de l'image » ----------
export interface PictureFormat { fx: PicFx; alt: string; width?: number }
/** Bordure, coins, ombre, couleur, luminosité, contraste et texte de remplacement, avec aperçu. */
export async function formatPictureDialog(src: string, cur: PictureFormat, opts: { widthLabel?: boolean } = {}): Promise<PictureFormat | null> {
  const fx: PicFx = { ...cur.fx };
  const prev = h('img', { class: 'pf-preview-img', alt: '' }) as HTMLImageElement;
  const refresh = async () => {
    const r = await displayPicture(src, fx);
    prev.src = r.url;
    const k = Math.min(220 / r.w, 180 / r.h, 1);
    const w = Math.round(r.w * k), hh = Math.round(r.h * k);
    Object.assign(prev.style, { width: `${w}px`, height: `${hh}px` }, pictureStyle(fx, w, hh));
  };
  const row = (label: string, ...ctl: (HTMLElement | string)[]) => h('label', { class: 'pf-row' }, h('span', {}, label), ...ctl);
  const range = (min: number, max: number, val: number, set: (v: number) => void) => {
    const out = h('output', {}, String(val));
    const r = h('input', { type: 'range', min: String(min), max: String(max), value: String(val), oninput: () => { out.textContent = r.value; set(Number(r.value)); void refresh(); } });
    return [r, out];
  };
  const colorSel = h('select', { class: 'ui-input', onchange: () => { fx.color = colorSel.value as ColorMode; void refresh(); } },
    h('option', { value: 'normal' }, $L('Couleurs d’origine')), h('option', { value: 'gray' }, $L('Nuances de gris')), h('option', { value: 'bw' }, $L('Noir et blanc')));
  colorSel.value = fx.color ?? 'normal';
  const bw = h('select', { class: 'ui-input', onchange: () => { const v = Number(bw.value); fx.border = v ? { color: bc.value, width: v } : undefined; void refresh(); } },
    ...[['0', $L('Aucune')], ['1', $L('Fine (1 px)')], ['2', $L('Moyenne (2 px)')], ['4', $L('Épaisse (4 px)')], ['8', $L('Très épaisse (8 px)')]].map(([v, l]) => h('option', { value: v }, l)));
  bw.value = String(fx.border?.width ?? 0);
  if (![...bw.options].some((o) => o.value === bw.value)) bw.append(h('option', { value: bw.value }, `${bw.value} px`));
  const bc = h('input', { type: 'color', value: fx.border?.color ?? '#404040', oninput: () => { if (fx.border) fx.border = { ...fx.border, color: bc.value }; void refresh(); } });
  const shadow = h('input', { type: 'checkbox', onchange: () => { fx.shadow = shadow.checked || undefined; void refresh(); } });
  shadow.checked = !!fx.shadow;
  const alt = h('textarea', { class: 'ui-input pf-alt', rows: '3', placeholder: $L('Décrivez l’image en une ou deux phrases (lue par les lecteurs d’écran).') }, cur.alt);
  const width = h('input', { type: 'number', class: 'ui-input', min: '0.5', max: '60', step: '0.1', value: cur.width ? (cur.width / 37.8).toFixed(1) : '' });
  const body = h('div', { class: 'pf-dlg' },
    h('div', { class: 'pf-preview' }, prev),
    h('div', { class: 'pf-fields' },
      h('div', { class: 'pf-title' }, $L('Couleur')),
      row($L('Couleur'), colorSel),
      row($L('Luminosité'), ...range(-100, 100, fx.bright ?? 0, (v) => { fx.bright = v || undefined; })),
      row($L('Contraste'), ...range(-100, 100, fx.contrast ?? 0, (v) => { fx.contrast = v || undefined; })),
      h('div', { class: 'pf-title' }, 'Style'),
      row($L('Bordure'), bw, bc),
      row($L('Coins arrondis'), ...range(0, 50, Math.round((fx.radius ?? 0) * 100), (v) => { fx.radius = v ? v / 100 : undefined; })),
      row($L('Ombre'), shadow),
      ...(opts.widthLabel !== false && cur.width ? [h('div', { class: 'pf-title' }, $L('Taille')), row($L('Largeur (cm)'), width)] : []),
      h('div', { class: 'pf-title' }, $L('Texte de remplacement')), alt));
  await refresh();
  return new Promise((resolve) => {
    let done = false;
    openDialog($L('Format de l’image'), body, [
      { label: $L('Annuler') },
      { label: 'OK', primary: true, action: () => {
        done = true;
        const wcm = parseFloat(width.value.replace(',', '.'));
        resolve({ fx, alt: alt.value.trim(), width: cur.width && wcm > 0 ? Math.round(wcm * 37.8) : cur.width });
      } },
    ], () => { if (!done) resolve(null); });
  });
}

/** Menu de choix de compression, commun aux applications. */
export const COMPRESS_LEVELS: { label: string; side: number; quality: number }[] = [
  { label: $L('Courrier électronique (léger, 1 024 px)'), side: 1024, quality: 0.78 },
  { label: $L('Écran (1 600 px)'), side: 1600, quality: 0.82 },
  { label: $L('Impression (2 400 px)'), side: 2400, quality: 0.88 },
];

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
