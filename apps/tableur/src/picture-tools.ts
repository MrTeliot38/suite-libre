// Outils d'image du Tableur : onglet « Format de l'image » et menu (clic droit, appui long).
// SPDX-License-Identifier: MPL-2.0
import { $L, locale } from '@suite/ui/i18n';
import * as I from 'lucide';
import {
  COMPRESS_LEVELS, askText, compressPicture, cropDialog, displayPicture, flattenPicture, flipFx, formatPictureDialog, rotateFx, toast,
  type ColorMode, type MenuControl, type PicFx, type RibbonTab,
} from '@suite/ui';
import type { Picture, Workbook } from './model';
import { loadPicture, pickImage } from './features';

export interface PictureHost {
  /** Image sélectionnée sur la feuille active. */
  pic(): Picture | undefined;
  update(id: string, patch: Partial<Picture>, label: string): void;
  remove(id: string): void;
  workbook(): Workbook;
  /** Remplace les images de tout le classeur en une seule étape d'annulation. */
  replaceAll(patches: Map<string, Partial<Picture>>, label: string): void;
}

const cleanFx = (fx: PicFx): PicFx | null => {
  const f = Object.fromEntries(Object.entries(fx).filter(([, v]) => v !== undefined && v !== false)) as PicFx;
  return Object.keys(f).length ? f : null;
};

export function createPictureTools(host: PictureHost): { tab: RibbonTab; menu: () => MenuControl['items'] } {
  const withPic = (fn: (p: Picture) => void | Promise<void>) => () => {
    const p = host.pic();
    if (!p) { toast($L('Sélectionnez d’abord une image.')); return; }
    void fn(p);
  };
  const setFx = (p: Picture, fx: PicFx, label: string, extra: Partial<Picture> = {}) => host.update(p.id, { fx: cleanFx(fx), ...extra }, label);

  const crop = withPic(async (p) => {
    const c = await cropDialog(p.src, p.fx);
    if (!c) return;
    const old = p.fx?.crop ?? { x: 0, y: 0, w: 1, h: 1 };
    const full = c.w >= 1 && c.h >= 1 && !c.x && !c.y;
    // La taille suit la partie gardée : l'image n'est pas étirée.
    setFx(p, { ...(p.fx ?? {}), crop: full ? undefined : c }, $L('Rogner l’image'),
      { w: Math.max(16, Math.round(p.w * (c.w / old.w))), h: Math.max(16, Math.round(p.h * (c.h / old.h))) });
  });
  // Un quart de tour échange largeur et hauteur, autour du même centre.
  const rotate = (cw: boolean) => withPic((p) => setFx(p, rotateFx(p.fx, cw), $L('Faire pivoter l’image'),
    { w: p.h, h: p.w, x: Math.max(0, Math.round(p.x + (p.w - p.h) / 2)), y: Math.max(0, Math.round(p.y + (p.h - p.w) / 2)) }));
  const flip = (hz: boolean) => withPic((p) => setFx(p, flipFx(p.fx, hz), $L('Retourner l’image')));
  const color = (mode: ColorMode) => withPic((p) => setFx(p, { ...(p.fx ?? {}), color: mode === 'normal' ? undefined : mode, ...(mode === 'normal' ? { bright: undefined, contrast: undefined } : {}) }, $L('Couleur de l’image')));
  const adjust = (key: 'bright' | 'contrast', step: number) => withPic((p) =>
    setFx(p, { ...(p.fx ?? {}), [key]: Math.max(-100, Math.min(100, (p.fx?.[key] ?? 0) + step)) || undefined }, $L('Couleur de l’image')));
  const border = (width: number, c = '#404040') => withPic((p) => setFx(p, { ...(p.fx ?? {}), border: width ? { color: c, width } : undefined }, $L('Bordure de l’image')));
  const toggle = (key: 'shadow' | 'radius') => withPic((p) =>
    setFx(p, { ...(p.fx ?? {}), [key]: p.fx?.[key] ? undefined : key === 'shadow' ? true : 0.08 }, key === 'shadow' ? $L('Ombre de l’image') : $L('Coins arrondis')));
  const format = withPic(async (p) => {
    const r = await formatPictureDialog(p.src, { fx: p.fx ?? {}, alt: p.name ?? '', width: p.w });
    if (!r) return;
    const w = Math.max(16, Math.round(r.width ?? p.w));
    host.update(p.id, { fx: cleanFx(r.fx), name: r.alt.trim() || undefined, w, h: Math.round(w * (p.h / p.w)) }, $L('Format de l’image'));
  });
  const altText = withPic(async (p) => {
    const t = await askText($L('Texte de remplacement'), $L('Décrivez l’image pour les personnes qui utilisent un lecteur d’écran'), p.name ?? '');
    if (t !== null) host.update(p.id, { name: t.trim() || undefined }, $L('Texte de remplacement'));
  });
  const replace = withPic(async (p) => {
    const f = await pickImage();
    if (!f) return;
    const n = await loadPicture(f);
    // Même largeur, même style ; le rognage et la rotation repartent de zéro.
    const { border: b, radius, shadow, color: c, bright, contrast } = p.fx ?? {};
    host.update(p.id, { src: n.src, fx: cleanFx({ border: b, radius, shadow, color: c, bright, contrast }), h: Math.round(p.w * (n.h / n.w)) }, $L('Remplacer l’image'));
  });
  const reset = withPic(async (p) => {
    const r = await displayPicture(p.src, null);
    host.update(p.id, { fx: null, h: Math.round(p.w * (r.h / r.w)) }, $L('Rétablir l’image'));
  });
  const original = withPic(async (p) => {
    const r = await displayPicture(p.src, p.fx);
    host.update(p.id, { w: r.w, h: r.h }, $L('Taille de l’image'));
  });
  const anchor = (a: 'move' | 'fixed') => withPic((p) => host.update(p.id, { anchor: a === 'move' ? undefined : 'fixed' }, $L('Position de l’image')));
  const compress = (all: boolean, level: (typeof COMPRESS_LEVELS)[number]) => async () => {
    const list: Picture[] = all ? host.workbook().sheets.flatMap((s) => s.images) : [host.pic()].filter((p): p is Picture => !!p);
    if (!list.length) { toast(all ? $L('Le classeur ne contient pas d’image.') : $L('Sélectionnez d’abord une image.')); return; }
    toast($L('Compression des images…'));
    let before = 0, after = 0;
    const patches = new Map<string, Partial<Picture>>();
    for (const p of list) {
      // Les zones rognées sont supprimées et la rotation appliquée avant de réduire.
      const flat = await flattenPicture(p.src, p.fx);
      const out = await compressPicture(flat.src, level.side, level.quality);
      before += p.src.length; after += out.length;
      if (out !== p.src) patches.set(p.id, { src: out, fx: cleanFx(flat.fx) });
    }
    if (!patches.size) { toast($L('Les images sont déjà légères.')); return; }
    host.replaceAll(patches, $L('Compresser les images'));
    const kb = (n: number) => $L('{0} Ko', Math.round((n * 0.75) / 1024).toLocaleString(locale));
    toast($L('Images compressées : {0} → {1}.', kb(before), kb(after)), 4000);
  };

  const fxOf = () => host.pic()?.fx;
  const rotItems: MenuControl['items'] = [
    { label: $L('Faire pivoter à droite de 90°'), action: rotate(true) },
    { label: $L('Faire pivoter à gauche de 90°'), action: rotate(false) },
    { label: $L('Retourner horizontalement'), action: flip(true) },
    { label: $L('Retourner verticalement'), action: flip(false) },
  ];
  const colorItems: MenuControl['items'] = [
    { label: $L('Couleurs d’origine'), action: color('normal'), isActive: () => !fxOf()?.color && !fxOf()?.bright && !fxOf()?.contrast },
    { label: $L('Nuances de gris'), action: color('gray'), isActive: () => fxOf()?.color === 'gray' },
    { label: $L('Noir et blanc'), action: color('bw'), isActive: () => fxOf()?.color === 'bw' },
    { label: $L('Plus clair'), action: adjust('bright', 20) },
    { label: $L('Plus sombre'), action: adjust('bright', -20) },
    { label: $L('Plus de contraste'), action: adjust('contrast', 20) },
    { label: $L('Moins de contraste'), action: adjust('contrast', -20) },
  ];
  const borderItems: MenuControl['items'] = [
    { label: $L('Aucune bordure'), action: border(0) },
    { label: $L('Fine, gris foncé'), action: border(1) },
    { label: $L('Moyenne, gris foncé'), action: border(2) },
    { label: $L('Épaisse, noire'), action: border(4, '#000000') },
    { label: $L('Épaisse, blanche (cadre photo)'), action: border(8, '#ffffff') },
    { label: $L('Verte (couleur du Tableur)'), action: border(3, '#0F9D7A') },
  ];
  const anchorItems: MenuControl['items'] = [
    { label: $L('Déplacer avec les cellules'), action: anchor('move'), isActive: () => host.pic()?.anchor !== 'fixed' },
    { label: $L('Ne pas déplacer avec les cellules'), action: anchor('fixed'), isActive: () => host.pic()?.anchor === 'fixed' },
  ];
  const compressItems = (all: boolean): MenuControl['items'] => COMPRESS_LEVELS.map((l) => ({ label: all ? $L('Toutes les images : {0}', l.label) : l.label, action: () => void compress(all, l)() }));

  /** Menu de l'image (les sous-menus s'ouvrent au même endroit). */
  const menu = (): MenuControl['items'] => [
    { label: $L('Rogner…'), action: crop },
    { label: $L('Format de l’image…'), action: format },
    { label: $L('Texte de remplacement…'), action: altText },
    ...rotItems.slice(0, 2),
    ...anchorItems,
    { label: $L('Remplacer l’image…'), action: replace },
    { label: $L('Compresser (écran)'), action: () => void compress(false, COMPRESS_LEVELS[1])() },
    { label: $L('Taille d’origine'), action: original },
    { label: $L('Rétablir l’image'), action: reset },
    { label: $L('Supprimer l’image'), action: withPic((p) => host.remove(p.id)) },
  ];

  const tab: RibbonTab = { id: 'picture', label: $L('Format de l’image'), contextual: () => !!host.pic(), groups: [
    { label: $L('Ajuster'), collapse: 1, controls: [
      { type: 'menu', label: $L('Couleur'), icon: I.Palette, size: 'large', items: colorItems },
      { type: 'menu', label: $L('Compresser les images'), icon: I.FileArchive, items: [...compressItems(false), ...compressItems(true)] },
      { type: 'button', label: $L('Remplacer l’image'), icon: I.Replace, showLabel: true, action: replace },
      { type: 'button', label: $L('Rétablir l’image'), icon: I.RotateCcw, showLabel: true, action: reset },
    ] },
    { label: $L('Styles d’image'), collapse: 3, controls: [
      { type: 'menu', label: $L('Bordure'), icon: I.Square, items: borderItems },
      { type: 'button', label: $L('Coins arrondis'), icon: I.SquareDashed, showLabel: true, isActive: () => !!fxOf()?.radius, action: toggle('radius') },
      { type: 'button', label: $L('Ombre'), icon: I.Layers, showLabel: true, isActive: () => !!fxOf()?.shadow, action: toggle('shadow') },
      { type: 'button', label: $L('Format de l’image…'), icon: I.SlidersHorizontal, size: 'large', action: format },
    ] },
    { label: $L('Accessibilité'), collapse: 2, controls: [
      { type: 'button', label: $L('Texte de remplacement'), icon: I.MessageSquareText, size: 'large', action: altText },
    ] },
    { label: $L('Organiser'), collapse: 4, controls: [
      { type: 'menu', label: 'Position', icon: I.Anchor, size: 'large', items: anchorItems },
      { type: 'menu', label: $L('Faire pivoter'), icon: I.RotateCw, items: rotItems },
    ] },
    { label: $L('Taille'), collapse: 5, controls: [
      { type: 'button', label: $L('Rogner'), icon: I.Crop, size: 'large', action: crop },
      { type: 'button', label: $L('Taille d’origine'), icon: I.Maximize, showLabel: true, action: original },
    ] },
  ] };
  return { tab, menu };
}
