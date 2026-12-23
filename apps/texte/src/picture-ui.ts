// Outils d'image de Texte : onglet « Format de l'image », menu (clic droit, appui long), commandes.
// SPDX-License-Identifier: MPL-2.0
import { $L, locale } from '@suite/ui/i18n';
import type { Editor } from '@tiptap/core';
import { NodeSelection, TextSelection } from '@tiptap/pm/state';
import * as I from 'lucide';
import {
  COMPRESS_LEVELS, askText, compressPicture, cropDialog, displayPicture, flattenPicture, flipFx, formatPictureDialog,
  h, openMenu, rotateFx, toast, type ColorMode, type MenuControl, type PicFx, type RibbonTab,
} from '@suite/ui';
import { openFile, toDataUrl } from '@suite/platform';
import { WRAPS, pictureAt, selectedPicture, setPicture, setPictureMenuHandler, type PicAlign, type PictureAttrs, type Wrap } from './picture-node';

export function createPictureTools(editor: Editor): { tab: RibbonTab; insertCaption: () => void } {
  const sel = () => selectedPicture(editor);
  const withPic = (fn: (pos: number, a: PictureAttrs) => void | Promise<void>) => () => {
    const s = sel();
    if (!s) { toast($L('Sélectionnez d’abord une image.')); return; }
    void fn(s.pos, s.attrs);
  };
  const setFx = (pos: number, a: PictureAttrs, fx: PicFx) => setPicture(editor, pos, { fx: Object.keys(fx).length ? fx : null });

  const crop = async (pos: number, a: PictureAttrs) => {
    const c = await cropDialog(a.src, a.fx);
    if (!c) return;
    const cur = pictureAt(editor, pos);
    if (!cur) return;
    // La largeur affichée suit la partie gardée, pour que l'image ne soit pas agrandie.
    const old = cur.fx?.crop ?? { x: 0, y: 0, w: 1, h: 1 };
    const fx = { ...(cur.fx ?? {}), crop: c.w >= 1 && c.h >= 1 && !c.x && !c.y ? undefined : c };
    const width = cur.width ? Math.max(24, Math.round(cur.width * (c.w / old.w))) : cur.width;
    setPicture(editor, pos, { fx: Object.values(fx).some((v) => v !== undefined) ? fx : null, width });
  };
  const rotate = (cw: boolean) => withPic((pos, a) => {
    const fx = rotateFx(a.fx, cw);
    // Après un quart de tour, la largeur affichée reprend la hauteur précédente.
    void displayPicture(a.src, a.fx).then((r) => {
      const w = a.width ?? r.w;
      setPicture(editor, pos, { fx, width: Math.round(Math.min(w * (r.h / r.w), editorWidth())) });
    });
  });
  const flip = (hz: boolean) => withPic((pos, a) => setFx(pos, a, flipFx(a.fx, hz)));
  const color = (mode: ColorMode, bright?: number, contrast?: number) => withPic((pos, a) => {
    const fx: PicFx = { ...(a.fx ?? {}), color: mode === 'normal' ? undefined : mode };
    if (bright !== undefined) fx.bright = bright || undefined;
    if (contrast !== undefined) fx.contrast = contrast || undefined;
    setFx(pos, a, fx);
  });
  const border = (width: number, c = '#404040') => withPic((pos, a) => setFx(pos, a, { ...(a.fx ?? {}), border: width ? { color: c, width } : undefined }));
  const toggle = (key: 'shadow' | 'radius') => withPic((pos, a) => {
    const fx = { ...(a.fx ?? {}) };
    if (key === 'shadow') fx.shadow = fx.shadow ? undefined : true;
    else fx.radius = fx.radius ? undefined : 0.08;
    setFx(pos, a, fx);
  });
  const format = withPic(async (pos, a) => {
    const r = await formatPictureDialog(a.src, { fx: a.fx ?? {}, alt: a.alt ?? '', width: a.width ?? undefined });
    if (!r) return;
    const clean = Object.fromEntries(Object.entries(r.fx).filter(([, v]) => v !== undefined));
    setPicture(editor, pos, { fx: Object.keys(clean).length ? clean : null, alt: r.alt || null, width: r.width ?? a.width });
  });
  const altText = withPic(async (pos, a) => {
    const t = await askText($L('Texte de remplacement'), $L('Décrivez l’image pour les personnes qui utilisent un lecteur d’écran'), a.alt ?? '');
    if (t !== null) setPicture(editor, pos, { alt: t.trim() || null });
  });
  const wrap = (w: Wrap) => withPic((pos, a) => {
    const patch: Partial<PictureAttrs> = { wrap: w };
    // Derrière ou devant le texte : l'image garde sa place à l'écran.
    if ((w === 'behind' || w === 'front') && a.wrap !== 'behind' && a.wrap !== 'front') {
      const dom = editor.view.nodeDOM(pos) as HTMLElement | null;
      const box = dom?.querySelector('.pic-box') as HTMLElement | null;
      patch.x = box ? box.offsetLeft : 0;
      patch.y = 0;
    }
    setPicture(editor, pos, patch);
  });
  const align = (al: PicAlign) => withPic((pos, a) => {
    if (a.wrap === 'left' || a.wrap === 'right') setPicture(editor, pos, { wrap: al === 'right' ? 'right' : 'left' });
    else if (a.wrap === 'behind' || a.wrap === 'front') {
      const W = editorWidth(), w = a.width ?? 300;
      setPicture(editor, pos, { x: al === 'left' ? 0 : al === 'center' ? Math.round((W - w) / 2) : Math.round(W - w) });
    } else setPicture(editor, pos, { align: al });
  });
  const replace = withPic(async (pos) => {
    const f = await openFile([{ description: $L('Images'), mime: 'image/*', extensions: ['.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp', '.svg'] }]);
    if (!f) return;
    const ext = f.name.split('.').pop()!.toLowerCase();
    const src = await toDataUrl(f.data, ext === 'svg' ? 'image/svg+xml' : `image/${ext === 'jpg' ? 'jpeg' : ext}`);
    const cur = pictureAt(editor, pos);
    if (!cur) return;
    // Même largeur, même habillage, même style ; rognage et rotation remis à zéro.
    const { border, radius, shadow, color: c, bright, contrast } = cur.fx ?? {};
    const fx = Object.fromEntries(Object.entries({ border, radius, shadow, color: c, bright, contrast }).filter(([, v]) => v !== undefined));
    setPicture(editor, pos, { src, fx: Object.keys(fx).length ? fx : null });
  });
  const reset = withPic((pos, a) => {
    void displayPicture(a.src, null).then((r) => setPicture(editor, pos, { fx: null, width: Math.min(r.w, editorWidth()) }));
  });
  const original = withPic((pos, a) => {
    void displayPicture(a.src, a.fx).then((r) => setPicture(editor, pos, { width: Math.min(r.w, editorWidth()) }));
  });
  const compress = (all: boolean, level: (typeof COMPRESS_LEVELS)[number]) => async () => {
    const targets: number[] = [];
    if (all) editor.state.doc.descendants((n, p) => { if (n.type.name === 'image') targets.push(p); });
    else { const s = sel(); if (s) targets.push(s.pos); }
    if (!targets.length) { toast(all ? $L('Le document ne contient pas d’image.') : $L('Sélectionnez d’abord une image.')); return; }
    toast($L('Compression des images…'));
    let before = 0, after = 0;
    const results: [number, string][] = [];
    for (const p of targets) {
      const a = pictureAt(editor, p);
      if (!a) continue;
      // Les zones rognées sont supprimées et la rotation appliquée avant de réduire.
      const flat = await flattenPicture(a.src, a.fx);
      const out = await compressPicture(flat.src, level.side, level.quality);
      before += a.src.length; after += out.length;
      if (out !== a.src) results.push([p, out]);
    }
    if (!results.length) { toast($L('Les images sont déjà légères.')); return; }
    let tr = editor.state.tr;
    for (const [p, src] of results) {
      const n = tr.doc.nodeAt(p);
      if (!n) continue;
      const { border, radius, shadow } = (n.attrs.fx ?? {}) as PicFx;
      const fx = Object.fromEntries(Object.entries({ border, radius, shadow }).filter(([, v]) => v !== undefined));
      tr = tr.setNodeMarkup(p, undefined, { ...n.attrs, src, fx: Object.keys(fx).length ? fx : null });
    }
    editor.view.dispatch(tr);
    const kb = (n: number) => $L('{0} Ko', Math.round((n * 0.75) / 1024).toLocaleString(locale));
    toast($L('Images compressées : {0} → {1}.', kb(before), kb(after)), 4000);
  };
  const insertCaption = () => {
    const s = sel();
    if (!s) { toast($L('Sélectionnez d’abord une image.')); return; }
    let n = 1;
    editor.state.doc.descendants((node, p) => { if (p < s.pos && node.isTextblock && /^Figure \d+/.test(node.textContent)) n++; });
    const node = editor.state.doc.nodeAt(s.pos)!;
    const at = s.pos + node.nodeSize;
    const label = $L('Figure {0} : ', n);
    editor.chain().focus().insertContentAt(at, { type: 'paragraph', attrs: { textAlign: s.attrs.align === 'left' && s.attrs.wrap === 'inline' ? 'left' : 'center' },
      content: [{ type: 'text', text: label, marks: [{ type: 'italic' }, { type: 'textStyle', attrs: { fontSize: '9pt', color: '#44546A' } }] }] }).run();
    const end = at + 1 + label.length;
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, end)));
    editor.view.focus();
  };
  const remove = withPic((pos) => { editor.view.dispatch(editor.state.tr.delete(pos, pos + editor.state.doc.nodeAt(pos)!.nodeSize)); editor.view.focus(); });
  const editorWidth = () => (editor.view.dom as HTMLElement).clientWidth - 2;

  const isWrap = (w: Wrap) => () => sel()?.attrs.wrap === w;
  const wrapItems: MenuControl['items'] = WRAPS.map((w) => ({ label: w.label, action: wrap(w.value), isActive: isWrap(w.value) }));
  const rotItems: MenuControl['items'] = [
    { label: $L('Faire pivoter à droite de 90°'), action: rotate(true) },
    { label: $L('Faire pivoter à gauche de 90°'), action: rotate(false) },
    { label: $L('Retourner horizontalement'), action: flip(true) },
    { label: $L('Retourner verticalement'), action: flip(false) },
  ];
  const colorItems: MenuControl['items'] = [
    { label: $L('Couleurs d’origine'), action: color('normal', 0, 0), isActive: () => !sel()?.attrs.fx?.color && !sel()?.attrs.fx?.bright && !sel()?.attrs.fx?.contrast },
    { label: $L('Nuances de gris'), action: color('gray'), isActive: () => sel()?.attrs.fx?.color === 'gray' },
    { label: $L('Noir et blanc'), action: color('bw'), isActive: () => sel()?.attrs.fx?.color === 'bw' },
    { label: $L('Plus clair'), action: withPic((p, a) => setFx(p, a, { ...(a.fx ?? {}), bright: Math.min(100, (a.fx?.bright ?? 0) + 20) || undefined })) },
    { label: $L('Plus sombre'), action: withPic((p, a) => setFx(p, a, { ...(a.fx ?? {}), bright: Math.max(-100, (a.fx?.bright ?? 0) - 20) || undefined })) },
    { label: $L('Plus de contraste'), action: withPic((p, a) => setFx(p, a, { ...(a.fx ?? {}), contrast: Math.min(100, (a.fx?.contrast ?? 0) + 20) || undefined })) },
    { label: $L('Moins de contraste'), action: withPic((p, a) => setFx(p, a, { ...(a.fx ?? {}), contrast: Math.max(-100, (a.fx?.contrast ?? 0) - 20) || undefined })) },
  ];
  const borderItems: MenuControl['items'] = [
    { label: $L('Aucune bordure'), action: border(0) },
    { label: $L('Fine, gris foncé'), action: border(1) },
    { label: $L('Moyenne, gris foncé'), action: border(2) },
    { label: $L('Épaisse, noire'), action: border(4, '#000000') },
    { label: $L('Épaisse, blanche (cadre photo)'), action: border(8, '#ffffff') },
    { label: $L('Couleur du document'), action: withPic((p, a) => setFx(p, a, { ...(a.fx ?? {}), border: { color: getComputedStyle(document.documentElement).getPropertyValue('--accent').trim() || '#4361EE', width: 3 } })) },
  ];
  const compressItems = (all: boolean): MenuControl['items'] => COMPRESS_LEVELS.map((l) => ({ label: l.label, action: () => void compress(all, l)() }));

  /** Menu de l'image : clic droit sur ordinateur, appui long au doigt. */
  setPictureMenuHandler((pos, x, y) => {
    const anchor = h('div', { style: `position:fixed;left:${x}px;top:${y}px;width:0;height:0` });
    document.body.append(anchor);
    const sub = (items: MenuControl['items']) => () => { setTimeout(() => { openMenu(anchor, items); setTimeout(() => anchor.remove(), 0); }, 0); };
    if (!(editor.state.selection instanceof NodeSelection && editor.state.selection.from === pos))
      editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)));
    openMenu(anchor, [
      { label: $L('Rogner…'), action: withPic(crop) },
      { label: $L('Habillage ›'), action: sub(wrapItems) },
      { label: $L('Faire pivoter ›'), action: sub(rotItems) },
      { label: $L('Couleur ›'), action: sub(colorItems) },
      { label: $L('Bordure ›'), action: sub(borderItems) },
      { label: $L('Format de l’image…'), action: format },
      { label: $L('Texte de remplacement…'), action: altText },
      { label: $L('Insérer une légende'), action: insertCaption },
      { label: $L('Remplacer l’image…'), action: replace },
      { label: $L('Taille d’origine'), action: original },
      { label: $L('Rétablir l’image'), action: reset },
      { label: $L('Supprimer l’image'), action: remove },
    ]);
    setTimeout(() => { if (!document.querySelector('.ui-menu')) anchor.remove(); }, 0);
  });

  const on = () => !!sel();
  const tab: RibbonTab = { id: 'picture', label: $L('Format de l’image'), contextual: on, groups: [
    { label: $L('Ajuster'), collapse: 1, controls: [
      { type: 'menu', label: $L('Couleur'), icon: I.Palette, size: 'large', items: colorItems },
      { type: 'menu', label: $L('Compresser les images'), icon: I.FileArchive, items: [...compressItems(false), ...compressItems(true).map((i) => ({ ...i, label: $L('Toutes les images : {0}', i.label) }))] },
      { type: 'button', label: $L('Remplacer l’image'), icon: I.Replace, showLabel: true, action: replace },
      { type: 'button', label: $L('Rétablir l’image'), icon: I.RotateCcw, showLabel: true, action: reset },
    ] },
    { label: $L('Styles d’image'), collapse: 3, controls: [
      { type: 'menu', label: $L('Bordure'), icon: I.Square, items: borderItems },
      { type: 'button', label: $L('Coins arrondis'), icon: I.SquareDashed, showLabel: true, isActive: () => !!sel()?.attrs.fx?.radius, action: toggle('radius') },
      { type: 'button', label: $L('Ombre'), icon: I.Layers, showLabel: true, isActive: () => !!sel()?.attrs.fx?.shadow, action: toggle('shadow') },
      { type: 'button', label: $L('Format de l’image…'), icon: I.SlidersHorizontal, size: 'large', action: format },
    ] },
    { label: $L('Accessibilité'), collapse: 2, controls: [
      { type: 'button', label: $L('Texte de remplacement'), icon: I.MessageSquareText, size: 'large', action: altText },
    ] },
    { label: $L('Organiser'), collapse: 4, controls: [
      { type: 'menu', label: $L('Habillage'), icon: I.WrapText, size: 'large', items: wrapItems },
      { type: 'menu', label: 'Position', icon: I.AlignCenter, items: [
        { label: $L('À gauche'), action: align('left') }, { label: $L('Au centre'), action: align('center') }, { label: $L('À droite'), action: align('right') }] },
      { type: 'menu', label: $L('Faire pivoter'), icon: I.RotateCw, items: rotItems },
    ] },
    { label: $L('Taille'), collapse: 5, controls: [
      { type: 'button', label: $L('Rogner'), icon: I.Crop, size: 'large', action: withPic(crop) },
      { type: 'button', label: $L('Taille d’origine'), icon: I.Maximize, showLabel: true, action: original },
      { type: 'button', label: $L('Insérer une légende'), icon: I.Captions, showLabel: true, action: insertCaption },
    ] },
  ] };
  return { tab, insertCaption };
}
