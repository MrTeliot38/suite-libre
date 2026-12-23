// Images du document : habillage (comme Word), rognage, rotation, couleur, bordure, coins, ombre.
// L'image d'origine reste dans le document ; l'affichage applique les réglages (voir @suite/ui/picture).
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import Image from '@tiptap/extension-image';
import type { Editor } from '@tiptap/core';
import type { Node as PMNode } from '@tiptap/pm/model';
import { NodeSelection, Plugin } from '@tiptap/pm/state';
import { displayPicture, pictureStyle, type PicFx } from '@suite/ui';

/** Habillage : comme le menu « Habillage » de Word. */
export type Wrap = 'inline' | 'left' | 'right' | 'top' | 'behind' | 'front';
export const WRAPS: { value: Wrap; label: string }[] = [
  { value: 'inline', label: $L('Aligné sur le texte') },
  { value: 'left', label: $L('Encadré, image à gauche') },
  { value: 'right', label: $L('Encadré, image à droite') },
  { value: 'top', label: $L('Haut et bas') },
  { value: 'behind', label: $L('Derrière le texte') },
  { value: 'front', label: $L('Devant le texte') },
];
export type PicAlign = 'left' | 'center' | 'right';
export interface PictureAttrs {
  src: string; alt: string | null; width: number | null; height: number | null;
  wrap: Wrap; align: PicAlign; x: number; y: number; fx: PicFx | null;
}

let menuHandler: (pos: number, x: number, y: number) => void = () => {};
/** Menu de l'image (clic droit, appui long). */
export const setPictureMenuHandler = (fn: typeof menuHandler) => { menuHandler = fn; };

const json = (v: string | null) => { if (!v) return null; try { return JSON.parse(v); } catch { return null; } };

export const Picture = Image.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      wrap: { default: 'inline', parseHTML: (el) => el.getAttribute('data-wrap') ?? 'inline',
        renderHTML: (a) => (a.wrap === 'inline' ? {} : { 'data-wrap': a.wrap,
          // Pour les pages web et le copier-coller : l'habillage encadré devient un flottant.
          style: a.wrap === 'left' ? 'float:left;margin:2pt 12pt 6pt 0' : a.wrap === 'right' ? 'float:right;margin:2pt 0 6pt 12pt' : a.wrap === 'top' ? 'display:block;margin:0 auto 8pt' : '' }) },
      align: { default: 'left', parseHTML: (el) => el.getAttribute('data-align') ?? 'left', renderHTML: (a) => (a.align !== 'left' ? { 'data-align': a.align } : {}) },
      x: { default: 0, parseHTML: (el) => Number(el.getAttribute('data-x') ?? 0), renderHTML: (a) => (a.x ? { 'data-x': a.x } : {}) },
      y: { default: 0, parseHTML: (el) => Number(el.getAttribute('data-y') ?? 0), renderHTML: (a) => (a.y ? { 'data-y': a.y } : {}) },
      fx: { default: null, parseHTML: (el) => json(el.getAttribute('data-fx')), renderHTML: (a) => (a.fx ? { 'data-fx': JSON.stringify(a.fx) } : {}) },
    };
  },
  addNodeView() {
    return ({ node, getPos, editor }) => new PictureView(node, editor, getPos as () => number | undefined);
  },
  addProseMirrorPlugins() {
    return [new Plugin({ props: { handleDOMEvents: {
      // Image derrière le texte : comme dans Word, un clic à côté des lettres (et non sur elles) la sélectionne.
      mousedown: (view, e) => {
        if (e.button !== 0) return false;
        for (const box of view.dom.querySelectorAll<HTMLElement>('figure.pic-behind > .pic-box')) {
          const r = box.getBoundingClientRect();
          if (e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom) continue;
          if (overGlyph(e.clientX, e.clientY)) return false;
          const pos = view.posAtDOM(box.parentElement!, 0);
          const $p = view.state.doc.resolve(pos);
          const at = $p.nodeAfter?.type.name === 'image' ? pos : $p.nodeBefore?.type.name === 'image' ? pos - $p.nodeBefore.nodeSize : -1;
          if (at < 0) continue;
          e.preventDefault();
          view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, at)));
          view.focus();
          return true;
        }
        return false;
      },
    } } })];
  },
});

/** Le point est-il sur une lettre (et non dans un blanc entre les lignes ou après la fin d'une ligne) ? */
function overGlyph(x: number, y: number): boolean {
  const d = document as Document & { caretPositionFromPoint?: (x: number, y: number) => { offsetNode: Node; offset: number } | null };
  let node: Node | null = null, off = 0;
  if (d.caretPositionFromPoint) { const c = d.caretPositionFromPoint(x, y); if (c) { node = c.offsetNode; off = c.offset; } }
  else { const r = document.caretRangeFromPoint?.(x, y); if (r) { node = r.startContainer; off = r.startOffset; } }
  if (!node || node.nodeType !== 3) return false;
  const len = (node as Text).length, rng = document.createRange();
  for (const o of [off - 1, off]) {
    if (o < 0 || o >= len) continue;
    rng.setStart(node, o); rng.setEnd(node, o + 1);
    const b = rng.getBoundingClientRect();
    if (x >= b.left - 1 && x <= b.right + 1 && y >= b.top - 1 && y <= b.bottom + 1) return true;
  }
  return false;
}

class PictureView {
  dom: HTMLElement;
  private box: HTMLElement;
  private img: HTMLImageElement;
  private ratio = 0;
  private natW = 0;
  private renderKey = '';
  private longPress = 0;
  private pressedAt = 0;

  constructor(private node: PMNode, private editor: Editor, private getPos: () => number | undefined) {
    this.img = document.createElement('img');
    this.img.draggable = false;
    this.img.alt = '';
    this.box = document.createElement('span');
    this.box.className = 'pic-box';
    this.box.append(this.img);
    for (const d of ['nw', 'ne', 'sw', 'se']) {
      const hd = document.createElement('span');
      hd.className = `pic-h pic-${d}`;
      hd.dataset.d = d;
      this.box.append(hd);
    }
    this.dom = document.createElement('figure');
    this.dom.className = 'pic';
    this.dom.contentEditable = 'false';
    this.dom.append(this.box);
    this.render();
    this.box.addEventListener('pointerdown', (e) => this.pointerDown(e));
    this.dom.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      clearTimeout(this.longPress);
      this.select();
      const p = this.getPos();
      if (typeof p === 'number') menuHandler(p, e.clientX, e.clientY);
    });
  }

  private get a(): PictureAttrs { return this.node.attrs as PictureAttrs; }

  private render(): void {
    const a = this.a;
    const selected = this.dom.classList.contains('ProseMirror-selectednode');
    this.dom.className = `pic pic-${a.wrap} pic-al-${a.align}${selected ? ' ProseMirror-selectednode' : ''}`;
    this.dom.dataset.drag = a.wrap === 'behind' || a.wrap === 'front' ? 'move' : '';
    // Glisser l'image ailleurs dans le texte (sauf derrière/devant : on la déplace librement).
    this.dom.draggable = !matchMedia('(pointer: coarse)').matches && a.wrap !== 'behind' && a.wrap !== 'front';
    this.img.alt = a.alt ?? '';
    this.layout();
    const key = `${a.src?.length}:${a.src?.slice(-40)}:${JSON.stringify(a.fx)}`;
    if (key === this.renderKey) return;
    this.renderKey = key;
    void displayPicture(a.src, a.fx).then((r) => {
      if (key !== this.renderKey) return;
      this.img.src = r.url;
      this.ratio = r.w / r.h;
      this.natW = r.w;
      this.layout();
    });
  }

  private size(): { w: number; h: number } {
    const a = this.a;
    const w = a.width ?? Math.min(this.natW || 300, this.dom.parentElement?.clientWidth || 600);
    const h = this.ratio ? w / this.ratio : (a.height ?? w * 0.66);
    return { w, h };
  }

  private layout(w?: number): void {
    const a = this.a;
    const s = this.size();
    const W = w ?? s.w, H = this.ratio ? W / this.ratio : s.h * (W / s.w);
    Object.assign(this.box.style, { width: `${W}px`, height: `${H}px` });
    Object.assign(this.img.style, pictureStyle(a.fx, W, H));
    const free = a.wrap === 'behind' || a.wrap === 'front';
    // Sur un écran étroit (affichage mobile), l'image reste dans la largeur visible.
    Object.assign(this.box.style, free ? { left: `max(0px, min(${a.x}px, 100% - ${W}px))`, top: `${a.y}px` } : { left: '', top: '' });
    this.dom.style.width = a.wrap === 'left' || a.wrap === 'right' ? `${W}px` : '';
  }

  private select(): void {
    const p = this.getPos();
    if (typeof p !== 'number') return;
    const { state, dispatch } = this.editor.view;
    if (!(state.selection instanceof NodeSelection && state.selection.from === p)) dispatch(state.tr.setSelection(NodeSelection.create(state.doc, p)));
  }

  private commit(attrs: Partial<PictureAttrs>): void {
    const p = this.getPos();
    if (typeof p !== 'number') return;
    const { state, dispatch } = this.editor.view;
    const tr = state.tr.setNodeMarkup(p, undefined, { ...this.node.attrs, ...attrs });
    dispatch(tr.setSelection(NodeSelection.create(tr.doc, p)));
  }

  private pointerDown(e: PointerEvent): void {
    const handle = (e.target as HTMLElement).dataset.d;
    const a = this.a;
    const touch = e.pointerType === 'touch';
    // Appui long au doigt : menu de l'image.
    if (touch && !handle) {
      clearTimeout(this.longPress);
      const x0 = e.clientX, y0 = e.clientY;
      const cancel = () => { clearTimeout(this.longPress); window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', cancel); window.removeEventListener('pointercancel', cancel); };
      const move = (ev: PointerEvent) => { if (Math.hypot(ev.clientX - x0, ev.clientY - y0) > 10) cancel(); };
      window.addEventListener('pointermove', move);
      window.addEventListener('pointerup', cancel);
      window.addEventListener('pointercancel', cancel);
      this.longPress = window.setTimeout(() => {
        cancel();
        this.select();
        const p = this.getPos();
        if (typeof p === 'number') menuHandler(p, x0, y0);
      }, 520);
    }
    const free = a.wrap === 'behind' || a.wrap === 'front';
    if (!handle && !(free && this.dom.classList.contains('ProseMirror-selectednode'))) return;
    e.preventDefault();
    e.stopPropagation();
    const start = { x: e.clientX, y: e.clientY, w: this.size().w, ax: a.x, ay: a.y };
    const maxW = (this.dom.parentElement?.clientWidth ?? 800);
    let w = start.w, nx = a.x, ny = a.y;
    try { this.box.setPointerCapture(e.pointerId); } catch { /* ignore */ }
    const move = (ev: PointerEvent) => {
      const dx = ev.clientX - start.x, dy = ev.clientY - start.y;
      if (Math.abs(dx) + Math.abs(dy) > 6) clearTimeout(this.longPress);
      const z = this.zoom();
      if (handle) {
        const sign = handle.includes('w') ? -1 : 1;
        w = Math.round(Math.max(24, Math.min(maxW, start.w + (sign * dx) / z)));
        this.layout(w);
      } else {
        nx = Math.round(start.ax + dx / z); ny = Math.round(start.ay + dy / z);
        Object.assign(this.box.style, { left: `${nx}px`, top: `${ny}px` });
      }
    };
    const up = () => {
      this.box.removeEventListener('pointermove', move);
      this.box.removeEventListener('pointerup', up);
      this.box.removeEventListener('pointercancel', up);
      if (handle) { if (w !== start.w) this.commit({ width: w, height: Math.round(this.ratio ? w / this.ratio : w) }); }
      else if (nx !== a.x || ny !== a.y) this.commit({ x: nx, y: ny });
    };
    this.box.addEventListener('pointermove', move);
    this.box.addEventListener('pointerup', up);
    this.box.addEventListener('pointercancel', up);
  }

  /** Zoom d'affichage de la page (transform: scale) pour convertir les déplacements du pointeur. */
  private zoom(): number {
    const r = this.box.getBoundingClientRect();
    return r.width && this.box.offsetWidth ? r.width / this.box.offsetWidth : 1;
  }

  update(node: PMNode): boolean {
    if (node.type !== this.node.type) return false;
    this.node = node;
    this.render();
    return true;
  }
  selectNode(): void { this.dom.classList.add('ProseMirror-selectednode'); }
  deselectNode(): void { this.dom.classList.remove('ProseMirror-selectednode'); }
  stopEvent(e: Event): boolean {
    const t = e.target as HTMLElement;
    if (t.dataset?.d) return true;
    if (this.dom.dataset.drag === 'move' && this.dom.classList.contains('ProseMirror-selectednode') && e.type.startsWith('pointer')) return true;
    return false;
  }
  ignoreMutation(): boolean { return true; }
  destroy(): void { clearTimeout(this.longPress); }
}

// ---------- Commandes sur l'image sélectionnée ----------
export function selectedPicture(editor: Editor): { pos: number; attrs: PictureAttrs } | null {
  const sel = editor.state.selection;
  if (sel instanceof NodeSelection && sel.node.type.name === 'image') return { pos: sel.from, attrs: sel.node.attrs as PictureAttrs };
  return null;
}
export function pictureAt(editor: Editor, pos: number): PictureAttrs | null {
  const n = editor.state.doc.nodeAt(pos);
  return n?.type.name === 'image' ? (n.attrs as PictureAttrs) : null;
}
export function setPicture(editor: Editor, pos: number, attrs: Partial<PictureAttrs>): void {
  const n = editor.state.doc.nodeAt(pos);
  if (!n || n.type.name !== 'image') return;
  const tr = editor.state.tr.setNodeMarkup(pos, undefined, { ...n.attrs, ...attrs });
  editor.view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, pos)));
  editor.view.focus();
}
