// Moteur de pagination de Texte.
//
// Le document reste un seul flux éditable (ProseMirror). Aux endroits où une page se termine,
// on insère des « intercalaires » invisibles (décorations) dont la hauteur pousse la suite du texte
// en haut de la page suivante. Des feuilles blanches sont dessinées derrière le texte, séparées
// par un espace. Comme le flux a une période fixe (hauteur de page + espace), il peut aussi être
// réparti en colonnes CSS : c'est ainsi qu'est obtenu l'affichage « Côte à côte ».
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { Extension, type Editor } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import type { Node as PMNode } from '@tiptap/pm/model';
import { fillFields, geometry, hfIsEmpty, type HeaderFooter, type PageGeometry, type PageSettings } from './page';

interface Break { pos: number; inline: boolean }
const key = new PluginKey<DecorationSet>('pagination');

function spacer(inline: boolean) {
  return () => {
    const el = document.createElement('span');
    el.className = inline ? 'pg-spacer' : 'pg-spacer block';
    el.contentEditable = 'false';
    el.setAttribute('aria-hidden', 'true');
    return el;
  };
}

export const PaginationExtension = Extension.create({
  name: 'pagination',
  addProseMirrorPlugins() {
    return [new Plugin<DecorationSet>({
      key,
      state: {
        init: () => DecorationSet.empty,
        apply(tr, set) {
          const breaks = tr.getMeta(key) as Break[] | undefined;
          if (breaks) {
            return DecorationSet.create(tr.doc, breaks.map((b, i) =>
              Decoration.widget(b.pos, spacer(b.inline), { side: -1, ignoreSelection: true, key: `pg-${i}-${b.inline ? 'i' : 'b'}-${b.pos}` })));
          }
          return set.map(tr.mapping, tr.doc);
        },
      },
      props: { decorations: (state) => key.getState(state) },
    })];
  },
});

export type ViewMode = 'page' | 'side' | 'mobile';
/** Côte à côte en rangées de deux pages (défilement vertical) si le navigateur sait faire passer les colonnes à la ligne. */
export const SIDE_ROWS = localStorage.getItem('texte.test.nowrap') ? false : typeof CSS !== 'undefined' && CSS.supports('column-wrap', 'wrap') && CSS.supports('column-height', '10px');
export interface PaginatorHooks {
  settings(): PageSettings;
  title(): string;
  mode(): ViewMode;
  zoom(): number;
  onLayout(pages: number): void;
  editHeaderFooter(which: 'header' | 'footer'): void;
  editFootnote(pos: number): void;
}

interface Unit { node: PMNode; pos: number; breakPos: number; el: HTMLElement; top: number; bottom: number; mt: number }
interface Ref { pos: number; y: number; lh: number; noteH: number }

const GAP = 24; // espace entre les pages, en px à 100 %
const NOTE_SEP = 14;
const CONTAINERS = new Set(['bulletList', 'orderedList', 'listItem', 'blockquote']);

export class Paginator {
  pages = 1;
  private timer = 0;
  private breaksKey = '';
  private printing = false;
  readonly sheets = document.createElement('div');
  readonly overlay = document.createElement('div');
  private noteMeasure = document.createElement('div');

  constructor(private editor: Editor, private pageEl: HTMLElement, private hooks: PaginatorHooks) {
    this.sheets.className = 'pg-sheets';
    this.overlay.className = 'pg-overlay';
    this.noteMeasure.className = 'pg-notes pg-note-measure';
    pageEl.prepend(this.sheets);
    pageEl.append(this.overlay, this.noteMeasure);
    window.addEventListener('beforeprint', () => { this.printing = true; this.run(); });
    window.addEventListener('afterprint', () => { this.printing = false; this.run(); });
    document.fonts?.addEventListener?.('loadingdone', () => this.schedule(50));
  }

  get gap(): number { return this.printing ? 0 : GAP; }
  get geometry(): PageGeometry { return geometry(this.hooks.settings(), this.gap); }

  schedule(delay = 150): void {
    clearTimeout(this.timer);
    // Pendant la composition d'un mot (claviers à prédiction), déplacer une coupure de page le ferait répéter.
    this.timer = window.setTimeout(() => { if (this.editor.view.composing) this.schedule(250); else this.run(); }, delay);
  }

  /** Recalcule toute la mise en page. Tout se fait de manière synchrone, sans affichage intermédiaire. */
  run(): void {
    clearTimeout(this.timer);
    const view = this.editor.view;
    const dom = view.dom as HTMLElement;
    const s = this.hooks.settings();
    const mode = this.printing ? 'page' : this.hooks.mode();
    const pe = this.pageEl;
    pe.classList.toggle('mobile', mode === 'mobile');
    if (mode === 'mobile') {
      this.setBreaks([]);
      this.sheets.replaceChildren();
      this.overlay.replaceChildren();
      Object.assign(dom.style, { padding: '', minHeight: '', height: '', columnWidth: '', columnCount: '', columnGap: '', columnFill: '' });
      Object.assign(pe.style, { width: '', height: '' });
      this.renumberFootnotes();
      this.hooks.onLayout(1);
      return;
    }
    const g = this.geometry;
    const P = g.pageH + g.gap;
    const cols = mode === 'side' ? 1 : s.columns;

    // 1. État de mesure : zoom 100 %, affichage vertical, intercalaires à hauteur nulle.
    pe.style.zoom = '1';
    this.unplace();
    pe.classList.remove('side-rows');
    dom.style.width = '';
    pe.classList.remove('side');
    pe.classList.add('pg-measuring');
    Object.assign(dom.style, {
      padding: `${g.mTop}px ${g.mRight}px 0 ${g.mLeft}px`, height: '', minHeight: '',
      columnWidth: '', columnCount: '', columnGap: '', columnFill: '', columnWrap: '', columnHeight: '', rowGap: '',
    } as Partial<CSSStyleDeclaration>);
    pe.style.width = `${g.pageW}px`;
    pe.style.setProperty('--cols', String(cols));
    const colGap = 1.25 * 96 / 2.54;
    const colW = (g.textW - (cols - 1) * colGap) / cols;
    if (cols > 1) dom.style.paddingRight = `${g.mRight + g.textW - colW}px`;
    this.renumberFootnotes();

    let originY = dom.getBoundingClientRect().top + g.mTop;
    const units = this.collectUnits(cols > 1, originY);
    const refs = this.collectRefs(originY, g.textW);
    // Côte à côte sans « column-wrap » (Safari) : chaque paragraphe reste entier, pour pouvoir déplacer les pages.
    const breaks = cols > 1 ? this.layoutColumns(units, g, cols) : this.layoutFlow(units, refs, g, originY, !(mode === 'side' && !SIDE_ROWS));
    if (cols > 1) dom.style.paddingRight = `${g.mRight}px`;
    this.setBreaks(breaks);
    pe.classList.remove('pg-measuring');

    // 2. Dimensionnement des intercalaires : chacun amène la suite en haut de la page suivante.
    originY = dom.getBoundingClientRect().top + g.mTop;
    for (const sp of dom.querySelectorAll<HTMLElement>('.pg-spacer')) {
      sp.style.height = '0px';
      let top = sp.getBoundingClientRect().top - originY;
      const target = (Math.floor((top + 1) / P) + 1) * P;
      sp.style.height = `${Math.max(0, target - top)}px`;
      const r = sp.getBoundingClientRect();
      top = r.top - originY;
      if (Math.abs(r.bottom - originY - target) > 0.5) sp.style.height = `${Math.max(0, target - top)}px`;
    }

    // 3. Nombre de pages et notes de bas de page de chaque page.
    const last = (dom.lastElementChild as HTMLElement | null)?.getBoundingClientRect().bottom ?? originY;
    const pages = Math.max(1, Math.floor(Math.max(0, last - originY - 1) / P) + 1);
    const notesByPage: { n: number; text: string; pos: number }[][] = Array.from({ length: pages }, () => []);
    let n = 0;
    this.editor.state.doc.descendants((node, pos) => {
      if (node.type.name !== 'footnote') return;
      n++;
      const el = view.nodeDOM(pos) as HTMLElement | null;
      const y = el ? el.getBoundingClientRect().top - originY : 0;
      notesByPage[Math.min(pages - 1, Math.max(0, Math.floor(y / P)))].push({ n, text: node.attrs.text, pos });
    });
    this.pages = pages;

    // 4. Taille du conteneur, puis affichage côte à côte si demandé.
    dom.style.minHeight = `${pages * P - g.gap}px`;
    pe.style.height = `${pages * g.pageH + (pages - 1) * g.gap}px`;
    if (mode === 'side') {
      pe.classList.add('side');
      const W = g.pageW + g.gap;
      if (SIDE_ROWS) {
        // Deux pages par rangée, les rangées se suivent vers le bas : on fait défiler le document verticalement.
        const per = Math.min(2, pages), rows = Math.ceil(pages / 2);
        Object.assign(dom.style, {
          minHeight: '', height: '', columnWidth: `${g.textW}px`, columnCount: String(per),
          columnGap: `${g.mRight + g.gap + g.mLeft}px`, columnFill: 'auto', columnWrap: 'wrap', columnHeight: `${P}px`, rowGap: '0px',
        } as Partial<CSSStyleDeclaration>);
        pe.style.width = `${per * W - g.gap}px`;
        pe.style.height = `${rows * P - g.gap}px`;
      } else {
        // Safari : le texte reste sur une colonne de pages, puis chaque page impaire est glissée à droite
        // de la précédente et remontée d'un cran. Deux pages par rangée, défilement vertical.
        const per = Math.min(2, pages), rows = Math.ceil(pages / 2);
        dom.style.width = `${g.pageW}px`;
        pe.classList.add('side-rows');
        pe.style.width = `${per * W - g.gap}px`;
        pe.style.height = `${rows * P - g.gap}px`;
        this.place(dom, P, W);
      }
    }
    this.renderPages(pages, g, mode === 'side', notesByPage);
    pe.style.zoom = String(this.printing ? 1 : this.hooks.zoom());
    this.hooks.onLayout(pages);
  }

  /** Oublie la mise en page mémorisée (changement de document dans l'éditeur). */
  invalidate(): void { this.breaksKey = ''; this.moved = []; }

  private moved: HTMLElement[] = [];
  /** Déplace chaque bloc vers sa page dans la grille de deux pages par rangée. */
  private place(dom: HTMLElement, P: number, W: number): void {
    const view = this.editor.view as unknown as { domObserver: { stop(): void; start(): void } };
    const top0 = dom.getBoundingClientRect().top;
    const moves: [HTMLElement, string][] = [];
    const visit = (el: HTMLElement) => {
      const r = el.getBoundingClientRect();
      if (!r.height) return;
      const k = Math.max(0, Math.floor((r.top - top0 + 1) / P));
      const k2 = Math.max(k, Math.floor((r.bottom - top0 - 1) / P));
      // Une liste ou une citation à cheval sur deux pages : on déplace ses éléments un par un.
      if (k2 > k && /^(UL|OL|LI|BLOCKQUOTE)$/.test(el.tagName)) { for (const c of Array.from(el.children)) visit(c as HTMLElement); return; }
      if (k > 0) moves.push([el, `translate(${(k % 2) * W}px, ${(Math.floor(k / 2) - k) * P}px)`]);
    };
    for (const c of Array.from(dom.children)) visit(c as HTMLElement);
    view.domObserver.stop();
    for (const [el, t] of moves) el.style.transform = t;
    view.domObserver.start();
    this.moved = moves.map((m) => m[0]);
  }
  private unplace(): void {
    if (!this.moved.length) return;
    const view = this.editor.view as unknown as { domObserver: { stop(): void; start(): void } };
    view.domObserver.stop();
    for (const el of this.moved) el.style.transform = '';
    view.domObserver.start();
    this.moved = [];
  }

  private setBreaks(breaks: Break[]): void {
    const k = JSON.stringify(breaks);
    if (k === this.breaksKey) return;
    this.breaksKey = k;
    const tr = this.editor.state.tr.setMeta(key, breaks).setMeta('addToHistory', false);
    this.editor.view.dispatch(tr);
  }

  private collectUnits(topLevelOnly: boolean, originY: number): Unit[] {
    const view = this.editor.view;
    const units: Unit[] = [];
    const add = (node: PMNode, pos: number, breakPos: number) => {
      const el = view.nodeDOM(pos);
      if (!(el instanceof HTMLElement)) return;
      const r = el.getBoundingClientRect();
      units.push({ node, pos, breakPos, el, top: r.top - originY, bottom: r.bottom - originY, mt: parseFloat(getComputedStyle(el).marginTop) || 0 });
    };
    const walk = (parent: PMNode, base: number, firstBreak: number | null) => {
      parent.forEach((child, offset, index) => {
        const pos = base + offset;
        // Le premier élément d'une puce est repoussé avec sa puce entière.
        const breakPos = index === 0 && firstBreak !== null ? firstBreak : pos;
        if (!topLevelOnly && CONTAINERS.has(child.type.name)) walk(child, pos + 1, child.type.name === 'listItem' ? breakPos : index === 0 ? firstBreak : null);
        else add(child, pos, breakPos);
      });
    };
    walk(this.editor.state.doc, 0, null);
    return units;
  }

  private collectRefs(originY: number, textW: number): Ref[] {
    const view = this.editor.view;
    const refs: Ref[] = [];
    this.noteMeasure.style.width = `${textW}px`;
    this.editor.state.doc.descendants((node, pos) => {
      if (node.type.name !== 'footnote') return;
      const el = view.nodeDOM(pos) as HTMLElement | null;
      if (!el) return;
      const r = el.getBoundingClientRect();
      this.noteMeasure.innerHTML = '';
      const d = document.createElement('div');
      d.className = 'pg-note';
      d.textContent = `00 ${node.attrs.text}`;
      this.noteMeasure.append(d);
      refs.push({ pos, y: r.top - originY, lh: r.height, noteH: d.offsetHeight });
    });
    this.noteMeasure.innerHTML = '';
    return refs;
  }

  /** Répartition en pages d'un document sur une colonne, avec coupure possible à l'intérieur d'un paragraphe. */
  private layoutFlow(units: Unit[], refs: Ref[], g: PageGeometry, originY: number, inline = true): Break[] {
    const C = g.contentH;
    const availAt = (s: number) => {
      let a = C;
      for (let i = 0; i < 4; i++) {
        const notes = refs.filter((r) => r.y >= s - 0.5 && r.y + r.lh <= s + a + 0.5);
        const na = C - (notes.length ? NOTE_SEP + notes.reduce((t, r) => t + r.noteH, 0) : 0);
        if (na === a) break;
        a = na;
      }
      return a;
    };
    const breaks: Break[] = [];
    let start = 0;
    let boundary = availAt(0);
    let pending = false;
    units.forEach((u, i) => {
      if (pending) { start = u.top - u.mt; boundary = start + availAt(start); pending = false; }
      if (u.node.type.name === 'pageBreak') {
        if (i < units.length - 1) { breaks.push({ pos: u.pos + u.node.nodeSize, inline: false }); pending = true; }
        return;
      }
      for (let guard = 0; u.bottom > boundary + 0.5 && guard < 1000; guard++) {
        const split = inline && u.node.isTextblock && u.top < boundary - 4 ? this.lineBreak(u, boundary, originY) : null;
        if (split && split.top > start + 1) {
          breaks.push({ pos: split.pos, inline: true });
          start = split.top;
        } else if (u.top - u.mt > start + 1) {
          breaks.push({ pos: u.breakPos, inline: false });
          start = u.top - u.mt;
        } else {
          // Élément plus haut qu'une page (grande image, long tableau) : il déborde, la suite repart à la page d'après.
          if (i < units.length - 1) { breaks.push({ pos: u.pos + u.node.nodeSize, inline: false }); pending = true; }
          return;
        }
        boundary = start + availAt(start);
      }
    });
    return breaks;
  }

  /** Début de la première ligne d'un paragraphe qui dépasse la limite de la page. */
  private lineBreak(u: Unit, boundary: number, originY: number): { pos: number; top: number } | null {
    const view = this.editor.view;
    const from = u.pos + 1, to = u.pos + u.node.nodeSize - 1;
    const x = u.el.getBoundingClientRect().left + 1;
    let hit = view.posAtCoords({ left: x, top: originY + boundary - 2 });
    if (!hit) return null;
    let p = Math.min(to, Math.max(from, hit.pos));
    let c = view.coordsAtPos(p, 1);
    if (c.bottom - originY <= boundary + 0.5) {
      hit = view.posAtCoords({ left: x, top: c.bottom + 2 });
      if (!hit) return null;
      p = Math.min(to, Math.max(from, hit.pos));
      c = view.coordsAtPos(p, 1);
    }
    if (p <= from || c.top - originY <= u.top + 1) return null;
    return { pos: p, top: c.top - originY };
  }

  /** Répartition en colonnes : on remplit les colonnes d'une page, puis on passe à la suivante. */
  private layoutColumns(units: Unit[], g: PageGeometry, cols: number): Break[] {
    const breaks: Break[] = [];
    let col = 0, colStart = 0, pending = false;
    units.forEach((u, i) => {
      if (pending) { colStart = u.top - u.mt; col = 0; pending = false; }
      if (u.node.type.name === 'pageBreak') {
        if (i < units.length - 1) { breaks.push({ pos: u.pos + u.node.nodeSize, inline: false }); pending = true; }
        return;
      }
      if (u.bottom > colStart + g.contentH + 0.5 && u.top - u.mt > colStart + 1) {
        col++;
        colStart = u.top - u.mt;
        if (col >= cols) { breaks.push({ pos: u.pos, inline: false }); col = 0; }
      }
    });
    return breaks;
  }

  private renumberFootnotes(): void {
    let n = 0;
    this.editor.state.doc.descendants((node, pos) => {
      if (node.type.name !== 'footnote') return;
      const el = this.editor.view.nodeDOM(pos) as HTMLElement | null;
      if (el) el.textContent = String(++n);
    });
  }

  private renderPages(pages: number, g: PageGeometry, side: boolean, notes: { n: number; text: string; pos: number }[][]): void {
    const s = this.hooks.settings();
    const title = this.hooks.title();
    const hfTop = Math.min(12.5 * 96 / 25.4, g.mTop / 2);
    const hfBottom = Math.min(12.5 * 96 / 25.4, g.mBottom / 2);
    const sheets: HTMLElement[] = [];
    const over: HTMLElement[] = [];
    const px = (v: number) => `${v}px`;
    const hf = (which: 'header' | 'footer', data: HeaderFooter, k: number, x: number, y: number) => {
      const el = document.createElement('div');
      el.className = `pg-hf ${which} ${hfIsEmpty(data) ? 'empty' : ''}`;
      el.title = $L('Double-cliquez pour modifier {0}', which === 'header' ? $L('l\'en-tête') : $L('le pied de page'));
      Object.assign(el.style, { left: px(x + g.mLeft), width: px(g.textW) });
      if (which === 'header') el.style.top = px(y + hfTop);
      else el.style.top = px(y + g.pageH - hfBottom);
      for (const part of ['left', 'center', 'right'] as const) {
        const span = document.createElement('span');
        span.textContent = fillFields(data[part], k + 1, pages, title);
        el.append(span);
      }
      el.addEventListener('dblclick', () => this.hooks.editHeaderFooter(which));
      return el;
    };
    for (let k = 0; k < pages; k++) {
      const per = side ? Math.min(2, pages) : 1;
      const x = (k % per) * (g.pageW + g.gap);
      const y = Math.floor(k / per) * (g.pageH + g.gap);
      const rows = Math.ceil(pages / per);
      const sheet = document.createElement('div');
      sheet.className = 'pg-sheet';
      Object.assign(sheet.style, { left: px(x), top: px(y), width: px(g.pageW), height: px(g.pageH) });
      sheets.push(sheet);
      const first = k === 0 && s.differentFirst;
      over.push(hf('header', first ? { left: '', center: '', right: '' } : s.header, k, x, y));
      over.push(hf('footer', first ? { left: '', center: '', right: '' } : s.footer, k, x, y));
      if (notes[k]?.length) {
        const box = document.createElement('div');
        box.className = 'pg-notes';
        Object.assign(box.style, { left: px(x + g.mLeft), width: px(g.textW), bottom: px((rows - 1 - Math.floor(k / per)) * (g.pageH + g.gap) + g.mBottom) });
        for (const note of notes[k]) {
          const d = document.createElement('div');
          d.className = 'pg-note';
          const sup = document.createElement('sup');
          sup.textContent = String(note.n);
          d.append(sup, ' ', note.text || '…');
          d.title = $L('Cliquez pour modifier la note');
          d.addEventListener('click', () => this.hooks.editFootnote(note.pos));
          box.append(d);
        }
        over.push(box);
      }
    }
    this.sheets.replaceChildren(...sheets);
    this.overlay.replaceChildren(...over);
  }
}
