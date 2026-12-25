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
import { refreshSections, sectionIndex, sectionLayout, sectionsOf, type Section } from './sections';
import { refreshFields } from './fields';
import { decorateSheet, fillFields, geometry, hfIsEmpty, type HeaderFooter, type PageGeometry, type PageSettings } from './page';

/** `sec` : section de la page qui commence ; `side` : place parmi les éléments ajoutés à la même position (notes de fin). */
interface Break { pos: number; inline: boolean; sec: number; side?: number }
const key = new PluginKey<DecorationSet>('pagination');

function spacer(inline: boolean, sec: number) {
  return () => {
    const el = document.createElement('span');
    el.className = inline ? 'pg-spacer' : 'pg-spacer block';
    el.contentEditable = 'false';
    el.setAttribute('aria-hidden', 'true');
    el.dataset.sec = String(sec);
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
              Decoration.widget(b.pos, spacer(b.inline, b.sec), { side: b.side ?? -1, ignoreSelection: true, key: `pg-${i}-${b.inline ? 'i' : 'b'}-${b.pos}-${b.sec}` })));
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
  /** Mise en page d'impression prête (avant l'aperçu), puis terminée. */
  onPrint?(boxes: PageBox[] | null): void;
  editHeaderFooter(which: 'header' | 'footer'): void;
  editFootnote(pos: number): void;
}

interface Unit { kind: 'text' | 'block' | 'pageBreak' | 'sectionBreak'; size: number; pos: number; breakPos: number; el: HTMLElement; top: number; bottom: number; mt: number; sec: number; side?: number }
/** Une page : place dans le flux (y), section et géométrie ; px et py sont sa place à l'écran. */
export interface PageBox { y: number; sec: number; g: PageGeometry; px: number; py: number }
interface Ref { pos: number; y: number; lh: number; noteH: number }

const GAP = 24; // espace entre les pages, en px à 100 %
const NOTE_SEP = 14;
const CONTAINERS = new Set(['bulletList', 'orderedList', 'listItem', 'blockquote']);

export class Paginator {
  pages = 1;
  /** Pages de la dernière mise en page, avec leur taille et leur place à l'écran. */
  boxes: PageBox[] = [];
  private sections: Section[] = [];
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
    window.addEventListener('beforeprint', () => { this.printing = true; this.run(); this.hooks.onPrint?.(this.boxes); });
    window.addEventListener('afterprint', () => { this.printing = false; this.hooks.onPrint?.(null); this.run(); });
    document.fonts?.addEventListener?.('loadingdone', () => this.schedule(50));
  }

  get gap(): number { return this.printing ? 0 : GAP; }
  get geometry(): PageGeometry { return geometry(this.hooks.settings(), this.gap); }
  /** Section où se trouve cette position : sa mise en page et le décalage de ses pages dans la feuille la plus large. */
  sectionAt(pos: number): { index: number; at: number; page: PageSettings; geometry: PageGeometry; left: number } {
    const list = sectionsOf(this.editor.state.doc, this.hooks.settings()), index = sectionIndex(list, pos), g = geometry(list[index].page, this.gap);
    return { index, at: list[index].at, page: list[index].page, geometry: g, left: (this.widest - g.pageW) / 2 };
  }
  /** Plus grande largeur de page du document (en px). */
  get widest(): number { return Math.max(...sectionsOf(this.editor.state.doc, this.hooks.settings()).map((s) => geometry(s.page, this.gap).pageW)); }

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
      this.setSections([]);
      this.boxes = [];
      this.sheets.replaceChildren();
      this.overlay.replaceChildren();
      Object.assign(dom.style, { padding: '', minHeight: '', height: '', columnWidth: '', columnCount: '', columnGap: '', columnFill: '' });
      Object.assign(pe.style, { width: '', height: '' });
      this.renumberFootnotes();
      this.hooks.onLayout(1);
      return;
    }
    const g = this.geometry;
    this.sections = sectionsOf(this.editor.state.doc, s);
    // Avec plusieurs colonnes de texte, toutes les pages gardent la mise en page du document.
    const cols = mode === 'side' || this.sections.length > 1 ? 1 : s.columns;
    const geos = this.sections.map((x) => geometry(x.page, this.gap));
    const maxW = Math.max(...geos.map((x) => x.pageW)), left0 = (maxW - g.pageW) / 2 + g.mLeft;
    const mixed = geos.some((x) => x.pageW !== g.pageW || x.pageH !== g.pageH || x.mTop !== g.mTop || x.mLeft !== g.mLeft || x.contentH !== g.contentH || x.textW !== g.textW);
    this.setSections(geos.map((x) => ({ left: (maxW - x.pageW) / 2 + x.mLeft - left0, extra: x.textW - g.textW })));

    // 1. État de mesure : zoom 100 %, affichage vertical, intercalaires à hauteur nulle.
    pe.style.zoom = '1';
    this.unplace();
    pe.classList.remove('side-rows');
    dom.style.width = '';
    pe.classList.remove('side');
    pe.classList.add('pg-measuring');
    Object.assign(dom.style, {
      padding: `${g.mTop}px ${maxW - left0 - g.textW}px 0 ${left0}px`, height: '', minHeight: '',
      columnWidth: '', columnCount: '', columnGap: '', columnFill: '', columnWrap: '', columnHeight: '', rowGap: '',
    } as Partial<CSSStyleDeclaration>);
    pe.style.width = `${maxW}px`;
    pe.style.setProperty('--cols', String(cols));
    const colGap = 1.25 * 96 / 2.54;
    const colW = (g.textW - (cols - 1) * colGap) / cols;
    if (cols > 1) dom.style.paddingRight = `${g.mRight + g.textW - colW}px`;
    this.renumberFootnotes();

    let originY = dom.getBoundingClientRect().top + g.mTop;
    const units = this.collectUnits(cols > 1, originY);
    const refs = this.collectRefs(originY, geos);
    // Côte à côte sans « column-wrap » (Safari) : chaque paragraphe reste entier, pour pouvoir déplacer les pages.
    const rowsBySide = mode === 'side' && SIDE_ROWS && !mixed;
    const breaks = cols > 1 ? this.layoutColumns(units, g, cols) : this.layoutFlow(units, refs, geos, originY, !(mode === 'side' && !rowsBySide));
    if (cols > 1) dom.style.paddingRight = `${g.mRight}px`;
    this.setBreaks(breaks);
    pe.classList.remove('pg-measuring');

    // 2. Dimensionnement des intercalaires : chacun amène la suite en haut de la page suivante.
    originY = dom.getBoundingClientRect().top + g.mTop;
    const boxes: PageBox[] = [{ y: 0, sec: 0, g, px: 0, py: 0 }];
    const lastBox = () => boxes[boxes.length - 1];
    /** Haut du texte de la page, compté depuis celui de la première. */
    const textTop = (b: PageBox) => b.y + b.g.mTop - g.mTop;
    const add = (sec: number) => { const b = lastBox(); boxes.push({ y: b.y + b.g.pageH + g.gap, sec, g: geos[sec], px: 0, py: 0 }); };
    const pageH = (b: PageBox) => b.g.pageH + g.gap;
    for (const sp of dom.querySelectorAll<HTMLElement>('.pg-spacer')) {
      sp.style.height = '0px';
      let top = sp.getBoundingClientRect().top - originY;
      // Un élément plus haut qu'une page a pu en couvrir plusieurs.
      while (textTop(lastBox()) + pageH(lastBox()) <= top + 1) add(lastBox().sec);
      add(Math.min(geos.length - 1, Number(sp.dataset.sec) || 0));
      const target = textTop(lastBox());
      sp.style.height = `${Math.max(0, target - top)}px`;
      const r = sp.getBoundingClientRect();
      top = r.top - originY;
      if (Math.abs(r.bottom - originY - target) > 0.5) sp.style.height = `${Math.max(0, target - top)}px`;
    }

    // 3. Nombre de pages et notes de bas de page de chaque page.
    const last = (dom.lastElementChild as HTMLElement | null)?.getBoundingClientRect().bottom ?? originY;
    while (textTop(lastBox()) + pageH(lastBox()) <= last - originY - 1) add(lastBox().sec);
    const pages = boxes.length;
    const pageAt = (y: number) => { let k = 0; while (k + 1 < pages && textTop(boxes[k + 1]) <= y + 0.5) k++; return k; };
    const notesByPage: { n: number; text: string; pos: number }[][] = Array.from({ length: pages }, () => []);
    let n = 0;
    this.editor.state.doc.descendants((node, pos) => {
      if (node.type.name !== 'footnote' || node.attrs.end) return;
      n++;
      const el = view.nodeDOM(pos) as HTMLElement | null;
      notesByPage[pageAt(el ? el.getBoundingClientRect().top - originY : 0)].push({ n, text: node.attrs.text, pos });
    });
    this.pages = pages;
    this.boxes = boxes;
    refreshFields(this.editor, (pos) => { const el = view.nodeDOM(pos) as HTMLElement | null; return el ? pageAt(el.getBoundingClientRect().top - originY) + 1 : 1; });

    // 4. Taille du conteneur, puis affichage côte à côte si demandé.
    const total = lastBox().y + lastBox().g.pageH, P = g.pageH + g.gap;
    dom.style.minHeight = `${total}px`;
    pe.style.height = `${total}px`;
    for (const b of boxes) { b.px = (maxW - b.g.pageW) / 2; b.py = b.y; }
    if (mode === 'side') {
      pe.classList.add('side');
      // Deux pages par rangée, les rangées se suivent vers le bas : on fait défiler le document verticalement.
      const W = maxW + g.gap, per = Math.min(2, pages);
      let y = 0;
      for (let k = 0; k < pages; k += 2) {
        const row = boxes.slice(k, k + 2);
        row.forEach((b, i) => { b.px += i * W; b.py = y; });
        y += Math.max(...row.map((b) => b.g.pageH)) + g.gap;
      }
      pe.style.width = `${per * W - g.gap}px`;
      pe.style.height = `${y - g.gap}px`;
      if (rowsBySide) {
        Object.assign(dom.style, {
          minHeight: '', height: '', columnWidth: `${g.textW}px`, columnCount: String(per),
          columnGap: `${g.mRight + g.gap + g.mLeft}px`, columnFill: 'auto', columnWrap: 'wrap', columnHeight: `${P}px`, rowGap: '0px',
        } as Partial<CSSStyleDeclaration>);
      } else {
        // Safari, ou pages de tailles différentes : le texte reste sur une colonne de pages, puis chaque page
        // est glissée à sa place dans la grille.
        dom.style.width = `${maxW}px`;
        pe.classList.add('side-rows');
        this.place(dom, boxes, maxW);
      }
    }
    this.renderPages(boxes, notesByPage, parseFloat(pe.style.height));
    pe.style.zoom = String(this.printing ? 1 : this.hooks.zoom());
    this.hooks.onLayout(pages);
  }

  /** Oublie la mise en page mémorisée (changement de document dans l'éditeur). */
  invalidate(): void { this.breaksKey = ''; this.sectionsKey = ''; this.moved = []; }

  private sectionsKey = '';
  private setSections(offsets: { left: number; extra: number }[]): void {
    const k = JSON.stringify(offsets);
    if (k === this.sectionsKey) return;
    this.sectionsKey = k;
    const had = sectionLayout.offsets.length > 1;
    sectionLayout.offsets = offsets;
    if (had || offsets.length > 1) this.editor.view.dispatch(this.editor.state.tr.setMeta(refreshSections, true).setMeta('addToHistory', false));
  }

  private moved: HTMLElement[] = [];
  /** Déplace chaque bloc vers sa page dans la grille de deux pages par rangée. */
  private place(dom: HTMLElement, boxes: PageBox[], maxW: number): void {
    const view = this.editor.view as unknown as { domObserver: { stop(): void; start(): void } };
    const top0 = dom.getBoundingClientRect().top;
    const moves: [HTMLElement, string][] = [];
    const visit = (el: HTMLElement) => {
      const r = el.getBoundingClientRect();
      if (!r.height) return;
      const at = (y: number) => { let i = 0; while (i + 1 < boxes.length && boxes[i + 1].y <= y) i++; return i; };
      const k = at(r.top - top0 + 1), k2 = Math.max(k, at(r.bottom - top0 - 1));
      // Une liste ou une citation à cheval sur deux pages : on déplace ses éléments un par un.
      if (k2 > k && /^(UL|OL|LI|BLOCKQUOTE)$/.test(el.tagName)) { for (const c of Array.from(el.children)) visit(c as HTMLElement); return; }
      if (k > 0) { const b = boxes[k]; moves.push([el, `translate(${b.px - (maxW - b.g.pageW) / 2}px, ${b.py - b.y}px)`]); }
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
    const push = (el: globalThis.Node | null, u: Omit<Unit, 'el' | 'top' | 'bottom' | 'mt'>) => {
      if (!(el instanceof HTMLElement)) return;
      const r = el.getBoundingClientRect();
      units.push({ ...u, el, top: r.top - originY, bottom: r.bottom - originY, mt: parseFloat(getComputedStyle(el).marginTop) || 0 });
    };
    const add = (node: PMNode, pos: number, breakPos: number) => {
      const name = node.type.name, top = name === 'sectionBreak' && this.editor.state.doc.resolve(pos).depth === 0;
      push(view.nodeDOM(pos), { kind: name === 'pageBreak' ? 'pageBreak' : top ? 'sectionBreak' : node.isTextblock ? 'text' : 'block', size: node.nodeSize, pos, breakPos, sec: sectionIndex(this.sections, pos) });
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
    // Notes de fin : ajoutées après le dernier paragraphe, chacune d'un seul tenant.
    const end = this.editor.state.doc.content.size;
    view.dom.querySelectorAll<HTMLElement>(':scope > .pg-endnote').forEach((el) => push(el, { kind: 'block', size: 0, pos: end, breakPos: end, sec: this.sections.length - 1, side: Number(el.dataset.side) - 1 }));
    return units;
  }

  private collectRefs(originY: number, geos: PageGeometry[]): Ref[] {
    const view = this.editor.view;
    const refs: Ref[] = [];
    this.editor.state.doc.descendants((node, pos) => {
      if (node.type.name !== 'footnote' || node.attrs.end) return;
      const el = view.nodeDOM(pos) as HTMLElement | null;
      if (!el) return;
      const r = el.getBoundingClientRect();
      this.noteMeasure.style.width = `${geos[sectionIndex(this.sections, pos)].textW}px`;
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
  private layoutFlow(units: Unit[], refs: Ref[], geos: PageGeometry[], originY: number, inline = true): Break[] {
    const availAt = (s: number, sec: number) => {
      const C = geos[sec].contentH;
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
    let boundary = availAt(0, 0);
    let pending = false;
    units.forEach((u, i) => {
      if (pending) { start = u.top - u.mt; boundary = start + availAt(start, u.sec); pending = false; }
      if (u.kind === 'pageBreak' || u.kind === 'sectionBreak') {
        if (i < units.length - 1) { breaks.push({ pos: u.pos + u.size, inline: false, sec: units[i + 1].sec }); pending = true; }
        return;
      }
      for (let guard = 0; u.bottom > boundary + 0.5 && guard < 1000; guard++) {
        const split = inline && u.kind === 'text' && u.top < boundary - 4 ? this.lineBreak(u, boundary, originY) : null;
        if (split && split.top > start + 1) {
          breaks.push({ pos: split.pos, inline: true, sec: u.sec });
          start = split.top;
        } else if (u.top - u.mt > start + 1) {
          breaks.push({ pos: u.breakPos, inline: false, sec: u.sec, ...(u.side === undefined ? {} : { side: u.side }) });
          start = u.top - u.mt;
        } else {
          // Élément plus haut qu'une page (grande image, long tableau) : il déborde, la suite repart à la page d'après.
          if (i < units.length - 1) { const next = units[i + 1]; breaks.push({ pos: next.side === undefined ? u.pos + u.size : next.pos, inline: false, sec: next.sec, ...(next.side === undefined ? {} : { side: next.side }) }); pending = true; }
          return;
        }
        boundary = start + availAt(start, u.sec);
      }
    });
    return breaks;
  }

  /** Début de la première ligne d'un paragraphe qui dépasse la limite de la page. */
  private lineBreak(u: Unit, boundary: number, originY: number): { pos: number; top: number } | null {
    const view = this.editor.view;
    const from = u.pos + 1, to = u.pos + u.size - 1;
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
      if (u.kind === 'pageBreak' || u.kind === 'sectionBreak') {
        if (i < units.length - 1) { breaks.push({ pos: u.pos + u.size, inline: false, sec: 0 }); pending = true; }
        return;
      }
      if (u.bottom > colStart + g.contentH + 0.5 && u.top - u.mt > colStart + 1) {
        col++;
        colStart = u.top - u.mt;
        if (col >= cols) { breaks.push({ pos: u.breakPos, inline: false, sec: 0, ...(u.side === undefined ? {} : { side: u.side }) }); col = 0; }
      }
    });
    return breaks;
  }

  private renumberFootnotes(): void { refreshFields(this.editor); }

  private renderPages(boxes: PageBox[], notes: { n: number; text: string; pos: number }[][], height: number): void {
    const s = this.hooks.settings(), pages = boxes.length;
    const title = this.hooks.title();
    const sheets: HTMLElement[] = [];
    const over: HTMLElement[] = [];
    const px = (v: number) => `${v}px`;
    const hf = (which: 'header' | 'footer', data: HeaderFooter, k: number) => {
      const { g, px: x, py: y } = boxes[k];
      // Avec une bordure de page, l'en-tête et le pied se placent entre la bordure et le texte, s'il y a la place.
      const b = s.border, line = b ? b.inset * 96 / 25.4 + b.width * (b.style === 'double' ? 3 : 1) * 96 / 72 : 0;
      const at = (m: number) => { const d = Math.min(12.5 * 96 / 25.4, m / 2); return !b || d > line + 9 ? d : m - line >= 18 ? Math.min(line + 12, (line + m) / 2) : Math.max(8, (line - 3) / 2); };
      const hfTop = at(g.mTop), hfBottom = at(g.mBottom);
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
      const { g, px: x, py: y } = boxes[k];
      const sheet = document.createElement('div');
      sheet.className = 'pg-sheet';
      Object.assign(sheet.style, { left: px(x), top: px(y), width: px(g.pageW), height: px(g.pageH) });
      decorateSheet(sheet, s, g);
      sheets.push(sheet);
      const first = k === 0 && s.differentFirst;
      over.push(hf('header', first ? { left: '', center: '', right: '' } : s.header, k));
      over.push(hf('footer', first ? { left: '', center: '', right: '' } : s.footer, k));
      if (notes[k]?.length) {
        const box = document.createElement('div');
        box.className = 'pg-notes';
        Object.assign(box.style, { left: px(x + g.mLeft), width: px(g.textW), bottom: px(height - y - g.pageH + g.mBottom) });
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
