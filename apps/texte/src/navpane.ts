// Volet « Navigation » (Ctrl+F) comme dans Word : recherche avec résultats surlignés, et plan du document.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { Extension, type Editor } from '@tiptap/core';
import { Plugin, PluginKey, TextSelection } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { h, icon } from '@suite/ui';
import * as I from 'lucide';
import { headings } from './editor';

interface Match { from: number; to: number }
const key = new PluginKey<DecorationSet>('search');

/** Surlignage de tous les résultats ; le résultat courant est plus marqué. */
export const SearchHighlight = Extension.create({
  name: 'searchHighlight',
  addProseMirrorPlugins: () => [new Plugin<DecorationSet>({
    key,
    state: {
      init: () => DecorationSet.empty,
      apply: (tr, set) => (tr.getMeta(key) as DecorationSet | undefined) ?? set.map(tr.mapping, tr.doc),
    },
    props: { decorations: (s) => key.getState(s) },
  })],
});

const escapeRe = (s: string) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
/** Recherche dans le texte de chaque paragraphe (une expression peut couvrir plusieurs mises en forme). */
export function search(editor: Editor, query: string, opts: { matchCase: boolean; wholeWord: boolean }): Match[] {
  if (!query) return [];
  const flags = opts.matchCase ? 'gu' : 'giu';
  // Sans « Respecter la casse et les accents », « reunion » trouve aussi « réunion » (pratique au clavier tactile).
  const fold = (t: string) => (opts.matchCase ? t : [...t].map((c) => c.normalize('NFD').replace(/\p{M}/gu, '')[0] ?? c).join(''));
  const body = escapeRe(fold(query)).replace(/['’]/g, "['’]");
  const re = new RegExp(opts.wholeWord ? `(?<![\\p{L}\\p{N}_])${body}(?![\\p{L}\\p{N}_])` : body, flags);
  const out: Match[] = [];
  editor.state.doc.descendants((node, pos) => {
    if (!node.isTextblock) return true;
    // Texte du paragraphe avec, pour chaque caractère, sa position dans le document.
    let text = '';
    const map: number[] = [];
    node.forEach((child, off) => {
      if (child.isText) for (let i = 0; i < child.text!.length; i++) { text += fold(child.text![i]); map.push(pos + 1 + off + i); }
      else { text += '\ufffc'; map.push(pos + 1 + off); }
    });
    for (const m of text.matchAll(re)) {
      if (!m[0].length) continue;
      out.push({ from: map[m.index!], to: map[m.index! + m[0].length - 1] + 1 });
    }
    return false;
  });
  return out;
}

export class NavPane {
  readonly el: HTMLElement;
  private input: HTMLInputElement;
  private list: HTMLElement;
  private info: HTMLElement;
  private outline: HTMLElement;
  private matches: Match[] = [];
  private current = -1;
  private opts = { matchCase: false, wholeWord: false };
  private tab: 'results' | 'headings' = 'results';
  private timer = 0;

  constructor(private editor: Editor, private onToggle: (open: boolean) => void) {
    this.input = h('input', { class: 'ui-input nav-search', type: 'search', placeholder: $L('Rechercher dans le document'),
      'aria-label': $L('Rechercher dans le document'), enterkeyhint: 'search',
      oninput: () => { clearTimeout(this.timer); this.timer = window.setTimeout(() => this.run(), 150); },
      onkeydown: (ev: Event) => {
        const e = ev as KeyboardEvent;
        if (e.key === 'Enter') { e.preventDefault(); this.step(e.shiftKey ? -1 : 1); }
        if (e.key === 'Escape') { e.preventDefault(); this.close(); }
      } });
    const opt = (label: string, k: 'matchCase' | 'wholeWord') => {
      const c = h('input', { type: 'checkbox', onchange: () => { this.opts[k] = c.checked; this.run(); } });
      return h('label', { class: 'dlg-check' }, c, ` ${label}`);
    };
    this.info = h('div', { class: 'nav-info', 'aria-live': 'polite' });
    this.list = h('div', { class: 'nav-list', role: 'list' });
    this.outline = h('div', { class: 'nav-list', role: 'list' });
    const tabBtn = (id: 'results' | 'headings', label: string) => h('button', { class: 'nav-tab', role: 'tab', 'data-tab': id,
      onclick: () => this.showTab(id) }, label);
    this.el = h('aside', { class: 'nav-pane', 'aria-label': 'Navigation', hidden: true },
      h('div', { class: 'nav-head' }, h('strong', {}, 'Navigation'),
        h('button', { class: 'nav-icon', title: $L('Fermer (Échap)'), 'aria-label': $L('Fermer le volet'), onclick: () => this.close() }, icon(I.X, 16))),
      h('div', { class: 'nav-row' }, this.input,
        h('button', { class: 'nav-icon', title: $L('Résultat précédent (Maj+Entrée)'), 'aria-label': $L('Résultat précédent'), onclick: () => this.step(-1) }, icon(I.ChevronUp, 16)),
        h('button', { class: 'nav-icon', title: $L('Résultat suivant (Entrée)'), 'aria-label': $L('Résultat suivant'), onclick: () => this.step(1) }, icon(I.ChevronDown, 16))),
      h('div', { class: 'nav-opts' }, opt($L('Respecter la casse et les accents'), 'matchCase'), opt($L('Mot entier'), 'wholeWord')),
      h('div', { class: 'nav-tabs', role: 'tablist' }, tabBtn('results', $L('Résultats')), tabBtn('headings', $L('Titres'))),
      this.info, this.list, this.outline);
    this.showTab('results');
    let t = 0;
    editor.on('update', () => {
      if (this.el.hidden) return;
      clearTimeout(t);
      t = window.setTimeout(() => { if (this.input.value) this.run(false); this.renderOutline(); }, 300);
    });
  }

  get isOpen(): boolean { return !this.el.hidden; }

  open(query?: string): void {
    const { from, to } = this.editor.state.selection;
    const sel = query ?? (to - from < 80 ? this.editor.state.doc.textBetween(from, to, ' ') : '');
    this.el.hidden = false;
    this.onToggle(true);
    if (sel) this.input.value = sel;
    this.showTab(this.tab);
    this.run();
    this.input.focus();
    this.input.select();
  }

  close(): void {
    this.el.hidden = true;
    this.matches = [];
    this.paint();
    this.onToggle(false);
    this.editor.commands.focus();
  }

  toggle(): void { if (this.isOpen) this.close(); else this.open(); }

  private showTab(id: 'results' | 'headings'): void {
    this.tab = id;
    for (const b of this.el.querySelectorAll<HTMLElement>('.nav-tab')) b.setAttribute('aria-selected', String(b.dataset.tab === id));
    this.list.hidden = id !== 'results';
    this.info.hidden = id !== 'results';
    this.outline.hidden = id !== 'headings';
    if (id === 'headings') this.renderOutline();
  }

  private run(moveTo = true): void {
    const q = this.input.value;
    this.matches = search(this.editor, q, this.opts);
    const sel = this.editor.state.selection.from;
    this.current = this.matches.length ? Math.max(0, this.matches.findIndex((m) => m.from >= sel)) : -1;
    this.renderResults();
    this.paint();
    if (moveTo && this.current >= 0) this.scrollTo(this.current, false);
  }

  private step(dir: 1 | -1): void {
    if (!this.matches.length) { this.run(); return; }
    this.current = (this.current + dir + this.matches.length) % this.matches.length;
    this.paint();
    this.scrollTo(this.current, false);
    this.renderResults();
  }

  private scrollTo(i: number, select: boolean): void {
    const m = this.matches[i];
    const { view } = this.editor;
    if (select) {
      view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, m.from, m.to)).scrollIntoView());
      view.focus();
    } else {
      const dom = view.domAtPos(m.from).node as HTMLElement;
      (dom.nodeType === 3 ? dom.parentElement : dom)?.scrollIntoView({ block: 'center', behavior: 'smooth' });
    }
  }

  private paint(): void {
    const { state, view } = this.editor;
    const decos = this.matches.map((m, i) => Decoration.inline(m.from, m.to, { class: i === this.current ? 'search-hit current' : 'search-hit' }));
    view.dispatch(state.tr.setMeta(key, DecorationSet.create(state.doc, decos)).setMeta('addToHistory', false));
  }

  private renderResults(): void {
    const n = this.matches.length;
    this.info.textContent = !this.input.value ? $L('Tapez un mot ou une expression.')
      : n ? $L('Résultat {0} sur {1}', this.current + 1, n) : $L('Aucun résultat.');
    const doc = this.editor.state.doc;
    this.list.replaceChildren(...this.matches.slice(0, 300).map((m, i) => {
      const before = doc.textBetween(Math.max(m.from - 40, doc.resolve(m.from).start()), m.from, ' ');
      const after = doc.textBetween(m.to, Math.min(m.to + 60, doc.resolve(m.to).end()), ' ');
      return h('button', { class: `nav-item ${i === this.current ? 'active' : ''}`, role: 'listitem',
        onclick: () => { this.current = i; this.paint(); this.renderResults(); this.scrollTo(i, true); } },
      before.length >= 40 ? '…' + before.slice(-38) : before, h('mark', {}, doc.textBetween(m.from, m.to, ' ')), after);
    }));
    this.list.querySelector('.active')?.scrollIntoView({ block: 'nearest' });
  }

  private renderOutline(): void {
    const hs = headings(this.editor);
    this.outline.replaceChildren(...(hs.length ? hs.map((x) => h('button', { class: `nav-item lvl${x.level}`, role: 'listitem',
      onclick: () => {
        const { view } = this.editor;
        view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, x.pos + 1)).scrollIntoView());
        (view.nodeDOM(x.pos) as HTMLElement | null)?.scrollIntoView({ block: 'start', behavior: 'smooth' });
        view.focus();
      } }, x.text || $L('(titre vide)')))
      : [h('p', { class: 'nav-info' }, $L('Aucun titre. Appliquez les styles « Titre 1 », « Titre 2 »… pour construire le plan du document.'))]));
  }
}
