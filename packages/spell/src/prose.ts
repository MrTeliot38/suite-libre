// Vérification orthographique pendant la frappe : soulignement ondulé rouge et suggestions.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { Extension, type Editor } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { h } from '@suite/ui';
import { SpellEngine, wordsOf, type Lang } from './index';

const key = new PluginKey<DecorationSet>('spell');

export class SpellChecker {
  enabled = true;
  constructor(readonly engine = new SpellEngine()) {}
  get lang(): Lang { return this.engine.lang; }
  private timer = 0;
  private editor!: Editor;

  readonly extension = Extension.create({
    name: 'spell',
    addProseMirrorPlugins: () => [new Plugin<DecorationSet>({
      key,
      state: {
        init: () => DecorationSet.empty,
        apply: (tr, set) => (tr.getMeta(key) as DecorationSet | undefined) ?? set.map(tr.mapping, tr.doc),
      },
      props: { decorations: (s) => key.getState(s) },
    })],
  });

  attach(editor: Editor): void {
    this.editor = editor;
    editor.on('update', () => this.schedule());
    const dom = editor.view.dom as HTMLElement;
    dom.setAttribute('spellcheck', 'false');
    const coarse = matchMedia('(pointer: coarse)').matches;
    dom.addEventListener('contextmenu', (e) => this.menuAt(e, e.target as HTMLElement));
    // Sur tablette et téléphone (pas de clic droit), un toucher sur un mot souligné ouvre les suggestions.
    if (coarse) dom.addEventListener('click', (e) => this.menuAt(e, e.target as HTMLElement));
    this.schedule(50);
  }

  setLang(lang: Lang): void { this.engine.lang = lang; this.schedule(0); }
  setEnabled(on: boolean): void {
    this.enabled = on;
    this.schedule(0);
  }
  schedule(delay = 400): void {
    clearTimeout(this.timer);
    this.timer = window.setTimeout(() => this.check(), delay);
  }

  private async check(): Promise<void> {
    // Mot en cours de composition (clavier à prédiction d'Android ou d'iPad) : y toucher le ferait répéter.
    if (!this.editor || this.editor.isDestroyed) return;
    if (this.editor.view.composing) { this.schedule(300); return; }
    const { state } = this.editor;
    if (!this.enabled) { this.editor.view.dispatch(state.tr.setMeta(key, DecorationSet.empty).setMeta('addToHistory', false)); return; }
    const words: { from: number; to: number; w: string }[] = [];
    state.doc.descendants((node, pos, parent) => {
      if (!node.isText || parent?.type.name === 'codeBlock') return;
      if (node.marks.some((m) => m.type.name === 'link' || m.type.name === 'code')) return;
      for (const x of wordsOf(node.text!)) words.push({ from: pos + x.from, to: pos + x.to, w: x.w });
    });
    const editor = this.editor;
    await this.engine.learn(words.map((x) => x.w));
    if (editor !== this.editor || editor.isDestroyed) return;
    if (this.editor.state.doc !== state.doc || this.editor.view.composing) { this.schedule(200); return; }
    const decos = words.filter((x) => this.engine.isBad(x.w))
      .map((x) => Decoration.inline(x.from, x.to, { class: 'spell-error', 'data-word': x.w }));
    this.editor.view.dispatch(state.tr.setMeta(key, DecorationSet.create(state.doc, decos)).setMeta('addToHistory', false));
  }

  /** F7 : sélectionne la prochaine faute et ouvre ses suggestions. */
  nextError(): boolean {
    const view = this.editor.view;
    const all = (key.getState(view.state)?.find() ?? []).sort((a, b) => a.from - b.from);
    if (!all.length) return false;
    const cur = view.state.selection.to;
    const d = all.find((x) => x.from >= cur) ?? all[0];
    this.editor.chain().focus().setTextSelection({ from: d.from, to: d.to }).scrollIntoView().run();
    requestAnimationFrame(() => {
      const n = view.domAtPos(d.from + 1).node;
      const el = (n.nodeType === 3 ? n.parentElement : n as HTMLElement)?.closest('.spell-error') as HTMLElement | null;
      if (el) this.openMenu(el, d);
    });
    return true;
  }

  private menuAt(e: Event, target: HTMLElement): void {
    const el = target.closest('.spell-error') as HTMLElement | null;
    if (!el) return;
    e.preventDefault();
    e.stopPropagation();
    const view = this.editor.view;
    const pos = view.posAtDOM(el, 0);
    const deco = key.getState(view.state)!.find(pos - 1, pos + 1).find((d) => d.from <= pos && d.to >= pos);
    if (deco) this.openMenu(el, deco);
  }

  private async openMenu(el: HTMLElement, deco: { from: number; to: number }): Promise<void> {
    const word = el.dataset.word!;
    document.querySelector('.ui-menu')?.remove();
    const r = el.getBoundingClientRect();
    const menu = h('div', { class: 'ui-menu spell-menu', role: 'menu' }, h('div', { class: 'spell-loading' }, 'Suggestions…'));
    document.body.append(menu);
    const place = () => {
      menu.style.left = `${Math.max(4, Math.min(r.left, innerWidth - menu.offsetWidth - 4))}px`;
      menu.style.top = `${r.bottom + menu.offsetHeight + 4 > innerHeight ? r.top - menu.offsetHeight - 4 : r.bottom + 4}px`;
    };
    place();
    const close = () => menu.remove();
    setTimeout(() => document.addEventListener('click', close, { once: true }));
    const suggestions = await this.engine.suggest(word);
    const replace = (s: string) => { this.editor.chain().focus().insertContentAt({ from: deco.from, to: deco.to }, s).run(); close(); };
    menu.replaceChildren(
      ...(suggestions.length ? suggestions.map((s) => h('button', { class: 'spell-sugg', onclick: () => replace(s) }, s))
        : [h('div', { class: 'spell-loading' }, $L('Aucune suggestion'))]),
      h('hr', {}),
      h('button', { onclick: () => { this.engine.ignore(word); close(); this.schedule(0); } }, $L('Ignorer tout')),
      h('button', { onclick: async () => {
        await this.engine.add(word);
        close(); this.schedule(0);
      } }, $L('Ajouter au dictionnaire')));
    place();
  }
}
