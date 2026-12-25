// Vérification orthographique pendant la frappe : soulignement ondulé rouge et suggestions.
// SPDX-License-Identifier: MPL-2.0
import { $L, lang as uiLang, type UiLang } from '@suite/ui/i18n';
import { Extension, type Editor } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import { store } from '@suite/platform';
import { h } from '@suite/ui';

export type Lang = UiLang;
const key = new PluginKey<DecorationSet>('spell');
const WORD = /[\p{L}][\p{L}\p{M}'’-]*[\p{L}]|[\p{L}]/gu;

let worker: Worker | null = null;
let seq = 0;
const pending = new Map<number, (v: { bad?: string[]; suggestions?: string[] }) => void>();
function call(msg: Record<string, unknown>): Promise<{ bad?: string[]; suggestions?: string[] }> {
  worker ??= new Worker(new URL('./spell.worker.ts', import.meta.url), { type: 'module' });
  worker.onmessage = (e) => { pending.get(e.data.id)?.(e.data); pending.delete(e.data.id); };
  const id = ++seq;
  return new Promise((resolve) => { pending.set(id, resolve); worker!.postMessage({ ...msg, id }); });
}
const norm = (w: string) => w.replace(/’/g, "'").replace(/^['-]+|['-]+$/g, '');

export class SpellChecker {
  enabled = true;
  lang: Lang = uiLang;
  private cache = new Map<string, boolean>(); // `${lang}:${mot}` → correct ?
  private ignored = new Set<string>();
  private custom: string[] = [];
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

  async attach(editor: Editor): Promise<void> {
    this.editor = editor;
    this.custom = (await store.get<string[]>('spell.custom')) ?? [];
    editor.on('update', () => this.schedule());
    const dom = editor.view.dom as HTMLElement;
    dom.setAttribute('spellcheck', 'false');
    const coarse = matchMedia('(pointer: coarse)').matches;
    dom.addEventListener('contextmenu', (e) => this.menuAt(e, e.target as HTMLElement));
    // Sur tablette et téléphone (pas de clic droit), un toucher sur un mot souligné ouvre les suggestions.
    if (coarse) dom.addEventListener('click', (e) => this.menuAt(e, e.target as HTMLElement));
    if (this.custom.length) for (const lang of ['fr', 'en'] as const) call({ type: 'add', lang, words: this.custom });
    this.schedule(50);
  }

  setLang(lang: Lang): void { this.lang = lang; this.schedule(0); }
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
    if (this.editor.view.composing) { this.schedule(300); return; }
    const { state } = this.editor;
    if (!this.enabled) { this.editor.view.dispatch(state.tr.setMeta(key, DecorationSet.empty).setMeta('addToHistory', false)); return; }
    const words: { from: number; to: number; w: string }[] = [];
    state.doc.descendants((node, pos, parent) => {
      if (!node.isText || parent?.type.name === 'codeBlock') return;
      if (node.marks.some((m) => m.type.name === 'link' || m.type.name === 'code')) return;
      for (const m of node.text!.matchAll(WORD)) {
        const w = norm(m[0]);
        // On ignore les sigles en capitales (CGT, CFDT…) et les mots d'une lettre.
        if (w.length < 2 || (w === w.toUpperCase() && w.length <= 6)) continue;
        words.push({ from: pos + m.index!, to: pos + m.index! + m[0].length, w });
      }
    });
    const lang = this.lang;
    const unknown = [...new Set(words.map((x) => x.w).filter((w) => !this.cache.has(`${lang}:${w}`)))];
    if (unknown.length) {
      const { bad = [] } = await call({ type: 'check', lang, words: unknown });
      const badSet = new Set(bad);
      for (const w of unknown) this.cache.set(`${lang}:${w}`, !badSet.has(w));
    }
    if (this.editor.state.doc !== state.doc || this.editor.view.composing) { this.schedule(200); return; }
    const decos = words.filter((x) => this.cache.get(`${lang}:${x.w}`) === false && !this.ignored.has(x.w) && !this.custom.includes(x.w))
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
    const { suggestions = [] } = await call({ type: 'suggest', lang: this.lang, word });
    const replace = (s: string) => { this.editor.chain().focus().insertContentAt({ from: deco.from, to: deco.to }, s).run(); close(); };
    menu.replaceChildren(
      ...(suggestions.length ? suggestions.map((s) => h('button', { class: 'spell-sugg', onclick: () => replace(s) }, s))
        : [h('div', { class: 'spell-loading' }, $L('Aucune suggestion'))]),
      h('hr', {}),
      h('button', { onclick: () => { this.ignored.add(word); close(); this.schedule(0); } }, $L('Ignorer tout')),
      h('button', { onclick: async () => {
        this.custom.push(word);
        await store.set('spell.custom', this.custom);
        await call({ type: 'add', lang: this.lang, word });
        close(); this.schedule(0);
      } }, $L('Ajouter au dictionnaire')));
    place();
  }
}
