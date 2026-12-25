// Correcteur orthographique commun : dictionnaires, mots ignorés, vérification pas à pas (F7).
// SPDX-License-Identifier: MPL-2.0
import { $L, lang as uiLang, type UiLang } from '@suite/ui/i18n';
import { store } from '@suite/platform';
import { h, openDialog, toast } from '@suite/ui';

export type Lang = UiLang;
const WORD = /[\p{L}][\p{L}\p{M}'’-]*[\p{L}]|[\p{L}]/gu;
export const normWord = (w: string) => w.replace(/’/g, "'").replace(/^['-]+|['-]+$/g, '');
/** Mots à vérifier dans un texte : ni sigles en capitales (CGT, CFDT…), ni mots d'une lettre. */
export function wordsOf(text: string): { from: number; to: number; w: string }[] {
  const out: { from: number; to: number; w: string }[] = [];
  for (const m of text.matchAll(WORD)) {
    const w = normWord(m[0]);
    if (w.length < 2 || (w === w.toUpperCase() && w.length <= 6)) continue;
    // Adresse, courriel, nom de fichier : on n'y cherche pas de fautes.
    const around = /\S*$/.exec(text.slice(Math.max(0, m.index! - 80), m.index))![0] + m[0] + /^\S*/.exec(text.slice(m.index! + m[0].length, m.index! + m[0].length + 80))![0];
    if (/[@\\_]|:\/\/|www\.|\d|\w\.\w{2,}/.test(around)) continue;
    out.push({ from: m.index!, to: m.index! + m[0].length, w });
  }
  return out;
}

type Reply = { bad?: string[]; suggestions?: string[] };
let worker: Worker | null = null;
let seq = 0;
const pending = new Map<number, (v: Reply) => void>();
function call(msg: Record<string, unknown>): Promise<Reply> {
  worker ??= new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' });
  worker.onmessage = (e) => { pending.get(e.data.id)?.(e.data); pending.delete(e.data.id); };
  const id = ++seq;
  return new Promise((resolve) => { pending.set(id, resolve); worker!.postMessage({ ...msg, id }); });
}

export class SpellEngine {
  lang: Lang = uiLang;
  private cache = new Map<string, boolean>(); // `${lang}:${mot}` → correct ?
  private ignored = new Set<string>();
  private custom: string[] = [];
  private ready: Promise<void> | undefined;

  /** Dictionnaire personnel, commun aux applications de l'appareil. */
  private init(): Promise<void> {
    return (this.ready ??= (async () => {
      this.custom = (await store.get<string[]>('spell.custom')) ?? [];
      if (this.custom.length) for (const lang of ['fr', 'en'] as const) void call({ type: 'add', lang, words: this.custom });
    })());
  }
  /** Prépare le verdict de ces mots ; `isBad` répond ensuite sans attendre. */
  async learn(words: string[]): Promise<void> {
    await this.init();
    const lang = this.lang, unknown = [...new Set(words.filter((w) => !this.cache.has(`${lang}:${w}`)))];
    if (!unknown.length) return;
    const bad = new Set((await call({ type: 'check', lang, words: unknown })).bad);
    for (const w of unknown) this.cache.set(`${lang}:${w}`, !bad.has(w));
  }
  isBad(w: string): boolean { return this.cache.get(`${this.lang}:${w}`) === false && !this.ignored.has(w) && !this.custom.includes(w); }
  async suggest(word: string): Promise<string[]> { return (await call({ type: 'suggest', lang: this.lang, word })).suggestions ?? []; }
  ignore(w: string): void { this.ignored.add(w); }
  async add(word: string): Promise<void> {
    this.custom.push(word);
    await store.set('spell.custom', this.custom);
    for (const lang of ['fr', 'en'] as const) void call({ type: 'add', lang, word });
  }
}

/** Un morceau de texte à vérifier (une cellule, un paragraphe de diapositive…). */
export interface SpellUnit { text: string; where: string; show(): void; replace(from: number, to: number, by: string): void }

/** Vérification pas à pas, comme F7 dans Excel et PowerPoint. `units` est relu après chaque correction. */
export async function spellDialog(engine: SpellEngine, units: () => SpellUnit[], onLang: (l: Lang) => void): Promise<void> {
  let at = 0, offset = 0, fixed = 0;
  const always = new Map<string, string>();
  const find = async (): Promise<{ unit: SpellUnit; from: number; to: number; w: string } | null> => {
    const list = units();
    await engine.learn(list.slice(at).flatMap((u) => wordsOf(u.text).map((x) => x.w)));
    for (; at < list.length; at++, offset = 0) {
      const hit = wordsOf(list[at].text).find((x) => x.from >= offset && engine.isBad(x.w));
      if (!hit) continue;
      const by = always.get(hit.w);
      if (by === undefined) return { unit: list[at], ...hit };
      list[at].replace(hit.from, hit.to, by); fixed++;
      return find();
    }
    return null;
  };
  const end = () => toast(fixed ? $L('Vérification terminée : {0} mot(s) corrigé(s).', fixed) : $L('Aucune faute d’orthographe détectée.'), 4000);
  let hit = await find();
  if (!hit) { end(); return; }
  const where = h('p', { class: 'spell-where' }), context = h('p', { class: 'spell-context' });
  const input = h('input', { class: 'ui-input' }) as HTMLInputElement, list = h('div', { class: 'spell-list' });
  const langSel = h('select', { class: 'ui-input' }, h('option', { value: 'fr' }, 'Français'), h('option', { value: 'en' }, 'English')) as HTMLSelectElement;
  langSel.value = engine.lang;
  const show = async () => {
    const x = hit!;
    x.unit.show();
    where.textContent = x.unit.where;
    const a = Math.max(0, x.from - 60);
    context.replaceChildren(a ? '…' : '', x.unit.text.slice(a, x.from), h('mark', {}, x.unit.text.slice(x.from, x.to)), x.unit.text.slice(x.to, x.to + 60), x.to + 60 < x.unit.text.length ? '…' : '');
    input.value = x.w;
    list.replaceChildren(h('div', { class: 'spell-loading' }, 'Suggestions…'));
    const s = await engine.suggest(x.w);
    if (hit !== x) return;
    if (s.length) input.value = s[0];
    list.replaceChildren(...(s.length ? s.map((t) => h('button', { class: 'ui-button', onclick: () => { input.value = t; void change(); } }, t)) : [h('div', { class: 'spell-loading' }, $L('Aucune suggestion'))]));
  };
  const next = async () => { hit = await find(); if (hit) await show(); else { close(); end(); } };
  const change = async () => { const x = hit!; x.unit.replace(x.from, x.to, input.value); fixed++; offset = x.from + input.value.length; await next(); };
  const action = (label: string, fn: () => void | Promise<void>, primary = false) => h('button', { class: `ui-button ${primary ? 'primary' : ''}`, onclick: async () => { await fn(); } }, label);
  langSel.onchange = () => { engine.lang = langSel.value as Lang; onLang(engine.lang); at = 0; offset = 0; void next(); };
  input.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); void change(); } });
  const close = openDialog($L('Orthographe'), h('div', { class: 'spell-dialog' }, where, context,
    h('label', { class: 'ui-field' }, $L('Remplacer par'), input), list,
    h('div', { class: 'spell-actions' },
      action($L('Remplacer'), change, true),
      action($L('Remplacer partout'), () => { always.set(hit!.w, input.value); return next(); }),
      action($L('Ignorer'), () => { offset = hit!.to; return next(); }),
      action($L('Ignorer tout'), () => { engine.ignore(hit!.w); return next(); }),
      action($L('Ajouter au dictionnaire'), async () => { await engine.add(hit!.w); await next(); })),
    h('label', { class: 'ui-field' }, $L('Langue'), langSel)));
  await show();
}
