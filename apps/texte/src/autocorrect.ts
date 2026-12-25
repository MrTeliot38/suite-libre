// Correction automatique pendant la frappe : guillemets, espaces insécables, majuscules, remplacements.
// Retour arrière (ou Ctrl+Z) juste après une correction rend ce qui avait été tapé.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { h, openDialog } from '@suite/ui';
import { Extension } from '@tiptap/core';
import { Plugin, PluginKey, type EditorState, type Transaction } from '@tiptap/pm/state';
import type { EditorView } from '@tiptap/pm/view';

export interface AutoOptions { on: boolean; quotes: boolean; spaces: boolean; sentence: boolean; twoCaps: boolean; replace: boolean; pairs: [string, string][] }
const PAIRS: Record<'fr' | 'en', [string, string][]> = {
  fr: [['(c)', '©'], ['(r)', '®'], ['(tm)', '™'], ['...', '…'], ['-->', '→'], ['<--', '←'], ['==>', '⇒'], ['1/2', '½'], ['1/4', '¼'], ['3/4', '¾'],
    ['aprés', 'après'], ['trés', 'très'], ['auprés', 'auprès'], ['celà', 'cela'], ['çà', 'ça'], ['language', 'langage'], ['parmis', 'parmi'], ['malgrés', 'malgré'], ['biensur', 'bien sûr'], ['etre', 'être'], ['meme', 'même'],
    ['deja', 'déjà'], ['voila', 'voilà'], ['tres', 'très'], ['apres', 'après'], ['peutêtre', 'peut-être'], ['aujourdhui', 'aujourd’hui'], ['quelquechose', 'quelque chose'], ['doù', 'd’où'], ['ect', 'etc.'], ['oeuvre', 'œuvre'], ['soeur', 'sœur'], ['coeur', 'cœur'], ['voeux', 'vœux'], ['oeil', 'œil']],
  en: [['(c)', '©'], ['(r)', '®'], ['(tm)', '™'], ['...', '…'], ['-->', '→'], ['<--', '←'], ['==>', '⇒'], ['1/2', '½'], ['1/4', '¼'], ['3/4', '¾'],
    ['teh', 'the'], ['adn', 'and'], ['recieve', 'receive'], ['seperate', 'separate'], ['definately', 'definitely'], ['occured', 'occurred'], ['untill', 'until'], ['wich', 'which'], ['alot', 'a lot'], ['dont', 'don’t'], ['cant', 'can’t'], ['im', 'I’m'], ['i', 'I']],
};
const KEY = 'texte.autocorrect';
export function autoOptions(): AutoOptions {
  const d: AutoOptions = { on: true, quotes: true, spaces: true, sentence: true, twoCaps: true, replace: true, pairs: [] };
  try { return { ...d, ...JSON.parse(localStorage.getItem(KEY) ?? '{}') }; } catch { return d; }
}
let opts = autoOptions();
const ABBREV = /(?:^|\s)(?:etc|ex|cf|p|pp|art|al|M|MM|Mme|Mlle|Dr|St|n°|tél|vs|env|fig|chap|vol|réf|éd|c\.-à-d|e\.g|i\.e|Mr|Mrs|Ms|No)\.$/;
const OPENS = /[\s\u00a0\u202f([{«“‘—–/-]$/;
const NB = '\u00a0', NNB = '\u202f';

export interface Fix { /** Caractères retirés avant le curseur. */ del: number; /** Texte mis à leur place (caractère tapé compris). */ ins: string }
/** Corrections déclenchées par un caractère, d'après le texte qui précède le curseur dans le paragraphe. */
export function autocorrect(before: string, ch: string, lang: 'fr' | 'en', o: AutoOptions, startsBlock = true): Fix | null {
  if (!o.on) return null;
  if (o.quotes && ch === '"') {
    const open = !before || OPENS.test(before);
    return { del: 0, ins: lang === 'fr' ? (open ? `«${NB}` : /[\s\u00a0]$/.test(before) ? '»' : `${NB}»`) : open ? '“' : '”' };
  }
  if (o.quotes && ch === "'") return { del: 0, ins: !before || OPENS.test(before) ? '‘' : '’' };
  // Espace insécable devant : ; ! ? en français (pas dans une heure, une adresse ou une suite de signes).
  if (o.spaces && lang === 'fr' && /^[;:!?]$/.test(ch)) {
    if (/ $/.test(before) && /\S $/.test(before)) return { del: 1, ins: (ch === ':' ? NB : NNB) + ch };
    if (/[\p{L}\d)»%]$/u.test(before) && ch !== ':' && !/\S*[/@&=]\S*$|https?\S*$|www\S*$/.test(before)) return { del: 0, ins: NNB + ch };
  }
  if (o.replace && before.endsWith('..') && ch === '.' && !before.endsWith('...')) return { del: 2, ins: '…' };
  if (!/^[\s.,;:!?)»”]$/.test(ch) && ch !== '\n') return null;
  // Fin d'un mot : remplacements, puis majuscules.
  const word = /\S+$/.exec(before)?.[0] ?? '';
  if (!word) return null;
  const end = ch === '\n' ? '' : ch;
  const bare = word.replace(/^[(«“"'’\u00a0]+/, '');
  if (o.replace) {
    const all = [...o.pairs, ...PAIRS[lang]];
    for (const w of [word, bare]) {
      const hit = all.find(([a]) => a === w) ?? all.find(([a]) => a.toLowerCase() === w.toLowerCase() && /^\p{Lu}/u.test(w) && w.slice(1) === w.slice(1).toLowerCase());
      if (hit && w) { const up = /^\p{Lu}/u.test(w) && hit[0] !== w; return { del: w.length, ins: (up ? hit[1][0].toUpperCase() + hit[1].slice(1) : hit[1]) + end }; }
    }
  }
  if (/[@/\\_\d.]|www/.test(bare)) return null;
  if (o.twoCaps && (/^\p{Lu}{2}\p{Ll}{2,}$/u.test(bare) || /^(?:LEs|DEs|CEs|SEs|MEs|TEs|UNe|LUi|QUe|QUi|PAr|SUr|NOn|OUi|THe|ANd|FOr)$/.test(bare))) return { del: bare.length, ins: bare[0] + bare.slice(1).toLowerCase() + end };
  if (o.sentence && /^\p{Ll}+$/u.test(bare) && word === bare) {
    const prev = before.slice(0, -word.length).replace(/[\s\u00a0\u202f]+$/, '');
    if ((prev ? /[.!?…]$/.test(prev) && !ABBREV.test(prev) : startsBlock) && !/\.\.\.$/.test(prev)) return { del: bare.length, ins: bare[0].toUpperCase() + bare.slice(1) + end };
  }
  return null;
}

interface Undo { from: number; to: number; typed: string }
const key = new PluginKey<Undo | null>('autocorrect');
export const AutoCorrect = Extension.create<{ lang: () => 'fr' | 'en' }>({
  name: 'autocorrect',
  addOptions: () => ({ lang: () => 'fr' }),
  addProseMirrorPlugins() {
    const { lang } = this.options;
    const context = (s: EditorState): string | null => {
      const { $from, empty } = s.selection;
      if (!empty || !$from.parent.isTextblock || $from.parent.type.spec.code || $from.marks().some((m) => m.type.name === 'code')) return null;
      return $from.parent.textBetween(0, $from.parentOffset, undefined, '\ufffc');
    };
    const apply = (view: EditorView, ch: string): boolean => {
      // Pendant la composition d'un mot (claviers à prédiction), on ne touche à rien.
      if (view.composing || !opts.on) return false;
      const s = view.state, before = context(s);
      if (before === null) return false;
      const { $from } = s.selection, fix = autocorrect(before, ch, lang(), opts, $from.depth === 1 && $from.parent.type.name === 'paragraph');
      if (!fix || before.slice(-fix.del || undefined).includes('\ufffc') && fix.del) return false;
      const from = $from.pos - fix.del, typed = before.slice(before.length - fix.del) + (ch === '\n' ? '' : ch);
      const node = s.schema.text(fix.ins, s.storedMarks ?? $from.marks());
      const tr: Transaction = s.tr.replaceWith(from, $from.pos, node);
      tr.setMeta(key, { from, to: from + fix.ins.length, typed } satisfies Undo).scrollIntoView();
      view.dispatch(tr);
      return ch !== '\n';
    };
    return [new Plugin<Undo | null>({
      key,
      state: { init: () => null, apply: (tr, v) => (tr.getMeta(key) as Undo | undefined) ?? (tr.docChanged || tr.selectionSet ? null : v) },
      props: {
        handleTextInput: (view, _f, _t, text) => (text.length === 1 ? apply(view, text) : false),
        handleKeyDown: (view, e) => {
          if (e.key === 'Enter' && !e.ctrlKey && !e.metaKey && !e.altKey) { apply(view, '\n'); return false; }
          const u = e.key === 'Backspace' ? key.getState(view.state) : null;
          if (!u) return false;
          view.dispatch(view.state.tr.insertText(u.typed, u.from, u.to));
          return true;
        },
      },
    })];
  },
});

export function autocorrectDialog(): void {
  const o = autoOptions();
  const check = (k: 'on' | 'quotes' | 'spaces' | 'sentence' | 'twoCaps' | 'replace', label: string) => { const c = h('input', { type: 'checkbox', checked: o[k], onchange: () => { o[k] = c.checked; } }); return h('label', { class: 'dlg-check' }, c, ` ${label}`); };
  const list = h('div', { class: 'ac-list' });
  const from = h('input', { class: 'ui-input', placeholder: $L('Remplacer'), 'aria-label': $L('Remplacer') }), to = h('input', { class: 'ui-input', placeholder: $L('Par'), 'aria-label': $L('Par') });
  const paint = () => list.replaceChildren(...o.pairs.map((p, i) => h('div', { class: 'ac-row' }, h('span', {}, p[0]), h('span', {}, `→ ${p[1]}`),
    h('button', { class: 'ui-button', type: 'button', onclick: () => { o.pairs.splice(i, 1); paint(); } }, $L('Supprimer')))));
  const add = () => { const a = from.value.trim(), b = to.value; if (!a || !b || /\s/.test(a)) return; o.pairs = [[a, b], ...o.pairs.filter((p) => p[0] !== a)]; from.value = to.value = ''; paint(); from.focus(); };
  to.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); add(); } });
  paint();
  openDialog($L('Correction automatique'), h('div', {},
    check('on', $L('Corriger pendant la frappe')),
    h('div', { class: 'ac-group' }, check('quotes', $L('Guillemets français « » et apostrophes courbes')), check('spaces', $L('Espace insécable devant : ; ! ? (en français)')),
      check('sentence', $L('Majuscule en début de phrase')), check('twoCaps', $L('Deux majuscules au début d’un mot (LEs → Les)')), check('replace', $L('Remplacer les fautes courantes et les signes : (c) → ©, --> → →, 1/2 → ½'))),
    h('div', { class: 'sig-new' }, $L('Vos remplacements')),
    h('div', { class: 'ac-row' }, from, to, h('button', { class: 'ui-button', type: 'button', onclick: add }, $L('Ajouter'))), list,
    h('p', { class: 'dlg-info' }, $L('Exemple : « snc » → « secrétaire nationale ». La touche Retour arrière annule la dernière correction.'))), [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => { add(); opts = o; localStorage.setItem(KEY, JSON.stringify(o)); } },
  ]);
}
