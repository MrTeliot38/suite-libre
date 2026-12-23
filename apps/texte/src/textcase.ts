// « Modifier la casse » comme dans Word : majuscules, minuscules, 1re lettre des mots, phrase, inverser.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import type { Editor } from '@tiptap/core';
import { TextSelection } from '@tiptap/pm/state';

export type CaseMode = 'sentence' | 'lower' | 'upper' | 'title' | 'toggle';
export const CASE_MODES: { mode: CaseMode; label: string }[] = [
  { mode: 'sentence', label: $L('Majuscule en début de phrase.') },
  { mode: 'lower', label: $L('minuscules') },
  { mode: 'upper', label: 'MAJUSCULES' },
  { mode: 'title', label: $L('1re Lettre Des Mots En Majuscule') },
  { mode: 'toggle', label: $L('iNVERSER lA cASSE') },
];

const up = (s: string) => s.toLocaleUpperCase('fr-FR');
const low = (s: string) => s.toLocaleLowerCase('fr-FR');
const LETTER = /\p{L}/u;

/** Transforme un texte suivant le mode ; `state` suit le début de phrase et de mot d'un morceau à l'autre. */
function transform(text: string, mode: CaseMode, state: { start: boolean; wordStart: boolean }): string {
  if (mode === 'upper') return up(text);
  if (mode === 'lower') return low(text);
  let out = '';
  for (const ch of text) {
    const isLetter = LETTER.test(ch);
    if (mode === 'toggle') out += ch === up(ch) ? low(ch) : up(ch);
    else if (mode === 'title') out += isLetter ? (state.wordStart ? up(ch) : low(ch)) : ch;
    else out += isLetter ? (state.start ? up(ch) : low(ch)) : ch;
    if (isLetter) { state.start = false; state.wordStart = false; }
    else if (/[.!?…]/.test(ch)) { state.start = true; state.wordStart = true; }
    else if (/[\s\-–—/(«"]/u.test(ch)) state.wordStart = true;
    // Les apostrophes ne coupent pas le mot pour les majuscules de titre (« L'École », pas « L'école »).
    else if (/['’]/.test(ch)) state.wordStart = true;
  }
  return out;
}

/** Sans sélection, Word agit sur le mot où se trouve le curseur. */
function wordAround(editor: Editor): { from: number; to: number } | null {
  const { $from } = editor.state.selection;
  const text = $from.parent.textContent;
  const off = $from.parentOffset;
  const isW = (c: string | undefined) => !!c && /[\p{L}\p{N}'’-]/u.test(c);
  let a = off, b = off;
  while (a > 0 && isW(text[a - 1])) a--;
  while (b < text.length && isW(text[b])) b++;
  if (a === b) return null;
  const start = $from.start();
  return { from: start + a, to: start + b };
}

export function changeCase(editor: Editor, mode: CaseMode): boolean {
  let { from, to } = editor.state.selection;
  if (from === to) {
    const w = wordAround(editor);
    if (!w) return false;
    ({ from, to } = w);
  }
  const { state } = editor;
  const tr = state.tr;
  const st = { start: true, wordStart: true };
  // La phrase commence-t-elle avant la sélection ?
  const before = state.doc.textBetween(Math.max(0, from - 200), from, '\n');
  if (mode === 'sentence') st.start = before.trim() === '' || /[.!?…\n]\s*$/.test(before);
  if (mode === 'title') st.wordStart = !/[\p{L}\p{N}]$/u.test(before);
  const pieces: { pos: number; text: string; marks: readonly import('@tiptap/pm/model').Mark[] }[] = [];
  state.doc.nodesBetween(from, to, (node, pos) => {
    if (!node.isText) {
      // Un nouveau paragraphe commence une nouvelle phrase.
      if (node.isTextblock && pos >= from) { st.wordStart = true; st.start = true; }
      return true;
    }
    const s = Math.max(from, pos), e = Math.min(to, pos + node.nodeSize);
    pieces.push({ pos: s, text: node.text!.slice(s - pos, e - pos), marks: node.marks });
    return false;
  });
  // On calcule dans l'ordre du texte, puis on remplace de la fin vers le début.
  const changes = pieces.map((p) => ({ ...p, out: transform(p.text, mode, st) }));
  for (const c of changes.reverse()) {
    if (c.out !== c.text) tr.replaceWith(c.pos, c.pos + c.text.length, state.schema.text(c.out, c.marks));
  }
  if (!tr.docChanged) return true;
  tr.setSelection(TextSelection.create(tr.doc, tr.mapping.map(from, -1), tr.mapping.map(to, 1)));
  editor.view.dispatch(tr.scrollIntoView());
  return true;
}

/** Maj+F3 : minuscules → MAJUSCULES → 1re Lettre Des Mots → minuscules… */
export function cycleCase(editor: Editor): void {
  let { from, to } = editor.state.selection;
  if (from === to) { const w = wordAround(editor); if (!w) return; ({ from, to } = w); }
  const t = editor.state.doc.textBetween(from, to, ' ');
  const mode: CaseMode = t === low(t) ? 'upper' : t === up(t) ? 'title' : 'lower';
  changeCase(editor, mode);
}
