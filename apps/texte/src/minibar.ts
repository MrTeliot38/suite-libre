// Mini-barre d'outils au-dessus du texte sélectionné, comme dans Word.
// Très utile sur iPad et téléphone : les commandes courantes sont sous le doigt.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import type { Editor } from '@tiptap/core';
import { TextSelection } from '@tiptap/pm/state';
import { h, icon, openMenu, type IconNode } from '@suite/ui';
import * as I from 'lucide';
import { CASE_MODES, changeCase } from './textcase';

export function createMiniBar(editor: Editor, scroller: HTMLElement): { hide: () => void } {
  const run = () => editor.chain().focus();
  const keep = (e: Event) => { if (!(e.target as HTMLElement).closest('input')) e.preventDefault(); };
  const updaters: (() => void)[] = [];
  const btn = (label: string, ic: IconNode, action: () => void, isActive?: () => boolean) => {
    const b = h('button', { class: 'mb-btn', title: label, 'aria-label': label, onclick: action }, icon(ic, 17));
    if (isActive) updaters.push(() => b.classList.toggle('active', isActive()));
    return b;
  };
  const color = (label: string, ic: IconNode, get: () => string, set: (c: string) => void) => {
    const bar = h('span', { class: 'rb-color-bar' });
    const input = h('input', { type: 'color', class: 'rb-color-input', 'aria-label': label, oninput: () => set(input.value) });
    updaters.push(() => { const v = get(); bar.style.background = v; if (/^#[0-9a-f]{6}$/i.test(v)) input.value = v; });
    return h('label', { class: 'mb-btn rb-color', title: label }, icon(ic, 17), bar, input);
  };
  const caseBtn: HTMLButtonElement = h('button', { class: 'mb-btn', title: $L('Modifier la casse (Maj+F3)'), 'aria-label': $L('Modifier la casse'),
    onclick: (e: Event) => { e.stopPropagation(); openMenu(caseBtn, CASE_MODES.map((m) => ({ label: m.label, action: () => changeCase(editor, m.mode) }))); } },
  icon(I.CaseSensitive, 19));
  const align = (v: 'left' | 'center' | 'right' | 'justify', label: string, ic: IconNode) =>
    btn(label, ic, () => run().setTextAlign(v).run(), () => editor.isActive({ textAlign: v }));

  const bar = h('div', { class: 'mini-bar', role: 'toolbar', 'aria-label': $L('Mise en forme rapide'), onmousedown: keep },
    btn($L('Gras (Ctrl+G)'), I.Bold, () => run().toggleBold().run(), () => editor.isActive('bold')),
    btn($L('Italique (Ctrl+I)'), I.Italic, () => run().toggleItalic().run(), () => editor.isActive('italic')),
    btn($L('Souligné (Ctrl+U)'), I.Underline, () => run().toggleUnderline().run(), () => editor.isActive('underline')),
    color($L('Couleur de police'), I.Baseline, () => editor.getAttributes('textStyle').color ?? '#c00000', (c) => run().setColor(c).run()),
    color($L('Surlignage'), I.Highlighter, () => editor.getAttributes('highlight').color ?? '#ffff00', (c) => run().setHighlight({ color: c }).run()),
    caseBtn,
    h('span', { class: 'mb-sep' }),
    align('left', $L('Aligner à gauche (Ctrl+Maj+G)'), I.AlignLeft),
    align('center', $L('Centrer (Ctrl+E)'), I.AlignCenter),
    align('right', $L('Aligner à droite (Ctrl+Maj+D)'), I.AlignRight),
    align('justify', $L('Justifier (Ctrl+J)'), I.AlignJustify),
    h('span', { class: 'mb-sep' }),
    btn($L('Puces'), I.List, () => run().toggleBulletList().run(), () => editor.isActive('bulletList')),
  );
  bar.hidden = true;
  document.body.append(bar);

  let pointerDown = false;
  const dom = editor.view.dom as HTMLElement;
  dom.addEventListener('pointerdown', () => { pointerDown = true; hide(); });
  const release = () => { if (pointerDown) { pointerDown = false; setTimeout(show, 10); } };
  document.addEventListener('pointerup', release);
  // iPad : un appui long sélectionne un mot et annule le geste (pointercancel), puis on ajuste avec les poignées
  // d'iOS sans aucun événement de pointeur. La barre apparaît donc quand la sélection ne bouge plus.
  document.addEventListener('pointercancel', release);
  const coarse = matchMedia('(pointer: coarse)').matches;
  let settle = 0;
  editor.on('selectionUpdate', () => {
    if (editor.state.selection.empty) { hide(); return; }
    if (!pointerDown && !bar.hidden) place();
    if (coarse && !pointerDown) { clearTimeout(settle); settle = window.setTimeout(() => { if (!editor.state.selection.empty && editor.isFocused) show(); }, 450); }
  });
  editor.on('transaction', () => { if (!bar.hidden) for (const u of updaters) u(); });
  editor.on('blur', ({ event }) => { if (!bar.contains((event as FocusEvent).relatedTarget as Node)) setTimeout(() => { if (!bar.matches(':focus-within')) hide(); }, 150); });
  scroller.addEventListener('scroll', () => { if (!bar.hidden) place(); }, { passive: true });
  dom.addEventListener('keydown', (e) => { if (!e.shiftKey || !e.key.startsWith('Arrow')) hide(); });

  function show(): void {
    const sel = editor.state.selection;
    if (sel.empty || !(sel instanceof TextSelection) || document.body.classList.contains('drawing')) { hide(); return; }
    bar.hidden = false;
    for (const u of updaters) u();
    place();
  }
  function place(): void {
    const { from, to } = editor.state.selection;
    const a = editor.view.coordsAtPos(from), b = editor.view.coordsAtPos(to);
    const top = Math.min(a.top, b.top), bottom = Math.max(a.bottom, b.bottom);
    const box = scroller.getBoundingClientRect();
    if (bottom < box.top || top > box.bottom) { bar.style.visibility = 'hidden'; return; }
    bar.style.visibility = '';
    const w = bar.offsetWidth, hgt = bar.offsetHeight;
    // Au doigt, iOS et Android affichent leur propre menu au-dessus de la sélection : on se place dessous.
    const touch = matchMedia('(pointer: coarse)').matches;
    let y = touch ? bottom + 12 : top - hgt - 8;
    if (y < box.top + 4) y = bottom + 12;
    if (y + hgt > box.bottom - 4) y = Math.max(box.top + 4, top - hgt - 8);
    const x = Math.max(4, Math.min((a.left + b.left) / 2 - w / 2, innerWidth - w - 4));
    bar.style.left = `${x}px`;
    bar.style.top = `${y}px`;
  }
  function hide(): void { bar.hidden = true; }
  return { hide };
}
