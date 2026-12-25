// Raccourcis clavier de Word (version française), avec les équivalents anglais quand ils ne se contredisent pas.
// Ctrl sous Windows et Android, ⌘ (Cmd) sur iPad et Mac.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import type { Editor } from '@tiptap/core';
import { h, openDialog } from '@suite/ui';
import { cycleCase, changeCase } from './textcase';
import { formatPainter } from './editor';

export interface ShortcutContext {
  editor: Editor;
  newDoc: () => void; closeDoc: () => void; nextDoc: (step: number) => void; open: () => void; save: () => void; saveAs: () => void; print: () => void;
  find: () => void; replace: () => void; link: () => void; footnote: () => void; endnote: () => void; equation: () => void;
  stepSize: (dir: 1 | -1) => void; stepPoint: (dir: 1 | -1) => void;
  spelling: () => void; toggleRibbon: () => void; commandSearch: () => void; fontBox: () => void;
  closePanes: () => boolean;
  comment: () => void; toggleTrack: () => void;
}

interface Shortcut {
  keys: string;
  label: string;
  group: string;
  /** Teste la touche ; `mod` = Ctrl ou ⌘. */
  match: (e: KeyboardEvent, mod: boolean) => boolean;
  run: (c: ShortcutContext, e: KeyboardEvent) => void;
  /** Déjà géré par l'éditeur ou le système : seulement affiché dans l'aide. */
  native?: boolean;
}

const k = (e: KeyboardEvent) => e.key.toLowerCase();
// Ctrl+Alt sous Windows = AltGr : on ne vole jamais un caractère tapé avec AltGr (@, #, €, {…).
const altGr = (e: KeyboardEvent) => e.getModifierState?.('AltGraph') || (e.ctrlKey && e.altKey && e.key.length === 1 && !/[\w&é"'(§è!çà]/i.test(e.key));
const plain = (e: KeyboardEvent, mod: boolean, key: string) => mod && !e.shiftKey && !e.altKey && k(e) === key;
const shift = (e: KeyboardEvent, mod: boolean, key: string) => mod && e.shiftKey && !e.altKey && k(e) === key;
const digit = (e: KeyboardEvent, n: number) => e.code === `Digit${n}` || e.code === `Numpad${n}`;
const run = (c: ShortcutContext) => c.editor.chain().focus();

export const SHORTCUTS: Shortcut[] = [
  // Fichier
  { group: $L('Fichier'), keys: 'Ctrl+N', label: $L('Nouveau document'), match: (e, m) => plain(e, m, 'n'), run: (c) => c.newDoc() },
  { group: $L('Fichier'), keys: 'Ctrl+W', label: $L('Fermer le document'), match: (e, m) => plain(e, m, 'w') || (m && !e.shiftKey && e.key === 'F4'), run: (c) => c.closeDoc() },
  { group: $L('Fichier'), keys: 'Ctrl+Tab', label: $L('Document suivant (Ctrl+Maj+Tab : précédent)'), match: (e, m) => m && !e.altKey && e.key === 'Tab', run: (c, e) => c.nextDoc(e.shiftKey ? -1 : 1) },
  { group: $L('Fichier'), keys: 'Ctrl+O', label: $L('Ouvrir'), match: (e, m) => plain(e, m, 'o') || (m && e.key === 'F12'), run: (c) => c.open() },
  { group: $L('Fichier'), keys: 'Ctrl+S', label: $L('Enregistrer'), match: (e, m) => plain(e, m, 's') || (e.shiftKey && !m && e.key === 'F12'), run: (c) => c.save() },
  { group: $L('Fichier'), keys: 'F12', label: $L('Enregistrer sous'), match: (e, m) => (!m && !e.shiftKey && e.key === 'F12') || shift(e, m, 's'), run: (c) => c.saveAs() },
  { group: $L('Fichier'), keys: 'Ctrl+P', label: $L('Imprimer / PDF'), match: (e, m) => plain(e, m, 'p') || (m && e.key === 'F2'), run: (c) => c.print() },
  // Édition
  { group: $L('Édition'), keys: 'Ctrl+Z', label: $L('Annuler'), match: () => false, run: () => {}, native: true },
  { group: $L('Édition'), keys: 'Ctrl+Y', label: $L('Rétablir'), match: () => false, run: () => {}, native: true },
  { group: $L('Édition'), keys: 'Ctrl+A', label: $L('Tout sélectionner'), match: () => false, run: () => {}, native: true },
  { group: $L('Édition'), keys: 'Ctrl+X / C / V', label: $L('Couper / Copier / Coller'), match: () => false, run: () => {}, native: true },
  { group: $L('Édition'), keys: 'Ctrl+F', label: $L('Rechercher (volet Navigation)'), match: (e, m) => plain(e, m, 'f'), run: (c) => c.find() },
  { group: $L('Édition'), keys: 'Ctrl+H', label: $L('Remplacer'), match: (e, m) => plain(e, m, 'h'), run: (c) => c.replace() },
  { group: $L('Édition'), keys: 'Alt+Q', label: $L('Rechercher une commande'), match: (e, m) => !m && e.altKey && !e.shiftKey && k(e) === 'q', run: (c) => c.commandSearch() },
  { group: $L('Édition'), keys: $L('Ctrl+Maj+C'), label: $L('Copier la mise en forme'), match: (e, m) => shift(e, m, 'c'), run: (c) => formatPainter.copy(c.editor, false) },
  { group: $L('Édition'), keys: $L('Ctrl+Maj+V'), label: $L('Coller la mise en forme'), match: (e, m) => shift(e, m, 'v'), run: (c) => formatPainter.apply(c.editor) },
  { group: $L('Révision'), keys: $L('Ctrl+Maj+E'), label: $L('Suivi des modifications'), match: (e, m) => shift(e, m, 'e'), run: (c) => c.toggleTrack() },
  { group: $L('Révision'), keys: 'Ctrl+Alt+M', label: $L('Nouveau commentaire'), match: (e, m) => m && e.altKey && e.code === 'KeyM' && !e.getModifierState?.('AltGraph'), run: (c) => c.comment() },
  // Caractères
  { group: $L('Caractères'), keys: $L('Ctrl+G ou Ctrl+B'), label: $L('Gras'), match: (e, m) => plain(e, m, 'g') || plain(e, m, 'b'), run: (c) => run(c).toggleBold().run() },
  { group: $L('Caractères'), keys: 'Ctrl+I', label: $L('Italique'), match: (e, m) => plain(e, m, 'i'), run: (c) => run(c).toggleItalic().run() },
  { group: $L('Caractères'), keys: 'Ctrl+U', label: $L('Souligné'), match: (e, m) => plain(e, m, 'u'), run: (c) => run(c).toggleUnderline().run() },
  { group: $L('Caractères'), keys: 'Ctrl+=', label: $L('Indice'), match: (e, m) => m && !e.altKey && e.key === '=', run: (c) => run(c).toggleSubscript().run() },
  { group: $L('Caractères'), keys: $L('Ctrl+Maj+='), label: $L('Exposant'), match: (e, m) => m && !e.altKey && e.key === '+', run: (c) => run(c).toggleSuperscript().run() },
  { group: $L('Caractères'), keys: $L('Ctrl+Maj+>'), label: $L('Augmenter la taille de police'), match: (e, m) => m && e.key === '>', run: (c) => c.stepSize(1) },
  { group: $L('Caractères'), keys: 'Ctrl+<', label: $L('Réduire la taille de police'), match: (e, m) => m && e.key === '<', run: (c) => c.stepSize(-1) },
  { group: $L('Caractères'), keys: 'Ctrl+] / Ctrl+[', label: $L('Taille +1 / −1 point'), match: (e, m) => m && !altGr(e) && (e.key === ']' || e.key === '['), run: (c, e) => c.stepPoint(e.key === ']' ? 1 : -1) },
  { group: $L('Caractères'), keys: $L('Ctrl+Espace'), label: $L('Supprimer la mise en forme des caractères'), match: (e, m) => m && !e.shiftKey && e.code === 'Space', run: (c) => run(c).unsetAllMarks().run() },
  { group: $L('Caractères'), keys: 'Ctrl+D', label: $L('Police'), match: (e, m) => plain(e, m, 'd'), run: (c) => c.fontBox() },
  { group: $L('Caractères'), keys: $L('Maj+F3'), label: $L('Modifier la casse (minuscules, MAJUSCULES, 1re lettre)'), match: (e, m) => !m && e.shiftKey && e.key === 'F3', run: (c) => cycleCase(c.editor) },
  { group: $L('Caractères'), keys: $L('Ctrl+Maj+A'), label: $L('Tout en majuscules'), match: (e, m) => shift(e, m, 'a'), run: (c) => changeCase(c.editor, 'upper') },
  // Paragraphes
  { group: $L('Paragraphes'), keys: $L('Ctrl+Maj+G ou Ctrl+L'), label: $L('Aligner à gauche'), match: (e, m) => shift(e, m, 'g') || plain(e, m, 'l'), run: (c) => run(c).setTextAlign('left').run() },
  { group: $L('Paragraphes'), keys: 'Ctrl+E', label: $L('Centrer'), match: (e, m) => plain(e, m, 'e'), run: (c) => run(c).setTextAlign('center').run() },
  { group: $L('Paragraphes'), keys: $L('Ctrl+Maj+D ou Ctrl+R'), label: $L('Aligner à droite'), match: (e, m) => shift(e, m, 'd') || plain(e, m, 'r'), run: (c) => run(c).setTextAlign('right').run() },
  { group: $L('Paragraphes'), keys: 'Ctrl+J', label: $L('Justifier'), match: (e, m) => plain(e, m, 'j'), run: (c) => run(c).setTextAlign('justify').run() },
  { group: $L('Paragraphes'), keys: 'Ctrl+1', label: $L('Interligne simple'), match: (e, m) => m && !e.altKey && !e.shiftKey && digit(e, 1), run: (c) => run(c).setLineSpacing('1.0').run() },
  { group: $L('Paragraphes'), keys: 'Ctrl+5', label: $L('Interligne 1,5'), match: (e, m) => m && !e.altKey && !e.shiftKey && digit(e, 5), run: (c) => run(c).setLineSpacing('1.5').run() },
  { group: $L('Paragraphes'), keys: 'Ctrl+2', label: $L('Interligne double'), match: (e, m) => m && !e.altKey && !e.shiftKey && digit(e, 2), run: (c) => run(c).setLineSpacing('2.0').run() },
  { group: $L('Paragraphes'), keys: 'Ctrl+M', label: $L('Augmenter le retrait'), match: (e, m) => plain(e, m, 'm'), run: (c) => run(c).changeIndent(1).run() },
  { group: $L('Paragraphes'), keys: $L('Ctrl+Maj+M'), label: $L('Diminuer le retrait'), match: (e, m) => shift(e, m, 'm'), run: (c) => run(c).changeIndent(-1).run() },
  { group: $L('Paragraphes'), keys: 'Ctrl+Q', label: $L('Supprimer la mise en forme du paragraphe'),
    match: (e, m) => plain(e, m, 'q'), run: (c) => run(c).resetParagraph().run() },
  { group: $L('Paragraphes'), keys: 'Ctrl+T', label: $L('Retrait négatif (suspendu)'), match: (e, m) => plain(e, m, 't'), run: (c) => run(c).changeHanging(1).run() },
  { group: $L('Paragraphes'), keys: $L('Ctrl+Maj+T'), label: $L('Réduire le retrait négatif'), match: (e, m) => shift(e, m, 't'), run: (c) => run(c).changeHanging(-1).run() },
  { group: $L('Paragraphes'), keys: 'Tab', label: $L('Tabulation (alignée sur les taquets de la règle)'), match: () => false, run: () => {}, native: true },
  { group: $L('Paragraphes'), keys: $L('Ctrl+Maj+L'), label: $L('Liste à puces'), match: (e, m) => shift(e, m, 'l'), run: (c) => run(c).toggleBulletList().run() },
  { group: $L('Paragraphes'), keys: $L('Ctrl+Maj+N'), label: $L('Style Normal'), match: (e, m) => shift(e, m, 'n'), run: (c) => run(c).setParagraph().run() },
  { group: $L('Paragraphes'), keys: 'Ctrl+Alt+1 / 2 / 3', label: $L('Style Titre 1, 2 ou 3'),
    match: (e, m) => m && e.altKey && !altGr(e) && (digit(e, 1) || digit(e, 2) || digit(e, 3)),
    run: (c, e) => run(c).toggleHeading({ level: Number(e.code.slice(-1)) as 1 | 2 | 3 }).run() },
  // Insertion
  { group: $L('Insertion'), keys: $L('Ctrl+Entrée'), label: $L('Saut de page'), match: () => false, run: () => {}, native: true },
  { group: $L('Insertion'), keys: $L('Maj+Entrée'), label: $L('Saut de ligne'), match: () => false, run: () => {}, native: true },
  { group: $L('Insertion'), keys: 'Ctrl+K', label: $L('Lien hypertexte'), match: (e, m) => plain(e, m, 'k'), run: (c) => c.link() },
  { group: $L('Insertion'), keys: 'Ctrl+Alt+F', label: $L('Note de bas de page'), match: (e, m) => m && e.altKey && !altGr(e) && k(e) === 'f', run: (c) => c.footnote() },
  { group: $L('Insertion'), keys: 'Ctrl+Alt+D', label: $L('Note de fin'), match: (e, m) => m && e.altKey && !altGr(e) && k(e) === 'd', run: (c) => c.endnote() },
  { group: $L('Insertion'), keys: 'Alt+=', label: $L('Équation'), match: (e, m) => !m && e.altKey && e.key === '=', run: (c) => c.equation() },
  // Affichage et outils
  { group: $L('Outils'), keys: 'F7', label: $L('Orthographe : faute suivante'), match: (e, m) => !m && !e.shiftKey && e.key === 'F7', run: (c) => c.spelling() },
  { group: $L('Outils'), keys: 'Ctrl+F1', label: $L('Réduire / afficher le ruban'), match: (e, m) => m && e.key === 'F1', run: (c) => c.toggleRibbon() },
  { group: $L('Outils'), keys: 'F1', label: $L('Liste des raccourcis clavier'), match: (e, m) => !m && !e.shiftKey && e.key === 'F1', run: () => shortcutsDialog() },
  { group: $L('Outils'), keys: $L('Échap'), label: $L('Fermer le volet ou la boîte ouverte'), match: () => false, run: () => {}, native: true },
];

/** Installe les raccourcis. Ils passent avant l'éditeur, qui a parfois d'autres usages (Ctrl+E). */
export function installShortcuts(ctx: ShortcutContext): void {
  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && ctx.closePanes()) { e.preventDefault(); return; }
    const mod = e.ctrlKey || e.metaKey;
    if (!mod && !e.altKey && !/^F\d+$/.test(e.key)) return;
    if (altGr(e)) return;
    // Dans un champ de saisie (recherche, boîte de dialogue), on laisse les raccourcis d'édition natifs.
    const t = e.target as HTMLElement;
    const inField = t.matches('input, textarea, select') && !t.closest('.ProseMirror');
    if (document.querySelector('.ui-overlay') && !e.key.startsWith('F')) return;
    for (const s of SHORTCUTS) {
      if (!s.match(e, mod)) continue;
      if (inField && ![$L('Fichier'), $L('Outils')].includes(s.group) && !(s.keys === 'Ctrl+F' || s.keys === 'Ctrl+H')) return;
      e.preventDefault();
      e.stopPropagation();
      s.run(ctx, e);
      return;
    }
  }, true);
}

/** F1 : la liste des raccourcis, par catégorie. */
export function shortcutsDialog(): void {
  const apple = /iPad|iPhone|Mac/.test(navigator.userAgent);
  const groups = [...new Set(SHORTCUTS.map((s) => s.group))];
  const fmt = (keys: string) => (apple ? keys.replace(/Ctrl/g, '⌘') : keys);
  openDialog($L('Raccourcis clavier'), h('div', { class: 'kb-help' },
    h('p', { class: 'dlg-info' }, apple ? $L('Sur iPad et Mac, utilisez la touche ⌘ (Commande) à la place de Ctrl.')
      : $L('Les mêmes raccourcis que Word. Sur iPad avec clavier, utilisez ⌘ à la place de Ctrl.')),
    ...groups.map((g) => h('section', {}, h('h3', {}, g),
      h('table', {}, ...SHORTCUTS.filter((s) => s.group === g).map((s) => h('tr', {}, h('td', {}, s.label), h('td', {}, h('kbd', {}, fmt(s.keys))))))))),
  [{ label: $L('Fermer'), primary: true }]);
}
