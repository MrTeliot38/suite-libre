// Équation dans le texte : nœud de l'éditeur et boîte de saisie avec aperçu.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { h, openDialog } from '@suite/ui';
import { Node, type Editor } from '@tiptap/core';
import type { Node as PMNode } from '@tiptap/pm/model';
import { parseTex, toMathML } from './math';

let onEdit: (pos: number) => void = () => {};
export const setEquationHandler = (fn: (pos: number) => void) => { onEdit = fn; };
export const equationHtml = (tex: string, display: boolean) => { try { return toMathML(parseTex(tex), display); } catch { return ''; } };

export const Equation = Node.create({
  name: 'equation', group: 'inline', inline: true, atom: true, selectable: true,
  addAttributes: () => ({
    tex: { default: '', parseHTML: (el) => el.getAttribute('data-tex') ?? '', renderHTML: (a) => ({ 'data-tex': a.tex }) },
    display: { default: false, parseHTML: (el) => el.hasAttribute('data-display'), renderHTML: (a) => (a.display ? { 'data-display': '' } : {}) },
  }),
  parseHTML: () => [{ tag: 'span[data-tex]' }],
  renderHTML: ({ HTMLAttributes }) => ['span', HTMLAttributes],
  addNodeView() {
    return ({ node, getPos }) => {
      const dom = document.createElement('span');
      const paint = (n: PMNode) => {
        dom.className = `equation${n.attrs.display ? ' display' : ''}`;
        dom.innerHTML = equationHtml(n.attrs.tex, n.attrs.display);
        dom.title = $L('Équation (double-cliquez pour modifier)');
        dom.setAttribute('role', 'math');
        dom.setAttribute('aria-label', n.attrs.tex);
      };
      paint(node);
      dom.addEventListener('dblclick', () => { const p = getPos(); if (typeof p === 'number') onEdit(p); });
      return { dom, ignoreMutation: () => true, update: (n) => { if (n.type.name !== 'equation') return false; paint(n); return true; } };
    };
  },
});

/** Page web : les équations y sont écrites en MathML, compris par tous les navigateurs récents. */
export function renderEquations(html: string): string {
  if (!html.includes('data-tex')) return html;
  const box = new DOMParser().parseFromString(html, 'text/html').body;
  box.querySelectorAll<HTMLElement>('span[data-tex]').forEach((s) => { s.innerHTML = equationHtml(s.dataset.tex!, s.hasAttribute('data-display')); });
  return box.innerHTML;
}

// Le repère ▢ marque l'emplacement à remplir.
const PALETTE: { label: string; items: [string, string][] }[] = [
  { label: $L('Structures'), items: [['\\frac{a}{b}', '\\frac{▢}{▢}'], ['x^{n}', '^{▢}'], ['x_{i}', '_{▢}'], ['\\sqrt{x}', '\\sqrt{▢}'], ['\\sqrt[n]{x}', '\\sqrt[▢]{▢}'], ['\\left(x\\right)', '\\left(▢\\right)'], ['\\left|x\\right|', '\\left|▢\\right|'],
    ['\\sum_{i}^{n}', '\\sum_{▢}^{▢} '], ['\\prod_{i}^{n}', '\\prod_{▢}^{▢} '], ['\\int_{a}^{b}', '\\int_{▢}^{▢} '], ['\\lim_{x}', '\\lim_{x \\to ▢} '], ['\\vec{u}', '\\vec{▢}'], ['\\bar{x}', '\\bar{▢}'],
    ['\\begin{pmatrix}a&b\\\\c&d\\end{pmatrix}', '\\begin{pmatrix} ▢ & ▢ \\\\ ▢ & ▢ \\end{pmatrix}'], ['\\begin{cases}a\\\\b\\end{cases}', '\\begin{cases} ▢ \\\\ ▢ \\end{cases}']] },
  { label: $L('Symboles'), items: ['\\times', '\\div', '\\cdot', '\\pm', '\\leq', '\\geq', '\\neq', '\\approx', '\\infty', '\\to', '\\Rightarrow', '\\Leftrightarrow', '\\in', '\\notin', '\\subset', '\\cup', '\\cap', '\\forall', '\\exists', '\\partial', '\\mathbb{R}', '\\mathbb{N}', '\\mathbb{Z}'].map((s) => [s, `${s} `]) },
  { label: $L('Lettres grecques'), items: ['alpha', 'beta', 'gamma', 'delta', 'varepsilon', 'theta', 'lambda', 'mu', 'pi', 'rho', 'sigma', 'tau', 'varphi', 'omega', 'Gamma', 'Delta', 'Sigma', 'Phi', 'Omega'].map((s) => [`\\${s}`, `\\${s} `]) },
];
const SAMPLES: [string, string][] = [
  [$L('Second degré'), 'x=\\frac{-b\\pm \\sqrt{b^{2}-4ac}}{2a}'], [$L('Pythagore'), 'a^{2}+b^{2}=c^{2}'], [$L('Pourcentage d’évolution'), '\\frac{V_{f}-V_{i}}{V_{i}}\\times 100'],
  [$L('Moyenne'), '\\bar{x}=\\frac{1}{n}\\sum_{i=1}^{n}x_{i}'], [$L('Aire du disque'), 'A=\\pi r^{2}'],
];
export function equationDialog(initial: { tex: string; display: boolean }, onSave: (v: { tex: string; display: boolean } | null) => void, exists = false): void {
  const ta = h('textarea', { class: 'ui-input eq-src', rows: '3', spellcheck: 'false', autocapitalize: 'off', 'aria-label': $L('Équation') });
  ta.value = initial.tex;
  const display = h('input', { type: 'checkbox', checked: initial.display });
  const preview = h('div', { class: 'eq-preview', 'aria-live': 'polite' });
  const paint = () => { preview.innerHTML = ta.value.trim() ? equationHtml(ta.value.replace(/▢/g, '□'), true) : ''; };
  const nextHole = (from = 0) => { const i = ta.value.indexOf('▢', from); if (i >= 0) ta.setSelectionRange(i, i + 1); return i >= 0; };
  const insert = (code: string) => {
    const s = ta.selectionStart, sel = ta.value.slice(s, ta.selectionEnd), t = sel && sel !== '▢' ? code.replace('▢', sel) : code;
    ta.setRangeText(t, s, ta.selectionEnd, 'end');
    ta.focus();
    if (t.includes('▢')) nextHole(s);
    paint();
  };
  const btn = (show: string, code: string) => { const b = h('button', { class: 'eq-btn', type: 'button', title: code.replace(/▢/g, '…').trim(), onmousedown: (e: Event) => e.preventDefault(), onclick: () => insert(code) }); b.innerHTML = equationHtml(show, false); return b; };
  ta.addEventListener('input', paint);
  // Tab passe à l'emplacement suivant à remplir.
  ta.addEventListener('keydown', (e) => { if (e.key === 'Tab' && !e.shiftKey && nextHole(ta.selectionEnd)) e.preventDefault(); });
  const samples = h('select', { class: 'ui-input', 'aria-label': $L('Modèles'), onchange: () => { const s = SAMPLES[samples.selectedIndex - 1]; if (s) { ta.value = s[1]; paint(); ta.focus(); } } },
    h('option', {}, $L('Modèles…')), ...SAMPLES.map(([l]) => h('option', {}, l)));
  const body = h('div', { class: 'eq-dialog' },
    ...PALETTE.map((g) => h('div', { class: 'eq-palette', role: 'group', 'aria-label': g.label }, ...g.items.map(([a, b]) => btn(a, b)))),
    ta, preview,
    h('div', { class: 'eq-foot' }, samples, h('label', { class: 'dlg-check' }, display, $L(' Centrée, sur sa propre ligne'))),
    h('p', { class: 'dlg-info' }, $L('Cliquez sur les boutons, ou écrivez en LaTeX : \\frac{1}{2}, x^2, \\sqrt{x}… La touche Tab passe au carré suivant.')));
  openDialog($L('Équation'), body, [
    ...(exists ? [{ label: $L('Supprimer'), action: () => onSave(null) }] : []),
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => { const tex = ta.value.replace(/▢/g, '').trim(); if (tex || exists) onSave(tex ? { tex, display: display.checked } : null); } },
  ]);
  paint();
  setTimeout(() => ta.focus(), 0);
}
export function insertEquation(editor: Editor): void {
  const alone = !editor.state.selection.$from.parent.content.size;
  equationDialog({ tex: '', display: alone }, (v) => {
    if (!v) return;
    const node = { type: 'equation', attrs: v };
    if (v.display && !alone) editor.chain().focus().insertContent({ type: 'paragraph', attrs: { textAlign: 'center' }, content: [node] }).run();
    else if (v.display) editor.chain().focus().setTextAlign('center').insertContent(node).run();
    else editor.chain().focus().insertContent(node).run();
  });
}
export function editEquation(editor: Editor, pos: number): void {
  const node = editor.state.doc.nodeAt(pos);
  if (node?.type.name !== 'equation') return;
  equationDialog(node.attrs as { tex: string; display: boolean }, (v) => {
    if (!v) editor.chain().focus().deleteRange({ from: pos, to: pos + 1 }).run();
    else editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, v, node.marks));
  }, true);
}
