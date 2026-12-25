// Document témoin qui utilise les nouveautés de Texte 0.4.
// SPDX-License-Identifier: MPL-2.0
import type { JSONContent } from '@tiptap/core';
import { defaultPage, type PageSettings } from '../apps/texte/src/page';

export const t = (text: string, ...marks: string[]): JSONContent => ({ type: 'text', text, ...(marks.length ? { marks: marks.map((type) => ({ type })) } : {}) });
export const p = (attrs: Record<string, unknown>, ...content: JSONContent[]): JSONContent => ({ type: 'paragraph', attrs, content });
export const all = (n: JSONContent, type: string): JSONContent[] => [...(n.type === type ? [n] : []), ...(n.content ?? []).flatMap((c) => all(c, type))];
export const text = (n: JSONContent): string => (n.type === 'text' ? n.text ?? '' : (n.content ?? []).map(text).join(''));
export const TEX = ['x=\\frac{-b\\pm \\sqrt{b^{2}-4ac}}{2a}', '\\sum_{i=1}^{n}x_{i}=S', '\\begin{pmatrix}a & b \\\\ c & d\\end{pmatrix}', '\\sqrt[3]{8}=2', '\\lim_{x\\to \\infty }\\vec{u}', '\\int_{0}^{1}f\\left(x\\right)dx=\\alpha '];

export const wide = { paper: 'A4', width: 210, height: 297, landscape: true, margins: { top: 20, right: 15, bottom: 20, left: 15 } };
export const small = { paper: 'A5', width: 148, height: 210, landscape: false, margins: { top: 12, right: 12, bottom: 12, left: 12 } };
export const richPage = (): PageSettings => ({ ...defaultPage(), header: { left: '', center: 'Rapport', right: '' }, footer: { left: '', center: '{PAGE} / {PAGES}', right: '' },
  watermark: { text: 'BROUILLON', color: '#C0C0C0', diagonal: true }, border: { style: 'double', width: 1.5, color: '#2F4AA8', inset: 8 },
  sources: [{ tag: 'Dup24', type: 'Book', author: 'Dupont, Jean ; Martin, Anne', title: 'Le droit syndical', year: '2024', publisher: 'Éditions du Port', city: 'Marseille' },
    { tag: 'INS23', type: 'InternetSite', author: 'INSEE', title: 'Emploi et salaires', year: '2023', journal: 'insee.fr', url: 'https://www.insee.fr', accessed: '12/03/2026' }], citeStyle: 'apa' });
export const richDoc = (): JSONContent => ({ type: 'doc', content: [
  { type: 'heading', attrs: { level: 1, anchor: '_Ref100000001' }, content: [t('Contexte')] },
  p({ dropCap: 3 }, t('Le syndicat présente ici son rapport annuel, avec une lettrine sur trois lignes. Ce paragraphe est assez long pour que le texte entoure la grande lettre et continue ensuite dessous, comme dans un livre ou un journal imprimé avec soin par une équipe attentive.')),
  p({}, t('Une note'), { type: 'footnote', attrs: { text: 'Note du bas', end: false } }, t(' et une note de fin'), { type: 'footnote', attrs: { text: 'Première note de fin', end: true } }, t('. Voir '), { type: 'crossRef', attrs: { target: '_Ref100000002', kind: 'label' } }, t(', page '), { type: 'crossRef', attrs: { target: '_Ref100000002', kind: 'page' } }, t(', et la partie « '), { type: 'crossRef', attrs: { target: '_Ref100000001', kind: 'text' } }, t(' ».')),
  p({}, t('Selon '), { type: 'citation', attrs: { tag: 'Dup24', pages: '12' } }, t(' et '), { type: 'citation', attrs: { tag: 'INS23', pages: '' } }, t('.')),
  p({ textAlign: 'center' }, { type: 'equation', attrs: { tex: TEX[0], display: true } }),
  p({}, t('Dans le texte : '), { type: 'equation', attrs: { tex: 'a^{2}+b^{2}=c^{2}', display: false } }, t(' (Pythagore).')),
  { type: 'sectionBreak', attrs: { page: wide } },
  { type: 'table', content: [{ type: 'tableRow', content: ['Année', 'Adhérents', 'Budget'].map((x) => ({ type: 'tableHeader', content: [p({}, t(x))] })) }] },
  p({ caption: true, textAlign: 'center', anchor: '_Ref100000002' }, t('Tableau '), { type: 'seqField', attrs: { name: 'Tableau' } }, t(' : effectifs')),
  { type: 'sectionBreak', attrs: { page: small } },
  p({}, t('Page A5 à la fin'), { type: 'footnote', attrs: { text: 'Seconde note de fin', end: true } }),
  { type: 'bibliography' },
] });
