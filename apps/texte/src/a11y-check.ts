// Vérificateur d'accessibilité de Texte : images sans description, plan des titres, tableaux, liens, contrastes.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { askText, contrast, type A11yIssue } from '@suite/ui';
import type { Editor } from '@tiptap/core';

const FILE_NAME = /\.(png|jpe?g|gif|bmp|webp|svg)$/i;
const cut = (t: string) => (t.length > 40 ? `${t.slice(0, 39)}…` : t);

export function checkDocument(editor: Editor): A11yIssue[] {
  const out: A11yIssue[] = [];
  const go = (pos: number) => () => {
    editor.chain().focus().setTextSelection(Math.min(pos + 1, editor.state.doc.content.size)).scrollIntoView().run();
  };
  let last = 0, words = 0, first = true, low = 0;
  editor.state.doc.descendants((node, pos) => {
    const a = node.attrs as Record<string, unknown>;
    switch (node.type.name) {
      case 'image': {
        const alt = String(a.alt ?? '').trim();
        if (!alt || FILE_NAME.test(alt)) out.push({ level: 'error', title: $L('Image sans description'), where: alt || undefined, go: go(pos),
          why: $L('Un lecteur d’écran ne peut pas dire ce que montre l’image.'),
          fix: { label: $L('Décrire…'), run: () => { void askText($L('Texte de remplacement'), $L('Décrivez l’image pour les personnes qui utilisent un lecteur d’écran'), FILE_NAME.test(alt) ? '' : alt).then((t) => {
            const n = editor.state.doc.nodeAt(pos);
            if (t !== null && n?.type.name === 'image') editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ...n.attrs, alt: t.trim() || null }));
          }); } } });
        break;
      }
      case 'heading': {
        const level = Number(a.level), text = node.textContent.trim();
        if (!text) out.push({ level: 'error', title: $L('Titre vide'), go: go(pos), why: $L('Il apparaît comme une ligne muette dans le plan du document.') });
        else if (level > last + 1) out.push({ level: 'tip', title: $L('Niveau de titre sauté'), where: cut(text), go: go(pos),
          why: last ? $L('Ce Titre {0} suit un Titre {1} : un niveau manque dans le plan.', level, last) : $L('Le premier titre est un Titre {0} ; commencez par un Titre 1.', level) });
        if (text) last = level;
        break;
      }
      case 'table': {
        const row = node.firstChild;
        let header = !!row?.childCount;
        row?.forEach((c) => { if (c.type.name !== 'tableHeader') header = false; });
        if (!header) out.push({ level: 'error', title: $L('Tableau sans ligne d’en-tête'), go: go(pos),
          why: $L('Le lecteur d’écran ne peut pas annoncer à quelle colonne appartient chaque cellule.'),
          fix: { label: $L('Ajouter l’en-tête'), run: () => { editor.chain().setTextSelection(pos + 3).toggleHeaderRow().run(); } } });
        break;
      }
    }
    if (node.isText) {
      words += node.text!.split(/\s+/).filter(Boolean).length;
      const link = node.marks.find((m) => m.type.name === 'link');
      if (link && /^(https?:\/\/|www\.|ici$|cliquez|here$|click)/i.test(node.text!.trim())) out.push({ level: 'tip', title: $L('Lien peu explicite'), where: cut(node.text!.trim()), go: go(pos - 1),
        why: $L('Le texte du lien devrait dire où il mène, même lu seul.') });
      const style = node.marks.find((m) => m.type.name === 'textStyle')?.attrs.color as string | undefined;
      const back = (node.marks.find((m) => m.type.name === 'highlight')?.attrs.color as string | undefined) ?? '#ffffff';
      if (style && node.text!.trim() && contrast(style, back) < 4.5 && low++ < 5) out.push({ level: 'error', title: $L('Texte trop peu contrasté'), where: cut(node.text!.trim()), go: go(pos - 1),
        why: $L('Choisissez une couleur plus foncée, ou un fond plus clair.'),
        fix: { label: $L('Couleur normale'), run: () => { editor.chain().setTextSelection({ from: pos, to: pos + node.nodeSize }).unsetColor().run(); } } });
    }
    if (node.type.name === 'heading') first = false;
  });
  if (first && words > 300) out.push({ level: 'tip', title: $L('Aucun titre'), why: $L('Dans un long document, les styles Titre 1, Titre 2… permettent de se repérer et de passer d’une partie à l’autre.') });
  return out;
}
