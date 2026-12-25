// Édition du texte des diapositives (TipTap) : dans la zone en cours d'édition, ou sur tout le texte
// d'objets sélectionnés (gras, couleur, taille… appliqués d'un coup, comme dans PowerPoint).
// SPDX-License-Identifier: MPL-2.0
import { Editor, type AnyExtension, type ChainedCommands } from '@tiptap/core';
import StarterKit from '@tiptap/starter-kit';
import { TextStyle, Color, FontFamily, FontSize, BackgroundColor } from '@tiptap/extension-text-style';
import TextAlign from '@tiptap/extension-text-align';

export const textExtensions = () => [
  StarterKit.configure({ heading: false, codeBlock: false, blockquote: false, horizontalRule: false, code: false, trailingNode: false,
    link: { openOnClick: false, autolink: false, linkOnPaste: true, HTMLAttributes: { rel: null, target: null, class: null } } }),
  TextStyle, Color, FontFamily, FontSize, BackgroundColor,
  TextAlign.configure({ types: ['paragraph'], alignments: ['left', 'center', 'right', 'justify'] }),
];

export function createTextEditor(mount: HTMLElement, html: string, onUpdate: (html: string) => void, extra: AnyExtension[] = []): Editor {
  return new Editor({
    element: mount,
    extensions: [...textExtensions(), ...extra],
    content: html,
    editorProps: { attributes: { class: 'txt-edit', spellcheck: 'false' } },
    onUpdate: ({ editor }) => onUpdate(editor.getHTML()),
  });
}

let scratch: Editor | null = null;
/** Applique une commande à tout le texte d'un HTML (objet sélectionné sans édition en cours). */
export function transformHtml(html: string, cmd: (c: ChainedCommands, ed: Editor) => ChainedCommands): string {
  scratch ??= new Editor({ element: document.createElement('div'), extensions: textExtensions(), content: '' });
  scratch.commands.setContent(html, { emitUpdate: false });
  cmd(scratch.chain().selectAll(), scratch).run();
  return scratch.getHTML();
}
/** Lecture d'un état (gras, liste…) sur tout le texte. */
export function htmlState<T>(html: string, read: (ed: Editor) => T): T {
  scratch ??= new Editor({ element: document.createElement('div'), extensions: textExtensions(), content: '' });
  scratch.commands.setContent(html, { emitUpdate: false });
  scratch.commands.selectAll();
  return read(scratch);
}

/** Morceaux de texte d'un HTML à vérifier, avec de quoi remplacer un mot sans toucher à la mise en forme. */
export function htmlTexts(html: string): { text: string; replace(from: number, to: number, by: string): string }[] {
  const root = document.createElement('div');
  root.innerHTML = html;
  const walk = document.createTreeWalker(root, NodeFilter.SHOW_TEXT), nodes: Text[] = [];
  while (walk.nextNode()) nodes.push(walk.currentNode as Text);
  return nodes.filter((n) => n.data.trim()).map((n) => ({ text: n.data, replace: (from, to, by) => { n.data = n.data.slice(0, from) + by + n.data.slice(to); return root.innerHTML; } }));
}
