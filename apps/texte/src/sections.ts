// Sections : plusieurs mises en page (format, orientation, marges) dans un même document.
// Le saut de section porte les réglages de la section qui le suit ; la première utilise ceux du document.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { Node, mergeAttributes } from '@tiptap/core';
import type { Node as PMNode } from '@tiptap/pm/model';
import { Plugin, PluginKey, type EditorState } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import type { PageSettings } from './page';

export type SectionPage = Pick<PageSettings, 'paper' | 'width' | 'height' | 'landscape' | 'margins'>;
export const sectionPage = (p: PageSettings): SectionPage => ({ paper: p.paper, width: p.width, height: p.height, landscape: p.landscape, margins: { ...p.margins } });
export interface Section { /** Position du saut (-1 pour la première section). */ at: number; from: number; page: PageSettings }

/** Sections du document, dans l'ordre. Seuls les sauts placés entre deux blocs (hors tableaux et listes) comptent. */
export function sectionsOf(doc: PMNode, base: PageSettings): Section[] {
  const out: Section[] = [{ at: -1, from: 0, page: base }];
  doc.forEach((n, pos) => { if (n.type.name === 'sectionBreak') out.push({ at: pos, from: pos + n.nodeSize, page: { ...base, ...(n.attrs.page as SectionPage | null ?? {}) } }); });
  return out;
}
export const sectionIndex = (list: Section[], pos: number): number => { let i = 0; while (i + 1 < list.length && list[i + 1].from <= pos) i++; return i; };

declare module '@tiptap/core' {
  interface Commands<ReturnType> { sectionBreak: { setSectionBreak: (page: SectionPage) => ReturnType } }
}
/** Décalage et largeur de chaque section par rapport à la première (en px), donnés par la pagination. */
export const sectionLayout: { offsets: { left: number; extra: number }[] } = { offsets: [] };
const key = new PluginKey<DecorationSet>('sections');
export const refreshSections = key;

function decorate(state: EditorState): DecorationSet {
  const list: Decoration[] = [];
  let s = 0;
  state.doc.forEach((n, pos) => {
    if (n.type.name === 'sectionBreak') { s++; return; }
    const o = s ? sectionLayout.offsets[s] : undefined;
    if (o && (o.left || o.extra)) list.push(Decoration.node(pos, pos + n.nodeSize, { class: 'sec', style: `--sx:${o.left}px;--sd:${o.extra}px;--ir:${Number(n.attrs.indentRight) || 0}mm` }));
  });
  return list.length ? DecorationSet.create(state.doc, list) : DecorationSet.empty;
}

export const SectionBreak = Node.create({
  name: 'sectionBreak',
  group: 'block',
  atom: true,
  addAttributes: () => ({ page: { default: null, parseHTML: (el) => { try { return JSON.parse(el.getAttribute('data-section') || 'null'); } catch { return null; } }, renderHTML: (a) => ({ 'data-section': JSON.stringify(a.page) }) } }),
  parseHTML: () => [{ tag: 'div[data-section]' }],
  renderHTML: ({ HTMLAttributes }) => ['div', mergeAttributes(HTMLAttributes, { class: 'page-break section-break', 'data-label': $L('Saut de section (page suivante)') })],
  addCommands() {
    return {
      setSectionBreak: (page) => ({ state, tr, dispatch }) => {
        // Toujours entre deux blocs du document : à l'intérieur d'une liste ou d'un tableau, après celui-ci.
        const { $from } = state.selection, node = this.type.create({ page });
        if (dispatch) {
          if ($from.depth === 1 && $from.parent.isTextblock && $from.parentOffset > 0 && $from.parentOffset < $from.parent.content.size) { tr.split($from.pos); tr.insert(tr.mapping.map($from.pos) - 1, node); }
          else {
            const at = $from.depth === 1 && $from.parentOffset === 0 && $from.parent.content.size ? $from.before(1) : $from.depth ? $from.after(1) : $from.pos;
            tr.insert(at, node);
            if (at + node.nodeSize >= tr.doc.content.size) tr.insert(at + node.nodeSize, state.schema.nodes.paragraph.create());
          }
          tr.scrollIntoView();
        }
        return true;
      },
    };
  },
  addProseMirrorPlugins() {
    return [new Plugin<DecorationSet>({
      key,
      state: { init: () => DecorationSet.empty, apply: (tr, set, _old, state) => (tr.docChanged || tr.getMeta(key) ? decorate(state) : set) },
      props: { decorations: (s) => key.getState(s) },
    })];
  },
});
