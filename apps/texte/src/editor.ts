// Moteur d'édition de Texte (Tiptap / ProseMirror).
// SPDX-License-Identifier: MPL-2.0
import { $L, lang } from '@suite/ui/i18n';
import { Editor, Extension, Node, mergeAttributes, type AnyExtension } from '@tiptap/core';
import StarterKit from '@tiptap/starter-kit';
import { TextStyle, Color, FontFamily, FontSize } from '@tiptap/extension-text-style';
import TextAlign from '@tiptap/extension-text-align';
import Highlight from '@tiptap/extension-highlight';
import { TableKit } from '@tiptap/extension-table';
import { Picture } from './picture-node';
import Subscript from '@tiptap/extension-subscript';
import Superscript from '@tiptap/extension-superscript';
import { CharacterCount, Placeholder } from '@tiptap/extensions';
import { Footnote, Ink, Shape } from './objects';
import { PaginationExtension } from './pagination';
import Code from '@tiptap/extension-code';
import { Review, type ReviewOptions } from './review';
import { MergeField } from './merge';
import { Fields } from './fields';
import { SectionBreak } from './sections';
import { Equation } from './equation';

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    pageBreak: { setPageBreak: () => ReturnType };
    tableOfContents: { insertTableOfContents: () => ReturnType };
    paragraphFormat: {
      setLineSpacing: (value: string | null) => ReturnType;
      changeIndent: (delta: 1 | -1) => ReturnType;
      /** Retrait négatif (Ctrl+T) : la première ligne reste, les suivantes se décalent. */
      changeHanging: (delta: 1 | -1) => ReturnType;
      setIndents: (v: Partial<Indents>) => ReturnType;
      setTabStops: (tabs: TabStop[]) => ReturnType;
      resetParagraph: () => ReturnType;
    };
  }
}

// ---------- Retraits et taquets de tabulation (en millimètres, comme la mise en page) ----------
export type TabAlign = 'left' | 'center' | 'right' | 'decimal';
export type TabLeader = 'none' | 'dot' | 'hyphen' | 'underscore';
/** Taquet de tabulation : position depuis la marge de gauche (ou le bord de la cellule), en mm. */
export interface TabStop { pos: number; align: TabAlign; leader?: TabLeader }
/** Retraits : gauche et droite depuis les marges ; `first` est le décalage de la 1re ligne (négatif = suspendu). */
export interface Indents { left: number; right: number; first: number }
/** Taquets par défaut de Word : tous les 1,25 cm. */
export const DEFAULT_TAB_MM = 12.5;
const round2 = (n: number) => Math.round(n * 100) / 100;
/** Convertit une longueur CSS en mm. */
export function cssToMm(v: string | null | undefined): number {
  if (!v) return 0;
  const n = parseFloat(v);
  if (!Number.isFinite(n)) return 0;
  const unit = v.trim().replace(/^[-\d.]+/, '');
  const mm = unit === 'cm' ? n * 10 : unit === 'mm' ? n : unit === 'in' ? n * 25.4 : unit === 'pt' ? n * 25.4 / 72 : unit === 'em' ? n * 4.2 : n * 25.4 / 96;
  return round2(mm);
}
export function parseTabs(v: unknown): TabStop[] {
  if (!v) return [];
  try {
    const arr = (typeof v === 'string' ? JSON.parse(v) : v) as TabStop[];
    return Array.isArray(arr) ? arr.filter((t) => Number.isFinite(t.pos)).map((t) => ({ pos: round2(t.pos), align: t.align ?? 'left', leader: t.leader ?? 'none' })).sort((a, b) => a.pos - b.pos) : [];
  } catch { return []; }
}
export const indentsOf = (a: Record<string, unknown>): Indents => ({ left: Number(a.indentLeft) || 0, right: Number(a.indentRight) || 0, first: Number(a.indentFirst) || 0 });

/** Interligne, retraits et taquets au niveau du paragraphe, comme dans Word. */
export const ParagraphFormat = Extension.create({
  name: 'paragraphFormat',
  addGlobalAttributes() {
    return [{
      types: ['paragraph', 'heading'],
      attributes: {
        lineSpacing: {
          default: null,
          parseHTML: (el) => el.style.lineHeight || null,
          renderHTML: (a) => (a.lineSpacing ? { style: `line-height:${a.lineSpacing}` } : {}),
        },
        indentLeft: {
          default: 0,
          parseHTML: (el) => cssToMm(el.style.marginLeft),
          renderHTML: (a) => (a.indentLeft ? { style: `margin-left:${a.indentLeft}mm` } : {}),
        },
        indentRight: {
          default: 0,
          parseHTML: (el) => cssToMm(el.style.marginRight),
          renderHTML: (a) => (a.indentRight ? { style: `margin-right:${a.indentRight}mm` } : {}),
        },
        indentFirst: {
          default: 0,
          parseHTML: (el) => cssToMm(el.style.textIndent),
          renderHTML: (a) => (a.indentFirst ? { style: `text-indent:${a.indentFirst}mm` } : {}),
        },
        tabs: {
          default: null,
          parseHTML: (el) => { const t = parseTabs(el.getAttribute('data-tabs')); return t.length ? t : null; },
          renderHTML: (a) => ((a.tabs as TabStop[] | null)?.length ? { 'data-tabs': JSON.stringify(a.tabs) } : {}),
        },
      },
    }];
  },
  addCommands() {
    const forEachBlock = (fn: (attrs: Record<string, unknown>) => Record<string, unknown>) =>
      ({ tr, state }: { tr: import('@tiptap/pm/state').Transaction; state: import('@tiptap/pm/state').EditorState }) => {
        const { from, to } = state.selection;
        state.doc.nodesBetween(from, to, (node, pos) => {
          if (node.type.name === 'paragraph' || node.type.name === 'heading') tr.setNodeMarkup(pos, undefined, { ...node.attrs, ...fn(node.attrs) });
        });
        return true;
      };
    const step = (v: number, d: 1 | -1) => Math.max(0, d > 0 ? (Math.floor(v / DEFAULT_TAB_MM + 1e-6) + 1) * DEFAULT_TAB_MM : (Math.ceil(v / DEFAULT_TAB_MM - 1e-6) - 1) * DEFAULT_TAB_MM);
    return {
      setLineSpacing: (value) => forEachBlock(() => ({ lineSpacing: value })),
      changeIndent: (delta) => (props) => {
        // Dans une liste, on change le niveau de la liste ; sinon le retrait jusqu'au taquet suivant (1,25 cm).
        if (props.editor.isActive('listItem'))
          return delta > 0 ? props.commands.sinkListItem('listItem') : props.commands.liftListItem('listItem');
        return forEachBlock((a) => ({ indentLeft: Math.min(200, step(Number(a.indentLeft) || 0, delta)) }))(props);
      },
      changeHanging: (delta) => (props) => forEachBlock((a) => {
        // La 1re ligne reste en place ; les lignes suivantes vont au taquet suivant (ou précédent).
        const i = indentsOf(a);
        const firstAbs = i.left + i.first;
        const left = Math.min(200, step(i.left, delta));
        return { indentLeft: left, indentFirst: round2(Math.min(0, firstAbs - left)) };
      })(props),
      setIndents: (v) => (props) => forEachBlock(() => ({
        ...(v.left !== undefined ? { indentLeft: round2(v.left) } : {}),
        ...(v.right !== undefined ? { indentRight: round2(v.right) } : {}),
        ...(v.first !== undefined ? { indentFirst: round2(v.first) } : {}),
      }))(props),
      setTabStops: (tabs) => (props) => forEachBlock(() => ({ tabs: tabs.length ? parseTabs(tabs) : null }))(props),
      resetParagraph: () => (props) => forEachBlock(() => ({ indentLeft: 0, indentRight: 0, indentFirst: 0, tabs: null, lineSpacing: null, textAlign: null }))(props),
    };
  },
  addKeyboardShortcuts() {
    // Tab insère une tabulation, comme dans Word (dans une liste ou un tableau, l'extension concernée garde la main).
    const inOwn = () => this.editor.isActive('listItem') || this.editor.isActive('table') || this.editor.isActive('codeBlock');
    return {
      Tab: () => (inOwn() ? false : this.editor.commands.insertContent('\t')),
      'Shift-Tab': () => !inOwn(),
    };
  },
});

/** Saut de page : visible à l'écran, réel à l'impression et dans le .docx. */
export const PageBreak = Node.create({
  name: 'pageBreak',
  group: 'block',
  atom: true,
  parseHTML: () => [{ tag: 'div[data-page-break]' }, { tag: 'br[style*="page-break"]' }],
  renderHTML: ({ HTMLAttributes }) => ['div', mergeAttributes(HTMLAttributes, { 'data-page-break': '', class: 'page-break' })],
  addCommands() {
    return { setPageBreak: () => ({ commands }) => commands.insertContent({ type: this.name }) };
  },
  addKeyboardShortcuts() {
    return { 'Mod-Enter': () => this.editor.commands.setPageBreak() };
  },
});

export interface TocEntry { level: number; text: string; pos: number }
export function headings(editor: Editor): TocEntry[] {
  const out: TocEntry[] = [];
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === 'heading' && node.textContent.trim()) out.push({ level: node.attrs.level, text: node.textContent, pos });
  });
  return out;
}

/** Table des matières vivante : se met à jour à chaque modification des titres. */
export const TableOfContents = Node.create({
  name: 'tableOfContents',
  group: 'block',
  atom: true,
  parseHTML: () => [{ tag: 'nav[data-toc]' }],
  renderHTML: ({ HTMLAttributes }) => ['nav', mergeAttributes(HTMLAttributes, { 'data-toc': '', class: 'toc' })],
  addCommands() {
    return { insertTableOfContents: () => ({ commands }) => commands.insertContent({ type: this.name }) };
  },
  addNodeView() {
    return ({ editor }) => {
      const dom = document.createElement('nav');
      dom.className = 'toc';
      dom.contentEditable = 'false';
      let last = '';
      const render = () => {
        const list = headings(editor);
        const key = JSON.stringify(list.map((h) => [h.level, h.text]));
        if (key === last) return;
        last = key;
        dom.replaceChildren();
        const title = document.createElement('div');
        title.className = 'toc-title';
        title.textContent = $L('Table des matières');
        dom.append(title);
        if (!list.length) {
          const p = document.createElement('div');
          p.className = 'toc-empty';
          p.textContent = $L('Appliquez les styles « Titre 1 », « Titre 2 »… pour remplir la table des matières.');
          dom.append(p);
        }
        for (const h of list) {
          const a = document.createElement('a');
          a.className = `toc-entry toc-${h.level}`;
          a.textContent = h.text;
          a.onclick = () => {
            const target = headings(editor).find((x) => x.text === h.text && x.level === h.level);
            if (!target) return;
            editor.chain().focus().setTextSelection(target.pos + 1).run();
            (editor.view.nodeDOM(target.pos) as HTMLElement | null)?.scrollIntoView({ behavior: 'smooth', block: 'start' });
          };
          dom.append(a);
        }
      };
      render();
      editor.on('update', render);
      return { dom, destroy: () => editor.off('update', render) };
    };
  },
});

export function createEditor(mount: HTMLElement, review: ReviewOptions, extra: AnyExtension[] = []): Editor {
  return new Editor({
    element: mount,
    extensions: [
      StarterKit.configure({ code: false, link: { openOnClick: false, autolink: true }, heading: { levels: [1, 2, 3] } }),
      // Le code en ligne accepte les marques de révision et les commentaires.
      Code.extend({ excludes: 'bold italic strike underline textStyle highlight link subscript superscript' }),
      Review.configure(review),
      TextStyle, Color, FontFamily, FontSize, ParagraphFormat,
      TextAlign.configure({ types: ['heading', 'paragraph'] }),
      Highlight.configure({ multicolor: true }),
      TableKit.configure({ table: { resizable: true } }),
      Picture.configure({ allowBase64: true }),
      Subscript, Superscript, CharacterCount,
      Placeholder.configure({ placeholder: $L('Commencez à écrire…') }),
      PageBreak, SectionBreak, TableOfContents, Footnote, Fields, Equation, MergeField, Shape, Ink, PaginationExtension, ...extra,
    ],
    editorProps: { attributes: { class: 'doc-content', spellcheck: 'false', lang, role: 'textbox', 'aria-multiline': 'true', 'aria-label': 'Document' } },
  });
}

// ---------- Reproduire la mise en forme (pinceau) ----------
type Painted = { marks: { type: string; attrs: Record<string, unknown> }[] };
let painted: Painted | null = null;
let brushing = false;
export const formatPainter = {
  /** Pinceau actif : la prochaine sélection reçoit la mise en forme. */
  get armed() { return brushing; },
  /** `brush` : pinceau (un clic) ; sinon Ctrl+Maj+C, qui mémorise sans armer le pinceau. */
  copy(editor: Editor, brush = true) {
    const { from, $from } = editor.state.selection;
    const marks = (editor.state.storedMarks ?? editor.state.doc.resolve(from).marks() ?? $from.marks())
      .map((m) => ({ type: m.type.name, attrs: m.attrs }));
    painted = { marks };
    brushing = brush;
    if (brush) document.body.classList.add('painter');
  },
  /** Applique la mise en forme copiée à la sélection, puis se désarme (comme un simple clic sur le pinceau). */
  apply(editor: Editor) {
    if (!painted || editor.state.selection.empty) return false;
    let chain = editor.chain().focus().unsetAllMarks();
    for (const m of painted.marks) chain = chain.setMark(m.type, m.attrs);
    chain.run();
    // Le pinceau se désarme ; Ctrl+Maj+V peut, lui, être répété.
    if (brushing) { painted = null; brushing = false; document.body.classList.remove('painter'); }
    return true;
  },
};
