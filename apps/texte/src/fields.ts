// Champs calculés : numéros des notes et des légendes, renvois, citations et bibliographie, notes de fin.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { Extension, Node, mergeAttributes, type Editor, type JSONContent } from '@tiptap/core';
import type { Node as PMNode } from '@tiptap/pm/model';
import { Plugin, PluginKey, Selection, type EditorState } from '@tiptap/pm/state';
import { Decoration, DecorationSet } from '@tiptap/pm/view';
import type { PageSettings } from './page';
import { refreshSections, sectionLayout } from './sections';
import { parseTex, toLinear } from './math';
import { citationText, entryPieces, orderSources, type Piece } from './sources';

declare module '@tiptap/core' {
  interface Commands<ReturnType> { fields: { insertCaption: (label: string) => ReturnType } }
}
export const CAPTIONS = [{ name: 'Figure', label: 'Figure' }, { name: 'Tableau', label: $L('Tableau') }, { name: 'Équation', label: $L('Équation') }];
export type RefKind = 'text' | 'label' | 'page';
let host: { page: () => PageSettings; editNote: (pos: number) => void } = { page: () => ({}) as PageSettings, editNote: () => {} };
export const setFieldsHost = (h: typeof host) => { host = h; };

const ROMAN: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
export const roman = (n: number): string => { let s = ''; for (const [v, r] of ROMAN) while (n >= v) { s += r; n -= v; } return s; };

// ---------- Calcul (sur le document de l'éditeur ou sur sa copie JSON) ----------
type AnyNode = PMNode | JSONContent;
const nameOf = (n: AnyNode): string => (typeof n.type === 'string' ? n.type : (n.type as { name: string } | undefined)?.name ?? '');
const kidsOf = (n: AnyNode): AnyNode[] => { const c = n.content as unknown; return Array.isArray(c) ? c : ((c as { content?: AnyNode[] } | undefined)?.content ?? []); };
export interface Anchor { id: string; text: string; label: string; caption: boolean; node: AnyNode }
export interface FieldInfo {
  /** Valeur affichée de chaque champ, dans l'ordre du document. */
  values: { node: AnyNode; name: string; text: string }[];
  anchors: Map<string, Anchor>;
  /** Titres, légendes : tout ce à quoi un renvoi peut mener. */
  targets: { kind: 'heading' | 'caption'; node: AnyNode; text: string; label: string }[];
  /** Notes de bas de page et notes de fin, dans l'ordre. */
  footnotes: { n: string; text: string }[];
  endnotes: { n: string; text: string }[];
  /** Étiquettes des sources citées, dans l'ordre d'apparition. */
  cited: string[];
}
const FIELDS = new Set(['footnote', 'seqField', 'crossRef', 'citation', 'bibliography']);
export function computeFields(doc: AnyNode, page: PageSettings, pageOf?: (id: string) => number | undefined): FieldInfo {
  const seq = new Map<string, number>(), seqText = new Map<AnyNode, string>(), order: AnyNode[] = [];
  const info: FieldInfo = { values: [], anchors: new Map(), targets: [], footnotes: [], endnotes: [], cited: [] };
  let foot = 0;
  const notes: string[] = [];
  /** Texte d'un paragraphe (numéro de légende compris) ; `upTo` s'arrête après le numéro. */
  const textOf = (n: AnyNode, upTo = false): string => {
    let s = '', stop = false;
    const walk = (x: AnyNode) => {
      if (stop) return;
      const nm = nameOf(x);
      if (nm === 'text') s += x.text ?? '';
      else if (nm === 'seqField') { s += seqText.get(x) ?? ''; if (upTo) stop = true; }
      else kidsOf(x).forEach(walk);
    };
    walk(n);
    return s.trim();
  };
  const walk = (n: AnyNode) => {
    const nm = nameOf(n);
    if (FIELDS.has(nm)) {
      order.push(n);
      if (nm === 'footnote') {
        if (n.attrs?.end) { const t = roman(info.endnotes.length + 1); info.endnotes.push({ n: t, text: String(n.attrs.text ?? '') }); notes.push(t); } else { notes.push(String(++foot)); info.footnotes.push({ n: String(foot), text: String(n.attrs?.text ?? '') }); }
      } else if (nm === 'seqField') { const k = String(n.attrs?.name), v = (seq.get(k) ?? 0) + 1; seq.set(k, v); seqText.set(n, String(v)); }
      else if (nm === 'citation' && !info.cited.includes(String(n.attrs?.tag))) info.cited.push(String(n.attrs?.tag));
      return;
    }
    kidsOf(n).forEach(walk);
    if (nm !== 'paragraph' && nm !== 'heading') return;
    const caption = nm === 'paragraph' && !!n.attrs?.caption;
    if (nm === 'heading' || caption) {
      const text = textOf(n), label = caption ? textOf(n, true) : text;
      if (text) info.targets.push({ kind: caption ? 'caption' : 'heading', node: n, text, label });
    }
    const id = n.attrs?.anchor as string | null;
    if (id && !info.anchors.has(id)) info.anchors.set(id, { id, text: textOf(n), label: caption ? textOf(n, true) : textOf(n), caption, node: n });
  };
  walk(doc);
  const style = page.citeStyle ?? 'apa', sources = page.sources ?? [];
  let k = 0;
  for (const n of order) {
    const name = nameOf(n);
    let text = '';
    if (name === 'footnote') text = notes[k++];
    else if (name === 'seqField') text = seqText.get(n)!;
    else if (name === 'crossRef') {
      const a = info.anchors.get(String(n.attrs?.target));
      text = !a ? $L('(renvoi introuvable)') : n.attrs?.kind === 'page' ? String(pageOf?.(a.id) ?? '?') : (n.attrs?.kind === 'label' ? a.label : a.text) || $L('(renvoi introuvable)');
    } else if (name === 'citation') text = citationText(sources.find((s) => s.tag === n.attrs?.tag), style, info.cited.indexOf(String(n.attrs?.tag)) + 1, String(n.attrs?.pages ?? ''));
    info.values.push({ node: n, name, text });
  }
  return info;
}
/** Notices de la bibliographie, prêtes à afficher ou à écrire. */
export function bibliography(page: PageSettings, cited: string[]): Piece[][] {
  const style = page.citeStyle ?? 'apa';
  return orderSources(page.sources ?? [], cited, style).map((s, i) => entryPieces(s, style, i + 1));
}

// ---------- Mise à jour à l'écran ----------
/** Page de chaque repère, connue après la mise en page. */
const pages = new Map<string, number>();
export const pageOfAnchor = (id: string): number | undefined => pages.get(id);
export function refreshFields(editor: Editor, pageOf?: (pos: number) => number): void {
  const { doc } = editor.state, found: number[] = [], wanted = new Set<string>();
  doc.descendants((n, pos) => { if (FIELDS.has(n.type.name)) { found.push(pos); if (n.type.name === 'crossRef' && n.attrs.kind === 'page') wanted.add(n.attrs.target); } });
  if (!found.length) return;
  if (pageOf && wanted.size) doc.descendants((n, pos) => { if (n.attrs.anchor && wanted.has(n.attrs.anchor)) { wanted.delete(n.attrs.anchor); pages.set(n.attrs.anchor, pageOf(pos)); } });
  const info = computeFields(doc, host.page(), pageOfAnchor);
  info.values.forEach((v, i) => {
    const el = editor.view.nodeDOM(found[i]) as HTMLElement | null;
    if (!el) return;
    if (v.name === 'bibliography') { paintBibliography(el, info.cited); return; }
    if (el.textContent !== v.text) el.textContent = v.text;
  });
}
function paintBibliography(el: HTMLElement, cited: string[]): void {
  const list = bibliography(host.page(), cited), key = JSON.stringify(list);
  if (el.dataset.key === key) return;
  el.dataset.key = key;
  const p = (cls: string, ...c: (string | globalThis.Node)[]) => { const d = document.createElement('div'); d.className = cls; d.append(...c); return d; };
  el.replaceChildren(p('toc-title', $L('Bibliographie')), ...(list.length ? list.map((e) => p('biblio-entry', ...e.map((x) => { if (!x.i) return x.t; const i = document.createElement('i'); i.textContent = x.t; return i; })))
    : [p('toc-empty', $L('Ajoutez des sources avec Références › Insérer une citation.'))]));
}

// ---------- Nœuds ----------
const view = (cls: string, title: string) => () => () => {
  const dom = document.createElement('span');
  dom.className = cls;
  dom.title = title;
  dom.textContent = '…';
  return { dom, ignoreMutation: () => true };
};
const inlineAtom = { group: 'inline', inline: true, atom: true, selectable: true } as const;
/** Numéro automatique d'une légende. */
export const SeqField = Node.create({
  ...inlineAtom, name: 'seqField',
  addAttributes: () => ({ name: { default: 'Figure', parseHTML: (el) => el.getAttribute('data-seq'), renderHTML: (a) => ({ 'data-seq': a.name }) } }),
  parseHTML: () => [{ tag: 'span[data-seq]' }],
  renderHTML: ({ HTMLAttributes }) => ['span', HTMLAttributes, '#'],
  addNodeView: view('field-seq', $L('Numéro automatique')),
});
export const CrossRef = Node.create({
  ...inlineAtom, name: 'crossRef',
  addAttributes: () => ({
    target: { default: '', parseHTML: (el) => el.getAttribute('data-ref'), renderHTML: (a) => ({ 'data-ref': a.target }) },
    kind: { default: 'text', parseHTML: (el) => el.getAttribute('data-kind'), renderHTML: (a) => ({ 'data-kind': a.kind }) },
  }),
  parseHTML: () => [{ tag: 'span[data-ref]' }],
  renderHTML: ({ HTMLAttributes }) => ['span', HTMLAttributes, '…'],
  addNodeView() {
    return ({ node, editor }) => {
      const dom = document.createElement('span');
      dom.className = 'field-ref';
      dom.title = $L('Renvoi : Ctrl+clic pour y aller');
      dom.textContent = '…';
      dom.addEventListener('click', (e) => {
        if (!e.ctrlKey && !e.metaKey) return;
        let at = -1;
        editor.state.doc.descendants((n, pos) => { if (at < 0 && n.attrs.anchor === node.attrs.target) at = pos; return at < 0; });
        if (at >= 0) { editor.chain().focus().setTextSelection(at + 1).run(); (editor.view.nodeDOM(at) as HTMLElement | null)?.scrollIntoView({ behavior: 'smooth', block: 'center' }); }
      });
      return { dom, ignoreMutation: () => true };
    };
  },
});
export const Citation = Node.create({
  ...inlineAtom, name: 'citation',
  addAttributes: () => ({
    tag: { default: '', parseHTML: (el) => el.getAttribute('data-cite'), renderHTML: (a) => ({ 'data-cite': a.tag }) },
    pages: { default: '', parseHTML: (el) => el.getAttribute('data-pages') ?? '', renderHTML: (a) => (a.pages ? { 'data-pages': a.pages } : {}) },
  }),
  parseHTML: () => [{ tag: 'span[data-cite]' }],
  renderHTML: ({ HTMLAttributes }) => ['span', HTMLAttributes, '…'],
  addNodeView: view('field-cite', $L('Citation')),
});
export const Bibliography = Node.create({
  name: 'bibliography', group: 'block', atom: true,
  parseHTML: () => [{ tag: 'div[data-biblio]' }],
  renderHTML: ({ HTMLAttributes }) => ['div', mergeAttributes(HTMLAttributes, { 'data-biblio': '' })],
  addNodeView: () => () => { const dom = document.createElement('div'); dom.className = 'toc biblio'; dom.contentEditable = 'false'; return { dom, ignoreMutation: () => true }; },
});

// ---------- Notes de fin affichées après le texte ----------
const endKey = new PluginKey<DecorationSet>('endnotes');
function endnotes(state: EditorState): DecorationSet {
  const list: { text: string; pos: number }[] = [];
  state.doc.descendants((n, pos) => { if (n.type.name === 'footnote' && n.attrs.end) list.push({ text: n.attrs.text, pos }); });
  if (!list.length) return DecorationSet.empty;
  const o = sectionLayout.offsets.at(-1), end = state.doc.content.size;
  return DecorationSet.create(state.doc, list.map((e, i) => Decoration.widget(end, () => {
    const d = document.createElement('div');
    d.className = `pg-endnote${i ? '' : ' first'}${o && (o.left || o.extra) ? ' sec' : ''}`;
    if (o) d.style.cssText = `--sx:${o.left}px;--sd:${o.extra}px`;
    d.contentEditable = 'false';
    d.dataset.side = String(2 * i + 2);
    d.title = $L('Cliquez pour modifier la note');
    const sup = document.createElement('sup');
    sup.textContent = roman(i + 1);
    d.append(sup, ' ', e.text || '…');
    d.addEventListener('click', () => host.editNote(e.pos));
    return d;
  }, { side: 2 * i + 2, ignoreSelection: true, key: `en-${i}-${e.pos}-${e.text}-${o ? `${o.left}/${o.extra}` : ''}` })));
}

export const newAnchor = () => `_Ref${String(Math.floor(1e8 + Math.random() * 8.9e8))}`;
/** Repères, légendes, lettrines : attributs de paragraphe ; notes de fin ; insertion d'une légende. */
export const Fields = Extension.create({
  name: 'fields',
  addExtensions: () => [SeqField, CrossRef, Citation, Bibliography],
  addGlobalAttributes: () => [
    { types: ['paragraph', 'heading'], attributes: { anchor: { default: null, keepOnSplit: false, parseHTML: (el) => el.getAttribute('data-anchor'), renderHTML: (a) => (a.anchor ? { 'data-anchor': a.anchor, id: a.anchor } : {}) } } },
    { types: ['paragraph'], attributes: {
      caption: { default: null, keepOnSplit: false, parseHTML: (el) => (el.classList.contains('doc-caption') ? true : null), renderHTML: (a) => (a.caption ? { class: 'doc-caption' } : {}) },
      dropCap: { default: null, keepOnSplit: false, parseHTML: (el) => Number(el.getAttribute('data-dropcap')) || null, renderHTML: (a) => (a.dropCap ? { class: 'drop-cap', 'data-dropcap': a.dropCap, style: `--dc:${a.dropCap}` } : {}) },
    } },
  ],
  addCommands() {
    return {
      // La légende va sous le bloc sélectionné (image, tableau), ou à l'emplacement du curseur.
      insertCaption: (label) => ({ state, tr, dispatch }) => {
        const { $from, $to } = state.selection, s = state.schema;
        const name = CAPTIONS.find((c) => c.label === label)?.name ?? label;
        const node = s.nodes.paragraph.create({ caption: true, textAlign: 'center' }, [s.text(`${label} `), s.nodes.seqField.create({ name }), s.text($L(' : '))]);
        if (dispatch) {
          const empty = $from.parent.isTextblock && !$from.parent.content.size && $from.depth === 1;
          const at = empty ? $from.before(1) : $to.depth ? $to.after(1) : $to.pos + ($to.nodeAfter?.isBlock && $from.pos === $to.pos ? $to.nodeAfter.nodeSize : 0);
          if (empty) tr.replaceWith(at, at + $from.parent.nodeSize, node); else tr.insert(at, node);
          tr.setSelection(Selection.near(tr.doc.resolve(at + node.nodeSize - 1), -1)).scrollIntoView();
        }
        return true;
      },
    };
  },
  addProseMirrorPlugins: () => [new Plugin<DecorationSet>({
    key: endKey,
    state: { init: (_c, s) => endnotes(s), apply: (tr, set, _o, s) => (tr.docChanged || tr.getMeta(refreshSections) ? endnotes(s) : set) },
    props: { decorations: (s) => endKey.getState(s) },
  })],
});

/** Copie du document où les champs sont remplacés par leur texte (RTF, page web, texte brut). `notes` : les notes y sont écrites à la fin. */
export function flattenFields(json: JSONContent, page: PageSettings, opts: { notes?: boolean; math?: boolean } = {}): JSONContent {
  const info = computeFields(json, page, pageOfAnchor), values = new Map(info.values.map((v) => [v.node, v]));
  const biblio = bibliography(page, info.cited);
  const map = (n: JSONContent): JSONContent[] => {
    const v = values.get(n);
    if (v?.name === 'bibliography') return [{ type: 'heading', attrs: { level: 1 }, content: [{ type: 'text', text: $L('Bibliographie') }] },
      ...biblio.map((e) => ({ type: 'paragraph', content: e.map((x) => ({ type: 'text', text: x.t, ...(x.i ? { marks: [{ type: 'italic' }] } : {}) })) }))];
    if (v?.name === 'footnote' && !opts.notes) return [n];
    if (n.type === 'equation' && !opts.math) return [{ type: 'text', text: toLinear(parseTex(String(n.attrs?.tex ?? ''))).replace(/\s+/g, ' ').trim() || ' ', marks: n.marks }];
    if (v) return v.text ? [{ type: 'text', text: v.text, marks: v.name === 'footnote' ? [{ type: 'superscript' }] : n.marks }] : [];
    return [n.content ? { ...n, content: n.content.flatMap(map) } : n];
  };
  const out = map(json)[0];
  const all = [...info.footnotes, ...info.endnotes];
  if (opts.notes && all.length) out.content = [...(out.content ?? []), { type: 'horizontalRule' }, ...all.map((e) => ({ type: 'paragraph', content: [{ type: 'text', text: e.n, marks: [{ type: 'superscript' }] }, { type: 'text', text: ` ${e.text}` }] }))];
  return out;
}
