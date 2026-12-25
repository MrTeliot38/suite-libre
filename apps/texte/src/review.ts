// Révision : commentaires et suivi des modifications (ajouts, suppressions, marques de paragraphe), comme dans Word.
// Tout est dans le document (marques et attributs) : annulation, brouillons et onglets fonctionnent sans rien de plus.
// SPDX-License-Identifier: MPL-2.0
import { $L, locale } from '@suite/ui/i18n';
import { Extension, Mark, mergeAttributes, type Editor, type JSONContent } from '@tiptap/core';
import type { Mark as PMMark, Node as PMNode, Schema } from '@tiptap/pm/model';
import { Fragment, Slice } from '@tiptap/pm/model';
import { EditorState, NodeSelection, Plugin, PluginKey, TextSelection, type Transaction } from '@tiptap/pm/state';
import { ReplaceAroundStep, ReplaceStep, Step } from '@tiptap/pm/transform';
import { Decoration, DecorationSet } from '@tiptap/pm/view';

export interface Stamp { author: string; date: string }
export interface Reply extends Stamp { text: string }
export interface CommentData extends Reply { done?: boolean; replies?: Reply[] }
export interface CommentItem { id: string; data: CommentData; from: number; to: number; quote: string }
export type RevKind = 'insertion' | 'deletion';
export interface Change extends Stamp { kind: RevKind; from: number; to: number; text: string }
/** Marque de fin de paragraphe ajoutée ou supprimée. */
export interface ParaMark extends Stamp { kind: 'ins' | 'del' }

/** Transaction à ne pas suivre (accepter, refuser, commenter…). */
export const SKIP = 'review:skip';
const COLORS = ['#B3261E', '#1F5FBF', '#1B7A3D', '#8A3FA0', '#8F5200', '#00707A'];
export const authorColor = (name: string): string => COLORS[[...name].reduce((n, c) => (n * 31 + c.charCodeAt(0)) >>> 0, 0) % COLORS.length];
/** Date à la minute près, comme Word : les frappes voisines forment une seule modification. */
export const stampNow = (): string => `${new Date().toISOString().slice(0, 16)}:00Z`;
export const formatStamp = (date: string): string => {
  const d = new Date(date);
  return Number.isNaN(d.getTime()) ? '' : d.toLocaleString(locale, { day: 'numeric', month: 'short', year: d.getFullYear() === new Date().getFullYear() ? undefined : 'numeric', hour: '2-digit', minute: '2-digit' });
};
export const initials = (name: string): string => name.split(/[\s-]+/).filter(Boolean).slice(0, 3).map((w) => w[0].toUpperCase()).join('') || '?';

// ---------- Marques ----------
const stampAttrs = {
  author: { default: '', parseHTML: (el: HTMLElement) => el.dataset.author ?? '', renderHTML: () => ({}) },
  date: { default: '', parseHTML: (el: HTMLElement) => el.dataset.date ?? '', renderHTML: () => ({}) },
};
const revHtml = (kind: RevKind, a: Record<string, unknown>) => ({
  class: `tc tc-${kind === 'insertion' ? 'ins' : 'del'}`, 'data-tc': '', 'data-author': a.author, 'data-date': a.date,
  style: `--tc:${authorColor(String(a.author))}`, title: $L('{0} de {1}, {2}', kind === 'insertion' ? $L('Ajout') : $L('Suppression'), a.author, formatStamp(String(a.date))),
});
export const Insertion = Mark.create({
  name: 'insertion', inclusive: false, priority: 60,
  addAttributes: () => stampAttrs,
  parseHTML: () => [{ tag: 'ins[data-tc]', priority: 100 }],
  renderHTML: ({ mark }) => ['ins', revHtml('insertion', mark.attrs), 0],
});
export const Deletion = Mark.create({
  name: 'deletion', inclusive: false, priority: 61,
  addAttributes: () => stampAttrs,
  parseHTML: () => [{ tag: 'del[data-tc]', priority: 100 }],
  renderHTML: ({ mark }) => ['del', revHtml('deletion', mark.attrs), 0],
});
export const Comment = Mark.create({
  name: 'comment', inclusive: false, excludes: '', priority: 59,
  addAttributes: () => ({
    id: { default: '', parseHTML: (el) => el.dataset.comment ?? '', renderHTML: (a) => ({ 'data-comment': a.id }) },
    data: { default: null, parseHTML: (el) => { try { return JSON.parse(el.dataset.data ?? 'null'); } catch { return null; } },
      renderHTML: (a) => ({ 'data-data': JSON.stringify(a.data), class: `cmt${(a.data as CommentData | null)?.done ? ' cmt-done' : ''}` }) },
  }),
  parseHTML: () => [{ tag: 'span[data-comment]', priority: 100 }],
  renderHTML: ({ HTMLAttributes }) => ['span', mergeAttributes(HTMLAttributes), 0],
});

// ---------- Outils sur le document ----------
const BARRIER = new Set(['tableCell', 'tableHeader', 'doc']);
/** Paragraphe qui serait fusionné si l'on supprimait la fin de celui-ci (jamais d'une cellule à l'autre). */
function nextTextblock(doc: PMNode, pos: number): { pos: number; node: PMNode } | null {
  let $p = doc.resolve(pos + doc.nodeAt(pos)!.nodeSize);
  while (!$p.nodeAfter) {
    if (!$p.depth || BARRIER.has($p.parent.type.name)) return null;
    $p = doc.resolve($p.after());
  }
  let at = $p.pos, node: PMNode | null = $p.nodeAfter;
  while (node && !node.isTextblock) {
    if (node.isAtom || node.type.name === 'table') return null;
    at++;
    node = node.firstChild;
  }
  return node ? { pos: at, node } : null;
}
/** Retire pour de bon des passages et fusionne des paragraphes avec le suivant (positions dans tr.doc). */
function removeRanges(tr: Transaction, kills: [number, number][], joins: number[]): void {
  type Op = { at: number; run: () => void };
  const ops: Op[] = kills.map(([a, b]) => ({ at: a, run: () => { tr.delete(a, b); } }));
  for (const pos of joins) {
    const node = tr.doc.nodeAt(pos)!, end = pos + 1 + node.content.size;
    const dead = kills.reduce((n, [a, b]) => n + Math.max(0, Math.min(b, end) - Math.max(a, pos + 1)), 0) >= node.content.size;
    ops.push({ at: end, run: () => {
      const next = nextTextblock(tr.doc, pos);
      if (!next) { tr.setNodeAttribute(pos, 'pmark', null); return; }
      const { type, attrs } = next.node;
      const before = tr.doc.content.size;
      tr.delete(end, next.pos + 1);
      if (tr.doc.content.size === before) { tr.setNodeAttribute(pos, 'pmark', null); return; }
      // Un paragraphe vidé disparaît : c'est la mise en forme du suivant qui reste.
      if (dead) tr.setNodeMarkup(pos, type, attrs); else tr.setNodeAttribute(pos, 'pmark', attrs.pmark ?? null);
    } });
  }
  for (const o of ops.sort((x, y) => y.at - x.at)) o.run();
}

// ---------- Suivi : chaque modification devient un ajout ou une suppression marquée ----------
const BLOCKS_OK = new Set(['paragraph', 'heading', 'bulletList', 'orderedList', 'listItem', 'blockquote']);
const simple = (f: Fragment): boolean => {
  let ok = true;
  f.descendants((n) => { if (!n.isInline && !BLOCKS_OK.has(n.type.name)) ok = false; return ok; });
  return ok;
};
function canTrack(step: ReplaceStep, doc: PMNode, schema: Schema): boolean {
  const { from, to, slice } = step;
  const $f = doc.resolve(from), $t = doc.resolve(to);
  for (const $p of [$f, $t]) if ($p.parent.inlineContent && !$p.parent.type.allowsMarkType(schema.marks.insertion)) return false;
  if (!simple(slice.content)) return false;
  // Réglage d'une forme, d'une image… : l'objet est remplacé par lui-même.
  if (slice.content.childCount === 1 && slice.content.firstChild!.isLeaf && !slice.content.firstChild!.isText && $f.nodeAfter?.type === slice.content.firstChild!.type && to - from === 1) return false;
  if (from < to && !$f.parent.inlineContent && !$t.parent.inlineContent) {
    // Seulement des objets entiers (tableau, ligne, image…) : supprimés sans suivi. Mêlés à du texte, on suit le texte.
    let objects = false, text = false;
    doc.nodesBetween(from, to, (n, pos) => {
      if (!n.isInline && pos >= from && pos + n.nodeSize <= to && !BLOCKS_OK.has(n.type.name)) { objects = true; return false; }
      if (n.isTextblock && n.content.size) text = true;
      return true;
    });
    if (objects && !text) return false;
  }
  return true;
}
const inlineIn = (f: Fragment): boolean => { let yes = false; f.descendants((n) => { if (n.isInline) yes = true; return !yes; }); return yes; };
/** Remplacement à cheval sur des blocs différents : l'éditeur déplace la fin du dernier bloc ; pour le suivi, c'est une suppression et un ajout. */
function plainStep(step: Step, doc: PMNode): Step {
  // Suppression à cheval sur plusieurs blocs : le morceau de structure ajouté, vide, ne sert qu'à refermer la liste ou le tableau.
  if (step instanceof ReplaceStep && step.slice.size && step.from < step.to && !inlineIn(step.slice.content) && doc.textBetween(step.from, step.to)
    && !(doc.resolve(step.from).sameParent(doc.resolve(step.to)) && doc.resolve(step.from).parent.inlineContent)) return new ReplaceStep(step.from, step.to, Slice.empty);
  if (step instanceof ReplaceStep && step.slice.size && step.from < step.to && !doc.resolve(step.from).sameParent(doc.resolve(step.to))) {
    // La fin du dernier bloc, gardée, a été recopiée dans l'ajout : seul ce qui la précède est supprimé.
    const text = step.slice.content.textBetween(0, step.slice.content.size), $to = doc.resolve(step.to);
    const kept = $to.parent.inlineContent ? $to.parent.textBetween(Math.max(0, $to.parentOffset - text.length), $to.parentOffset) : '';
    if (text && kept === text) return new ReplaceStep(step.from, step.to - text.length, Slice.empty);
  }
  if (!(step instanceof ReplaceAroundStep) || !(doc.textBetween(step.from, step.gapFrom) + doc.textBetween(step.gapTo, step.to))) return step;
  const inline: PMNode[] = [];
  step.slice.content.descendants((n) => { if (n.isInline) inline.push(n); return !n.isInline; });
  return new ReplaceStep(step.from, step.gapFrom, new Slice(Fragment.from(inline), 0, 0));
}
type MapFn = (p: number, assoc: number) => number;

export function trackTransaction(tr: Transaction, state: EditorState, author: string): Transaction {
  if (!tr.docChanged || tr.getMeta(SKIP) || tr.getMeta('history$') || tr.getMeta('addToHistory') === false) return tr;
  const { schema } = state;
  const steps = tr.steps.map((s, i) => plainStep(s, tr.docs[i]));
  if (!steps.some((s, i) => s instanceof ReplaceStep && canTrack(s, tr.docs[i], schema))) return tr;
  // Paragraphe seulement déplacé (sortir d'une liste, rejoindre un élément…) : le texte n'a pas changé.
  if (tr.steps.length > 1 && steps.some((s) => s instanceof ReplaceStep && s.slice.content.textBetween(0, s.slice.content.size)) && tr.doc.textContent === state.doc.textContent) return tr;
  const out = state.tr;
  const stamp: Stamp = { author, date: stampNow() };
  const ins = schema.marks.insertion.create(stamp), del = schema.marks.deletion.create(stamp);
  const own = (m: PMMark | undefined) => m?.attrs.author === author;
  let prev: MapFn = (p) => p;

  steps.forEach((step, i) => {
    const start = out.steps.length, old = prev;
    const since = (p: number, assoc: number, end = out.steps.length) => out.mapping.slice(start, end).map(p, assoc);
    if (!(step instanceof ReplaceStep) || !canTrack(step, tr.docs[i], schema)) {
      const json = step.toJSON() as Record<string, unknown>;
      for (const k of ['from', 'gapFrom', 'pos']) if (typeof json[k] === 'number') json[k] = old(json[k], 1);
      for (const k of ['to', 'gapTo']) if (typeof json[k] === 'number') json[k] = Math.max(json[k === 'to' ? 'from' : 'gapFrom'] as number, old(json[k], json.from === json.to ? 1 : -1));
      out.maybeStep(Step.fromJSON(schema, json));
      const inv = step.getMap().invert(), end = out.steps.length;
      prev = (p, assoc) => since(old(inv.map(p, assoc), assoc), assoc, end);
      return;
    }
    const size = step.slice.size;
    const from = old(step.from, 1);
    let at = step.from === step.to ? from : Math.max(from, old(step.to, -1));
    // 1. Le texte retiré reste, barré ; ce que l'on a soi-même ajouté disparaît vraiment.
    if (from < at) {
      const to = at, kills: [number, number][] = [], joins: number[] = [], marks: [number, number][] = [], paras: number[] = [];
      out.doc.nodesBetween(from, to, (node, pos) => {
        if (node.isInline) {
          const a = Math.max(from, pos), b = Math.min(to, pos + node.nodeSize);
          if (a < b) { if (own(schema.marks.insertion.isInSet(node.marks))) kills.push([a, b]); else if (!schema.marks.deletion.isInSet(node.marks)) marks.push([a, b]); }
          return false;
        }
        if (node.isTextblock) {
          const end = pos + 1 + node.content.size;
          if (from <= end && to > end && nextTextblock(out.doc, pos)) {
            const pm = node.attrs.pmark as ParaMark | null;
            if (pm?.kind === 'ins' && pm.author === author) joins.push(pos); else if (pm?.kind !== 'del') paras.push(pos);
          }
          return true;
        }
        if (node.isAtom && pos >= from && pos + node.nodeSize <= to) { kills.push([pos, pos + node.nodeSize]); return false; }
        return true;
      });
      for (const [a, b] of marks) out.addMark(a, b, del);
      for (const p of paras) out.setNodeAttribute(p, 'pmark', { kind: 'del', ...stamp });
      removeRanges(out, kills, joins);
      at = since(to, 1);
    }
    // 2. Le nouveau texte est ajouté après, marqué comme ajout.
    let insertAt = at, inserted = 0;
    if (size) {
      if (!out.doc.resolve(at).parent.inlineContent && step.slice.content.firstChild?.isInline) at = TextSelection.near(out.doc.resolve(at), -1).from;
      insertAt = at;
      const wasPara = out.doc.resolve(at).parent.inlineContent ? out.doc.resolve(at).parent.attrs.pmark ?? null : null;
      const before = out.doc.content.size;
      out.replace(at, at, step.slice);
      inserted = out.doc.content.size - before;
      const end = at + inserted;
      if (inserted > 0) {
        out.removeMark(at, end, schema.marks.deletion);
        out.removeMark(at, end, schema.marks.insertion);
        out.addMark(at, end, ins);
        const split: number[] = [];
        out.doc.nodesBetween(at, end, (node, pos) => {
          if (!node.isTextblock) return !node.isInline;
          const close = pos + 1 + node.content.size;
          if (close >= at && close < end) split.push(pos);
          else if (split.length && (node.attrs.pmark ?? null) !== wasPara) out.setNodeAttribute(pos, 'pmark', wasPara);
          return false;
        });
        for (const p of split) out.setNodeAttribute(p, 'pmark', { kind: 'ins', ...stamp });
      }
    }
    const end = out.steps.length, f = step.from, t = step.to;
    prev = (p, assoc) => {
      if (size && p >= f && p <= f + size && !(p === f && assoc < 0)) return insertAt + Math.min(inserted, p - f);
      if (p < f || (p === f && assoc < 0)) return since(old(p, assoc), assoc, end);
      return since(old(p - size + (t - f), assoc), assoc, end);
    };
  });

  // Curseur : avant le texte barré (Retour arrière), après lui (Suppr), après l'ajout.
  const sel = tr.selection, last = steps[steps.length - 1];
  const forward = state.selection.empty && last instanceof ReplaceStep && !last.slice.size && last.from >= state.selection.head;
  try {
    if (sel instanceof NodeSelection) out.setSelection(NodeSelection.create(out.doc, prev(sel.from, 1)));
    else if (sel instanceof TextSelection) out.setSelection(TextSelection.between(out.doc.resolve(prev(sel.anchor, forward ? 1 : -1)), out.doc.resolve(prev(sel.head, forward ? 1 : -1))));
  } catch { /* la sélection suit d'elle-même */ }
  if (tr.storedMarksSet) out.setStoredMarks(tr.storedMarks);
  if (tr.scrolledIntoView) out.scrollIntoView();
  for (const [k, v] of Object.entries((tr as unknown as { meta: Record<string, unknown> }).meta)) out.setMeta(k, v);
  return out;
}

// ---------- Copier, coller : le texte sans marques de révision ----------
function cleanFragment(f: Fragment): Fragment {
  const out: PMNode[] = [];
  f.forEach((n) => {
    if (n.isInline && n.marks.some((m) => m.type.name === 'deletion')) return;
    const marks = n.marks.filter((m) => !['insertion', 'deletion', 'comment'].includes(m.type.name));
    if (n.isText) out.push(n.mark(marks));
    else if (n.isLeaf) out.push(n.mark(marks));
    else out.push(n.type.create(n.attrs.pmark ? { ...n.attrs, pmark: null } : n.attrs, cleanFragment(n.content), marks));
  });
  return Fragment.from(out);
}
const cleanSlice = (s: Slice) => { const c = cleanFragment(s.content); return c.eq(s.content) ? s : new Slice(c, Math.min(s.openStart, depthOf(c, true)), Math.min(s.openEnd, depthOf(c, false))); };
function depthOf(f: Fragment, first: boolean): number {
  let d = 0;
  for (let n = first ? f.firstChild : f.lastChild; n && !n.isLeaf; n = first ? n.firstChild : n.lastChild) d++;
  return d;
}

const activeKey = new PluginKey<string | null>('activeComment');
export interface ReviewOptions { tracking: () => boolean; author: () => string }
export const Review = Extension.create<ReviewOptions>({
  name: 'review',
  addOptions: () => ({ tracking: () => false, author: () => '' }),
  addExtensions: () => [Insertion, Deletion, Comment],
  addGlobalAttributes: () => [{ types: ['paragraph', 'heading'], attributes: { pmark: {
    default: null, keepOnSplit: false,
    parseHTML: (el) => { try { return JSON.parse(el.dataset.pmark ?? 'null'); } catch { return null; } },
    renderHTML: (a) => { const p = a.pmark as ParaMark | null; return p ? { 'data-pmark': JSON.stringify(p), 'data-pk': p.kind, style: `--tc:${authorColor(p.author)}` } : {}; },
  } } }],
  dispatchTransaction({ transaction, next }) {
    next(this.options.tracking() ? trackTransaction(transaction, this.editor.state, this.options.author()) : transaction);
  },
  addProseMirrorPlugins() {
    const { tracking, author } = this.options;
    return [new Plugin<string | null>({
      key: activeKey,
      state: { init: () => null, apply: (tr, v) => { const m = tr.getMeta(activeKey) as { id: string | null } | undefined; return m ? m.id : v; } },
      props: {
        decorations(s) {
          const id = activeKey.getState(s);
          const c = id && comments(s.doc).find((x) => x.id === id);
          return c ? DecorationSet.create(s.doc, [Decoration.inline(c.from, c.to, { class: 'cmt-active' })]) : null;
        },
        transformPasted: cleanSlice, transformCopied: cleanSlice,
      },
      // La frappe suivante porte déjà la marque d'ajout : les claviers à prédiction (Android, iPad) ne sont pas interrompus.
      appendTransaction(_trs, _old, s) {
        const { $from, empty } = s.selection;
        const { insertion, deletion } = s.schema.marks;
        if (!empty || !$from.parent.inlineContent || !$from.parent.type.allowsMarkType(insertion)) return null;
        const cur = s.storedMarks ?? $from.marks();
        const struck = cur.some((m) => m.type === deletion), mine = cur.some((m) => m.type === insertion && m.attrs.author === author());
        if (!struck && (!tracking() || mine)) return null;
        const keep = cur.filter((m) => m.type !== deletion && m.type !== insertion);
        return s.tr.setStoredMarks(tracking() ? insertion.create({ author: author(), date: stampNow() }).addToSet(keep) : keep);
      },
    })];
  },
});

// ---------- Commentaires ----------
const commentCache = new WeakMap<PMNode, CommentItem[]>();
export function comments(doc: PMNode): CommentItem[] {
  const hit = commentCache.get(doc);
  if (hit) return hit;
  const map = new Map<string, CommentItem>();
  doc.descendants((n, pos) => {
    if (!n.isInline) return;
    for (const m of n.marks) {
      if (m.type.name !== 'comment' || !m.attrs.data) continue;
      const c = map.get(m.attrs.id);
      const t = n.isText ? n.text! : ' ';
      if (c) { if (pos > c.to) c.quote += ' '; c.to = pos + n.nodeSize; c.quote += t; } else map.set(m.attrs.id, { id: m.attrs.id, data: m.attrs.data, from: pos, to: pos + n.nodeSize, quote: t });
    }
  });
  const list = [...map.values()];
  commentCache.set(doc, list);
  return list;
}
export const newCommentId = () => `c${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`;
export function addComment(editor: Editor, from: number, to: number, data: CommentData): string {
  const id = newCommentId();
  editor.view.dispatch(editor.state.tr.addMark(from, to, editor.schema.marks.comment.create({ id, data })).setMeta(SKIP, true));
  return id;
}
/** Change un commentaire (réponse, résolu, texte) ou l'efface (`null`). */
export function updateComment(editor: Editor, id: string, data: CommentData | null): void {
  const tr = editor.state.tr.setMeta(SKIP, true);
  editor.state.doc.descendants((n, pos) => {
    const m = n.isInline && n.marks.find((x) => x.type.name === 'comment' && x.attrs.id === id);
    if (!m) return;
    tr.removeMark(pos, pos + n.nodeSize, m);
    if (data) tr.addMark(pos, pos + n.nodeSize, m.type.create({ id, data }));
  });
  if (tr.docChanged) editor.view.dispatch(tr);
}
export function activateComment(editor: Editor, id: string | null): void {
  if (activeKey.getState(editor.state) !== id) editor.view.dispatch(editor.state.tr.setMeta(activeKey, { id }).setMeta('addToHistory', false));
}
export const commentAt = (state: EditorState): string | null => {
  const { from, $from } = state.selection;
  const m = [...$from.marks(), ...($from.nodeAfter?.marks ?? [])].filter((x) => x.type.name === 'comment');
  return m.length ? (m[m.length - 1].attrs.id as string) : comments(state.doc).find((c) => c.from <= from && from <= c.to && state.selection.empty === false)?.id ?? null;
};

// ---------- Modifications suivies ----------
const changeCache = new WeakMap<PMNode, Change[]>();
export function changes(doc: PMNode): Change[] {
  const hit = changeCache.get(doc);
  if (hit) return hit;
  const list: Change[] = [];
  const open: Partial<Record<RevKind, Change>> = {};
  const feed = (kind: RevKind, stamp: Stamp | null, from: number, to: number, text: string) => {
    const cur = open[kind];
    if (!stamp) { open[kind] = undefined; return; }
    if (cur && cur.author === stamp.author) { cur.to = to; cur.text += text; return; }
    open[kind] = { kind, author: stamp.author, date: stamp.date, from, to, text };
    list.push(open[kind]!);
  };
  doc.descendants((node, pos) => {
    if (node.isAtom && node.isBlock) { open.insertion = open.deletion = undefined; return false; }
    if (!node.isTextblock) return true;
    node.forEach((c, off) => {
      const at = pos + 1 + off;
      for (const kind of ['insertion', 'deletion'] as const) {
        const m = c.marks.find((x) => x.type.name === kind);
        feed(kind, m ? (m.attrs as Stamp) : null, at, at + c.nodeSize, c.isText ? c.text! : ' ');
      }
    });
    const p = node.attrs.pmark as ParaMark | null, end = pos + 1 + node.content.size;
    feed('insertion', p?.kind === 'ins' ? p : null, end, end + 1, '¶');
    feed('deletion', p?.kind === 'del' ? p : null, end, end + 1, '¶');
    return false;
  });
  list.sort((x, y) => x.from - y.from);
  changeCache.set(doc, list);
  return list;
}
/** Accepte ou refuse les modifications d'un passage (tout le document par défaut). */
export function resolveChanges(tr: Transaction, accept: boolean, range?: { from: number; to: number; kind?: RevKind }): Transaction {
  const from = range?.from ?? 0, to = range?.to ?? tr.doc.content.size;
  const { insertion, deletion } = tr.doc.type.schema.marks;
  const kills: [number, number][] = [], joins: number[] = [], clear: [number, number, PMMark][] = [], paras: number[] = [];
  tr.doc.nodesBetween(from, to, (node, pos) => {
    if (node.isInline) {
      const a = Math.max(from, pos), b = Math.min(to, pos + node.nodeSize);
      if (a >= b) return false;
      const i = range?.kind !== 'deletion' ? insertion.isInSet(node.marks) : undefined, d = range?.kind !== 'insertion' ? deletion.isInSet(node.marks) : undefined;
      if (accept ? d : i) kills.push([a, b]);
      else for (const m of [i, d]) if (m) clear.push([a, b, m]);
      return false;
    }
    const p = node.attrs.pmark as ParaMark | null, end = pos + 1 + node.content.size;
    if (node.isTextblock && p && from <= end && to > end && (!range?.kind || (range.kind === 'insertion') === (p.kind === 'ins'))) {
      if (accept === (p.kind === 'del')) joins.push(pos); else paras.push(pos);
    }
    return true;
  });
  for (const [a, b, m] of clear) tr.removeMark(a, b, m);
  for (const p of paras) tr.setNodeAttribute(p, 'pmark', null);
  removeRanges(tr, kills, joins);
  return tr.setMeta(SKIP, true);
}
/** Le document tel qu'il serait une fois tout accepté, sans commentaires (formats qui ne gardent pas la révision). */
export function finalDoc(state: Pick<EditorState, 'doc' | 'schema'>): PMNode {
  const tr = resolveChanges(EditorState.create({ doc: state.doc }).tr, true);
  tr.removeMark(0, tr.doc.content.size, state.schema.marks.comment);
  return tr.doc;
}
export const hasReview = (doc: PMNode): boolean => changes(doc).length > 0 || comments(doc).length > 0;

/** Pour les exports : premier et dernier morceau de texte de chaque commentaire. */
export function commentRanges(json: JSONContent): { list: { id: string; data: CommentData }[]; starts: Map<JSONContent, number[]>; ends: Map<JSONContent, number[]> } {
  const list: { id: string; data: CommentData; first: JSONContent; last: JSONContent }[] = [];
  const walk = (n: JSONContent) => {
    for (const m of n.marks ?? []) if (m.type === 'comment' && m.attrs?.data) {
      const c = list.find((x) => x.id === m.attrs!.id);
      if (c) c.last = n; else list.push({ id: m.attrs.id, data: m.attrs.data, first: n, last: n });
    }
    n.content?.forEach(walk);
  };
  walk(json);
  const starts = new Map<JSONContent, number[]>(), ends = new Map<JSONContent, number[]>();
  list.forEach((c, i) => { starts.set(c.first, [...(starts.get(c.first) ?? []), i]); ends.set(c.last, [...(ends.get(c.last) ?? []), i]); });
  return { list, starts, ends };
}
