// Comparer deux versions d'un document : les différences deviennent des modifications suivies.
// SPDX-License-Identifier: MPL-2.0
import type { JSONContent } from '@tiptap/core';
import type { Stamp } from './review';

type Op<T> = { op: 'same'; a: T; b: T } | { op: 'del'; a: T } | { op: 'ins'; b: T };
/** Plus longue suite commune ; les débuts et fins identiques sont mis de côté avant le calcul. */
export function diff<T>(a: T[], b: T[], eq: (x: T, y: T) => boolean): Op<T>[] {
  let s = 0, e = 0;
  while (s < a.length && s < b.length && eq(a[s], b[s])) s++;
  while (e < a.length - s && e < b.length - s && eq(a[a.length - 1 - e], b[b.length - 1 - e])) e++;
  const A = a.slice(s, a.length - e), B = b.slice(s, b.length - e), n = A.length, m = B.length, mid: Op<T>[] = [];
  if (n * m > 25e6) mid.push(...A.map((x): Op<T> => ({ op: 'del', a: x })), ...B.map((x): Op<T> => ({ op: 'ins', b: x })));
  else {
    const L = new Uint32Array((n + 1) * (m + 1)), W = m + 1;
    for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) L[i * W + j] = eq(A[i], B[j]) ? L[(i + 1) * W + j + 1] + 1 : Math.max(L[(i + 1) * W + j], L[i * W + j + 1]);
    let i = 0, j = 0;
    while (i < n || j < m) {
      if (i < n && j < m && eq(A[i], B[j])) mid.push({ op: 'same', a: A[i++], b: B[j++] });
      else if (i < n && (j >= m || L[(i + 1) * W + j] >= L[i * W + j + 1])) mid.push({ op: 'del', a: A[i++] });
      else mid.push({ op: 'ins', b: B[j++] });
    }
  }
  return [...a.slice(0, s).map((x, i): Op<T> => ({ op: 'same', a: x, b: b[i] })), ...mid, ...a.slice(a.length - e).map((x, i): Op<T> => ({ op: 'same', a: x, b: b[b.length - e + i] }))];
}

const isText = (n: JSONContent) => n.type === 'paragraph' || n.type === 'heading';
const LISTS = new Set(['bulletList', 'orderedList', 'listItem', 'blockquote']);
/** Texte d'un bloc, objets compris (une image changée compte comme une différence). */
export const textOf = (n: JSONContent): string => (n.type === 'text' ? n.text ?? '' : n.content ? n.content.map(textOf).join(n.content[0]?.type === 'text' ? '' : '\n') : n.type === 'paragraph' || n.type === 'heading' ? '' : `\u0001${n.type}${JSON.stringify(n.attrs ?? {})}`);
const words = (s: string): string[] => s.toLowerCase().match(/[\p{L}\d]+/gu) ?? [];
/** Part de mots communs, entre 0 et 1. */
function likeness(a: string, b: string): number {
  if (a === b) return 1;
  const x = words(a), y = words(b);
  if (!x.length || !y.length) return 0;
  const count = new Map<string, number>();
  for (const w of x) count.set(w, (count.get(w) ?? 0) + 1);
  let both = 0;
  for (const w of y) { const c = count.get(w) ?? 0; if (c) { both++; count.set(w, c - 1); } }
  return (2 * both) / (x.length + y.length);
}
/** Mots, espaces et signes d'un paragraphe, chacun avec sa mise en forme. */
const tokens = (n: JSONContent): JSONContent[] => (n.content ?? []).flatMap((c) => (c.type === 'text' ? (c.text!.match(/[\p{L}\d’']+|\s+|[^\s\p{L}\d]/gu) ?? []).map((t) => ({ ...c, text: t })) : [c]));
const clean = (n: JSONContent): JSONContent => ({ ...n, ...(n.marks ? { marks: n.marks.filter((m) => !['insertion', 'deletion', 'comment'].includes(m.type)) } : {}), ...(n.attrs && 'pmark' in n.attrs ? { attrs: { ...n.attrs, pmark: null } } : {}), ...(n.content ? { content: n.content.map(clean) } : {}) });

export interface CompareResult { doc: JSONContent; changes: number }
/** `before` et `after` : versions sans suivi (révisions acceptées). Le résultat est `after`, avec ce qui a changé marqué. */
export function compareDocs(before: JSONContent, after: JSONContent, stamp: Stamp): CompareResult {
  let changes = 0;
  const mark = (n: JSONContent, type: 'insertion' | 'deletion'): JSONContent => ({ ...n, marks: [...(n.marks ?? []), { type, attrs: { ...stamp } }] });
  const flat = (list: JSONContent[]): JSONContent[] => {
    const out: JSONContent[] = [];
    for (const n of list) {
      const p = out.at(-1);
      if (n.type === 'text' && p?.type === 'text' && JSON.stringify(p.marks ?? []) === JSON.stringify(n.marks ?? [])) p.text += n.text!; else out.push({ ...n });
    }
    return out;
  };
  const whole = (n: JSONContent, kind: 'insertion' | 'deletion'): JSONContent => {
    if (isText(n)) return { ...n, attrs: { ...n.attrs, pmark: { kind: kind === 'insertion' ? 'ins' : 'del', ...stamp } }, ...(n.content ? { content: n.content.map((c) => mark(c, kind)) } : {}) };
    return n.content ? { ...n, content: n.content.map((c) => whole(c, kind)) } : n;
  };
  const merge = (a: JSONContent, b: JSONContent): JSONContent => {
    if (isText(a) && isText(b)) {
      const ops = diff(tokens(a), tokens(b), (x, y) => x.type === y.type && (x.type === 'text' ? x.text === y.text : JSON.stringify(x.attrs) === JSON.stringify(y.attrs)));
      if (!ops.some((o) => o.op !== 'same')) return b;
      // Une espace commune entre deux mots changés rejoint le changement : la lecture est plus claire.
      for (let i = 1; i < ops.length - 1; i++) {
        const o = ops[i];
        if (o.op === 'same' && o.a.type === 'text' && /^\s+$/.test(o.a.text!) && ops[i - 1].op !== 'same' && ops[i + 1].op !== 'same') ops.splice(i, 1, { op: 'del', a: o.a }, { op: 'ins', b: o.b });
      }
      const out: JSONContent[] = [];
      for (let i = 0; i < ops.length;) {
        const o = ops[i];
        if (o.op === 'same') { out.push(o.b); i++; continue; }
        const dels: JSONContent[] = [], ins: JSONContent[] = [];
        for (; i < ops.length && ops[i].op !== 'same'; i++) { const x = ops[i]; if (x.op === 'del') dels.push(mark(x.a, 'deletion')); else if (x.op === 'ins') ins.push(mark(x.b, 'insertion')); }
        changes += (dels.length ? 1 : 0) + (ins.length ? 1 : 0);
        out.push(...dels, ...ins);
      }
      return { ...b, content: flat(out) };
    }
    if (a.type === b.type && a.content && b.content && (LISTS.has(a.type!) || a.type!.startsWith('table'))) return { ...b, content: walk(a.content, b.content) };
    return b;
  };
  const alike = (a: JSONContent, b: JSONContent): number => (isText(a) && isText(b) ? likeness(textOf(a), textOf(b)) : a.type !== b.type ? 0 : a.type!.startsWith('table') || LISTS.has(a.type!) ? Math.max(0.2, likeness(textOf(a), textOf(b))) : 0);
  const walk = (A: JSONContent[], B: JSONContent[]): JSONContent[] => {
    const ops = diff(A, B, (x, y) => x.type === y.type && textOf(x) === textOf(y)), out: JSONContent[] = [];
    for (let i = 0; i < ops.length;) {
      const o = ops[i];
      if (o.op === 'same') { out.push(o.b); i++; continue; }
      const dels: JSONContent[] = [], ins: JSONContent[] = [];
      for (; i < ops.length && ops[i].op !== 'same'; i++) { const x = ops[i]; if (x.op === 'del') dels.push(x.a); else if (x.op === 'ins') ins.push(x.b); }
      // Blocs qui se ressemblent : on compare leurs mots ; les autres sont ajoutés ou supprimés en entier.
      let d = 0;
      for (const b of ins) {
        let best = -1, score = 0.34;
        for (let k = d; k < dels.length; k++) { const s = alike(dels[k], b) - (LISTS.has(b.type!) || b.type!.startsWith('table') ? -0.2 : 0); if (s > score) { score = s; best = k; } }
        if (best < 0) { changes++; out.push(whole(b, 'insertion')); continue; }
        for (; d < best; d++) { changes++; out.push(whole(dels[d], 'deletion')); }
        out.push(merge(dels[d++], b));
      }
      for (; d < dels.length; d++) { changes++; out.push(whole(dels[d], 'deletion')); }
    }
    return out;
  };
  return { doc: { type: 'doc', content: walk(clean(before).content ?? [], clean(after).content ?? []) }, changes };
}
