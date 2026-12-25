// Champs lus dans un fichier Word (complets ou simples) et renvois retrouvés d'après leurs repères.
// SPDX-License-Identifier: MPL-2.0
import type { JSONContent } from '@tiptap/core';
import { CAPTIONS } from './fields';

const unquote = (s: string) => s.replace(/^"|"$/g, '');
/** Code d'un champ Word → élément du document, ou `null` si le champ n'est pas géré (sa valeur affichée est alors gardée). */
export function readField(code: string): JSONContent | null {
  const [name, ...rest] = code.trim().match(/"[^"]*"|\S+/g) ?? [], first = rest[0] ? unquote(rest[0]) : '';
  if (!name || !first || first.startsWith('\\')) return null;
  const opt = (k: string) => { const i = rest.findIndex((r) => r.toLowerCase() === `\\${k}`); return i >= 0 && rest[i + 1] ? unquote(rest[i + 1]) : ''; };
  switch (name.toUpperCase()) {
    case 'MERGEFIELD': return { type: 'mergeField', attrs: { name: first } };
    case 'SEQ': { const n = first.replace(/_/g, ' '); return { type: 'seqField', attrs: { name: CAPTIONS.find((c) => c.name.toLowerCase() === n.toLowerCase())?.name ?? n } }; }
    case 'REF': return { type: 'crossRef', attrs: { target: first, kind: 'text' } };
    case 'PAGEREF': return { type: 'crossRef', attrs: { target: first, kind: 'page' } };
    case 'CITATION': return { type: 'citation', attrs: { tag: first, pages: opt('p') } };
    default: return null;
  }
}
/**
 * Relie chaque renvoi au paragraphe de son repère. Un paragraphe peut porter plusieurs repères (tout le texte, le numéro seul) :
 * il n'en garde qu'un. Un renvoi vers autre chose qu'un titre ou une légende devient du texte ordinaire.
 */
export function finishRefs(content: JSONContent[], labels: Set<string>): void {
  const alias = new Map<string, string>();
  const gather = (n: JSONContent) => {
    const list = n.attrs?.['§marks'] as string[] | undefined;
    if (list) {
      delete n.attrs!['§marks'];
      const id = list.find((m) => !labels.has(m)) ?? list[0].replace(/L$/, '');
      if (n.type === 'heading' || n.type === 'paragraph') { n.attrs!.anchor = id; for (const m of list) alias.set(m, id); }
    }
    n.content?.forEach(gather);
  };
  content.forEach(gather);
  const fix = (n: JSONContent): JSONContent[] => {
    if (n.type === 'crossRef') {
      const { target, kind, '§text': shown } = n.attrs as { target: string; kind: string; '§text'?: string }, id = alias.get(target);
      if (!id) return shown ? [{ type: 'text', text: shown, marks: n.marks }] : [];
      return [{ ...n, attrs: { target: id, kind: kind === 'text' && labels.has(target) ? 'label' : kind } }];
    }
    if (n.content) n.content = n.content.flatMap(fix);
    return [n];
  };
  for (const n of content) fix(n);
}
