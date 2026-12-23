// Publipostage : champs de fusion et remplissage du document pour chaque destinataire.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { Node, mergeAttributes, type JSONContent } from '@tiptap/core';

declare module '@tiptap/core' {
  interface Commands<ReturnType> { mergeField: { insertMergeField: (name: string) => ReturnType } }
}

/** Valeur montrée dans le document pendant l'aperçu ; null = on montre le nom du champ. */
let preview: ((name: string) => string) | null = null;
const views = new Set<() => void>();
export function setMergePreview(fn: typeof preview): void { preview = fn; for (const v of views) v(); }

/** Champ de fusion : remplacé par la valeur de la colonne du même nom. */
export const MergeField = Node.create({
  name: 'mergeField',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,
  addAttributes: () => ({ name: { default: '', parseHTML: (el) => el.getAttribute('data-field') ?? '', renderHTML: (a) => ({ 'data-field': a.name as string }) } }),
  parseHTML: () => [{ tag: 'span[data-field]' }],
  renderHTML: ({ HTMLAttributes, node }) => ['span', mergeAttributes(HTMLAttributes, { class: 'merge-field' }), `«${node.attrs.name}»`],
  renderText: ({ node }) => `«${node.attrs.name}»`,
  addCommands() {
    return { insertMergeField: (name) => ({ commands }) => commands.insertContent({ type: this.name, attrs: { name } }) };
  },
  addNodeView() {
    return ({ node }) => {
      const dom = document.createElement('span');
      const show = () => {
        dom.className = preview ? 'merge-field merge-preview' : 'merge-field';
        dom.textContent = preview ? preview(node.attrs.name) : `«${node.attrs.name}»`;
        dom.title = $L('Champ de publipostage : {0}', node.attrs.name);
      };
      show();
      views.add(show);
      return { dom, ignoreMutation: () => true, destroy: () => { views.delete(show); } };
    };
  },
});

/** Noms des champs utilisés dans le document, dans l'ordre. */
export function fieldNames(json: JSONContent): string[] {
  const out = new Set<string>();
  const walk = (n: JSONContent) => { if (n.type === 'mergeField') out.add(n.attrs?.name ?? ''); n.content?.forEach(walk); };
  walk(json);
  return [...out];
}

/** « Code Postal », « code_postal » et « CODE POSTAL » désignent la même colonne. */
export const fieldKey = (s: string) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, '');

const isBlank = (n: JSONContent) => n.type === 'text' && !(n.text ?? '').trim();

/** Remplit une ligne ; renvoie null si elle ne contenait que des champs vides (ligne d'adresse absente, par exemple). */
function fillLine(nodes: JSONContent[], value: (name: string) => string): JSONContent[] | null {
  const out: JSONContent[] = [];
  let fields = false, kept = false, swallow = false;
  for (const n of nodes) {
    if (n.type === 'mergeField') {
      fields = true;
      const v = value(n.attrs?.name ?? '');
      if (!v.trim()) { const last = out.at(-1); if (!last || /\s$/.test(last.text ?? '')) swallow = true; continue; }
      kept = true; swallow = false;
      v.split(/\r\n|\r|\n/).forEach((t, i) => {
        if (i) out.push({ type: 'hardBreak' });
        if (t) out.push({ type: 'text', text: t, ...(n.marks?.length ? { marks: n.marks } : {}) });
      });
      continue;
    }
    // Champ vide entre deux espaces : on n'en garde qu'une.
    if (swallow && n.type === 'text') { swallow = false; const t = (n.text ?? '').replace(/^[ \u00a0]/, ''); if (t) out.push({ ...n, text: t }); if (t.trim()) kept = true; continue; }
    swallow = false;
    if (!isBlank(n)) kept = true;
    out.push(n);
  }
  return fields && !kept ? null : out;
}

function fill(n: JSONContent, value: (name: string) => string, parent?: string): JSONContent | null {
  const c = n.content;
  if (!c) return n;
  if (!c.some((x) => x.type === 'mergeField')) return { ...n, content: c.flatMap((x) => fill(x, value, n.type) ?? []) };
  const lines: JSONContent[][] = [[]];
  for (const x of c) if (x.type === 'hardBreak') lines.push([]); else lines.at(-1)!.push(x);
  const done = lines.flatMap((l) => { const f = fillLine(l, value); return f ? [f] : []; });
  if (!done.length && parent === 'doc') return null;
  return { ...n, content: done.flatMap((l, i) => (i ? [{ type: 'hardBreak' }, ...l] : l)) };
}

/** Document rempli pour un destinataire. */
export function mergeOne(doc: JSONContent, value: (name: string) => string): JSONContent {
  const r = fill(doc, value)!;
  return r.content?.length ? r : { ...r, content: [{ type: 'paragraph' }] };
}

/** Un seul document, chaque destinataire commençant sur une nouvelle page. */
export function mergeAll(doc: JSONContent, values: ((name: string) => string)[]): JSONContent {
  return { ...doc, content: values.flatMap((v, i) => [...(i ? [{ type: 'pageBreak' }] : []), ...mergeOne(doc, v).content!]) };
}
