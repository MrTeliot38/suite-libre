// Boîtes de dialogue : renvois, citations et sources, filigrane, bordures de page, comparaison.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { h, openDialog, toast } from '@suite/ui';
import type { Editor } from '@tiptap/core';
import type { Node as PMNode } from '@tiptap/pm/model';
import { computeFields, newAnchor, type RefKind } from './fields';
import type { PageBorder, PageSettings, Watermark } from './page';
import { authorText, newTag, people, SOURCE_TYPES, type CiteStyle, type Source, type SourceType } from './sources';

const field = (label: string, el: HTMLElement) => h('label', { class: 'ui-field' }, label, el);
const select = (options: string[], value = 0) => { const s = h('select', { class: 'ui-input' }, ...options.map((o) => h('option', {}, o))); s.selectedIndex = value; return s; };

// ---------- Renvoi ----------
export function crossRefDialog(editor: Editor, page: PageSettings): void {
  const all = computeFields(editor.state.doc, page).targets;
  if (!all.length) { toast($L('Aucun titre ni légende dans ce document. Appliquez un style « Titre » ou ajoutez une légende.'), 5000); return; }
  const at = editor.state.selection.from;
  const kinds = select([$L('Titres'), $L('Légendes (figures, tableaux…)')], all.some((t) => t.kind === 'heading') ? 0 : 1);
  const what = h('select', { class: 'ui-input' });
  const list = h('select', { class: 'ui-input ref-list', size: '8' });
  const shown = () => all.filter((t) => t.kind === (kinds.selectedIndex ? 'caption' : 'heading'));
  const paint = () => {
    list.replaceChildren(...shown().map((t) => h('option', {}, t.text)));
    list.selectedIndex = 0;
    const o: [RefKind, string][] = kinds.selectedIndex ? [['label', $L('Étiquette et numéro (« Figure 1 »)')], ['text', $L('Légende entière')], ['page', $L('Numéro de page')]] : [['text', $L('Texte du titre')], ['page', $L('Numéro de page')]];
    what.replaceChildren(...o.map(([v, l]) => h('option', { value: v }, l)));
  };
  kinds.onchange = paint;
  paint();
  const insert = () => {
    const t = shown()[list.selectedIndex];
    if (!t) return;
    const node = t.node as PMNode;
    let pos = -1;
    editor.state.doc.descendants((n, p) => { if (n === node && pos < 0) pos = p; return pos < 0; });
    if (pos < 0) return;
    const id = (node.attrs.anchor as string | null) ?? newAnchor(), tr = editor.state.tr;
    if (!node.attrs.anchor) tr.setNodeAttribute(pos, 'anchor', id);
    tr.insert(tr.mapping.map(at), editor.schema.nodes.crossRef.create({ target: id, kind: what.value }));
    editor.view.dispatch(tr);
    editor.commands.focus();
  };
  const close = openDialog($L('Renvoi'), h('div', {}, h('div', { class: 'dlg-cols' }, field($L('Vers'), kinds), field($L('Afficher'), what)), field($L('Élément'), list),
    h('p', { class: 'dlg-info' }, $L('Le renvoi suit le titre ou la légende : il se met à jour tout seul. Ctrl+clic pour y aller.'))), [
    { label: $L('Annuler') }, { label: $L('Insérer'), primary: true, action: insert }]);
  list.ondblclick = () => { insert(); close(); };
}

// ---------- Sources ----------
export function sourceDialog(initial: Source | null, used: string[], onSave: (s: Source) => void): void {
  const type = select(SOURCE_TYPES.map((t) => t.label), Math.max(0, SOURCE_TYPES.findIndex((t) => t.type === initial?.type)));
  const inputs = new Map<keyof Source, HTMLInputElement>();
  const input = (k: keyof Source, placeholder = '') => { const i = h('input', { class: 'ui-input', value: initial?.[k] ?? '', placeholder }); inputs.set(k, i); return i; };
  const rows: [keyof Source, string, string, SourceType[] | null][] = [
    ['author', $L('Auteurs'), $L('Nom, Prénom ; Nom, Prénom'), null], ['title', $L('Titre'), '', null], ['year', $L('Année'), '2026', null],
    ['publisher', $L('Éditeur ou organisme'), '', ['Book', 'Report', 'Misc']], ['city', $L('Ville'), '', ['Book', 'Report']], ['journal', $L('Revue ou nom du site'), '', ['JournalArticle', 'InternetSite', 'Misc']],
    ['volume', $L('Volume'), '', ['JournalArticle']], ['issue', $L('Numéro'), '', ['JournalArticle']], ['pages', $L('Pages'), '12-18', ['JournalArticle', 'Book']],
    ['url', $L('Adresse web'), 'https://…', ['InternetSite', 'Report', 'JournalArticle', 'Misc']], ['accessed', $L('Consulté le'), $L('JJ/MM/AAAA'), ['InternetSite']],
  ];
  const labels = rows.map(([k, l, p]) => field(l, input(k, p)));
  const refresh = () => rows.forEach((r, i) => { labels[i].hidden = !!r[3] && !r[3].includes(SOURCE_TYPES[type.selectedIndex].type); });
  type.onchange = refresh;
  refresh();
  openDialog(initial ? $L('Modifier la source') : $L('Nouvelle source'), h('div', { class: 'src-form' }, field($L('Type'), type), ...labels), [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      const v = (k: keyof Source) => inputs.get(k)!.value.trim();
      if (!v('title') && !v('author')) { toast($L('Indiquez au moins un titre ou un auteur.')); return false; }
      const s: Source = { tag: initial?.tag ?? '', type: SOURCE_TYPES[type.selectedIndex].type, author: authorText(people(v('author'))), title: v('title'), year: v('year') };
      for (const [k, , , only] of rows.slice(3)) if (v(k) && (!only || only.includes(s.type))) (s as unknown as Record<string, string>)[k] = v(k);
      if (!s.tag) s.tag = newTag(s, used);
      onSave(s);
      return true;
    } },
  ]);
}
const sourceLabel = (s: Source) => `${people(s.author)[0]?.last ?? s.title}${s.year ? ` (${s.year})` : ''} — ${s.title}`;
export function citationDialog(editor: Editor, get: () => PageSettings, set: (p: Partial<PageSettings>) => void): void {
  const list = h('select', { class: 'ui-input ref-list', size: '6' }), pages = h('input', { class: 'ui-input', placeholder: '12-14' });
  const paint = (tag?: string) => { const all = get().sources ?? []; list.replaceChildren(...all.map((s) => h('option', { value: s.tag }, sourceLabel(s)))); list.selectedIndex = Math.max(0, all.findIndex((s) => s.tag === tag)); };
  paint();
  const add = () => sourceDialog(null, (get().sources ?? []).map((s) => s.tag), (s) => { set({ sources: [...(get().sources ?? []), s] }); paint(s.tag); });
  const insert = () => { if (!list.value) { toast($L('Ajoutez d’abord une source.')); return false; } editor.chain().focus().insertContent({ type: 'citation', attrs: { tag: list.value, pages: pages.value.trim() } }).run(); return true; };
  openDialog($L('Insérer une citation'), h('div', {}, field($L('Source'), list), h('div', { class: 'sig-tools' }, h('button', { class: 'ui-button', type: 'button', onclick: add }, $L('Nouvelle source…'))), field($L('Pages citées (facultatif)'), pages)), [
    { label: $L('Annuler') }, { label: $L('Insérer'), primary: true, action: insert }]);
  if (!get().sources?.length) add();
}
export function sourcesDialog(get: () => PageSettings, set: (p: Partial<PageSettings>) => void, cited: () => string[]): void {
  const list = h('div', { class: 'src-list' });
  const btn = (l: string, fn: () => void) => h('button', { class: 'ui-button', type: 'button', onclick: fn }, l);
  const paint = () => {
    const all = get().sources ?? [], used = cited();
    list.replaceChildren(...(all.length ? all.map((s, i) => h('div', { class: 'ac-row' }, h('span', {}, sourceLabel(s), used.includes(s.tag) ? h('small', {}, $L(' citée')) : null),
      btn($L('Modifier'), () => sourceDialog(s, [], (n) => { set({ sources: all.map((x, k) => (k === i ? n : x)) }); paint(); })),
      btn($L('Supprimer'), () => { if (used.includes(s.tag)) { toast($L('Cette source est citée dans le document : supprimez d’abord ses citations.'), 5000); return; } set({ sources: all.filter((_, k) => k !== i) }); paint(); })))
      : [h('p', { class: 'dlg-info' }, $L('Aucune source pour l’instant.'))]));
  };
  const style = select([$L('Auteur et date : (Dupont, 2024)'), $L('Numéros : [1]')], get().citeStyle === 'num' ? 1 : 0);
  style.onchange = () => set({ citeStyle: (style.selectedIndex ? 'num' : 'apa') as CiteStyle });
  paint();
  openDialog($L('Sources du document'), h('div', {}, field($L('Présentation'), style), list, h('div', { class: 'sig-tools' }, btn($L('Nouvelle source…'), () => sourceDialog(null, (get().sources ?? []).map((s) => s.tag), (s) => { set({ sources: [...(get().sources ?? []), s] }); paint(); })))), [{ label: $L('Fermer'), primary: true }]);
}

// ---------- Filigrane et bordure de page ----------
export function watermarkDialog(cur: Watermark | undefined, onSave: (w: Watermark | undefined) => void): void {
  const text = h('input', { class: 'ui-input', value: cur?.text ?? $L('BROUILLON'), maxlength: '60' }), color = h('input', { type: 'color', value: cur?.color ?? '#c0c0c0' }), diag = h('input', { type: 'checkbox', checked: cur?.diagonal ?? true });
  openDialog($L('Filigrane'), h('div', {}, field($L('Texte'), text), field($L('Couleur'), color), h('label', { class: 'dlg-check' }, diag, $L(' En diagonale'))), [
    ...(cur ? [{ label: $L('Supprimer'), action: () => onSave(undefined) }] : []), { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => onSave(text.value.trim() ? { text: text.value.trim(), color: color.value, diagonal: diag.checked } : undefined) }]);
}
export function borderDialog(cur: PageBorder | undefined, onSave: (b: PageBorder | undefined) => void): void {
  const styles: PageBorder['style'][] = ['single', 'double', 'dashed', 'dotted'], widths = [0.5, 1, 1.5, 2.25, 3, 4.5, 6];
  const style = select([$L('Trait simple'), $L('Trait double'), $L('Tirets'), $L('Pointillés')], Math.max(0, styles.indexOf(cur?.style ?? 'single')));
  const width = select(widths.map((w) => `${w} pt`), Math.max(0, widths.findIndex((w) => w >= (cur?.width ?? 1))));
  const color = h('input', { type: 'color', value: cur?.color ?? '#2f4aa8' }), inset = h('input', { class: 'ui-input', type: 'number', min: '3', max: '10.9', step: '0.5', value: String(cur?.inset ?? 8.5) });
  openDialog($L('Bordure de page'), h('div', {}, h('div', { class: 'dlg-cols' }, field($L('Style'), style), field($L('Épaisseur'), width)), h('div', { class: 'dlg-cols' }, field($L('Couleur'), color), field($L('Distance au bord (mm)'), inset))), [
    ...(cur ? [{ label: $L('Supprimer'), action: () => onSave(undefined) }] : []), { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => onSave({ style: styles[style.selectedIndex], width: widths[width.selectedIndex], color: color.value, inset: Math.min(10.9, Math.max(3, Number(inset.value) || 8.5)) }) }]);
}

// ---------- Comparer ----------
export interface Version { name: string; load: () => Promise<{ json: import('@tiptap/core').JSONContent; page: PageSettings }> }
export function compareDialog(open: Version[], pick: () => Promise<Version | null>, onCompare: (before: Version, after: Version) => void): void {
  const list = [...open];
  const side = (label: string, value: number) => {
    const s = select([], 0);
    const paint = (i: number) => { s.replaceChildren(...list.map((v) => h('option', {}, v.name))); s.selectedIndex = i; };
    paint(value);
    return { s, paint, el: field(label, h('div', { class: 'ac-row' }, s, h('button', { class: 'ui-button', type: 'button', onclick: async () => { const v = await pick(); if (!v) return; list.push(v); const a = before.s.selectedIndex, b = after.s.selectedIndex; before.paint(a); after.paint(b); s.selectedIndex = list.length - 1; } }, $L('Fichier…')))) };
  };
  const before = side($L('Version d’origine'), -1), after = side($L('Version modifiée'), 0);
  openDialog($L('Comparer deux versions'), h('div', {}, before.el, after.el, h('p', { class: 'dlg-info' }, $L('Le résultat s’ouvre dans un nouvel onglet : les différences y sont des modifications suivies, à accepter ou à refuser. Vos deux documents ne changent pas.'))), [
    { label: $L('Annuler') },
    { label: $L('Comparer'), primary: true, action: () => {
      const a = list[before.s.selectedIndex], b = list[after.s.selectedIndex];
      if (!a || !b || a === b) { toast($L('Choisissez deux versions différentes.')); return false; }
      onCompare(a, b);
      return true;
    } },
  ]);
}
