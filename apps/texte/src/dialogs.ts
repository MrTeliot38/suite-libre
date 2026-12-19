// Boîtes de dialogue de Texte.
// SPDX-License-Identifier: MPL-2.0
import type { Editor } from '@tiptap/core';
import { h, openDialog, toast } from '@suite/ui';
import { InkPad, signatures } from '@suite/ink';
import type { HeaderFooter } from './page';

// ---------- Rechercher et remplacer ----------
function findAll(editor: Editor, query: string, matchCase: boolean): { from: number; to: number }[] {
  const out: { from: number; to: number }[] = [];
  if (!query) return out;
  const q = matchCase ? query : query.toLowerCase();
  editor.state.doc.descendants((node, pos) => {
    if (!node.isText || !node.text) return;
    const text = matchCase ? node.text : node.text.toLowerCase();
    for (let i = text.indexOf(q); i !== -1; i = text.indexOf(q, i + q.length)) out.push({ from: pos + i, to: pos + i + q.length });
  });
  return out;
}

export function findReplaceDialog(editor: Editor, withReplace: boolean): void {
  const { from, to } = editor.state.selection;
  const find = h('input', { class: 'ui-input', value: editor.state.doc.textBetween(from, to) });
  const repl = h('input', { class: 'ui-input' });
  const mc = h('input', { type: 'checkbox' });
  const info = h('div', { class: 'dlg-info' });
  const next = () => {
    const all = findAll(editor, find.value, mc.checked);
    if (!all.length) { info.textContent = 'Aucun résultat.'; return; }
    const cur = editor.state.selection.to;
    const hit = all.find((m) => m.from >= cur) ?? all[0];
    editor.chain().setTextSelection(hit).scrollIntoView().run();
    info.textContent = `Résultat ${all.indexOf(hit) + 1} sur ${all.length}`;
  };
  const replaceOne = () => {
    const { from: f, to: t } = editor.state.selection;
    const sel = editor.state.doc.textBetween(f, t);
    if (sel && (mc.checked ? sel === find.value : sel.toLowerCase() === find.value.toLowerCase()))
      editor.chain().insertContentAt({ from: f, to: t }, repl.value).run();
    next();
  };
  const replaceAll = () => {
    const all = findAll(editor, find.value, mc.checked);
    // De la fin vers le début pour ne pas décaler les positions.
    let chain = editor.chain();
    for (const m of [...all].reverse()) chain = chain.insertContentAt(m, repl.value);
    chain.run();
    info.textContent = `${all.length} remplacement(s) effectué(s).`;
  };
  const body = h('div', {},
    h('label', { class: 'ui-field' }, 'Rechercher', find),
    withReplace ? h('label', { class: 'ui-field' }, 'Remplacer par', repl) : null,
    h('label', { class: 'dlg-check' }, mc, ' Respecter la casse'),
    info);
  find.addEventListener('keydown', (e) => { if (e.key === 'Enter') next(); });
  openDialog(withReplace ? 'Rechercher et remplacer' : 'Rechercher', body, [
    ...(withReplace ? [{ label: 'Tout remplacer', action: () => { replaceAll(); return false; } },
      { label: 'Remplacer', action: () => { replaceOne(); return false; } }] : []),
    { label: 'Suivant', primary: true, action: () => { next(); return false; } },
    { label: 'Fermer' },
  ]);
  find.select();
}

// ---------- Signature ----------
export async function signatureDialog(editor: Editor): Promise<void> {
  const insert = (png: string) => {
    editor.chain().focus().setImage({ src: png, alt: 'Signature', width: 220 }).run();
  };
  const list = h('div', { class: 'sig-list' });
  const refresh = async () => {
    const all = await signatures.list();
    list.replaceChildren(...(all.length ? all.map((s) => h('div', { class: 'sig-item' },
      h('button', { class: 'sig-thumb', title: `Insérer « ${s.name} »`, onclick: () => { insert(s.png); close(); } },
        h('img', { src: s.png, alt: s.name })),
      h('span', {}, s.name),
      h('button', { class: 'ui-button', onclick: async () => { await signatures.remove(s.id); refresh(); } }, 'Supprimer'),
    )) : [h('p', { class: 'dlg-info' }, 'Aucune signature enregistrée. Dessinez-en une ci-dessous.')]));
  };
  const width = Math.min(440, innerWidth - 80);
  const pad = new InkPad(width, 160);
  const name = h('input', { class: 'ui-input', value: 'Ma signature' });
  const remember = h('input', { type: 'checkbox', checked: true });
  const body = h('div', {},
    list,
    h('div', { class: 'sig-new' }, 'Nouvelle signature (doigt, stylet ou souris)'),
    h('div', { class: 'sig-pad' }, pad.canvas, h('div', { class: 'sig-line' })),
    h('div', { class: 'sig-tools' },
      h('button', { class: 'ui-button', onclick: () => pad.undo() }, 'Annuler le trait'),
      h('button', { class: 'ui-button', onclick: () => pad.clear() }, 'Effacer'),
      ...(['#1a237e', '#000000', '#0b5d1e'].map((c) => h('button', { class: 'sig-color', style: `background:${c}`,
        'aria-label': 'Couleur de l’encre', onclick: () => { pad.color = c; } })))),
    h('label', { class: 'ui-field' }, 'Nom', name),
    h('label', { class: 'dlg-check' }, remember, ' Enregistrer sur cet appareil pour la réutiliser'),
    h('p', { class: 'dlg-info' }, 'Vos signatures restent uniquement sur cet appareil. Elles ne sont jamais envoyées.'));
  await refresh();
  const close = openDialog('Signature', body, [
    { label: 'Annuler' },
    { label: 'Insérer', primary: true, action: () => {
      if (pad.isEmpty) { toast('Dessinez votre signature dans le cadre.'); return false; }
      const png = pad.toPng();
      if (remember.checked) signatures.add(name.value.trim() || 'Signature', png);
      insert(png);
    } },
  ]);
}

// ---------- Statistiques ----------
export function statsDialog(editor: Editor): void {
  const cc = editor.storage.characterCount;
  const text = editor.state.doc.textContent;
  let paragraphs = 0;
  editor.state.doc.descendants((n) => { if (n.isTextblock && n.textContent.trim()) paragraphs++; });
  const rows: [string, number][] = [
    ['Mots', cc.words()], ['Caractères (espaces compris)', cc.characters()],
    ['Caractères (sans les espaces)', text.replace(/\s/g, '').length], ['Paragraphes', paragraphs],
  ];
  openDialog('Statistiques', h('table', { class: 'dlg-stats' },
    ...rows.map(([k, v]) => h('tr', {}, h('td', {}, k), h('td', {}, v.toLocaleString('fr-FR'))))));
}

// ---------- En-tête et pied de page ----------
export function headerFooterDialog(which: 'header' | 'footer', current: HeaderFooter, differentFirst: boolean,
  onSave: (hf: HeaderFooter, differentFirst: boolean) => void): void {
  const fields = (['left', 'center', 'right'] as const).map((k) => h('input', { class: 'ui-input', value: current[k], 'data-k': k }));
  let last: HTMLInputElement = fields[1];
  fields.forEach((f) => f.addEventListener('focus', () => { last = f; }));
  const insert = (token: string) => {
    const s = last.selectionStart ?? last.value.length;
    last.value = last.value.slice(0, s) + token + last.value.slice(last.selectionEnd ?? s);
    last.focus();
    last.setSelectionRange(s + token.length, s + token.length);
  };
  const first = h('input', { type: 'checkbox', checked: differentFirst });
  const body = h('div', { class: 'hf-dialog' },
    h('div', { class: 'hf-row' },
      h('label', { class: 'ui-field' }, 'À gauche', fields[0]),
      h('label', { class: 'ui-field' }, 'Au centre', fields[1]),
      h('label', { class: 'ui-field' }, 'À droite', fields[2])),
    h('div', { class: 'sig-tools' }, 'Insérer :',
      ...([['N° de page', '{PAGE}'], ['Nombre de pages', '{PAGES}'], ['Date', '{DATE}'], ['Titre', '{TITRE}']] as const)
        .map(([l, t]) => h('button', { class: 'ui-button', onmousedown: (e: Event) => e.preventDefault(), onclick: () => insert(t) }, l))),
    h('label', { class: 'dlg-check' }, first, ' Première page différente (sans en-tête ni pied de page)'),
    h('p', { class: 'dlg-info' }, 'Le même contenu s’affiche sur toutes les pages. Exemple : « Page {PAGE} sur {PAGES} ».'));
  openDialog(which === 'header' ? 'En-tête' : 'Pied de page', body, [
    { label: 'Supprimer', action: () => onSave({ left: '', center: '', right: '' }, first.checked) },
    { label: 'Annuler' },
    { label: 'OK', primary: true, action: () => onSave({ left: fields[0].value, center: fields[1].value, right: fields[2].value }, first.checked) },
  ]);
}

// ---------- Note de bas de page ----------
export function footnoteDialog(initial: string, onSave: (text: string | null) => void): void {
  const ta = h('textarea', { class: 'ui-input fn-text', rows: '4' });
  ta.value = initial;
  openDialog('Note de bas de page', h('label', { class: 'ui-field' }, 'Texte de la note', ta), [
    { label: 'Supprimer la note', action: () => onSave(null) },
    { label: 'Annuler' },
    { label: 'OK', primary: true, action: () => onSave(ta.value.trim()) },
  ]);
  setTimeout(() => ta.focus(), 0);
}
