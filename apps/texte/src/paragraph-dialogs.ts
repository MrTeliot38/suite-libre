// Boîtes « Paragraphe » (retraits, interligne), « Tabulations » et « Taille du papier », comme dans Word.
// SPDX-License-Identifier: MPL-2.0
import { $L, dec } from '@suite/ui/i18n';
import type { Editor } from '@tiptap/core';
import { h, openDialog, toast } from '@suite/ui';
import { DEFAULT_TAB_MM, indentsOf, parseTabs, type TabAlign, type TabLeader, type TabStop } from './editor';

const toCm = (mm: number) => dec((Math.round(mm * 10) / 100));
const fromCm = (s: string) => {
  const n = parseFloat(s.replace(',', '.').replace(/\s*cm\s*$/i, ''));
  return Number.isFinite(n) ? Math.round(n * 1000) / 100 : NaN;
};
const cmInput = (mm: number, extra: Record<string, string> = {}) =>
  h('input', { class: 'ui-input num', inputmode: 'decimal', value: toCm(mm), ...extra }) as HTMLInputElement;
const field = (label: string, input: HTMLElement, suffix = 'cm') => h('label', { class: 'ui-field' }, label, h('span', { class: 'with-unit' }, input, h('span', {}, suffix)));
const select = (options: [string, string][], value: string) => {
  const s = h('select', { class: 'ui-input' }, ...options.map(([v, l]) => h('option', { value: v }, l))) as HTMLSelectElement;
  s.value = value;
  return s;
};
const blockAttrs = (editor: Editor): Record<string, unknown> => {
  const p = editor.state.selection.$from.parent;
  return p.type.name === 'paragraph' || p.type.name === 'heading' ? p.attrs : {};
};

export function paragraphDialog(editor: Editor, openTabs: () => void): void {
  const a = blockAttrs(editor);
  const i = indentsOf(a);
  const left = cmInput(i.left), right = cmInput(i.right);
  const special = select([['none', $L('(aucun)')], ['first', $L('Première ligne')], ['hanging', $L('Suspendu')]], i.first > 0 ? 'first' : i.first < 0 ? 'hanging' : 'none');
  const by = cmInput(Math.abs(i.first) || 12.5);
  const sync = () => { by.disabled = special.value === 'none'; };
  special.onchange = sync; sync();
  const ls = select([['1.0', $L('Simple')], ['1.15', $L('1,15 (par défaut)')], ['1.5', $L('1,5 ligne')], ['2.0', 'Double']], String(a.lineSpacing ?? '1.15'));
  const align = select([['left', $L('Gauche')], ['center', $L('Centré')], ['right', $L('Droite')], ['justify', $L('Justifié')]], String(a.textAlign ?? 'left'));
  const close = openDialog($L('Paragraphe'), h('div', { class: 'para-dlg' },
    h('h3', {}, $L('Général')),
    h('div', { class: 'hf-row' }, field($L('Alignement'), align, '')),
    h('h3', {}, $L('Retrait')),
    h('div', { class: 'hf-row' }, field($L('Gauche'), left), field($L('Droite'), right)),
    h('div', { class: 'hf-row' }, field($L('De 1re ligne'), special, ''), field($L('De'), by)),
    h('h3', {}, $L('Espacement')),
    h('div', { class: 'hf-row' }, field($L('Interligne'), ls, '')),
    h('p', { class: 'dlg-info' }, $L('Astuce : faites glisser les marqueurs de la règle pour régler les retraits à la souris ou au doigt.'))), [
    { label: $L('Tabulations…'), action: () => { setTimeout(openTabs, 0); } },
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      const l = fromCm(left.value), r = fromCm(right.value), b = fromCm(by.value);
      if ([l, r].some(Number.isNaN) || (special.value !== 'none' && Number.isNaN(b))) { toast($L('Saisissez des mesures en centimètres, par exemple 1,25.')); return false; }
      const first = special.value === 'first' ? b : special.value === 'hanging' ? -b : 0;
      const chain = editor.chain().focus().setIndents({ left: l, right: r, first }).setLineSpacing(ls.value === '1.15' ? null : ls.value);
      (align.value === 'left' ? chain.unsetTextAlign() : chain.setTextAlign(align.value)).run();
      return true;
    } },
  ]);
  void close;
}

const ALIGNS: [TabAlign, string][] = [['left', $L('Gauche')], ['center', $L('Centré')], ['right', $L('Droite')], ['decimal', $L('Décimal')]];
const LEADERS: [TabLeader, string][] = [['none', $L('Aucun')], ['dot', $L('……… (points)')], ['hyphen', $L('- - - - (tirets)')], ['underscore', $L('____ (trait)')]];

export function tabsDialog(editor: Editor): void {
  let tabs: TabStop[] = parseTabs(blockAttrs(editor).tabs);
  let selected = tabs.length ? 0 : -1;
  const pos = cmInput(tabs[0]?.pos ?? 0, { placeholder: $L('ex. 8,5') });
  const list = h('div', { class: 'tab-list', role: 'listbox', 'aria-label': $L('Taquets') });
  const align = select(ALIGNS, tabs[0]?.align ?? 'left');
  const leader = select(LEADERS, tabs[0]?.leader ?? 'none');
  const render = () => {
    list.replaceChildren(...(tabs.length ? tabs.map((t, k) => h('button', {
      class: `tab-item ${k === selected ? 'active' : ''}`, role: 'option', 'aria-selected': String(k === selected),
      onclick: () => { selected = k; pos.value = toCm(t.pos); align.value = t.align; leader.value = t.leader ?? 'none'; render(); },
    }, `${toCm(t.pos)} cm`, h('small', {}, ` ${ALIGNS.find(([v]) => v === t.align)![1].toLowerCase()}${t.leader && t.leader !== 'none' ? $L(', points de suite') : ''}`)))
      : [h('p', { class: 'dlg-info' }, $L('Aucun taquet : les tabulations s’arrêtent tous les 1,25 cm.'))]));
  };
  const define = () => {
    const p = fromCm(pos.value);
    if (!(p > 0)) { toast($L('Indiquez une position en centimètres, par exemple 8,5.')); return; }
    tabs = tabs.filter((t) => Math.abs(t.pos - p) > 0.05);
    tabs.push({ pos: p, align: align.value as TabAlign, leader: leader.value as TabLeader });
    tabs.sort((x, y) => x.pos - y.pos);
    selected = tabs.findIndex((t) => t.pos === p);
    render();
  };
  render();
  openDialog($L('Tabulations'), h('div', { class: 'tabs-dlg' },
    h('div', { class: 'tabs-cols' },
      h('div', {}, field($L('Position du taquet'), pos), list),
      h('div', {},
        field($L('Alignement'), align, ''),
        field($L('Points de suite'), leader, ''),
        h('p', { class: 'dlg-info' }, $L('Taquets par défaut : tous les {0} cm.', dec(DEFAULT_TAB_MM / 10))))),
    h('div', { class: 'tabs-btns' },
      h('button', { class: 'ui-button', onclick: define }, $L('Définir')),
      h('button', { class: 'ui-button', onclick: () => { if (selected >= 0) { tabs.splice(selected, 1); selected = Math.min(selected, tabs.length - 1); render(); } } }, $L('Effacer')),
      h('button', { class: 'ui-button', onclick: () => { tabs = []; selected = -1; render(); } }, $L('Effacer tout')))), [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      // Une position saisie mais pas encore « définie » est ajoutée, comme dans Word.
      const p = fromCm(pos.value);
      if (p > 0 && !tabs.some((t) => Math.abs(t.pos - p) <= 0.05)) define();
      editor.chain().focus().setTabStops(tabs).run();
    } },
  ]);
}

/** Taille du papier personnalisée (largeur × hauteur), en plus des formats prédéfinis. */
export function paperSizeDialog(widthMm: number, heightMm: number, onOk: (w: number, h: number) => void): void {
  const w = cmInput(widthMm), hh = cmInput(heightMm);
  openDialog($L('Taille du papier'), h('div', {},
    h('div', { class: 'hf-row' }, field($L('Largeur'), w), field($L('Hauteur'), hh)),
    h('p', { class: 'dlg-info' }, $L('Entre 5 et 300 cm. L’orientation (portrait ou paysage) se règle à part.'))), [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      const a = fromCm(w.value), b = fromCm(hh.value);
      if (!(a >= 50 && a <= 3000 && b >= 50 && b <= 3000)) { toast($L('Saisissez une largeur et une hauteur entre 5 et 300 cm.')); return false; }
      onOk(a, b);
      return true;
    } },
  ]);
}
