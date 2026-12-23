// Boîtes de dialogue du Tableur : format de cellule (Ctrl+1), rechercher/remplacer, insérer une fonction, trier, raccourcis.
// SPDX-License-Identifier: MPL-2.0
import { $L, $LX, lang, monthFirst, many } from '@suite/ui/i18n';
import { h, openDialog, toast } from '@suite/ui';
import { norm, colName, cellName, type Range, type Style } from './model';
import { ACCOUNTING, DATE_CODE, DATE_TIME_CODE, LONG_DATE_CODE, MONEY, moneyCode, formatValue, editValue } from './numfmt';
import { localFormatToEn, FUNCTION_NAMES } from './calc';
import { ARG_SEP, toLocal, localName } from './formula';
import { FUNC_HELP, CATEGORIES, MOST_USED } from './funchelp';
import type { SpreadDoc } from './doc';
import { fontStack } from './grid';

/** Code de format interne → tel qu'un utilisateur d'Excel en français l'écrit (« # ##0,00 € », « jj/mm/aaaa »). */
export function enFormatToFr(code: string): string {
  if (!code || code === 'General') return $LX('Standard', 'General');
  if (lang !== 'fr') return code;
  let out = '', q = false, br = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '"') { q = !q; out += ch; continue; }
    if (ch === '[') br = true;
    if (ch === ']') br = false;
    if (q || br || ch === '\\' || ch === '_' || ch === '*') { out += ch; if (ch === '\\' || ch === '_' || ch === '*') out += code[++i] ?? ''; continue; }
    if (ch === 'd' || ch === 'D') out += 'j';
    else if (ch === 'y' || ch === 'Y') out += 'a';
    else if (ch === '.') out += ',';
    else if (ch === ',') out += ' ';
    else out += ch;
  }
  return out;
}
export const frFormatToCode = (fr: string) => (/^(standard|general)$/i.test(fr.trim()) ? 'General' : localFormatToEn(fr.trim()));

interface Cat { label: string; codes: { code: string; label?: string }[]; decimals?: boolean }
const CATS: Cat[] = [
  { label: $LX('Standard', 'General'), codes: [{ code: 'General' }] },
  { label: $L('Nombre'), codes: [{ code: '#,##0.00' }, { code: '0.00' }, { code: '#,##0.00;[Red]-#,##0.00' }], decimals: true },
  { label: $L('Monétaire'), codes: [{ code: MONEY }, { code: `${MONEY};[Red]-${MONEY}` }, { code: moneyCode(0) }], decimals: true },
  { label: $L('Comptabilité'), codes: [{ code: ACCOUNTING }], decimals: true },
  { label: 'Date', codes: [{ code: DATE_CODE }, { code: LONG_DATE_CODE }, { code: monthFirst ? 'mmmm d, yyyy' : 'd mmmm yyyy' }, { code: monthFirst ? 'mmm d, yyyy' : 'd mmm yyyy' }, { code: 'mmmm yyyy' }, { code: 'mm/yyyy' }, { code: DATE_TIME_CODE }] },
  { label: $L('Heure'), codes: [{ code: 'hh:mm' }, { code: 'hh:mm:ss' }, { code: '[h]:mm', label: $L('Durée (plus de 24 h)') }] },
  { label: $L('Pourcentage'), codes: [{ code: '0.00%' }, { code: '0%' }], decimals: true },
  { label: 'Fraction', codes: [{ code: '# ?/?' }, { code: '# ??/??' }] },
  { label: $L('Scientifique'), codes: [{ code: '0.00E+00' }], decimals: true },
  { label: $L('Texte'), codes: [{ code: '@', label: $L('Le contenu est gardé tel que saisi') }] },
  { label: $L('Spécial'), codes: [{ code: '00 00 00 00 00', label: $L('Téléphone') }, { code: '00000', label: $L('Code postal') }, { code: '0 00 00 00 000 000 00', label: $L('N° de sécurité sociale') }] },
];
const sampleFor = (code: string) => (/[dyhs]/i.test(code.replace(/"[^"]*"/g, '')) ? 46388.6 : /^0+( 0+)+$/.test(code) ? 612345678 : code === '00000' ? 38000 : -1234.5);
const withDecimals = (code: string, n: number) => code.replace(/0(\.0+)?(?=[^0#]|$)/g, (m, d) => (d !== undefined || n ? '0' + (n ? '.' + '0'.repeat(n) : '') : m));
const decimalsOf = (code: string) => /0\.(0+)/.exec(code)?.[1].length ?? 0;

/** Format de cellule (Ctrl+1). */
export function formatCellsDialog(doc: SpreadDoc, tab: 'number' | 'align' | 'font' | 'fill' = 'number'): void {
  const range = doc.sel.range;
  const cell = doc.sheet.get(doc.sel.r, doc.sel.c);
  const cur: Style = { ...(cell?.s ?? {}) };
  const sample = typeof cell?.v === 'number' ? cell.v : null;
  let code = cur.fmt ?? 'General';
  const patch: Partial<Style> = {};

  // --- Nombre ---
  const catList = h('div', { class: 'fc-cats', role: 'listbox' });
  const codesList = h('div', { class: 'fc-codes' });
  const preview = h('div', { class: 'fc-preview' });
  const decInput = h('input', { class: 'ui-input', type: 'number', min: '0', max: '10', style: 'width:70px' }) as HTMLInputElement;
  const decRow = h('label', { class: 'ui-field inline' }, $L('Nombre de décimales : '), decInput);
  const custom = h('input', { class: 'ui-input', spellcheck: 'false', 'aria-label': $L('Code de format') }) as HTMLInputElement;
  let cat = CATS.find((c) => c.codes.some((x) => x.code === code)) ?? (code === 'General' ? CATS[0] : null);
  const showPreview = () => {
    const f = formatValue(sample ?? sampleFor(code), code);
    preview.textContent = $L('Exemple : {0}', f.text);
    preview.style.color = f.color ?? '';
  };
  const setCode = (c: string) => { code = c; patch.fmt = c === 'General' ? undefined : c; custom.value = enFormatToFr(c); renderCodes(); showPreview(); };
  const renderCats = () => catList.replaceChildren(...[...CATS, { label: $L('Personnalisée'), codes: [] } as Cat].map((c) => h('button', {
    class: `fc-cat${(cat ? cat.label : $L('Personnalisée')) === c.label ? ' on' : ''}`, role: 'option',
    onclick: () => { cat = c.codes.length ? c : null; if (c.codes.length) setCode(c.codes[0].code); else { renderCats(); renderCodes(); custom.focus(); } renderCats(); },
  }, c.label)));
  const renderCodes = () => {
    decRow.style.display = cat?.decimals ? '' : 'none';
    decInput.value = String(decimalsOf(code));
    codesList.replaceChildren(...(cat ? cat.codes : []).map((x) => h('button', {
      class: `fc-code${x.code === code || (!cat!.codes.some((y) => y.code === code) && withDecimals(x.code, decimalsOf(code)) === code) ? ' on' : ''}`,
      onclick: () => setCode(cat?.decimals ? withDecimals(x.code, decimalsOf(code) || decimalsOf(x.code)) : x.code),
    }, (() => {
      // Les variantes « négatif en rouge » sont montrées avec un nombre négatif, sinon on ne verrait pas la différence.
      const v = x.code.includes(';') && /\[Red\]/.test(x.code) ? -Math.abs(sample ?? 1234.5) : sample ?? sampleFor(x.code);
      const f = formatValue(v, x.code);
      return h('span', { style: f.color ? `color:${f.color}` : '' }, f.text);
    })(), x.label ? h('small', {}, x.label) : null)));
  };
  decInput.addEventListener('input', () => { const n = Math.max(0, Math.min(10, +decInput.value || 0)); if (cat?.decimals) setCode(withDecimals(code, n)); });
  custom.addEventListener('input', () => { code = frFormatToCode(custom.value || $LX('Standard', 'General')); patch.fmt = code === 'General' ? undefined : code; cat = CATS.find((c) => c.codes.some((x) => x.code === code)) ?? null; renderCats(); renderCodes(); showPreview(); });
  custom.value = enFormatToFr(code);
  renderCats(); renderCodes(); showPreview();
  const numberPane = h('div', { class: 'fc-pane fc-number' }, catList,
    h('div', { class: 'fc-right' }, preview, decRow, codesList, h('label', { class: 'ui-field' }, $L('Code (comme dans Excel) : '), custom)));

  // --- Alignement ---
  const sel = (label: string, options: [string, string][], value: string, on: (v: string) => void) => {
    const s = h('select', { class: 'ui-input', onchange: () => on(s.value) }, ...options.map(([v, l]) => h('option', { value: v, selected: v === value }, l))) as HTMLSelectElement;
    return h('label', { class: 'ui-field' }, label, s);
  };
  const check = (label: string, value: boolean, on: (v: boolean) => void) => {
    const c = h('input', { type: 'checkbox', checked: value, onchange: () => on(c.checked) }) as HTMLInputElement;
    return h('label', { class: 'ui-check' }, c, label);
  };
  const indent = h('input', { class: 'ui-input', type: 'number', min: '0', max: '15', value: String(cur.indent ?? 0), style: 'width:70px',
    oninput: () => { patch.indent = +indent.value || undefined; } }) as HTMLInputElement;
  const alignPane = h('div', { class: 'fc-pane fc-grid' },
    sel($L('Horizontal :'), [['', $LX('Standard', 'General')], ['left', $L('Gauche')], ['center', $L('Centré')], ['right', $L('Droite')]], cur.h ?? '', (v) => { patch.h = (v || undefined) as Style['h']; }),
    sel($L('Vertical :'), [['bottom', $L('Bas')], ['middle', $L('Centré')], ['top', $L('Haut')]], cur.v ?? 'bottom', (v) => { patch.v = v === 'bottom' ? undefined : v as Style['v']; }),
    h('label', { class: 'ui-field' }, $L('Retrait : '), indent),
    check($L('Renvoyer à la ligne automatiquement'), !!cur.wrap, (v) => { patch.wrap = v || undefined; }));

  // --- Police ---
  const fonts = ['Calibri', 'Arial', 'Cambria', 'Times New Roman', 'Courier New', 'Verdana'];
  const fontPrev = h('div', { class: 'fc-font-preview' }, $L('AaBbCc ' + formatValue(123.45, MONEY).text));
  const updFont = () => {
    const st = { ...cur, ...patch };
    Object.assign(fontPrev.style, { fontFamily: fontStack(st.font), fontWeight: st.bold ? '700' : '400', fontStyle: st.italic ? 'italic' : 'normal',
      textDecoration: `${st.underline ? 'underline' : ''} ${st.strike ? 'line-through' : ''}`.trim() || 'none', color: st.color ?? '#000', fontSize: `${(st.size ?? 11) * 1.333}px` });
  };
  const colorIn = (value: string, on: (v: string) => void) => { const c = h('input', { type: 'color', value, oninput: () => { on(c.value); updFont(); } }) as HTMLInputElement; return c; };
  const sizeIn = h('input', { class: 'ui-input', type: 'number', min: '6', max: '96', value: String(cur.size ?? 11), style: 'width:80px',
    oninput: () => { patch.size = +sizeIn.value === 11 ? undefined : +sizeIn.value || undefined; updFont(); } }) as HTMLInputElement;
  const fontPane = h('div', { class: 'fc-pane fc-grid' },
    sel($L('Police :'), fonts.map((f) => [f, f]), cur.font ?? 'Calibri', (v) => { patch.font = v === 'Calibri' ? undefined : v; updFont(); }),
    h('label', { class: 'ui-field' }, $L('Taille : '), sizeIn),
    check($L('Gras'), !!cur.bold, (v) => { patch.bold = v || undefined; updFont(); }),
    check($L('Italique'), !!cur.italic, (v) => { patch.italic = v || undefined; updFont(); }),
    check($L('Souligné'), !!cur.underline, (v) => { patch.underline = v || undefined; updFont(); }),
    check($L('Barré'), !!cur.strike, (v) => { patch.strike = v || undefined; updFont(); }),
    h('label', { class: 'ui-field' }, $L('Couleur : '), colorIn(cur.color ?? '#000000', (v) => { patch.color = v.toUpperCase() === '#000000' ? undefined : v.toUpperCase(); })),
    fontPrev);
  updFont();

  // --- Remplissage ---
  const FILLS = ['', '#FFFFFF', '#F2F2F2', '#D9D9D9', '#FFF2CC', '#FCE4D6', '#E2EFDA', '#DDEBF7', '#E4DFEC', '#FFFF00', '#92D050', '#00B0F0', '#FFC000', '#FF0000', '#0F9D7A', '#4472C4'];
  const fillPane = h('div', { class: 'fc-pane' }, h('div', { class: 'fc-swatches' }, ...FILLS.map((c) => h('button', {
    class: `fc-swatch${(cur.fill ?? '') === c ? ' on' : ''}`, title: c || $L('Aucun remplissage'), style: c ? `background:${c}` : '',
    onclick: (e: Event) => { patch.fill = c || undefined; (e.currentTarget as HTMLElement).parentElement!.querySelectorAll('.on').forEach((x) => x.classList.remove('on')); (e.currentTarget as HTMLElement).classList.add('on'); },
  }, c ? '' : '∅'))));

  const panes = { number: numberPane, align: alignPane, font: fontPane, fill: fillPane };
  const labels = { number: $L('Nombre'), align: $L('Alignement'), font: $L('Police'), fill: $L('Remplissage') };
  const tabs = h('div', { class: 'fc-tabs', role: 'tablist' });
  const body = h('div', { class: 'fc-body' });
  const show = (t: keyof typeof panes) => {
    tabs.replaceChildren(...(Object.keys(panes) as (keyof typeof panes)[]).map((k) => h('button', { class: `fc-tab${k === t ? ' on' : ''}`, role: 'tab', onclick: () => show(k) }, labels[k])));
    body.replaceChildren(panes[t]);
  };
  show(tab);
  openDialog($L('Format de cellule'), h('div', { class: 'fc' }, tabs, body), [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => { if (Object.keys(patch).length) doc.style(range, patch, $L('Format de cellule')); } },
  ]);
}

/** Rechercher et remplacer (Ctrl+F, Ctrl+H). */
export function findDialog(doc: SpreadDoc, goTo: (sheet: number, r: number, c: number) => void, replace = false): void {
  const what = h('input', { class: 'ui-input', 'aria-label': $L('Rechercher') }) as HTMLInputElement;
  const by = h('input', { class: 'ui-input', 'aria-label': $L('Remplacer par') }) as HTMLInputElement;
  const caseBox = h('input', { type: 'checkbox' }) as HTMLInputElement;
  const wholeBox = h('input', { type: 'checkbox' }) as HTMLInputElement;
  const allSheets = h('input', { type: 'checkbox' }) as HTMLInputElement;
  const info = h('p', { class: 'find-info', role: 'status' });
  const repRow = h('label', { class: 'ui-field' }, $L('Remplacer par : '), by);
  repRow.hidden = !replace;
  const textOf = (si: number, k: number) => {
    const cell = doc.wb.sheets[si].cells.get(k)!;
    return cell.f !== undefined ? '=' + toLocal(cell.f) : editValue(cell.v, cell.s?.fmt);
  };
  const shown = (si: number, k: number) => { const c = doc.wb.sheets[si].cells.get(k)!; return formatValue(c.v, c.s?.fmt).text; };
  const matches = (t: string) => {
    const q = what.value;
    if (!q) return false;
    const a = caseBox.checked ? t : t.toLocaleLowerCase('fr'), b = caseBox.checked ? q : q.toLocaleLowerCase('fr');
    return wholeBox.checked ? a === b : a.includes(b);
  };
  const list = () => {
    const out: { si: number; k: number }[] = [];
    const sheets = allSheets.checked ? doc.wb.sheets.map((_, i) => i) : [doc.active];
    for (const si of sheets) {
      const keys = [...doc.wb.sheets[si].cells.keys()].sort((x, y) => x - y);
      for (const k of keys) if (matches(textOf(si, k)) || matches(shown(si, k))) out.push({ si, k });
    }
    return out;
  };
  const next = () => {
    const found = list();
    if (!found.length) { info.textContent = $L('Aucun résultat.'); return null; }
    const here = doc.sel.r * 16384 + doc.sel.c;
    const hit = found.find((f) => (f.si === doc.active && f.k > here) || f.si > doc.active) ?? found[0];
    goTo(hit.si, Math.floor(hit.k / 16384), hit.k % 16384);
    info.textContent = $L('{0} cellule{1} trouvée{2}.', found.length, many(found.length) ? 's' : '', many(found.length) ? 's' : '');
    return hit;
  };
  const replaceIn = (si: number, k: number) => {
    const t = textOf(si, k);
    const re = new RegExp(what.value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), caseBox.checked ? 'g' : 'gi');
    const nt = wholeBox.checked ? by.value : t.replace(re, () => by.value);
    const prev = doc.active;
    doc.active = si;
    try { doc.input(Math.floor(k / 16384), k % 16384, nt); } catch { /* formule devenue invalide : on la laisse */ }
    doc.active = prev;
  };
  openDialog(replace ? $L('Rechercher et remplacer') : $L('Rechercher'), h('div', { class: 'find-dlg' },
    h('label', { class: 'ui-field' }, $L('Rechercher : '), what), repRow,
    h('label', { class: 'ui-check' }, caseBox, $L('Respecter la casse')),
    h('label', { class: 'ui-check' }, wholeBox, $L('Cellule entière')),
    h('label', { class: 'ui-check' }, allSheets, $L('Dans tout le classeur')), info), [
    { label: $L('Fermer') },
    ...(replace ? [
      { label: $L('Tout remplacer'), action: () => {
        const found = list();
        doc.change($L('Remplacer'), () => found.forEach((f) => replaceIn(f.si, f.k)));
        toast(found.length ? $L('{0} remplacement{1} effectué{2}.', found.length, many(found.length) ? 's' : '', many(found.length) ? 's' : '') : $L('Aucun résultat.'));
        return false;
      } },
      { label: $L('Remplacer'), action: () => {
        const k = doc.sel.r * 16384 + doc.sel.c;
        if (doc.sheet.cells.has(k) && matches(textOf(doc.active, k))) replaceIn(doc.active, k);
        next();
        return false;
      } },
    ] : []),
    { label: $L('Suivant'), primary: true, action: () => { next(); return false; } },
  ]);
  what.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); next(); } });
  setTimeout(() => what.focus(), 0);
}

/** Insérer une fonction : recherche, catégories, description. */
export function insertFunctionDialog(onPick: (en: string) => void): void {
  const q = h('input', { class: 'ui-input', placeholder: $L('Rechercher une fonction (ex. « somme », « date », « arrondi »)') }) as HTMLInputElement;
  const catSel = h('select', { class: 'ui-input' }, ...CATEGORIES.map((c) => h('option', { value: c }, c)), h('option', { value: '*' }, $L('Toutes'))) as HTMLSelectElement;
  const listEl = h('div', { class: 'fn-list', role: 'listbox' });
  const desc = h('div', { class: 'fn-desc' });
  let chosen = 'SUM';
  const fold = (s: string) => s.normalize('NFD').replace(/\p{M}/gu, '').toLowerCase();
  const all = FUNCTION_NAMES.filter((n) => n !== 'TRUE' && n !== 'FALSE');
  const render = () => {
    const term = fold(q.value.trim());
    let names = term ? all.filter((n) => fold(localName(n)).includes(term) || fold(FUNC_HELP[n]?.desc ?? '').includes(term) || n.toLowerCase().includes(term))
      : catSel.value === $L('Les plus utilisées') ? MOST_USED : catSel.value === '*' ? all : all.filter((n) => FUNC_HELP[n]?.cat === catSel.value);
    names = [...new Set(names)].sort((a, b) => (term || catSel.value !== $L('Les plus utilisées') ? localName(a).localeCompare(localName(b)) : 0));
    if (!names.includes(chosen)) chosen = names[0] ?? chosen;
    listEl.replaceChildren(...names.map((n) => h('button', { class: `fn-row${n === chosen ? ' on' : ''}`, role: 'option',
      onclick: () => { chosen = n; render(); }, ondblclick: () => { close(); onPick(chosen); } }, localName(n))));
    const help = FUNC_HELP[chosen];
    desc.replaceChildren(h('b', {}, `${localName(chosen)}(${help ? help.args.join(ARG_SEP) : '…'})`), h('p', {}, help?.desc ?? ''));
  };
  q.addEventListener('input', render);
  catSel.addEventListener('change', render);
  q.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); close(); onPick(chosen); } });
  render();
  const close = openDialog($L('Insérer une fonction'), h('div', { class: 'fn-dlg' }, q, h('label', { class: 'ui-field' }, $L('Catégorie : '), catSel), listEl, desc), [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => onPick(chosen) },
  ]);
  setTimeout(() => q.focus(), 0);
}

/** Tri personnalisé de la sélection. */
export function sortDialog(doc: SpreadDoc, range: Range): void {
  const g = norm(range);
  const first = doc.sheet.get(g.r1, g.c1);
  const looksHeader = typeof first?.v === 'string' && g.r2 > g.r1 && typeof doc.sheet.get(g.r1 + 1, g.c1)?.v !== 'string';
  const header = h('input', { type: 'checkbox', checked: looksHeader || !!first?.s?.bold }) as HTMLInputElement;
  const colSel = h('select', { class: 'ui-input' }) as HTMLSelectElement;
  const fill = () => {
    colSel.replaceChildren(...Array.from({ length: g.c2 - g.c1 + 1 }, (_, i) => {
      const c = g.c1 + i;
      const t = header.checked ? formatValue(doc.sheet.get(g.r1, c)?.v ?? null, doc.sheet.get(g.r1, c)?.s?.fmt).text : '';
      return h('option', { value: String(c) }, t ? $L('{0} (colonne {1})', t, colName(c)) : $L('Colonne {0}', colName(c)));
    }));
  };
  header.addEventListener('change', fill);
  fill();
  const order = h('select', { class: 'ui-input' }, h('option', { value: 'asc' }, $L('Du plus petit au plus grand (A → Z)')), h('option', { value: 'desc' }, $L('Du plus grand au plus petit (Z → A)'))) as HTMLSelectElement;
  openDialog($L('Trier'), h('div', { class: 'fc-grid' },
    h('p', {}, $L('Plage : {0}:{1}', cellName(g.r1, g.c1), cellName(g.r2, g.c2))),
    h('label', { class: 'ui-check' }, header, $L('Ma plage a des en-têtes')),
    h('label', { class: 'ui-field' }, $L('Trier par : '), colSel), h('label', { class: 'ui-field' }, $L('Ordre : '), order)), [
    { label: $L('Annuler') },
    { label: $L('Trier'), primary: true, action: () => doc.sort(g, +colSel.value, order.value === 'asc', header.checked) },
  ]);
}

export function shortcutsDialog(): void {
  const rows: [string, string][] = [
    [$L('Entrée / Maj+Entrée'), $L('Valider et descendre / monter')], [$L('Tab / Maj+Tab'), $L('Valider et aller à droite / à gauche')], ['F2', $L('Modifier la cellule')],
    [$L('Échap'), $L('Annuler la saisie')], [$L('Alt+Entrée'), $L('Retour à la ligne dans la cellule')], [$L('Ctrl+Entrée'), $L('Remplir toute la sélection')],
    [$L('Ctrl+flèche'), $L('Aller au bord des données')], [$L('Maj+flèche'), $L('Étendre la sélection')], [$L('Ctrl+Origine / Ctrl+Fin'), $L('Début / fin de la feuille')],
    [$L('Ctrl+Espace / Maj+Espace'), $L('Sélectionner la colonne / la ligne')], ['Ctrl+A', $L('Tout sélectionner')],
    ['Ctrl+C / Ctrl+X / Ctrl+V', $L('Copier / couper / coller')], ['Ctrl+Z / Ctrl+Y', $L('Annuler / rétablir')], [$L('Suppr'), $L('Effacer le contenu')],
    ['Ctrl+B / Ctrl+I / Ctrl+U', $L('Gras / italique / souligné')], ['Ctrl+1', $L('Format de cellule')], ['Ctrl+D / Ctrl+R', $L('Recopier vers le bas / à droite')],
    ['Ctrl+; / Ctrl+:', $L('Date du jour / heure actuelle')], ['Alt+=', $L('Somme automatique')], [$L('Ctrl+Maj+%'), $L('Format pourcentage')], [$L('Ctrl+Maj+$'), $L('Format monétaire')],
    ['Ctrl++ / Ctrl+-', $L('Insérer / supprimer des cellules')], [$L('Ctrl+Page suiv. / préc.'), $L('Feuille suivante / précédente')], [$L('Maj+F11'), $L('Nouvelle feuille')],
    ['Ctrl+F / Ctrl+H', $L('Rechercher / remplacer')], ['Ctrl+N / Ctrl+O / Ctrl+S', $L('Nouveau / ouvrir / enregistrer')], ['F12', $L('Enregistrer sous')],
    ['Ctrl+P', $L('Imprimer ou PDF')], ['Ctrl+W', $L('Fermer le classeur')], ['Ctrl+`', $L('Afficher les formules')], [$L('F4 (pendant la saisie)'), $L('Basculer les $ d’une référence')],
    [$L('Ctrl+Maj+L'), $L('Activer ou retirer le filtre')], [$L('Alt+Bas'), $L('Ouvrir la liste déroulante de la cellule')], [$L('Suppr (graphique sélectionné)'), $L('Supprimer le graphique')],
  ];
  openDialog($L('Raccourcis clavier'), h('div', { class: 'kbd-list' }, h('p', {}, $L('Les mêmes que dans Excel. Sur iPad, ⌘ remplace Ctrl.')),
    h('table', {}, ...rows.map(([k, d]) => h('tr', {}, h('td', {}, h('kbd', {}, k)), h('td', {}, d))))));
}
