// Boîtes de dialogue du Tableur : format de cellule (Ctrl+1), rechercher/remplacer, insérer une fonction, trier, raccourcis.
// SPDX-License-Identifier: MPL-2.0
import { h, openDialog, toast } from '@suite/ui';
import { norm, colName, cellName, type Range, type Style } from './model';
import { formatValue, editValue } from './numfmt';
import { frFormatToEn, FUNCTION_NAMES } from './calc';
import { toLocal, toFrName } from './formula';
import { FUNC_HELP, CATEGORIES, MOST_USED } from './funchelp';
import type { SpreadDoc } from './doc';
import { fontStack } from './grid';

/** Code de format interne → tel qu'un utilisateur d'Excel en français l'écrit (« # ##0,00 € », « jj/mm/aaaa »). */
export function enFormatToFr(code: string): string {
  if (!code || code === 'General') return 'Standard';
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
export const frFormatToCode = (fr: string) => (/^standard$/i.test(fr.trim()) ? 'General' : frFormatToEn(fr.trim()));

const EURO = '#,##0.00 "€"';
interface Cat { label: string; codes: { code: string; label?: string }[]; decimals?: boolean }
const CATS: Cat[] = [
  { label: 'Standard', codes: [{ code: 'General' }] },
  { label: 'Nombre', codes: [{ code: '#,##0.00' }, { code: '0.00' }, { code: '#,##0.00;[Red]-#,##0.00' }], decimals: true },
  { label: 'Monétaire', codes: [{ code: EURO }, { code: `${EURO};[Red]-${EURO}` }, { code: '#,##0 "€"' }], decimals: true },
  { label: 'Comptabilité', codes: [{ code: '#,##0.00 "€";-#,##0.00 "€";"- €"' }], decimals: true },
  { label: 'Date', codes: [{ code: 'dd/mm/yyyy' }, { code: 'dddd d mmmm yyyy' }, { code: 'd mmmm yyyy' }, { code: 'd mmm yyyy' }, { code: 'mmmm yyyy' }, { code: 'mm/yyyy' }, { code: 'dd/mm/yyyy hh:mm' }] },
  { label: 'Heure', codes: [{ code: 'hh:mm' }, { code: 'hh:mm:ss' }, { code: '[h]:mm', label: 'Durée (plus de 24 h)' }] },
  { label: 'Pourcentage', codes: [{ code: '0.00%' }, { code: '0%' }], decimals: true },
  { label: 'Fraction', codes: [{ code: '# ?/?' }, { code: '# ??/??' }] },
  { label: 'Scientifique', codes: [{ code: '0.00E+00' }], decimals: true },
  { label: 'Texte', codes: [{ code: '@', label: 'Le contenu est gardé tel que saisi' }] },
  { label: 'Spécial', codes: [{ code: '00 00 00 00 00', label: 'Téléphone' }, { code: '00000', label: 'Code postal' }, { code: '0 00 00 00 000 000 00', label: 'N° de sécurité sociale' }] },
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
  const decRow = h('label', { class: 'ui-field inline' }, 'Nombre de décimales : ', decInput);
  const custom = h('input', { class: 'ui-input', spellcheck: 'false', 'aria-label': 'Code de format' }) as HTMLInputElement;
  let cat = CATS.find((c) => c.codes.some((x) => x.code === code)) ?? (code === 'General' ? CATS[0] : null);
  const showPreview = () => {
    const f = formatValue(sample ?? sampleFor(code), code);
    preview.textContent = `Exemple : ${f.text}`;
    preview.style.color = f.color ?? '';
  };
  const setCode = (c: string) => { code = c; patch.fmt = c === 'General' ? undefined : c; custom.value = enFormatToFr(c); renderCodes(); showPreview(); };
  const renderCats = () => catList.replaceChildren(...[...CATS, { label: 'Personnalisée', codes: [] } as Cat].map((c) => h('button', {
    class: `fc-cat${(cat ? cat.label : 'Personnalisée') === c.label ? ' on' : ''}`, role: 'option',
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
  custom.addEventListener('input', () => { code = frFormatToCode(custom.value || 'Standard'); patch.fmt = code === 'General' ? undefined : code; cat = CATS.find((c) => c.codes.some((x) => x.code === code)) ?? null; renderCats(); renderCodes(); showPreview(); });
  custom.value = enFormatToFr(code);
  renderCats(); renderCodes(); showPreview();
  const numberPane = h('div', { class: 'fc-pane fc-number' }, catList,
    h('div', { class: 'fc-right' }, preview, decRow, codesList, h('label', { class: 'ui-field' }, 'Code (comme dans Excel) : ', custom)));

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
    sel('Horizontal :', [['', 'Standard'], ['left', 'Gauche'], ['center', 'Centré'], ['right', 'Droite']], cur.h ?? '', (v) => { patch.h = (v || undefined) as Style['h']; }),
    sel('Vertical :', [['bottom', 'Bas'], ['middle', 'Centré'], ['top', 'Haut']], cur.v ?? 'bottom', (v) => { patch.v = v === 'bottom' ? undefined : v as Style['v']; }),
    h('label', { class: 'ui-field' }, 'Retrait : ', indent),
    check('Renvoyer à la ligne automatiquement', !!cur.wrap, (v) => { patch.wrap = v || undefined; }));

  // --- Police ---
  const fonts = ['Calibri', 'Arial', 'Cambria', 'Times New Roman', 'Courier New', 'Verdana'];
  const fontPrev = h('div', { class: 'fc-font-preview' }, 'AaBbCc 123,45 €');
  const updFont = () => {
    const st = { ...cur, ...patch };
    Object.assign(fontPrev.style, { fontFamily: fontStack(st.font), fontWeight: st.bold ? '700' : '400', fontStyle: st.italic ? 'italic' : 'normal',
      textDecoration: `${st.underline ? 'underline' : ''} ${st.strike ? 'line-through' : ''}`.trim() || 'none', color: st.color ?? '#000', fontSize: `${(st.size ?? 11) * 1.333}px` });
  };
  const colorIn = (value: string, on: (v: string) => void) => { const c = h('input', { type: 'color', value, oninput: () => { on(c.value); updFont(); } }) as HTMLInputElement; return c; };
  const sizeIn = h('input', { class: 'ui-input', type: 'number', min: '6', max: '96', value: String(cur.size ?? 11), style: 'width:80px',
    oninput: () => { patch.size = +sizeIn.value === 11 ? undefined : +sizeIn.value || undefined; updFont(); } }) as HTMLInputElement;
  const fontPane = h('div', { class: 'fc-pane fc-grid' },
    sel('Police :', fonts.map((f) => [f, f]), cur.font ?? 'Calibri', (v) => { patch.font = v === 'Calibri' ? undefined : v; updFont(); }),
    h('label', { class: 'ui-field' }, 'Taille : ', sizeIn),
    check('Gras', !!cur.bold, (v) => { patch.bold = v || undefined; updFont(); }),
    check('Italique', !!cur.italic, (v) => { patch.italic = v || undefined; updFont(); }),
    check('Souligné', !!cur.underline, (v) => { patch.underline = v || undefined; updFont(); }),
    check('Barré', !!cur.strike, (v) => { patch.strike = v || undefined; updFont(); }),
    h('label', { class: 'ui-field' }, 'Couleur : ', colorIn(cur.color ?? '#000000', (v) => { patch.color = v.toUpperCase() === '#000000' ? undefined : v.toUpperCase(); })),
    fontPrev);
  updFont();

  // --- Remplissage ---
  const FILLS = ['', '#FFFFFF', '#F2F2F2', '#D9D9D9', '#FFF2CC', '#FCE4D6', '#E2EFDA', '#DDEBF7', '#E4DFEC', '#FFFF00', '#92D050', '#00B0F0', '#FFC000', '#FF0000', '#0F9D7A', '#4472C4'];
  const fillPane = h('div', { class: 'fc-pane' }, h('div', { class: 'fc-swatches' }, ...FILLS.map((c) => h('button', {
    class: `fc-swatch${(cur.fill ?? '') === c ? ' on' : ''}`, title: c || 'Aucun remplissage', style: c ? `background:${c}` : '',
    onclick: (e: Event) => { patch.fill = c || undefined; (e.currentTarget as HTMLElement).parentElement!.querySelectorAll('.on').forEach((x) => x.classList.remove('on')); (e.currentTarget as HTMLElement).classList.add('on'); },
  }, c ? '' : '∅'))));

  const panes = { number: numberPane, align: alignPane, font: fontPane, fill: fillPane };
  const labels = { number: 'Nombre', align: 'Alignement', font: 'Police', fill: 'Remplissage' };
  const tabs = h('div', { class: 'fc-tabs', role: 'tablist' });
  const body = h('div', { class: 'fc-body' });
  const show = (t: keyof typeof panes) => {
    tabs.replaceChildren(...(Object.keys(panes) as (keyof typeof panes)[]).map((k) => h('button', { class: `fc-tab${k === t ? ' on' : ''}`, role: 'tab', onclick: () => show(k) }, labels[k])));
    body.replaceChildren(panes[t]);
  };
  show(tab);
  openDialog('Format de cellule', h('div', { class: 'fc' }, tabs, body), [
    { label: 'Annuler' },
    { label: 'OK', primary: true, action: () => { if (Object.keys(patch).length) doc.style(range, patch, 'Format de cellule'); } },
  ]);
}

/** Rechercher et remplacer (Ctrl+F, Ctrl+H). */
export function findDialog(doc: SpreadDoc, goTo: (sheet: number, r: number, c: number) => void, replace = false): void {
  const what = h('input', { class: 'ui-input', 'aria-label': 'Rechercher' }) as HTMLInputElement;
  const by = h('input', { class: 'ui-input', 'aria-label': 'Remplacer par' }) as HTMLInputElement;
  const caseBox = h('input', { type: 'checkbox' }) as HTMLInputElement;
  const wholeBox = h('input', { type: 'checkbox' }) as HTMLInputElement;
  const allSheets = h('input', { type: 'checkbox' }) as HTMLInputElement;
  const info = h('p', { class: 'find-info', role: 'status' });
  const repRow = h('label', { class: 'ui-field' }, 'Remplacer par : ', by);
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
    if (!found.length) { info.textContent = 'Aucun résultat.'; return null; }
    const here = doc.sel.r * 16384 + doc.sel.c;
    const hit = found.find((f) => (f.si === doc.active && f.k > here) || f.si > doc.active) ?? found[0];
    goTo(hit.si, Math.floor(hit.k / 16384), hit.k % 16384);
    info.textContent = `${found.length} cellule${found.length > 1 ? 's' : ''} trouvée${found.length > 1 ? 's' : ''}.`;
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
  openDialog(replace ? 'Rechercher et remplacer' : 'Rechercher', h('div', { class: 'find-dlg' },
    h('label', { class: 'ui-field' }, 'Rechercher : ', what), repRow,
    h('label', { class: 'ui-check' }, caseBox, 'Respecter la casse'),
    h('label', { class: 'ui-check' }, wholeBox, 'Cellule entière'),
    h('label', { class: 'ui-check' }, allSheets, 'Dans tout le classeur'), info), [
    { label: 'Fermer' },
    ...(replace ? [
      { label: 'Tout remplacer', action: () => {
        const found = list();
        doc.change('Remplacer', () => found.forEach((f) => replaceIn(f.si, f.k)));
        toast(found.length ? `${found.length} remplacement${found.length > 1 ? 's' : ''} effectué${found.length > 1 ? 's' : ''}.` : 'Aucun résultat.');
        return false;
      } },
      { label: 'Remplacer', action: () => {
        const k = doc.sel.r * 16384 + doc.sel.c;
        if (doc.sheet.cells.has(k) && matches(textOf(doc.active, k))) replaceIn(doc.active, k);
        next();
        return false;
      } },
    ] : []),
    { label: 'Suivant', primary: true, action: () => { next(); return false; } },
  ]);
  what.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); next(); } });
  setTimeout(() => what.focus(), 0);
}

/** Insérer une fonction : recherche, catégories, description. */
export function insertFunctionDialog(onPick: (en: string) => void): void {
  const q = h('input', { class: 'ui-input', placeholder: 'Rechercher une fonction (ex. « somme », « date », « arrondi »)' }) as HTMLInputElement;
  const catSel = h('select', { class: 'ui-input' }, ...CATEGORIES.map((c) => h('option', { value: c }, c)), h('option', { value: '*' }, 'Toutes')) as HTMLSelectElement;
  const listEl = h('div', { class: 'fn-list', role: 'listbox' });
  const desc = h('div', { class: 'fn-desc' });
  let chosen = 'SUM';
  const fold = (s: string) => s.normalize('NFD').replace(/\p{M}/gu, '').toLowerCase();
  const all = FUNCTION_NAMES.filter((n) => n !== 'TRUE' && n !== 'FALSE');
  const render = () => {
    const term = fold(q.value.trim());
    let names = term ? all.filter((n) => fold(toFrName(n)).includes(term) || fold(FUNC_HELP[n]?.desc ?? '').includes(term) || n.toLowerCase().includes(term))
      : catSel.value === 'Les plus utilisées' ? MOST_USED : catSel.value === '*' ? all : all.filter((n) => FUNC_HELP[n]?.cat === catSel.value);
    names = [...new Set(names)].sort((a, b) => (term || catSel.value !== 'Les plus utilisées' ? toFrName(a).localeCompare(toFrName(b)) : 0));
    if (!names.includes(chosen)) chosen = names[0] ?? chosen;
    listEl.replaceChildren(...names.map((n) => h('button', { class: `fn-row${n === chosen ? ' on' : ''}`, role: 'option',
      onclick: () => { chosen = n; render(); }, ondblclick: () => { close(); onPick(chosen); } }, toFrName(n))));
    const help = FUNC_HELP[chosen];
    desc.replaceChildren(h('b', {}, `${toFrName(chosen)}(${help ? help.args.join(';') : '…'})`), h('p', {}, help?.desc ?? ''));
  };
  q.addEventListener('input', render);
  catSel.addEventListener('change', render);
  q.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); close(); onPick(chosen); } });
  render();
  const close = openDialog('Insérer une fonction', h('div', { class: 'fn-dlg' }, q, h('label', { class: 'ui-field' }, 'Catégorie : ', catSel), listEl, desc), [
    { label: 'Annuler' },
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
      return h('option', { value: String(c) }, t ? `${t} (colonne ${colName(c)})` : `Colonne ${colName(c)}`);
    }));
  };
  header.addEventListener('change', fill);
  fill();
  const order = h('select', { class: 'ui-input' }, h('option', { value: 'asc' }, 'Du plus petit au plus grand (A → Z)'), h('option', { value: 'desc' }, 'Du plus grand au plus petit (Z → A)')) as HTMLSelectElement;
  openDialog('Trier', h('div', { class: 'fc-grid' },
    h('p', {}, `Plage : ${cellName(g.r1, g.c1)}:${cellName(g.r2, g.c2)}`),
    h('label', { class: 'ui-check' }, header, 'Ma plage a des en-têtes'),
    h('label', { class: 'ui-field' }, 'Trier par : ', colSel), h('label', { class: 'ui-field' }, 'Ordre : ', order)), [
    { label: 'Annuler' },
    { label: 'Trier', primary: true, action: () => doc.sort(g, +colSel.value, order.value === 'asc', header.checked) },
  ]);
}

export function shortcutsDialog(): void {
  const rows: [string, string][] = [
    ['Entrée / Maj+Entrée', 'Valider et descendre / monter'], ['Tab / Maj+Tab', 'Valider et aller à droite / à gauche'], ['F2', 'Modifier la cellule'],
    ['Échap', 'Annuler la saisie'], ['Alt+Entrée', 'Retour à la ligne dans la cellule'], ['Ctrl+Entrée', 'Remplir toute la sélection'],
    ['Ctrl+flèche', 'Aller au bord des données'], ['Maj+flèche', 'Étendre la sélection'], ['Ctrl+Origine / Ctrl+Fin', 'Début / fin de la feuille'],
    ['Ctrl+Espace / Maj+Espace', 'Sélectionner la colonne / la ligne'], ['Ctrl+A', 'Tout sélectionner'],
    ['Ctrl+C / Ctrl+X / Ctrl+V', 'Copier / couper / coller'], ['Ctrl+Z / Ctrl+Y', 'Annuler / rétablir'], ['Suppr', 'Effacer le contenu'],
    ['Ctrl+B / Ctrl+I / Ctrl+U', 'Gras / italique / souligné'], ['Ctrl+1', 'Format de cellule'], ['Ctrl+D / Ctrl+R', 'Recopier vers le bas / à droite'],
    ['Ctrl+; / Ctrl+:', 'Date du jour / heure actuelle'], ['Alt+=', 'Somme automatique'], ['Ctrl+Maj+%', 'Format pourcentage'], ['Ctrl+Maj+$', 'Format monétaire'],
    ['Ctrl++ / Ctrl+-', 'Insérer / supprimer des cellules'], ['Ctrl+Page suiv. / préc.', 'Feuille suivante / précédente'], ['Maj+F11', 'Nouvelle feuille'],
    ['Ctrl+F / Ctrl+H', 'Rechercher / remplacer'], ['Ctrl+N / Ctrl+O / Ctrl+S', 'Nouveau / ouvrir / enregistrer'], ['F12', 'Enregistrer sous'],
    ['Ctrl+P', 'Imprimer ou PDF'], ['Ctrl+W', 'Fermer le classeur'], ['Ctrl+`', 'Afficher les formules'], ['F4 (pendant la saisie)', 'Basculer les $ d’une référence'],
    ['Ctrl+Maj+L', 'Activer ou retirer le filtre'], ['Alt+Bas', 'Ouvrir la liste déroulante de la cellule'], ['Suppr (graphique sélectionné)', 'Supprimer le graphique'],
  ];
  openDialog('Raccourcis clavier', h('div', { class: 'kbd-list' }, h('p', {}, 'Les mêmes que dans Excel. Sur iPad, ⌘ remplace Ctrl.'),
    h('table', {}, ...rows.map(([k, d]) => h('tr', {}, h('td', {}, h('kbd', {}, k)), h('td', {}, d))))));
}
