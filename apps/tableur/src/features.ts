// Filtres automatiques, listes déroulantes, mise en forme conditionnelle, validation des données et graphiques :
// fenêtres et menus.
// SPDX-License-Identifier: MPL-2.0
import { $L, lang, pct } from '@suite/ui/i18n';
import { h, icon, openDialog, toast, type IconNode } from '@suite/ui';
import * as I from 'lucide';
import {
  Sheet, norm, rangeName, parseCellName, colName, type Range, type Style, type CondRule, type CondKind, type CondOp,
  type FilterCrit, type Validation, type ValidKind, type Chart, type ChartKind, type TrendKind,
} from './model';
import type { SpreadDoc } from './doc';
import { formatValue, parseInput } from './numfmt';
import { fromLocal, toLocal, quoteSheet } from './formula';
import { checkInput, listItems, matchCrit, normSpace } from './cond';
import { TRENDS, chartData, renderChart, CHART_KINDS } from './charts';

// ---------- Fenêtre flottante ----------
/** Petite fenêtre accrochée sous un élément ; se ferme en cliquant ailleurs ou avec Échap. */
export function openPopup(anchor: DOMRect, content: HTMLElement, cls = ''): () => void {
  document.querySelector('.ta-pop')?.dispatchEvent(new Event('close'));
  const pop = h('div', { class: `ta-pop ${cls}`, role: 'dialog' }, content);
  document.body.append(pop);
  const w = pop.offsetWidth, ht = pop.offsetHeight;
  pop.style.left = `${Math.max(6, Math.min(anchor.left, innerWidth - w - 6))}px`;
  pop.style.top = `${anchor.bottom + ht + 6 > innerHeight && anchor.top - ht - 6 > 0 ? anchor.top - ht - 4 : Math.min(anchor.bottom + 4, innerHeight - ht - 6)}px`;
  const close = () => { pop.remove(); document.removeEventListener('pointerdown', outside, true); document.removeEventListener('keydown', esc, true); };
  const outside = (e: Event) => { if (!pop.contains(e.target as Node)) close(); };
  const esc = (e: KeyboardEvent) => { if (e.key === 'Escape') { e.stopPropagation(); close(); document.querySelector<HTMLElement>('.grid')?.focus(); } };
  setTimeout(() => document.addEventListener('pointerdown', outside, true));
  document.addEventListener('keydown', esc, true);
  pop.addEventListener('close', close);
  return close;
}

const OPS: { op: CondOp; label: string; two?: boolean; text?: boolean }[] = [
  { op: 'eq', label: $L('est égal à') }, { op: 'ne', label: $L('est différent de') },
  { op: 'gt', label: $L('est supérieur à') }, { op: 'ge', label: $L('est supérieur ou égal à') },
  { op: 'lt', label: $L('est inférieur à') }, { op: 'le', label: $L('est inférieur ou égal à') },
  { op: 'between', label: $L('est compris entre'), two: true }, { op: 'notBetween', label: $L('n’est pas compris entre'), two: true },
  { op: 'contains', label: $L('contient'), text: true }, { op: 'notContains', label: $L('ne contient pas'), text: true },
  { op: 'begins', label: $L('commence par'), text: true }, { op: 'ends', label: $L('se termine par'), text: true },
];
const opSelect = (ops: typeof OPS, value?: CondOp) => h('select', { class: 'ui-input' }, ...ops.map((o) => h('option', { value: o.op, selected: o.op === value }, o.label)));

// ---------- Filtre automatique ----------
/** Active ou retire le filtre (Ctrl+Maj+L). */
export function toggleFilter(doc: SpreadDoc, region: (r: number, c: number) => Range): void {
  if (doc.sheet.autoFilter) { doc.setAutoFilter(null); toast($L('Filtre retiré.')); return; }
  let g = norm(doc.sel.range);
  if (g.r1 === g.r2) g = region(g.r1, g.c1);
  if (g.r2 <= g.r1) { toast($L('Placez-vous dans un tableau qui a une ligne de titres.')); return; }
  doc.setAutoFilter(g);
}

/** Fenêtre du bouton ▾ d'une colonne filtrée : tri, critère, cases à cocher. */
export function filterPopup(doc: SpreadDoc, c: number, anchor: DOMRect, region: (r: number, c: number) => Range): void {
  const s = doc.sheet, af = s.autoFilter;
  if (!af) return;
  // Le filtre s'étend aux lignes ajoutées sous le tableau.
  const reg = region(af.range.r1, c);
  const r2 = Math.max(af.range.r2, reg.r2);
  const title = s.get(af.range.r1, c);
  const name = title ? formatValue(title.v, title.s?.fmt).text || colName(c) : colName(c);
  const crit = af.cols[c];
  // Valeurs de la colonne, parmi les lignes que les autres filtres laissent visibles.
  const others = Object.entries(af.cols).filter(([k]) => Number(k) !== c).map(([k, v]) => [Number(k), v] as const);
  const values = new Map<string, number | string>();
  let numeric = 0, total = 0;
  for (let r = af.range.r1 + 1; r <= r2; r++) {
    const ok = others.every(([cc, k]) => { const x = s.get(r, cc); return matchCrit(k, x?.v ?? null, x ? formatValue(x.v, x.s?.fmt).text : ''); });
    if (!ok) continue;
    const x = s.get(r, c);
    const text = x ? formatValue(x.v, x.s?.fmt).text : '';
    if (!values.has(text)) values.set(text, typeof x?.v === 'number' ? x.v : text.toLocaleLowerCase('fr'));
    total++;
    if (typeof x?.v === 'number') numeric++;
  }
  const sorted = [...values.entries()].sort((a, b) => {
    if (a[0] === '') return 1; if (b[0] === '') return -1;
    return typeof a[1] === 'number' && typeof b[1] === 'number' ? a[1] - b[1] : String(a[1]).localeCompare(String(b[1]), 'fr', { numeric: true });
  });
  const isNum = numeric > total / 2;
  const checks = sorted.map(([text]) => {
    const box = h('input', { type: 'checkbox', checked: !crit?.values || crit.values.some((v) => normSpace(v) === normSpace(text)) });
    return { text, box, row: h('label', { class: 'ui-check' }, box, h('span', {}, text === '' ? $L('(Vides)') : text)) };
  });
  const all = h('input', { type: 'checkbox' });
  const syncAll = () => { const n = checks.filter((x) => x.box.checked).length; all.checked = n === checks.length; all.indeterminate = n > 0 && n < checks.length; };
  all.addEventListener('change', () => { for (const x of checks) if (!x.row.hidden) x.box.checked = all.checked; syncAll(); });
  for (const x of checks) x.box.addEventListener('change', syncAll);
  syncAll();
  const search = h('input', { class: 'ui-input', type: 'search', placeholder: $L('Rechercher'), 'aria-label': $L('Rechercher une valeur') });
  search.addEventListener('input', () => {
    const q = search.value.toLocaleLowerCase('fr');
    for (const x of checks) { x.row.hidden = !!q && !x.text.toLocaleLowerCase('fr').includes(q); if (q) x.box.checked = !x.row.hidden; }
    syncAll();
  });
  const ops = OPS.filter((o) => (isNum ? !o.text : true));
  const op = opSelect([{ op: '' as CondOp, label: isNum ? $L('Filtre numérique…') : $L('Filtre textuel…') }, ...ops], crit?.op);
  const va = h('input', { class: 'ui-input', placeholder: $L('Valeur'), value: crit?.a ?? '', 'aria-label': $L('Valeur') });
  const vb = h('input', { class: 'ui-input', placeholder: $L('et'), value: crit?.b ?? '', 'aria-label': $L('Seconde valeur') });
  const syncOp = () => { vb.hidden = !OPS.find((o) => o.op === op.value)?.two; };
  op.addEventListener('change', syncOp);
  syncOp();
  const range = (): Range => ({ ...af.range, r2 });
  const item = (ic: IconNode, label: string, action: () => void, disabled = false) =>
    h('button', { class: 'ta-pop-item', disabled, onclick: () => { close(); action(); } }, icon(ic, 16), label);
  const apply = () => {
    const kept = checks.filter((x) => x.box.checked).map((x) => x.text);
    const k: FilterCrit = {};
    if (kept.length < checks.length) k.values = kept;
    if (op.value && va.value.trim()) { k.op = op.value as CondOp; k.a = va.value.trim(); if (!vb.hidden) k.b = vb.value.trim(); }
    if (!kept.length && !k.op) { toast($L('Cochez au moins une valeur.')); return; }
    close();
    doc.filterColumn(c, k.values || k.op ? k : null, r2);
  };
  const body = h('div', { class: 'flt' },
    item(I.ArrowDownAZ, isNum ? $L('Trier du plus petit au plus grand') : $L('Trier de A à Z'), () => doc.sort(range(), c, true, true)),
    item(I.ArrowDownZA, isNum ? $L('Trier du plus grand au plus petit') : $L('Trier de Z à A'), () => doc.sort(range(), c, false, true)),
    h('hr'),
    item(I.FunnelX, $L('Effacer le filtre de « {0} »', name), () => doc.filterColumn(c, null), !crit),
    h('div', { class: 'flt-custom' }, op, va, vb),
    search,
    h('div', { class: 'flt-values' }, h('label', { class: 'ui-check' }, all, h('b', {}, $L('(Sélectionner tout)'))), ...checks.map((x) => x.row)),
    h('div', { class: 'flt-actions' },
      h('button', { class: 'ui-button', onclick: () => close() }, $L('Annuler')),
      h('button', { class: 'ui-button primary', onclick: apply }, 'OK')));
  body.addEventListener('keydown', (e) => { if (e.key === 'Enter' && (e.target as HTMLElement).tagName === 'INPUT') { e.preventDefault(); apply(); } });
  const close = openPopup(anchor, body);
}

// ---------- Listes déroulantes ----------
export function listPopup(doc: SpreadDoc, r: number, c: number, anchor: DOMRect, onPick: () => void): void {
  const v = doc.sheet.validationAt(r, c);
  if (!v) return;
  const items = listItems(v, doc.sheet, doc.engine);
  if (!items.length) { toast($L('La liste est vide.')); return; }
  const cell = doc.sheet.get(r, c);
  const current = cell ? formatValue(cell.v, cell.s?.fmt).text : '';
  const list = h('div', { class: 'list-pop', role: 'listbox' }, ...items.map((t) =>
    h('button', { class: `ta-pop-item${t === current ? ' on' : ''}`, role: 'option', onclick: () => { close(); doc.input(r, c, t); onPick(); } }, t)));
  list.addEventListener('keydown', (e) => {
    const btns = [...list.querySelectorAll<HTMLButtonElement>('button')];
    const i = btns.indexOf(document.activeElement as HTMLButtonElement);
    if (e.key === 'ArrowDown') { e.preventDefault(); btns[Math.min(btns.length - 1, i + 1)]?.focus(); }
    if (e.key === 'ArrowUp') { e.preventDefault(); btns[Math.max(0, i - 1)]?.focus(); }
  });
  list.style.minWidth = `${Math.max(140, anchor.width)}px`;
  const close = openPopup(anchor, list);
  (list.querySelector<HTMLButtonElement>('.on') ?? list.querySelector('button'))?.focus();
}

/** Vérifie une saisie selon la validation de la cellule. Arrêt : refus ; avertissement : on demande. */
export function validateInput(doc: SpreadDoc, r: number, c: number, text: string, cancel: () => void, refocus: () => void): boolean | Promise<boolean> {
  const v = doc.sheet.validationAt(r, c);
  if (!v || v.kind === 'any' || text.startsWith('=')) return true;
  const p = text.trim() === '' ? { v: null } : parseInput(text);
  const msg = checkInput(v, p.v, text, doc.sheet, doc.engine);
  if (!msg) return true;
  if (v.strict === false) {
    return new Promise((resolve) => {
      let answered = false;
      openDialog($L('Avertissement'), h('p', {}, msg, h('br'), $L('Voulez-vous continuer ?')), [
        { label: $L('Non'), action: () => { answered = true; resolve(false); } },
        { label: $L('Oui'), primary: true, action: () => { answered = true; resolve(true); } },
      ], () => { if (!answered) resolve(false); });
    });
  }
  let cancelled = false;
  openDialog($L('Saisie non valide'), h('p', {}, msg), [
    { label: $L('Annuler'), action: () => { cancelled = true; cancel(); } },
    { label: $L('Réessayer'), primary: true },
  ], () => { if (!cancelled) setTimeout(refocus); });
  return false;
}

// ---------- Validation des données ----------
const KINDS: { kind: ValidKind; label: string }[] = [
  { kind: 'any', label: $L('Tout (aucune restriction)') }, { kind: 'list', label: $L('Liste') }, { kind: 'whole', label: $L('Nombre entier') },
  { kind: 'decimal', label: $L('Décimal') }, { kind: 'date', label: 'Date' }, { kind: 'length', label: $L('Longueur du texte') },
];
export function validationDialog(doc: SpreadDoc, range: Range): void {
  const g = norm(range);
  const old = doc.sheet.validationAt(g.r1, g.c1);
  const kind = h('select', { class: 'ui-input' }, ...KINDS.map((k) => h('option', { value: k.kind, selected: k.kind === (old?.kind ?? 'list') }, k.label)));
  const src = h('input', { class: 'ui-input', placeholder: $L('Oui;Non;Peut-être   ou   =$E$2:$E$10'),
    value: old?.source ? '=' + toLocal(old.source) : old?.items?.join(lang === 'fr' || old.items.some((x) => x.includes(',')) ? ';' : ',') ?? '' });
  const op = opSelect(OPS.filter((o) => !o.text), old?.op ?? 'between');
  const a = h('input', { class: 'ui-input', value: old?.a ?? '' });
  const b = h('input', { class: 'ui-input', value: old?.b ?? '' });
  const blank = h('input', { type: 'checkbox', checked: old?.blank !== false });
  const style = h('select', { class: 'ui-input' }, h('option', { value: 'stop', selected: old?.strict !== false }, $L('Arrêt (refuse la saisie)')), h('option', { value: 'warn', selected: old?.strict === false }, $L('Avertissement (demande confirmation)')));
  const err = h('input', { class: 'ui-input', value: old?.error ?? '', placeholder: $L('Message affiché en cas d’erreur (facultatif)') });
  const rows: Record<string, HTMLElement[]> = {};
  const row = (key: string, label: string, el: HTMLElement) => { const l = h('span', {}, label); (rows[key] ??= []).push(l, el); return [l, el]; };
  const body = h('div', { class: 'dv-grid' },
    h('span', {}, $L('Plage')), h('b', {}, rangeName(g)),
    ...row('all', $L('Autoriser'), kind),
    ...row('list', 'Source', src),
    ...row('num', $L('Données'), op),
    ...row('num', $L('Minimum / valeur'), a),
    ...row('two', 'Maximum', b),
    ...row('msg', $L('Style d’alerte'), style),
    ...row('msg', $L('Message d’erreur'), err),
    h('span'), h('label', { class: 'ui-check' }, blank, $L('Accepter les cellules vides')),
  );
  const hint = h('p', { class: 'muted', style: 'margin:8px 0 0;font-size:12px' });
  const sync = () => {
    const k = kind.value as ValidKind;
    for (const el of rows.list) el.hidden = k !== 'list';
    for (const el of rows.num) el.hidden = k === 'list' || k === 'any';
    for (const el of rows.two) el.hidden = k === 'list' || k === 'any' || !OPS.find((o) => o.op === op.value)?.two;
    for (const el of rows.msg) el.hidden = k === 'any';
    a.placeholder = k === 'date' ? $L('ex. 01/01/2027') : k === 'length' ? $L('nombre de caractères') : $L('ex. 0');
    b.placeholder = k === 'date' ? $L('ex. 31/12/2027') : $L('ex. 100');
    hint.textContent = k === 'list' ? $L('Séparez les choix par des points-virgules, ou indiquez une plage qui contient la liste (=$E$2:$E$10).') : '';
  };
  kind.addEventListener('change', sync); op.addEventListener('change', sync);
  sync();
  const toValue = (t: string, k: ValidKind) => {
    t = t.trim();
    if (!t) return undefined;
    if (t.startsWith('=')) return '=' + fromLocal(t.slice(1));
    const p = parseInput(t);
    if (typeof p.v !== 'number') throw new Error(k === 'date' ? $L('« {0} » n’est pas une date.', t) : $L('« {0} » n’est pas un nombre.', t));
    return String(p.v);
  };
  openDialog($L('Validation des données'), h('div', {}, body, hint), [
    { label: $L('Effacer tout'), action: () => { doc.setValidation(g, null); } },
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      const k = kind.value as ValidKind;
      if (k === 'any') { doc.setValidation(g, null); return; }
      const v: Omit<Validation, 'range'> = { kind: k, strict: style.value === 'stop', blank: blank.checked };
      if (err.value.trim()) v.error = err.value.trim();
      try {
        if (k === 'list') {
          const t = src.value.trim();
          if (!t) { toast($L('Indiquez les choix de la liste.')); return false; }
          if (t.startsWith('=')) v.source = fromLocal(t.slice(1));
          else v.items = t.split(lang === 'fr' || t.includes(';') ? ';' : ',').map((x) => x.trim()).filter(Boolean);
        } else {
          v.op = op.value as CondOp;
          v.a = toValue(a.value, k);
          if (!b.hidden) v.b = toValue(b.value, k);
          if (v.a === undefined || (!b.hidden && v.b === undefined)) { toast($L('Indiquez les valeurs limites.')); return false; }
        }
      } catch (e) { toast((e as Error).message); return false; }
      doc.setValidation(g, v);
      if (k === 'list') toast($L('Liste créée : touchez le bouton ▾ à droite de la cellule pour choisir.'));
    } },
  ]);
}

// ---------- Mise en forme conditionnelle ----------
export const CF_STYLES: { label: string; style: Style }[] = [
  { label: $L('Remplissage rouge clair, texte rouge foncé'), style: { fill: '#FFC7CE', color: '#9C0006' } },
  { label: $L('Remplissage jaune, texte jaune foncé'), style: { fill: '#FFEB9C', color: '#9C5700' } },
  { label: $L('Remplissage vert, texte vert foncé'), style: { fill: '#C6EFCE', color: '#006100' } },
  { label: $L('Remplissage rouge clair'), style: { fill: '#FFC7CE' } },
  { label: $L('Texte rouge'), style: { color: '#C00000' } },
  { label: $L('Texte gras'), style: { bold: true } },
  { label: $L('Remplissage bleu clair'), style: { fill: '#DDEBF7', color: '#1F4E79' } },
];
const PERIODS = [
  ['yesterday', $L('Hier')], ['today', $L('Aujourd’hui')], ['tomorrow', $L('Demain')], ['last7', $L('Les 7 derniers jours')],
  ['lastWeek', $L('La semaine dernière')], ['thisWeek', $L('Cette semaine')], ['nextWeek', $L('La semaine prochaine')],
  ['lastMonth', $L('Le mois dernier')], ['thisMonth', $L('Ce mois-ci')], ['nextMonth', $L('Le mois prochain')],
];
const SCALES: { label: string; colors: string[] }[] = [
  { label: $L('Vert – jaune – rouge'), colors: ['#63BE7B', '#FFEB84', '#F8696B'] },
  { label: $L('Rouge – jaune – vert'), colors: ['#F8696B', '#FFEB84', '#63BE7B'] },
  { label: $L('Blanc – vert'), colors: ['#FFFFFF', '#63BE7B'] },
];
const BARS: { label: string; color: string }[] = [
  { label: $L('Bleu'), color: '#638EC6' }, { label: $L('Vert'), color: '#63C384' }, { label: $L('Rouge'), color: '#FF555A' },
];

/** Description d'une règle, pour le gestionnaire. */
export function describeRule(r: CondRule): string {
  const v = (x?: string) => (x?.startsWith('=') ? '=' + toLocal(x.slice(1)) : formatValue(x !== undefined && /^-?\d+(\.\d+)?$/.test(x) ? Number(x) : x ?? '').text);
  const opl = (op?: CondOp) => OPS.find((o) => o.op === op)?.label ?? '';
  switch (r.kind) {
    case 'cell': return $L('Valeur {0} {1}{2}', opl(r.op), v(r.a), r.b !== undefined ? $L(' et {0}', v(r.b)) : '');
    case 'text': return $L('Texte qui {0} « {1} »', opl(r.op), r.a ?? '');
    case 'dup': return $L('Valeurs en double');
    case 'unique': return $L('Valeurs uniques');
    case 'top': return $L('{0}{1} valeurs les plus élevées', r.n ?? 10, r.percent ? pct('') : '');
    case 'bottom': return $L('{0}{1} valeurs les moins élevées', r.n ?? 10, r.percent ? pct('') : '');
    case 'aboveAvg': return $L('Au-dessus de la moyenne');
    case 'belowAvg': return $L('En dessous de la moyenne');
    case 'blank': return $L('Cellules vides');
    case 'notBlank': return $L('Cellules non vides');
    case 'date': return $L('Date : {0}', PERIODS.find((p) => p[0] === r.period)?.[1] ?? '').toLowerCase().replace(/^date/, 'Date');
    case 'formula': return $L('Formule : ={0}', toLocal(r.a ?? ''));
    case 'scale': return $L('Échelle de couleurs');
    case 'bar': return $L('Barres de données');
  }
}

/** Fenêtre d'une règle de surbrillance (supérieur à, texte qui contient, 10 premiers…). */
export function condRuleDialog(doc: SpreadDoc, kind: CondKind, range: Range, op?: CondOp, edit?: { index: number }): void {
  const g = norm(range);
  const old = edit ? doc.sheet.cond[edit.index] : undefined;
  const titles: Partial<Record<CondKind, string>> = {
    cell: $L('Mettre en évidence les cellules'), text: $L('Texte qui contient'), dup: $L('Valeurs en double'), top: $L('Valeurs les plus élevées'), bottom: $L('Valeurs les moins élevées'),
    date: $L('Une date se produisant'), formula: $L('Règle avec une formule'), aboveAvg: $L('Au-dessus de la moyenne'), belowAvg: $L('En dessous de la moyenne'), blank: $L('Cellules vides'),
  };
  const fields: HTMLElement[] = [];
  const add = (label: string, el: HTMLElement) => { fields.push(h('span', {}, label), el); return el; };
  const ops = kind === 'text' ? OPS.filter((o) => o.text) : OPS.filter((o) => !o.text);
  const opSel = kind === 'cell' || kind === 'text' ? add('Condition', opSelect(ops, old?.op ?? op ?? (kind === 'text' ? 'contains' : 'gt'))) as HTMLSelectElement : null;
  const show = (x?: string) => (x === undefined ? '' : x.startsWith('=') ? '=' + toLocal(x.slice(1)) : /^-?\d+(\.\d+)?(e-?\d+)?$/.test(x) ? formatValue(Number(x)).text : x);
  const a = kind === 'cell' || kind === 'text' ? add(kind === 'text' ? $L('Texte') : $L('Valeur'), h('input', { class: 'ui-input', value: show(old?.a), placeholder: kind === 'cell' ? $L('ex. 1000 ou =B2') : '' })) as HTMLInputElement : null;
  const b = kind === 'cell' ? add($L('Et'), h('input', { class: 'ui-input', value: show(old?.b) })) as HTMLInputElement : null;
  const dupSel = kind === 'dup' ? add($L('Mettre en évidence'), h('select', { class: 'ui-input' }, h('option', { value: 'dup' }, $L('les valeurs en double')), h('option', { value: 'unique', selected: old?.kind === 'unique' }, $L('les valeurs uniques')))) as HTMLSelectElement : null;
  const n = kind === 'top' || kind === 'bottom' ? add($L('Nombre'), h('input', { class: 'ui-input', type: 'number', min: '1', value: String(old?.n ?? 10) })) as HTMLInputElement : null;
  const pct = kind === 'top' || kind === 'bottom' ? h('input', { type: 'checkbox', checked: !!old?.percent }) : null;
  if (pct) fields.push(h('span'), h('label', { class: 'ui-check' }, pct, $L('En pourcentage')));
  const period = kind === 'date' ? add($L('Période'), h('select', { class: 'ui-input' }, ...PERIODS.map(([k, l]) => h('option', { value: k, selected: k === (old?.period ?? 'today') }, l)))) as HTMLSelectElement : null;
  const formula = kind === 'formula' ? add($L('Formule'), h('input', { class: 'ui-input', value: old?.a ? '=' + toLocal(old.a) : '=', placeholder: $L('ex. =$C{0}>1000', g.r1 + 1) })) as HTMLInputElement : null;
  const presetIdx = old?.style ? CF_STYLES.findIndex((p) => JSON.stringify(p.style) === JSON.stringify(old.style)) : 0;
  const styleSel = add('Format', h('select', { class: 'ui-input' }, ...CF_STYLES.map((p, i) => h('option', { value: String(i), selected: i === Math.max(0, presetIdx) }, p.label)))) as HTMLSelectElement;
  const preview = h('div', { class: 'cf-preview' }, 'AaBbCc 123');
  const syncPreview = () => {
    const st = CF_STYLES[Number(styleSel.value)].style;
    Object.assign(preview.style, { background: st.fill ?? '#fff', color: st.color ?? '#000', fontWeight: st.bold ? 'bold' : 'normal' });
    if (b) { const two = OPS.find((o) => o.op === opSel?.value)?.two; b.hidden = !two; (b.previousElementSibling as HTMLElement).hidden = !two; }
  };
  styleSel.addEventListener('change', syncPreview); opSel?.addEventListener('change', syncPreview);
  const help = kind === 'formula' ? h('p', { style: 'font-size:12px;margin:8px 0 0' },
    $L('La formule est écrite pour la première cellule ({0}) et adaptée aux autres. Elle doit renvoyer VRAI pour les cellules à mettre en forme.', rangeName({ ...g, r2: g.r1, c2: g.c1 }))) : null;
  const body = h('div', {}, h('div', { class: 'cf-grid' }, h('span', {}, $L('Plage')), h('b', {}, rangeName(g)), ...fields), h('div', { style: 'margin-top:10px' }, preview), help ?? '');
  setTimeout(syncPreview);
  const val = (t: string) => {
    t = t.trim();
    if (t.startsWith('=')) return '=' + fromLocal(t.slice(1));
    const p = parseInput(t);
    return typeof p.v === 'number' ? String(p.v) : t;
  };
  openDialog(titles[kind] ?? $L('Mise en forme conditionnelle'), body, [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      const rule: CondRule = { range: g, kind, style: { ...CF_STYLES[Number(styleSel.value)].style } };
      try {
        if (opSel) rule.op = opSel.value as CondOp;
        if (a) { if (!a.value.trim()) { toast($L('Indiquez une valeur.')); return false; } rule.a = kind === 'text' ? a.value.trim() : val(a.value); }
        if (b && !b.hidden) { if (!b.value.trim()) { toast($L('Indiquez la seconde valeur.')); return false; } rule.b = val(b.value); }
        if (dupSel) rule.kind = dupSel.value as CondKind;
        if (n) { rule.n = Math.max(1, Math.round(Number(n.value) || 10)); rule.percent = pct!.checked; }
        if (period) rule.period = period.value;
        if (formula) { const f = formula.value.trim().replace(/^=/, ''); if (!f) { toast($L('Écrivez une formule.')); return false; } rule.a = fromLocal(f); }
      } catch (e) { toast($L('Formule incorrecte : {0}', (e as Error).message)); return false; }
      if (edit) { const list = [...doc.sheet.cond]; list[edit.index] = { ...rule, range: old!.range }; doc.setCond(list); }
      else doc.addCond(rule);
    } },
  ]);
  setTimeout(() => (a ?? formula ?? n)?.focus(), 30);
}

/** Éléments du menu « Mise en forme conditionnelle ». */
export function condMenuItems(getDoc: () => SpreadDoc, sel: () => Range, manage: () => void): { label: string; action: () => void }[] {
  const quick = (rule: Omit<CondRule, 'range'>) => () => getDoc().addCond({ ...rule, range: sel() } as CondRule);
  return [
    { label: $L('Supérieur à…'), action: () => condRuleDialog(getDoc(), 'cell', sel(), 'gt') },
    { label: $L('Inférieur à…'), action: () => condRuleDialog(getDoc(), 'cell', sel(), 'lt') },
    { label: $L('Entre…'), action: () => condRuleDialog(getDoc(), 'cell', sel(), 'between') },
    { label: $L('Égal à…'), action: () => condRuleDialog(getDoc(), 'cell', sel(), 'eq') },
    { label: $L('Texte qui contient…'), action: () => condRuleDialog(getDoc(), 'text', sel(), 'contains') },
    { label: $L('Une date se produisant…'), action: () => condRuleDialog(getDoc(), 'date', sel()) },
    { label: $L('Valeurs en double…'), action: () => condRuleDialog(getDoc(), 'dup', sel()) },
    { label: $L('10 valeurs les plus élevées…'), action: () => condRuleDialog(getDoc(), 'top', sel()) },
    { label: $L('10 valeurs les moins élevées…'), action: () => condRuleDialog(getDoc(), 'bottom', sel()) },
    { label: $L('Au-dessus de la moyenne'), action: () => condRuleDialog(getDoc(), 'aboveAvg', sel()) },
    { label: $L('En dessous de la moyenne'), action: () => condRuleDialog(getDoc(), 'belowAvg', sel()) },
    ...BARS.map((x) => ({ label: $L('Barres de données : {0}', x.label.toLowerCase()), action: quick({ kind: 'bar', colors: [x.color] }) })),
    ...SCALES.map((x) => ({ label: $L('Échelle de couleurs : {0}', x.label.toLowerCase()), action: quick({ kind: 'scale', colors: x.colors }) })),
    { label: $L('Nouvelle règle avec une formule…'), action: () => condRuleDialog(getDoc(), 'formula', sel()) },
    { label: $L('Effacer les règles de la sélection'), action: () => getDoc().clearCond(sel()) },
    { label: $L('Effacer les règles de toute la feuille'), action: () => getDoc().clearCond() },
    { label: $L('Gérer les règles…'), action: manage },
  ];
}

const parseRange = (t: string): Range | null => {
  const [a, b] = t.replace(/\$/g, '').split(':');
  const p = parseCellName(a ?? ''), q = b ? parseCellName(b) : p;
  return p && q ? norm({ r1: p.r, c1: p.c, r2: q.r, c2: q.c }) : null;
};

/** Gestionnaire des règles de la feuille : ordre (priorité), plage, modification, suppression. */
export function condManager(doc: SpreadDoc): void {
  let rules = structuredClone(doc.sheet.cond);
  let selected = 0;
  const list = h('div', { class: 'cf-list' });
  const swatch = (r: CondRule) => {
    if (r.kind === 'scale') return h('div', { class: 'cf-swatch', style: `background:linear-gradient(90deg,${(r.colors ?? []).join(',')})` });
    if (r.kind === 'bar') return h('div', { class: 'cf-swatch', style: `background:linear-gradient(90deg,${r.colors?.[0]} 60%,#fff 60%)` });
    return h('div', { class: 'cf-swatch', style: `background:${r.style?.fill ?? '#fff'};color:${r.style?.color ?? '#000'};font-weight:${r.style?.bold ? 'bold' : 'normal'}` }, 'AaBb');
  };
  const btn = (ic: IconNode, label: string, fn: () => void, disabled = false) => h('button', { type: 'button', title: label, 'aria-label': label, disabled, onclick: fn }, icon(ic, 16));
  const render = () => {
    list.replaceChildren(...(rules.length ? rules.map((r, i) => {
      const rangeIn = h('input', { class: 'ui-input', value: rangeName(r.range), 'aria-label': $L('S’applique à') });
      rangeIn.addEventListener('change', () => { const g = parseRange(rangeIn.value); if (g) r.range = g; else { toast($L('Plage non valide (ex. B2:B20).')); rangeIn.value = rangeName(r.range); } });
      return h('div', { class: `cf-row${i === selected ? ' on' : ''}`, onclick: () => { selected = i; for (const el of list.children) el.classList.toggle('on', el === list.children[i]); } },
        swatch(r), h('span', {}, describeRule(r)), rangeIn,
        h('div', { class: 'cf-row-btns' },
          btn(I.ArrowUp, $L('Monter (plus prioritaire)'), () => { if (i > 0) { [rules[i - 1], rules[i]] = [rules[i], rules[i - 1]]; selected = i - 1; render(); } }, i === 0),
          btn(I.ArrowDown, $L('Descendre'), () => { if (i < rules.length - 1) { [rules[i + 1], rules[i]] = [rules[i], rules[i + 1]]; selected = i + 1; render(); } }, i === rules.length - 1),
          btn(I.Pencil, $L('Modifier'), () => { if (r.kind === 'scale' || r.kind === 'bar') { toast($L('Pour changer les couleurs, supprimez la règle et choisissez-en une autre.')); return; } close(); doc.setCond(rules); condRuleDialog(doc, r.kind === 'unique' ? 'dup' : r.kind, r.range, r.op, { index: i }); }, r.kind === 'scale' || r.kind === 'bar'),
          btn(I.Trash2, $L('Supprimer'), () => { rules.splice(i, 1); selected = Math.max(0, Math.min(selected, rules.length - 1)); render(); })));
    }) : [h('p', {}, $L('Aucune règle sur cette feuille. Sélectionnez des cellules puis choisissez une règle dans le menu « Mise en forme conditionnelle ».'))]));
  };
  render();
  const close = openDialog($L('Gérer les règles de mise en forme'), h('div', {}, h('p', { style: 'margin:0 0 8px;font-size:12px' }, $L('La règle du haut est prioritaire.')), list), [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => { doc.setCond(rules); } },
  ]);
}

// ---------- Graphiques ----------
const KIND_ICON: Record<ChartKind, IconNode> = {
  col: I.ChartColumnBig, bar: I.ChartBarBig, line: I.ChartLine, area: I.ChartArea, pie: I.ChartPie, doughnut: I.Donut, scatter: I.ChartScatter,
};
/** Position en pixels (zoom 100 %) d'une colonne ou d'une ligne. */
export const sheetX = (s: Sheet, c: number) => { let x = 0; for (let i = 0; i < c; i++) x += s.colWidth(i); return x; };
export const sheetY = (s: Sheet, r: number) => { let y = 0; for (let i = 0; i < r; i++) y += s.rowHeight(i); return y; };

/** Insertion ou modification d'un graphique, avec aperçu. */
export function chartDialog(doc: SpreadDoc, region: (r: number, c: number) => Range, existing?: Chart, kind0: ChartKind = 'col', combo = false): void {
  const s = doc.sheet;
  let g = norm(doc.sel.range);
  if (!existing && g.r1 === g.r2 && g.c1 === g.c2) g = region(g.r1, g.c1);
  const ch: Chart = existing ? structuredClone(existing) : {
    id: `ch${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`, kind: kind0,
    data: `${quoteSheet(s.name)}!${'$' + colName(g.c1) + '$' + (g.r1 + 1)}:${'$' + colName(g.c2) + '$' + (g.r2 + 1)}`,
    x: sheetX(s, g.c2 + 2), y: sheetY(s, g.r1), w: 480, h: 300,
  };
  if (combo) { const n = chartData(ch, s, doc.engine)?.series.length ?? 0; if (n > 1) { ch.lines = [n - 1]; ch.secondary = [n - 1]; } }
  if (!existing) {
    // Titre proposé : le texte au-dessus du tableau, ou le titre de la seule série.
    const above = g.r1 > 0 ? s.get(g.r1 - 1, g.c1) : undefined;
    const d0 = chartData(ch, s, doc.engine);
    ch.title = typeof above?.v === 'string' ? above.v : d0 && d0.series.length === 1 && d0.series[0].name !== $L('Série 1') ? d0.series[0].name : '';
  }
  const preview = h('div', { class: 'ch-preview' });
  const kinds = h('div', { class: 'ch-kinds', role: 'radiogroup', 'aria-label': $L('Type de graphique') });
  const title = h('input', { class: 'ui-input', value: ch.title ?? '' });
  const data = h('input', { class: 'ui-input', value: toLocal(ch.data) });
  const byRows = h('select', { class: 'ui-input' }, h('option', { value: 'c', selected: !ch.byRows }, $L('en colonnes')), h('option', { value: 'r', selected: !!ch.byRows }, $L('en lignes')));
  const legend = h('select', { class: 'ui-input' }, ...[['auto', $L('Automatique')], ['right', $L('À droite')], ['bottom', $L('En bas')], ['top', $L('En haut')], ['none', $L('Aucune')]].map(([v, l]) => h('option', { value: v, selected: (ch.legend ?? 'auto') === v }, l)));
  const labels = h('input', { type: 'checkbox', checked: ch.labels ?? (ch.kind === 'pie' || ch.kind === 'doughnut') });
  const stacked = h('input', { type: 'checkbox', checked: !!ch.stacked });
  const stackRow = h('label', { class: 'ui-check' }, stacked, $L('Empilé'));
  // Réglage par série : courbe sur un histogramme, axe de droite, courbe de tendance.
  const per = h('div', { class: 'ch-series' });
  let perKey = '';
  const fillSeries = () => {
    const d = chartData(ch, s, doc.engine), names = d?.series.map((x) => x.name) ?? [];
    const can = ['col', 'line', 'area', 'scatter'].includes(ch.kind) && !(ch.stacked && ch.kind !== 'line'), key = `${ch.kind}|${ch.stacked}|${names.join('|')}`;
    per.hidden = !can || !names.length;
    if (key === perKey || per.hidden) return;
    perKey = key;
    const flip = (k: 'lines' | 'secondary', i: number, on: boolean) => { const set = new Set(ch[k] ?? []); if (on) set.add(i); else set.delete(i); ch[k] = set.size ? [...set].sort((a, b) => a - b) : undefined; update(); };
    per.replaceChildren(h('b', {}, $L('Par série')), ...names.slice(0, 12).map((n, i) => h('div', { class: 'ch-serie' }, h('span', { title: n }, n),
      ch.kind === 'col' ? h('select', { class: 'ui-input', 'aria-label': $L('Dessin de {0}', n), onchange: (e: Event) => flip('lines', i, (e.target as HTMLSelectElement).value === 'l') },
        h('option', { value: 'c' }, $L('Barres')), h('option', { value: 'l', selected: !!ch.lines?.includes(i) }, $L('Courbe'))) : null,
      h('select', { class: 'ui-input', 'aria-label': $L('Tendance pour {0}', n), onchange: (e: Event) => { const v = (e.target as HTMLSelectElement).value as TrendKind | ''; const t = { ...ch.trends }; if (v) t[i] = v; else delete t[i]; ch.trends = Object.keys(t).length ? t : undefined; update(); } },
        h('option', { value: '' }, $L('Sans tendance')), ...TRENDS.map((t) => h('option', { value: t.kind, selected: ch.trends?.[i] === t.kind }, t.label))),
      ch.kind !== 'scatter' && names.length > 1 ? h('label', { class: 'ui-check' }, h('input', { type: 'checkbox', checked: !!ch.secondary?.includes(i), onchange: (e: Event) => flip('secondary', i, (e.target as HTMLInputElement).checked) }), $L('Axe de droite')) : null)));
  };
  const update = () => {
    ch.title = title.value.trim() || undefined;
    ch.byRows = byRows.value === 'r';
    ch.legend = legend.value === 'auto' ? undefined : (legend.value as Chart['legend']);
    ch.labels = labels.checked;
    ch.stacked = stacked.checked;
    try { ch.data = fromLocal(data.value.trim().replace(/^=/, '')); data.style.outline = ''; } catch { data.style.outline = '2px solid #d93025'; }
    stackRow.hidden = !['col', 'bar', 'area'].includes(ch.kind);
    for (const b of kinds.children) b.classList.toggle('on', (b as HTMLElement).dataset.kind === ch.kind);
    fillSeries();
    preview.innerHTML = renderChart(ch, chartData(ch, s, doc.engine), 400, 300);
  };
  kinds.append(...CHART_KINDS.map((k) => h('button', { type: 'button', class: 'ch-kind', role: 'radio', 'data-kind': k.kind, onclick: () => { ch.kind = k.kind; if (k.kind === 'pie' || k.kind === 'doughnut') labels.checked = true; update(); } }, icon(KIND_ICON[k.kind], 22), k.label)));
  for (const el of [title, data, byRows, legend, labels, stacked]) el.addEventListener(el.tagName === 'INPUT' && (el as HTMLInputElement).type !== 'checkbox' ? 'input' : 'change', update);
  const form = h('div', { class: 'cf-grid' },
    h('span', {}, $L('Titre')), title, h('span', {}, $L('Données')), data, h('span', {}, $L('Séries')), byRows, h('span', {}, $L('Légende')), legend,
    h('span'), h('label', { class: 'ui-check' }, labels, $L('Afficher les valeurs')), h('span'), stackRow);
  const body = h('div', { class: 'ch-dlg' }, h('div', {}, kinds, form), h('div', {}, preview, per));
  update();
  openDialog(existing ? $L('Modifier le graphique') : $L('Insérer un graphique'), body, [
    ...(existing ? [{ label: $L('Supprimer'), action: () => { doc.removeChart(existing.id); } }] : []),
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      update();
      if (!doc.engine.areaOf(ch.data, s)) { toast($L('Plage de données non valide (ex. A1:C8 ou Feuil1!A1:C8).')); return false; }
      if (existing) doc.updateChart(ch.id, ch); else doc.addChart(ch);
    } },
  ]);
}

// ---------- Images ----------
/** Choisit une image sur l'appareil (PNG, JPEG, GIF, WebP, SVG). */
export function pickImage(): Promise<File | null> {
  return new Promise((resolve) => {
    const input = h('input', { type: 'file', accept: 'image/png,image/jpeg,image/gif,image/webp,image/svg+xml', style: 'display:none' }) as HTMLInputElement;
    input.addEventListener('change', () => { resolve(input.files?.[0] ?? null); input.remove(); });
    input.addEventListener('cancel', () => { resolve(null); input.remove(); });
    document.body.append(input);
    input.click();
  });
}
const readAsDataUrl = (b: Blob) => new Promise<string>((ok, ko) => { const r = new FileReader(); r.onload = () => ok(String(r.result)); r.onerror = () => ko(r.error); r.readAsDataURL(b); });
/** Image prête à poser : les très grandes photos sont réduites (2000 px au plus) pour garder des classeurs légers. */
export async function loadPicture(file: Blob): Promise<{ src: string; w: number; h: number }> {
  let src = await readAsDataUrl(file);
  const img = new Image();
  img.src = src;
  await img.decode();
  let w = img.naturalWidth || 200, hh = img.naturalHeight || 150;
  const max = 2000;
  // SVG et WebP sont convertis en PNG (lisibles par toutes les versions d'Excel et de LibreOffice) ; SVG en double définition.
  const vector = file.type === 'image/svg+xml', webp = file.type === 'image/webp';
  if (vector || webp || (file.type !== 'image/gif' && Math.max(w, hh) > max)) {
    const k = Math.min(vector ? 2 : 1, max / Math.max(w, hh));
    const cv = h('canvas', { width: String(Math.round(w * k)), height: String(Math.round(hh * k)) }) as HTMLCanvasElement;
    cv.getContext('2d')!.drawImage(img, 0, 0, cv.width, cv.height);
    src = cv.toDataURL(file.type === 'image/jpeg' ? 'image/jpeg' : 'image/png', 0.88);
    if (!vector) { w = cv.width; hh = cv.height; }
  }
  return { src, w, h: hh };
}
/** Insère une image à la cellule active, à une taille raisonnable (400 px de large au plus). */
export async function insertImage(doc: SpreadDoc, file?: Blob | null, name?: string): Promise<void> {
  const f = file ?? await pickImage();
  if (!f) return;
  try {
    const p = await loadPicture(f);
    const k = Math.min(1, 400 / p.w, 300 / p.h);
    const s = doc.sheet;
    doc.addImage({ id: `img${Date.now().toString(36)}`, src: p.src, name: name ?? (f instanceof File ? f.name.replace(/\.[^.]+$/, '') : undefined),
      x: sheetX(s, doc.sel.c), y: sheetY(s, doc.sel.r), w: Math.round(p.w * k), h: Math.round(p.h * k) });
  } catch (e) {
    console.error(e);
    toast($L('Cette image n’a pas pu être lue.'));
  }
}

// ---------- Commentaires ----------
export function noteDialog(doc: SpreadDoc, r: number, c: number, done?: () => void): void {
  const m = doc.sheet.mergeAt(r, c);
  if (m) { r = m.r1; c = m.c1; }
  const old = doc.sheet.get(r, c)?.n;
  const area = h('textarea', { class: 'ui-input note-area', rows: '5', 'aria-label': $L('Commentaire') }) as HTMLTextAreaElement;
  area.value = old ?? '';
  area.addEventListener('keydown', (e) => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); doc.setNote(r, c, area.value); close(); } });
  const close = openDialog(`${old ? $L('Modifier le commentaire') : $L('Nouveau commentaire')} (${colName(c)}${r + 1})`, h('div', {}, area), [
    ...(old ? [{ label: $L('Supprimer'), action: () => doc.setNote(r, c, null) }] : []),
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => doc.setNote(r, c, area.value) },
  ], done);
  area.focus();
}
