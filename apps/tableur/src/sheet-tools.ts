// Outils de feuille : noms, protection, mini-graphiques, conversion en colonnes, titres à imprimer.
// SPDX-License-Identifier: MPL-2.0
import { $L, many } from '@suite/ui/i18n';
import { h, openDialog, toast } from '@suite/ui';
import { norm, nameProblem, rangeName, colName, type Range, type DefinedName, type Permission, type Sparkline } from './model';
import { toLocal, fromLocal, quoteSheet } from './formula';
import { formatValue } from './numfmt';
import { protectWith, checkPassword, hasPassword } from './sheet-password';
import { SPARK_COLOR, sparkSvg, sparkValues } from './sparks';
import type { SpreadDoc } from './doc';

const row = (label: string, el: HTMLElement) => h('label', { class: 'ui-field' }, label, el);
const input = (value = '', extra: Record<string, unknown> = {}) => h('input', { class: 'ui-input', value, autocomplete: 'off', spellcheck: 'false', ...extra }) as HTMLInputElement;
const check = (label: string, checked = false) => { const box = h('input', { type: 'checkbox', checked }) as HTMLInputElement; return { box, el: h('label', { class: 'ui-check' }, box, label) }; };

// ---------- Noms ----------
/** « Adhésions 2025 » → « Adhésions_2025 ». */
export const asName = (t: string) => { const n = t.trim().replace(/[^\w\u00c0-\u017f.]+/g, '_').replace(/^_+|_+$/g, ''); return /^[\d.]/.test(n) || nameProblem(n) ? `_${n}` : n; };

export function defineNameDialog(doc: SpreadDoc, old?: DefinedName, done?: () => void): void {
  const g = norm(doc.sel.range), left = g.c1 > 0 ? doc.sheet.get(g.r1, g.c1 - 1)?.v : null, above = g.r1 > 0 ? doc.sheet.get(g.r1 - 1, g.c1)?.v : null;
  // Nom proposé : le titre juste à gauche ou au-dessus.
  const guess = typeof left === 'string' ? asName(left) : typeof above === 'string' ? asName(above) : '';
  const name = input(old?.name ?? guess), ref = input(old ? toLocal(old.ref) : doc.absolute(g));
  const scope = h('select', { class: 'ui-input' }, h('option', { value: '' }, $L('Tout le classeur')),
    ...doc.wb.sheets.map((s) => h('option', { value: s.name, selected: old?.sheet === s.name }, s.name))) as HTMLSelectElement;
  openDialog(old ? $L('Modifier le nom') : $L('Définir un nom'), h('div', { class: 'fc-grid' }, row($L('Nom : '), name), row($L('Zone : '), scope), row($L('Fait référence à : '), ref),
    h('p', { class: 'muted' }, $L('Exemple : nommez B4 « Cotisation », puis écrivez =Cotisation*12 dans une formule.'))), [
    { label: $L('Annuler'), action: () => done?.() },
    { label: 'OK', primary: true, action: () => {
      const n = name.value.trim(), bad = nameProblem(n);
      if (bad) { toast(bad, 4000); name.focus(); return false; }
      const twin = doc.wb.names.find((x) => x !== old && x.name.toLowerCase() === n.toLowerCase() && (x.sheet ?? '') === scope.value);
      if (twin) { toast($L('Ce nom existe déjà.')); return false; }
      let r: string;
      try { r = fromLocal(ref.value.trim().replace(/^=/, '')); } catch { toast($L('Référence non valide. Exemples : B12, A1:D20, Feuil2!C3.')); return false; }
      if (!r) return false;
      doc.setName({ name: n, ref: r, ...(scope.value ? { sheet: scope.value } : {}) }, old);
      done?.();
    } },
  ]);
  setTimeout(() => { name.focus(); name.select(); }, 0);
}

export function namesDialog(doc: SpreadDoc, go: (n: DefinedName) => void): void {
  const list = h('div', { class: 'nm-list' });
  let close = () => {};
  const again = () => namesDialog(doc, go);
  const fill = () => list.replaceChildren(...(doc.wb.names.length ? [...doc.wb.names].sort((a, b) => a.name.localeCompare(b.name)).map((n) => {
    const a = doc.engine.areaOf(n.ref, doc.sheet), first = a && a.r1 === a.r2 && a.c1 === a.c2 ? a.sheet.get(a.r1, a.c1) : undefined;
    return h('div', { class: 'nm-row' },
      h('button', { type: 'button', class: 'nm-go', title: $L('Aller à {0}', n.name), onclick: () => { close(); go(n); } }, h('b', {}, n.name),
        h('small', {}, `${toLocal(n.ref)}${n.sheet ? ` · ${n.sheet}` : ''}${first ? ` · ${formatValue(first.v, first.s?.fmt).text}` : ''}`)),
      h('button', { type: 'button', class: 'ui-btn', onclick: () => { close(); defineNameDialog(doc, n, again); } }, $L('Modifier')),
      h('button', { type: 'button', class: 'ui-btn', 'aria-label': $L('Supprimer {0}', n.name), onclick: () => { doc.removeName(n); fill(); } }, $L('Supprimer')));
  }) : [h('p', { class: 'muted' }, $L('Aucun nom dans ce classeur. Un nom remplace une adresse dans les formules : =Cotisation*12 au lieu de =B4*12.'))]));
  fill();
  close = openDialog($L('Gestionnaire de noms'), list, [{ label: $L('Nouveau…'), action: () => { setTimeout(() => defineNameDialog(doc, undefined, again), 0); } }, { label: $L('Fermer'), primary: true }]);
}
/** Crée un nom par ligne (titres à gauche) ou par colonne (titres en haut). */
export function namesFromSelection(doc: SpreadDoc): void {
  const g = norm(doc.sel.range), s = doc.sheet;
  if (g.r1 === g.r2 && g.c1 === g.c2) { toast($L('Sélectionnez les cellules avec leurs titres (à gauche ou au-dessus).')); return; }
  const isText = (r: number, c: number) => typeof s.get(r, c)?.v === 'string';
  const top = check($L('Titres dans la ligne du haut'), g.r2 > g.r1 && isText(g.r1, g.c2)), left = check($L('Titres dans la colonne de gauche'), g.c2 > g.c1 && isText(g.r2, g.c1));
  openDialog($L('Créer des noms depuis la sélection'), h('div', { class: 'fc-grid' }, top.el, left.el), [{ label: $L('Annuler') }, { label: $L('Créer'), primary: true, action: () => {
    const made: DefinedName[] = [], r0 = g.r1 + (top.box.checked ? 1 : 0), c0 = g.c1 + (left.box.checked ? 1 : 0);
    const add = (t: unknown, range: Range) => { const n = typeof t === 'string' ? asName(t) : ''; if (n && !nameProblem(n) && range.r1 <= range.r2 && range.c1 <= range.c2) made.push({ name: n, ref: doc.absolute(range) }); };
    if (top.box.checked) for (let c = c0; c <= g.c2; c++) add(s.get(g.r1, c)?.v, { r1: r0, c1: c, r2: g.r2, c2: c });
    if (left.box.checked) for (let r = r0; r <= g.r2; r++) add(s.get(r, g.c1)?.v, { r1: r, c1: c0, r2: r, c2: g.c2 });
    doc.change($L('Créer des noms'), () => { for (const n of made) doc.setName(n, doc.wb.names.find((x) => x.sheet === undefined && x.name.toLowerCase() === n.name.toLowerCase())); });
    toast(made.length ? $L('{0} nom{1} créé{2}.', made.length, many(made.length) ? 's' : '', many(made.length) ? 's' : '') : $L('Aucun titre utilisable dans la sélection.'));
  } }]);
}

// ---------- Protection ----------
const PERMS: [Permission, string][] = [
  ['formatCells', $L('Mettre en forme les cellules')], ['formatColumns', $L('Changer la largeur des colonnes')], ['formatRows', $L('Changer la hauteur des lignes')],
  ['insertRows', $L('Insérer des lignes')], ['insertColumns', $L('Insérer des colonnes')], ['deleteRows', $L('Supprimer des lignes')], ['deleteColumns', $L('Supprimer des colonnes')],
  ['sort', $L('Trier')], ['autoFilter', $L('Utiliser le filtre')], ['objects', $L('Modifier les graphiques et les images')],
];
export function protectDialog(doc: SpreadDoc): void {
  const s = doc.sheet;
  if (s.protect) {
    if (!hasPassword(s.protect)) { doc.setProtection(undefined); toast($L('La feuille n’est plus protégée.')); return; }
    const pw = input('', { type: 'password', autocomplete: 'off' });
    openDialog($L('Ôter la protection de la feuille'), h('div', { class: 'fc-grid' }, row($L('Mot de passe : '), pw)), [{ label: $L('Annuler') }, { label: 'OK', primary: true, action: () => {
      if (!checkPassword(s.protect!, pw.value)) { toast($L('Mot de passe incorrect.')); pw.select(); return false; }
      doc.setProtection(undefined, s);
      toast($L('La feuille n’est plus protégée.'));
    } }]);
    setTimeout(() => pw.focus(), 0);
    return;
  }
  const pw = input('', { type: 'password', autocomplete: 'new-password' }), again = input('', { type: 'password', autocomplete: 'new-password' });
  const perms = PERMS.map(([k, label]) => ({ k, ...check(label) }));
  let free = 0;
  for (const c of s.cells.values()) if (c.s?.unlocked) free++;
  openDialog($L('Protéger la feuille'), h('div', { class: 'fc-grid' },
    h('p', {}, free ? $L('Les cellules verrouillées ne pourront plus être modifiées. {0} cellule{1} déverrouillée{2} restera modifiable.', free, many(free) ? 's' : '', many(free) ? 's' : '')
      : $L('Aucune cellule ne pourra être modifiée. Pour laisser des cellules à remplir, annulez, sélectionnez-les, puis choisissez « Déverrouiller les cellules ».')),
    row($L('Mot de passe (facultatif) : '), pw), row($L('Le retaper : '), again),
    h('p', { class: 'muted' }, $L('Un mot de passe oublié ne peut pas être retrouvé. Cette protection évite les erreurs ; pour cacher le contenu, choisissez Fichier › Protéger.')),
    h('fieldset', { class: 'ui-set' }, h('legend', {}, $L('Autoriser quand même :')), ...perms.map((p) => p.el))), [
    { label: $L('Annuler') },
    { label: $L('Protéger'), primary: true, action: () => {
      if (pw.value !== again.value) { toast($L('Les deux mots de passe ne sont pas identiques.')); again.select(); return false; }
      doc.setProtection({ allow: perms.filter((p) => p.box.checked).map((p) => p.k), ...protectWith(pw.value) }, s);
      toast($L('La feuille est protégée.'));
    } },
  ]);
  setTimeout(() => pw.focus(), 0);
}

// ---------- Mini-graphiques ----------
export function sparkDialog(doc: SpreadDoc, kind: Sparkline['kind'], region: (r: number, c: number) => Range): void {
  const s = doc.sheet, sel = norm(doc.sel.range);
  // Sélection de nombres : dessin à droite, une ligne par graphique. Sélection de cellules vides : données juste à gauche.
  const numeric = (g: Range) => { for (let r = g.r1; r <= Math.min(g.r2, g.r1 + 200); r++) for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 200); c++) if (typeof s.get(r, c)?.v === 'number') return true; return false; };
  let data = sel, out: Range;
  if (numeric(sel) && sel.c2 > sel.c1) { while (data.c1 < data.c2 && !numeric({ ...data, c2: data.c1 })) data = { ...data, c1: data.c1 + 1 }; while (data.r1 < data.r2 && !numeric({ ...data, r2: data.r1 })) data = { ...data, r1: data.r1 + 1 }; out = { r1: data.r1, r2: data.r2, c1: data.c2 + 1, c2: data.c2 + 1 }; }
  else { out = sel; const g = sel.c1 > 0 ? region(sel.r1, sel.c1 - 1) : sel; data = { r1: sel.r1, r2: sel.r2, c1: g.c1, c2: Math.max(g.c1, sel.c1 - 1) }; while (data.c1 < data.c2 && !numeric({ ...data, c2: data.c1 })) data.c1++; }
  const from = input(rangeName(data)), to = input(rangeName(out)), color = input(SPARK_COLOR, { type: 'color' }), marks = check($L('Marquer les points'));
  const type = h('select', { class: 'ui-input' }, ...([['line', $L('Courbe')], ['column', $L('Histogramme')], ['winLoss', $L('Positif / négatif')]] as const).map(([v, l]) => h('option', { value: v, selected: v === kind }, l))) as HTMLSelectElement;
  const view = h('div', { class: 'spark-view' });
  const build = (): Sparkline[] | null => {
    const parseR = (t: string) => { try { return doc.engine.areaOf(fromLocal(t.trim()), s); } catch { return null; } };
    const d = parseR(from.value), o = parseR(to.value);
    if (!d || !o || o.sheet !== s) return null;
    const n = (o.r2 - o.r1 + 1) * (o.c2 - o.c1 + 1), R = d.r2 - d.r1 + 1, C = d.c2 - d.c1 + 1, vertical = o.c2 > o.c1;
    const byCol = vertical ? n === C : n === 1 ? false : n === C && n !== R;
    if (n !== 1 && n !== R && n !== C) return null;
    return Array.from({ length: n }, (_, i) => {
      const g: Range = n === 1 ? d : byCol ? { r1: d.r1, r2: d.r2, c1: d.c1 + i, c2: d.c1 + i } : { r1: d.r1 + i, r2: d.r1 + i, c1: d.c1, c2: d.c2 };
      return { r: vertical ? o.r1 : o.r1 + i, c: vertical ? o.c1 + i : o.c1, data: `${quoteSheet(d.sheet.name)}!${rangeNameEn(g)}`, kind: type.value as Sparkline['kind'], color: color.value.toUpperCase(), ...(marks.box.checked ? { markers: true } : {}) };
    });
  };
  const show = () => { const l = build(); view.innerHTML = l ? l.slice(0, 4).map((x) => sparkSvg(x, sparkValues(x, s, doc.engine), 150, 34)).join('') : ''; };
  for (const el of [from, to, color, type, marks.box]) el.addEventListener('input', show);
  show();
  openDialog($L('Graphiques sparkline'), h('div', { class: 'fc-grid' }, row($L('Type : '), type), row($L('Données : '), from), row($L('Emplacement : '), to), row($L('Couleur : '), color), marks.el, view,
    h('p', { class: 'muted' }, $L('Un petit graphique est dessiné dans chaque cellule de l’emplacement : un par ligne (ou par colonne) de données.'))), [{ label: $L('Annuler') }, { label: 'OK', primary: true, action: () => {
    const l = build();
    if (!l) { toast($L('L’emplacement doit avoir autant de cellules que les données ont de lignes (ou de colonnes).'), 4500); return false; }
    doc.setSparklines(l);
  } }]);
}
const rangeNameEn = (g: Range) => `${colName(g.c1)}${g.r1 + 1}${g.r1 === g.r2 && g.c1 === g.c2 ? '' : `:${colName(g.c2)}${g.r2 + 1}`}`;

// ---------- Convertir (texte en colonnes) ----------
export function splitter(kind: string, other: string, collapse: boolean): (t: string) => string[] {
  if (kind === 'width') { const at = other.split(/[ ;,]+/).map(Number).filter((n) => n > 0).sort((a, b) => a - b); return (t) => [0, ...at].map((x, i) => t.slice(x, at[i] ?? undefined).trim()); }
  const sep = ({ semi: ';', comma: ',', tab: '\t', space: ' ', dash: '-' } as Record<string, string>)[kind] ?? other;
  return (t) => {
    if (!sep) return [t];
    // Un morceau entre guillemets n'est pas coupé.
    const out: string[] = []; let f = '', q = false;
    for (let i = 0; i < t.length; i++) {
      if (t[i] === '"' && (q || !f.trim())) { q = !q; continue; }
      if (!q && t.startsWith(sep, i)) { out.push(f); f = ''; i += sep.length - 1; } else f += t[i];
    }
    out.push(f);
    const parts = out.map((x) => x.trim());
    return collapse ? parts.filter((x, i) => x || i === 0) : parts;
  };
}
export function splitDialog(doc: SpreadDoc): void {
  const g = norm(doc.sel.range), s = doc.sheet, last = Math.min(g.r2, Math.max(g.r1, s.used().rows));
  const texts: string[] = [];
  for (let r = g.r1; r <= last && texts.length < 200; r++) { const c = s.get(r, g.c1); if (c && c.v !== null) texts.push(formatValue(c.v, c.s?.fmt).text); }
  if (!texts.length) { toast($L('Sélectionnez une colonne qui contient du texte à répartir.')); return; }
  const has = (x: string) => texts.filter((t) => t.includes(x)).length;
  const guess = ([['semi', ';'], ['tab', '\t'], ['comma', ','], ['space', ' ']] as const).find(([, x]) => has(x) > texts.length / 2)?.[0] ?? 'space';
  const kind = h('select', { class: 'ui-input' }, ...([['semi', $L('Point-virgule')], ['comma', $L('Virgule')], ['space', $L('Espace')], ['tab', $L('Tabulation')], ['dash', $L('Tiret')], ['other', $L('Autre…')], ['width', $L('Largeur fixe (positions)')]] as const)
    .map(([v, l]) => h('option', { value: v, selected: v === guess }, l))) as HTMLSelectElement;
  const other = input(''), otherRow = row($L('Séparateur ou positions : '), other), many1 = check($L('Compter les séparateurs qui se suivent comme un seul'), guess === 'space');
  const table = h('table', { class: 'split-view' });
  const show = () => {
    otherRow.hidden = kind.value !== 'other' && kind.value !== 'width';
    const cut = splitter(kind.value, other.value, many1.box.checked);
    table.replaceChildren(...texts.slice(0, 6).map((t) => h('tr', {}, ...cut(t).slice(0, 12).map((x) => h('td', {}, x)))));
  };
  for (const el of [kind, other, many1.box]) el.addEventListener('input', show);
  show();
  const go = () => { const n = doc.splitText({ ...g, r2: last }, splitter(kind.value, other.value, many1.box.checked)); toast($L('Texte réparti sur {0} colonne{1}.', n, many(n) ? 's' : '')); };
  openDialog($L('Convertir le texte en colonnes'), h('div', { class: 'fc-grid' }, row($L('Séparateur : '), kind), otherRow, many1.el, h('div', { class: 'split-wrap' }, table)), [{ label: $L('Annuler') }, { label: $L('Convertir'), primary: true, action: () => {
    const cut = splitter(kind.value, other.value, many1.box.checked), width = Math.max(...texts.map((t) => cut(t).length));
    let busy = false;
    for (let r = g.r1; r <= last && !busy; r++) for (let c = g.c1 + 1; c < g.c1 + width; c++) { const x = s.get(r, c); if (x && (x.v !== null || x.f !== undefined)) { busy = true; break; } }
    if (!busy) { go(); return; }
    setTimeout(() => openDialog($L('Convertir le texte en colonnes'), h('p', {}, $L('Les colonnes de droite contiennent déjà des données. Les remplacer ?')), [{ label: $L('Annuler') }, { label: $L('Remplacer'), primary: true, action: go }]), 0);
  } }]);
}
