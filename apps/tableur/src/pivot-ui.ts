// Tableaux croisés dynamiques : boîte de dialogue de création et de modification, avec aperçu.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { h, openDialog, toast } from '@suite/ui';
import { Sheet, norm, parseCellName, colName, type Range, type Pivot, type PivotFn, type PivotField } from './model';
import type { SpreadDoc } from './doc';
import { formatValue } from './numfmt';
import { fromLocal, toLocal, quoteSheet } from './formula';
import { computePivot, pivotSource, PIVOT_FNS } from './pivot';

export function pivotDialog(doc: SpreadDoc, region: (r: number, c: number) => Range, existing?: { pivot: Pivot; sheet: Sheet }, done?: () => void): void {
  const s = doc.sheet;
  let g = norm(doc.sel.range);
  if (!existing && g.r1 === g.r2 && g.c1 === g.c2) g = region(g.r1, g.c1);
  const p: Pivot = existing ? structuredClone(existing.pivot) : {
    id: `tcd${Date.now().toString(36)}`, rows: [], cols: [], values: [], r: 0, c: 0,
    source: `${quoteSheet(s.name)}!$${colName(g.c1)}$${g.r1 + 1}:$${colName(g.c2)}$${g.r2 + 1}`,
  };
  const host = existing?.sheet ?? s;
  const srcInput = h('input', { class: 'ui-input', value: toLocal(p.source) }) as HTMLInputElement;
  const fieldsBox = h('div', { class: 'pv-fields' });
  const preview = h('div', { class: 'pv-preview' });
  const where = h('select', { class: 'ui-input' }, h('option', { value: 'new' }, $L('Nouvelle feuille')), h('option', { value: 'here' }, $L('Cette feuille, cellule'))) as HTMLSelectElement;
  const at = h('input', { class: 'ui-input', value: `${colName(g.c2 + 2)}${g.r1 + 1}`, 'aria-label': $L('Cellule de départ') }) as HTMLInputElement;
  let src = pivotSource(p, host, doc.engine);
  let built = false;
  const zone = (col: number) => p.rows.some((f) => f.col === col) ? 'rows' : p.cols.some((f) => f.col === col) ? 'cols' : p.values.some((v) => v.col === col) ? 'values' : '';
  const isNum = (c: number) => !!src && src.rows.some((r) => typeof r[c] === 'number') && !src.dates[c];
  const isText = (c: number) => !!src && src.rows.some((r) => typeof r[c] === 'string');
  const place = (col: number, z: string) => {
    p.rows = p.rows.filter((f) => f.col !== col); p.cols = p.cols.filter((f) => f.col !== col); p.values = p.values.filter((v) => v.col !== col);
    if (z === 'rows') p.rows.push({ col, ...(src?.dates[col] ? { group: 'month' as const } : {}) });
    else if (z === 'cols') p.cols.push({ col, ...(src?.dates[col] ? { group: 'year' as const } : {}) });
    else if (z === 'values') p.values.push({ col, fn: isNum(col) && !isText(col) ? 'sum' : 'count' });
  };
  // Proposition de départ : la première colonne de texte (ou de dates) en lignes, les colonnes de nombres en valeurs.
  const suggest = () => {
    if (!src || existing || p.rows.length || p.values.length) return;
    const first = src.names.findIndex((_, c) => isText(c) || src!.dates[c]);
    if (first >= 0) place(first, 'rows');
    src.names.forEach((_, c) => { if (c !== first && isNum(c) && !isText(c)) place(c, 'values'); });
  };
  const renderFields = () => {
    fieldsBox.replaceChildren();
    if (!src) { fieldsBox.append(h('p', { class: 'pv-empty' }, $L('Choisissez une plage avec une ligne de titres et des données.'))); return; }
    src.names.forEach((name, col) => {
      const z = zone(col);
      const sel = h('select', { class: 'ui-input', 'aria-label': $L('Rôle du champ {0}', name) },
        ...[['', '—'], ['rows', $L('Lignes')], ['cols', $L('Colonnes')], ['values', $L('Valeurs')]].map(([v, l]) => h('option', { value: v, selected: z === v }, l))) as HTMLSelectElement;
      sel.addEventListener('change', () => { place(col, sel.value); renderFields(); update(); });
      const extra: HTMLElement[] = [];
      const val = p.values.find((v) => v.col === col);
      if (val) {
        const fn = h('select', { class: 'ui-input', 'aria-label': $L('Calcul') }, ...PIVOT_FNS.map(([k, l]) => h('option', { value: k, selected: val.fn === k }, l))) as HTMLSelectElement;
        fn.addEventListener('change', () => { val.fn = fn.value as PivotFn; update(); });
        extra.push(fn);
      }
      const fld = p.rows.find((f) => f.col === col) ?? p.cols.find((f) => f.col === col);
      if (fld && src!.dates[col]) {
        const grp = h('select', { class: 'ui-input', 'aria-label': $L('Regrouper les dates') },
          ...[['', $L('Par jour')], ['month', $L('Par mois')], ['quarter', $L('Par trimestre')], ['year', $L('Par année')]].map(([v, l]) => h('option', { value: v, selected: (fld.group ?? '') === v }, l))) as HTMLSelectElement;
        grp.addEventListener('change', () => { fld.group = (grp.value || undefined) as PivotField['group']; update(); });
        extra.push(grp);
      }
      fieldsBox.append(h('div', { class: `pv-field${z ? ' on' : ''}` }, h('span', { class: 'pv-name', title: name }, name), sel, ...extra));
    });
  };
  const update = () => {
    preview.replaceChildren();
    if (!src) return;
    if (!p.values.length && !p.rows.length) { preview.append(h('p', { class: 'pv-empty' }, $L('Choisissez au moins un champ en Lignes et un champ en Valeurs.'))); return; }
    const cells = computePivot(p, src);
    const table = h('table', { class: 'pv-table' });
    for (const row of cells.slice(0, 40)) table.append(h('tr', {}, ...row.map((c) => {
      const f = formatValue(c.v, c.s?.fmt);
      return h('td', { class: `${f.numeric ? 'num' : ''}${c.s?.bold ? ' b' : ''}`, style: c.s?.fill ? `background:${c.s.fill}` : '' }, f.text);
    })));
    preview.append(table);
    if (cells.length > 40) preview.append(h('p', { class: 'pv-empty' }, $L('… et {0} lignes de plus', cells.length - 40)));
  };
  srcInput.addEventListener('change', () => {
    try { p.source = fromLocal(srcInput.value.trim().replace(/^=/, '')); srcInput.style.outline = ''; } catch { srcInput.style.outline = '2px solid #d93025'; return; }
    src = pivotSource(p, host, doc.engine);
    p.rows = []; p.cols = []; p.values = [];
    suggest(); renderFields(); update();
  });
  where.addEventListener('change', () => { at.hidden = where.value !== 'here'; });
  at.hidden = true;
  suggest(); renderFields(); update();
  const body = h('div', { class: 'pv-dlg' },
    h('div', { class: 'pv-left' },
      h('label', { class: 'ui-field' }, $L('Données (avec la ligne de titres)'), srcInput),
      h('div', { class: 'pv-head' }, $L('Champs')), fieldsBox,
      existing ? h('p', { class: 'pv-empty' }, $L('Emplacement : {0}, {1}{2}', existing.sheet.name, colName(p.c), p.r + 1))
        : h('div', { class: 'ui-field' }, $L('Placer le tableau'), h('div', { class: 'pv-where' }, where, at))),
    h('div', { class: 'pv-right' }, h('div', { class: 'pv-head' }, $L('Aperçu')), preview));
  openDialog(existing ? $L('Modifier le tableau croisé dynamique') : $L('Tableau croisé dynamique'), body, [
    ...(existing ? [{ label: $L('Supprimer'), action: () => { doc.removePivot(p.id, existing.sheet); } }] : []),
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      if (!src) { toast($L('Plage source non valide.')); return false; }
      if (!p.values.length && !p.rows.length) { toast($L('Choisissez au moins un champ.')); return false; }
      let err: string | null = null;
      if (existing) err = doc.applyPivot(p, existing.sheet, $L('Modifier le tableau croisé'));
      else if (where.value === 'here') {
        const cell = parseCellName(at.value);
        if (!cell) { toast($L('Cellule non valide (ex. F2).')); return false; }
        p.r = cell.r; p.c = cell.c;
        err = doc.applyPivot(p, s);
      } else {
        let name = 'TCD';
        for (let i = 2; doc.wb.sheet(name); i++) name = `TCD${i}`;
        // Vérifié avant de créer la feuille, pour ne pas laisser une feuille vide en cas d'erreur.
        const test = new Sheet(name);
        test.pivots = [];
        doc.change($L('Tableau croisé dynamique'), () => {
          doc.addSheet(doc.active + 1, test);
          p.r = 2; p.c = 0;
          err = doc.applyPivot(p, doc.sheet);
        });
        if (err) doc.undo();
      }
      if (err) { toast(err, 5000); return false; }
      built = true;
    } },
  ], () => { if (built || existing) done?.(); });
}
