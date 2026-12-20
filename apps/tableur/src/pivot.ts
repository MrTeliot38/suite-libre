// Tableaux croisés dynamiques : calcul du résumé (totaux par catégorie, par mois…) à partir d'une plage.
// SPDX-License-Identifier: MPL-2.0
import { Sheet, CellError, type Cell, type Scalar, type Style, type Pivot, type PivotField, type PivotFn } from './model';
import type { Engine } from './calc';
import { formatValue, isDateFormat, serialToParts } from './numfmt';

export const PIVOT_FNS: [PivotFn, string][] = [['sum', 'Somme'], ['count', 'Nombre'], ['average', 'Moyenne'], ['max', 'Max'], ['min', 'Min']];
export const fnLabel = (fn: PivotFn) => PIVOT_FNS.find(([k]) => k === fn)![1];
const MONTHS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];

/** Données source : noms des champs (première ligne), lignes de valeurs et format de chaque colonne. */
export interface PivotSource { names: string[]; rows: Scalar[][]; fmts: (string | undefined)[]; dates: boolean[] }

export function pivotSource(p: Pick<Pivot, 'source'>, sheet: Sheet, engine: Engine): PivotSource | null {
  const a = engine.areaOf(p.source, sheet);
  if (!a || a.r2 <= a.r1) return null;
  const s = a.sheet;
  const names: string[] = [], fmts: (string | undefined)[] = [], dates: boolean[] = [];
  for (let c = a.c1; c <= a.c2; c++) {
    const h = s.get(a.r1, c);
    const t = h ? formatValue(h.v, h.s?.fmt).text.trim() : '';
    names.push(t || `Colonne ${c - a.c1 + 1}`);
    // Format de la colonne : celui de la première valeur non vide.
    let fmt: string | undefined;
    for (let r = a.r1 + 1; r <= a.r2 && r <= a.r1 + 50; r++) { const cell = s.get(r, c); if (cell && cell.v !== null) { fmt = cell.s?.fmt; break; } }
    fmts.push(fmt);
    dates.push(isDateFormat(fmt));
  }
  const rows: Scalar[][] = [];
  for (let r = a.r1 + 1; r <= a.r2; r++) {
    const row: Scalar[] = [];
    let any = false;
    for (let c = a.c1; c <= a.c2; c++) { const v = s.get(r, c)?.v ?? null; row.push(v); if (v !== null && v !== '') any = true; }
    if (any) rows.push(row);
  }
  return { names, rows, fmts, dates };
}

/** Clé de regroupement : valeur de tri et libellé affiché. */
interface Key { sort: number | string; label: string; blank?: boolean }
function keyOf(v: Scalar, f: PivotField, src: PivotSource): Key {
  if (v === null || v === '') return { sort: '\uffff', label: '(vide)', blank: true };
  if (typeof v === 'number' && f.group && src.dates[f.col]) {
    const p = serialToParts(v);
    if (f.group === 'year') return { sort: p.y, label: String(p.y) };
    if (f.group === 'quarter') return { sort: p.y * 4 + Math.floor((p.m - 1) / 3), label: `T${Math.floor((p.m - 1) / 3) + 1} ${p.y}` };
    return { sort: p.y * 12 + p.m - 1, label: `${MONTHS[p.m - 1]} ${p.y}` };
  }
  if (typeof v === 'number') return { sort: v, label: formatValue(v, src.fmts[f.col]).text };
  if (v instanceof CellError) return { sort: v.code, label: v.code };
  return { sort: String(v).toLocaleLowerCase('fr'), label: String(v) };
}
const cmpKey = (a: Key, b: Key) => {
  if (a.blank !== b.blank) return a.blank ? 1 : -1;
  if (typeof a.sort === 'number' && typeof b.sort === 'number') return a.sort - b.sort;
  if (typeof a.sort === 'number') return -1;
  if (typeof b.sort === 'number') return 1;
  return a.sort.localeCompare(b.sort, 'fr', { numeric: true });
};

class Acc {
  sum = 0; n = 0; count = 0; max = -Infinity; min = Infinity;
  add(v: Scalar): void {
    if (v === null || v === '') return;
    this.count++;
    if (typeof v === 'number') { this.sum += v; this.n++; if (v > this.max) this.max = v; if (v < this.min) this.min = v; }
  }
  get(fn: PivotFn): Scalar {
    if (fn === 'count') return this.count;
    if (fn === 'sum') return this.sum;
    if (!this.n) return fn === 'average' ? new CellError('#DIV/0!') : 0;
    return fn === 'average' ? this.sum / this.n : fn === 'max' ? this.max : this.min;
  }
}

const HEAD: Style = { bold: true, fill: '#D9EFE8', bb: { style: 'thin', color: '#0F9D7A' } };
const TOTAL: Style = { bold: true, fill: '#EEF7F4', bt: { style: 'thin', color: '#0F9D7A' } };
const SUB: Style = { bold: true };

/** Résultat du tableau croisé, cellule par cellule (lignes × colonnes). */
export function computePivot(p: Pivot, src: PivotSource): Cell[][] {
  const vals = p.values.length ? p.values : [];
  const valueLabel = (i: number) => `${fnLabel(vals[i].fn)} de ${src.names[vals[i].col]}`;
  const valFmt = (i: number) => (vals[i].fn === 'count' ? undefined : vals[i].fn === 'average' && !src.fmts[vals[i].col] ? '#,##0.00' : src.fmts[vals[i].col]);
  const keysOf = (row: Scalar[], fields: PivotField[]) => fields.map((f) => keyOf(row[f.col], f, src));
  const id = (ks: Key[]) => ks.map((k) => `${typeof k.sort}:${k.sort}`).join('\u0001');

  // Toutes les combinaisons présentes, en lignes et en colonnes.
  const rowKeys = new Map<string, Key[]>(), colKeys = new Map<string, Key[]>();
  const cells = new Map<string, Acc[]>();
  const acc = (k: string) => { let a = cells.get(k); if (!a) cells.set(k, (a = vals.map(() => new Acc()))); return a; };
  for (const row of src.rows) {
    const rk = keysOf(row, p.rows), ck = keysOf(row, p.cols);
    const ri = id(rk), ci = id(ck);
    rowKeys.set(ri, rk); colKeys.set(ci, ck);
    // Cellule, total de ligne, total de colonne, total général, et sous-totaux du premier champ de ligne.
    const targets = [`${ri}|${ci}`, `${ri}|*`, `*|${ci}`, '*|*'];
    if (p.rows.length > 1) { const sub = id(rk.slice(0, 1)); targets.push(`S${sub}|${ci}`, `S${sub}|*`); }
    for (const t of targets) acc(t).forEach((a, i) => a.add(row[vals[i].col]));
  }
  const sortKeys = (m: Map<string, Key[]>) => [...m].sort((a, b) => { for (let i = 0; i < a[1].length; i++) { const d = cmpKey(a[1][i], b[1][i]); if (d) return d; } return 0; });
  const rowsSorted = sortKeys(rowKeys), colsSorted = p.cols.length ? sortKeys(colKeys) : [];

  const out: Cell[][] = [];
  const nRowF = Math.max(1, p.rows.length);
  const valueCells = (rk: string, ck: string, st?: Style): Cell[] => {
    const a = cells.get(`${rk}|${ck}`);
    return vals.map((_, i) => ({ v: a ? a[i].get(vals[i].fn) : null, s: { ...st, ...(valFmt(i) ? { fmt: valFmt(i) } : {}) } }));
  };
  // En-têtes.
  const head: Cell[] = [];
  if (p.rows.length) for (const f of p.rows) head.push({ v: src.names[f.col], s: HEAD });
  else head.push({ v: vals.length ? '' : 'Aucune valeur', s: HEAD });
  if (p.cols.length) {
    for (const [, ck] of colsSorted) vals.forEach((_, i) => head.push({ v: ck.map((k) => k.label).join(' – ') + (vals.length > 1 ? ` – ${valueLabel(i)}` : ''), s: HEAD }));
    vals.forEach((_, i) => head.push({ v: vals.length > 1 ? `Total ${valueLabel(i)}` : 'Total général', s: HEAD }));
  } else vals.forEach((_, i) => head.push({ v: valueLabel(i), s: HEAD }));
  // Une seule valeur avec des colonnes : le nom de la valeur au-dessus, comme Excel.
  if (p.cols.length && vals.length === 1) out.push([{ v: valueLabel(0), s: { bold: true } }, ...Array.from({ length: head.length - 1 }, (): Cell => ({ v: null }))]);
  out.push(head);
  const line = (labels: Scalar[], rk: string, st?: Style): Cell[] => {
    const r: Cell[] = labels.map((v) => ({ v, s: st }));
    if (p.cols.length) for (const [ci] of colsSorted) r.push(...valueCells(rk, ci, st));
    r.push(...valueCells(rk, '*', st));
    return r;
  };
  // Lignes de données, avec sous-totaux quand il y a plusieurs champs en ligne.
  if (p.rows.length) {
    let prevFirst: string | null = null;
    rowsSorted.forEach(([ri, rk], idx) => {
      const first = id(rk.slice(0, 1));
      const labels: Scalar[] = rk.map((k, j) => (j === 0 && first === prevFirst ? null : k.label));
      out.push(line(labels, ri));
      prevFirst = first;
      const next = rowsSorted[idx + 1];
      if (p.rows.length > 1 && (!next || id(next[1].slice(0, 1)) !== first)) {
        out.push(line([`Total ${rk[0].label}`, ...Array.from({ length: nRowF - 1 }, () => null)], `S${first}`, SUB));
      }
    });
  }
  out.push(line(['Total général', ...Array.from({ length: nRowF - 1 }, () => null)], '*', TOTAL));
  return out;
}

/** Largeur conseillée d'une colonne du résultat (texte le plus long). */
export function pivotWidths(cells: Cell[][]): number[] {
  const w: number[] = [];
  for (const row of cells) row.forEach((cell, j) => {
    const t = formatValue(cell.v, cell.s?.fmt).text;
    w[j] = Math.max(w[j] ?? 0, Math.min(260, 14 + t.length * 7.2 * (cell.s?.bold ? 1.08 : 1)));
  });
  return w;
}

/** Définitions des tableaux croisés, gardées dans les propriétés du fichier (.xlsx et .ods) pour pouvoir les actualiser à la réouverture. */
export function pivotsToJson(sheets: Sheet[]): string | null {
  const out: Record<string, Pivot[]> = {};
  for (const s of sheets) if (s.pivots.length) out[s.name] = s.pivots;
  return Object.keys(out).length ? JSON.stringify(out) : null;
}
export function pivotsFromJson(sheets: Sheet[], json: string): void {
  try {
    const data = JSON.parse(json) as Record<string, Pivot[]>;
    for (const [name, list] of Object.entries(data)) {
      const s = sheets.find((x) => x.name === name);
      if (s && Array.isArray(list)) s.pivots = list.filter((p) => p && typeof p.source === 'string' && Array.isArray(p.rows) && Array.isArray(p.values));
    }
  } catch { /* propriété illisible : les résultats restent de simples valeurs */ }
}
