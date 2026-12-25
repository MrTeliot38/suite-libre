// Classeur ↔ objet simple, pour les brouillons gardés sur l'appareil (IndexedDB).
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { Sheet, Workbook, CellError, type Cell, type Merge, type AutoFilter, type CondRule, type Validation, type Chart, type Picture, type Pivot, type Protection, type PageLayout, type Sparkline, type DefinedName, type Range } from './model';

interface SheetData {
  name: string; cells: [number, Cell['v'] | { e: string }, string | undefined, Cell['s'] | undefined, (string | null)?, 1?][];
  colW: [number, number][]; rowH: [number, number][]; merges: Merge[]; fr: number; fc: number; grid: boolean;
  af?: AutoFilter; filtered?: number[]; cond?: CondRule[]; dv?: Validation[]; charts?: Chart[]; images?: Picture[]; pivots?: Pivot[];
  protect?: Protection; print?: Range[]; page?: PageLayout; rl?: [number, number][]; cl?: [number, number][]; fr2?: number[]; fc2?: number[]; spark?: Sparkline[];
  /** Noms du classeur (portés par la première feuille). */
  names?: DefinedName[];
}
export type WorkbookData = SheetData[];

export function toData(wb: Workbook): WorkbookData {
  return wb.sheets.map((s, i) => ({
    name: s.name,
    cells: [...s.cells].filter(([, c]) => c.sp === undefined || c.s || c.n !== undefined).map(([k, c]) => [k, c.sp !== undefined ? null : c.v instanceof CellError ? { e: c.v.code } : c.v, c.f, c.s, ...(c.n !== undefined || c.a ? [c.n ?? null] : []), ...(c.a ? [1] : [])] as SheetData['cells'][number]),
    colW: [...s.colW], rowH: [...s.rowH], merges: s.merges, fr: s.frozenRows, fc: s.frozenCols, grid: s.gridlines,
    af: s.autoFilter, filtered: [...s.filtered], cond: s.cond, dv: s.validations, charts: s.charts, images: s.images, pivots: s.pivots,
    protect: s.protect, print: s.printArea, page: s.page, rl: [...s.rowLevel], cl: [...s.colLevel], fr2: [...s.foldedRows], fc2: [...s.foldedCols], spark: s.sparklines,
    ...(i === 0 && wb.names.length ? { names: wb.names } : {}),
  }));
}

export function fromData(data: WorkbookData): Workbook {
  const wb = new Workbook(false);
  for (const d of data) {
    const s = new Sheet(d.name);
    for (const [k, v, f, st, n, arr] of d.cells) {
      const cell: Cell = { v: v && typeof v === 'object' ? new CellError((v as { e: string }).e as CellError['code']) : (v as Cell['v']) };
      if (f !== undefined && f !== null) cell.f = f;
      if (st) cell.s = st;
      if (typeof n === 'string') cell.n = n;
      if (arr) cell.a = true;
      s.cells.set(k, cell);
    }
    s.colW = new Map(d.colW);
    s.rowH = new Map(d.rowH);
    s.merges = d.merges ?? [];
    s.frozenRows = d.fr ?? 0;
    s.frozenCols = d.fc ?? 0;
    s.gridlines = d.grid ?? true;
    s.autoFilter = d.af;
    s.filtered = new Set(d.filtered ?? []);
    s.cond = d.cond ?? [];
    s.validations = d.dv ?? [];
    s.charts = d.charts ?? [];
    s.images = d.images ?? [];
    s.pivots = d.pivots ?? [];
    s.protect = d.protect;
    s.printArea = d.print ?? [];
    s.page = d.page ?? {};
    s.rowLevel = new Map(d.rl ?? []);
    s.colLevel = new Map(d.cl ?? []);
    s.foldedRows = new Set(d.fr2 ?? []);
    s.foldedCols = new Set(d.fc2 ?? []);
    s.sparklines = d.spark ?? [];
    if (d.names) wb.names = d.names;
    wb.sheets.push(s);
  }
  if (!wb.sheets.length) wb.sheets.push(new Sheet($L('Feuil1')));
  return wb;
}
