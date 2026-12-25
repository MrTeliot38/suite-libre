// Document ouvert : classeur, feuille active, sélection, calcul et historique (Annuler / Rétablir).
// Toutes les modifications passent par ici, ce qui permet de les annuler.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { Sheet, Workbook, norm, shiftRange, type Cell, type Range, type Style, type AutoFilter, type FilterCrit, type CondRule, type Validation, type Chart, type Picture, type Pivot, type DefinedName, type Permission, type Protection, type PageLayout, type Sparkline, isEmptyStyle, styleKey, colName, DEFAULT_COL_W, DEFAULT_ROW_H } from './model';
import { Engine } from './calc';
import { adjustFormula, fromLocal, quoteSheet, renameName, renameSheetInFormula, shiftFormula, FormulaError } from './formula';
import { parseInput, isDateFormat, dateToSerial, serialToParts, formatValue } from './numfmt';
import { matchCrit } from './cond';
import { computePivot, pivotSource, pivotWidths } from './pivot';

type CellPatch = { sheet: Sheet; key: number; before?: Cell; after?: Cell };
interface Step {
  label: string;
  cells: CellPatch[];
  /** Modifications de structure : la feuille entière (ou la liste des feuilles) avant et après. */
  sheets?: { before: [Sheet, Sheet][]; after: [Sheet, Sheet][] };
  sheetState?: { sheet: Sheet; before: Sheet; after: Sheet }[];
  names?: { before: DefinedName[]; after: DefinedName[] };
  selBefore: Selection; selAfter?: Selection;
}
export interface Selection { r: number; c: number; range: Range }

/** Modification refusée : la feuille (ou la cellule) est protégée. */
export class ProtectedError extends Error {}
/** Groupe de lignes ou de colonnes du plan. */
export interface OutlineGroup { from: number; to: number; level: number; folded: boolean }

const cloneCell = (c?: Cell): Cell | undefined => (c ? { ...c, s: c.s ? { ...c.s } : undefined } : undefined);

export class SpreadDoc {
  wb: Workbook;
  active = 0;
  sel: Selection = { r: 0, c: 0, range: { r1: 0, c1: 0, r2: 0, c2: 0 } };
  engine: Engine;
  private undoStack: Step[] = [];
  private redoStack: Step[] = [];
  private tx: Step | null = null;
  /** Numéro de révision : augmente à chaque modification (sert aux caches d'affichage). */
  rev = 0;
  /** Appelé après chaque modification (redessin, barre d'état, document modifié). */
  onChange: () => void = () => {};
  /** Appelé quand une modification est refusée par la protection de la feuille. */
  onProtected: () => void = () => {};
  /** Vrai pendant une opération qui a le droit de tout modifier (protection elle-même, tri autorisé…). */
  private free = false;

  constructor(wb = new Workbook()) {
    this.wb = wb;
    this.engine = new Engine(wb);
    this.engine.recalc();
  }

  get sheet(): Sheet { return this.wb.sheets[this.active]; }
  canUndo(): boolean { return this.undoStack.length > 0; }
  canRedo(): boolean { return this.redoStack.length > 0; }

  // ---------- Transactions ----------
  /** Regroupe des modifications en une seule étape d'annulation. */
  change(label: string, fn: () => void): void {
    if (this.tx) { fn(); return; }
    this.tx = { label, cells: [], selBefore: structuredClone(this.sel) };
    const names = this.wb.names, before = JSON.stringify(names), active = this.active;
    let refused = false;
    try { fn(); } catch (e) {
      if (!(e instanceof ProtectedError)) throw e;
      refused = true;
    } finally {
      const step = this.tx!;
      this.tx = null;
      this.free = false;
      if (JSON.stringify(this.wb.names) !== before) step.names = { before: names, after: this.wb.names };
      if (refused) {
        this.revert(step, 'before');
        this.active = active;
        this.sel = step.selBefore;
        this.engine.recalc();
        this.onProtected();
        return;
      }
      if (step.cells.length || step.sheets || step.sheetState?.length || step.names) {
        step.selAfter = structuredClone(this.sel);
        this.undoStack.push(step);
        if (this.undoStack.length > 200) this.undoStack.shift();
        this.redoStack = [];
        this.engine.recalc();
        this.rev++;
        this.onChange();
      }
    }
  }

  /** La cellule peut-elle être modifiée (feuille non protégée, ou cellule déverrouillée) ? */
  editable(r: number, c: number, s = this.sheet): boolean {
    const m = s.mergeAt(r, c);
    return !s.protect || !!s.get(m?.r1 ?? r, m?.c1 ?? c)?.s?.unlocked;
  }
  allowed(p: Permission, s = this.sheet): boolean { return !s.protect || s.protect.allow.includes(p); }
  private need(s: Sheet, p?: Permission): void { if (s.protect && !this.free && !(p && s.protect.allow.includes(p))) throw new ProtectedError(); }

  /** Écrit une cellule (undefined l'efface) en mémorisant l'état précédent. */
  write(sheet: Sheet, r: number, c: number, cell: Cell | undefined, note: 'keep' | 'replace' = 'keep'): void {
    const key = Sheet.key(r, c);
    const before = sheet.cells.get(key);
    // Valeur étalée par une formule voisine : changer la mise en forme ne la transforme pas en saisie.
    if (before?.sp !== undefined && cell && cell.f === undefined && cell.v === before.v) cell = { ...cell, v: null };
    if (cell?.sp !== undefined) { cell = { ...cell }; delete cell.sp; }
    if (sheet.protect && !this.free) {
      const same = before?.sp !== undefined ? (cell?.v ?? null) === null && cell?.f === undefined : (cell?.v ?? null) === (before?.v ?? null) && cell?.f === before?.f || (cell?.f !== undefined && cell.f === before?.f);
      if (!same) { if (!this.editable(r, c, sheet)) throw new ProtectedError(); }
      else if (styleKey(cell?.s) !== styleKey(before?.s)) this.need(sheet, 'formatCells');
      else if (cell && 'n' in cell && cell.n !== before?.n && !this.editable(r, c, sheet)) this.need(sheet, 'objects');
    }
    // Le commentaire reste sur la cellule quand on change sa valeur ou son format (sauf si la cellule entière est remplacée).
    if (note === 'keep' && before?.n !== undefined && !(cell && 'n' in cell)) cell = { ...(cell ?? { v: null }), n: before.n };
    if (cell && cell.n === undefined) delete cell.n;
    if (cell && cell.v === null && cell.f === undefined && isEmptyStyle(cell.s) && cell.n === undefined) cell = undefined;
    if (this.tx && !this.tx.sheets && !this.tx.sheetState?.some((s) => s.sheet === sheet)) {
      const prev = this.tx.cells.find((p) => p.sheet === sheet && p.key === key);
      if (prev) prev.after = cloneCell(cell);
      else this.tx.cells.push({ sheet, key, before: cloneCell(before), after: cloneCell(cell) });
    }
    if (cell) sheet.cells.set(key, cell); else sheet.cells.delete(key);
  }

  /** Modification de structure d'une feuille : elle est mémorisée entièrement. */
  private structural(sheet: Sheet, fn: () => void, perm?: Permission | 'view'): void {
    if (!this.tx) throw new Error('hors transaction');
    if (perm !== 'view') this.need(sheet, perm);
    let entry = this.tx.sheetState?.find((s) => s.sheet === sheet);
    if (!entry) {
      entry = { sheet, before: sheet.clone(), after: sheet };
      // Les cellules déjà modifiées dans cette étape sont remises dans leur état d'origine pour la copie « avant ».
      for (const p of this.tx.cells.filter((p) => p.sheet === sheet)) {
        if (p.before) entry.before.cells.set(p.key, cloneCell(p.before)!); else entry.before.cells.delete(p.key);
      }
      this.tx.cells = this.tx.cells.filter((p) => p.sheet !== sheet);
      (this.tx.sheetState ??= []).push(entry);
    }
    fn();
  }
  /** Modification de la liste des feuilles (ajout, suppression, ordre, noms dans toutes les formules). */
  private allSheets(fn: () => void): void {
    if (!this.tx) throw new Error('hors transaction');
    if (!this.tx.sheets) {
      // Chaque feuille garde son identité (les autres étapes d'annulation y font référence) ; on mémorise son contenu.
      const before: [Sheet, Sheet][] = this.wb.sheets.map((s) => [s, s.clone()]);
      // Restaure l'état d'origine des cellules déjà touchées.
      for (const p of this.tx.cells) {
        const e = before.find(([ref]) => ref === p.sheet);
        if (e) { if (p.before) e[1].cells.set(p.key, cloneCell(p.before)!); else e[1].cells.delete(p.key); }
      }
      for (const st of this.tx.sheetState ?? []) { const e = before.find(([ref]) => ref === st.sheet); if (e) e[1] = st.before; }
      this.tx.sheets = { before, after: [] };
      this.tx.cells = [];
      this.tx.sheetState = [];
    }
    fn();
  }

  undo(): void { this.travel(this.undoStack, this.redoStack, 'before'); }
  redo(): void { this.travel(this.redoStack, this.undoStack, 'after'); }
  private travel(from: Step[], to: Step[], side: 'before' | 'after'): void {
    const step = from.pop();
    if (!step) return;
    this.revert(step, side);
    const sel = side === 'before' ? step.selBefore : step.selAfter ?? step.selBefore;
    this.sel = structuredClone(sel);
    to.push(step);
    this.engine.recalc();
    this.rev++;
    this.onChange();
  }
  /** Remet le classeur dans l'état d'avant ou d'après une étape. */
  private revert(step: Step, side: 'before' | 'after'): void {
    if (step.names) this.wb.names = structuredClone(step.names[side]);
    if (step.sheets) {
      if (side === 'before') step.sheets.after = this.wb.sheets.map((s) => [s, s.clone()]);
      const target = side === 'before' ? step.sheets.before : step.sheets.after;
      for (const [ref, data] of target) restoreSheet(ref, data);
      this.wb.sheets = target.map(([ref]) => ref);
      this.active = Math.min(this.active, this.wb.sheets.length - 1);
    } else {
      for (const st of step.sheetState ?? []) {
        if (side === 'before') st.after = st.sheet.clone();
        restoreSheet(st.sheet, side === 'before' ? st.before : st.after, false);
      }
      for (const p of step.cells) {
        const c = cloneCell(side === 'before' ? p.before : p.after);
        if (c) p.sheet.cells.set(p.key, c); else p.sheet.cells.delete(p.key);
      }
    }
  }

  // ---------- Saisie ----------
  /** Saisie d'un texte dans une cellule : nombre, date, formule… Lève FormulaError si la formule est mal formée. */
  input(r: number, c: number, text: string, sheet = this.sheet): void {
    const old = sheet.get(r, c);
    const style = old?.s ? { ...old.s } : undefined;
    let cell: Cell;
    if (text.startsWith('=') && text.length > 1) {
      const f = fromLocal(text.slice(1));
      cell = { v: null, f, s: style };
    } else if ((text.startsWith('+') || text.startsWith('-')) && /^[+-][A-Za-z$]/.test(text) && !/^[+-]?\d/.test(text)) {
      // « +A1+B1 » comme dans les anciens tableurs.
      cell = { v: null, f: fromLocal(text.slice(1).replace(/^/, text[0] === '-' ? '-' : '')), s: style };
    } else {
      // Une cellule au format Texte garde la saisie telle quelle.
      if (style?.fmt === '@') cell = { v: text === '' ? null : text, s: style };
      else {
        const p = parseInput(text);
        const s2: Style | undefined = p.fmt && (!style?.fmt || style.fmt === 'General' || (isDateFormat(p.fmt) !== isDateFormat(style.fmt)))
          ? { ...style, fmt: p.fmt } : style;
        cell = { v: p.v, s: s2 };
      }
    }
    this.change($L('Saisie'), () => this.write(sheet, r, c, cell));
  }

  /** Applique une saisie à toute une plage (Ctrl+Entrée). */
  inputRange(range: Range, text: string): void {
    const g = norm(range);
    this.change($L('Saisie'), () => {
      const f0 = text.startsWith('=') && text.length > 1 ? fromLocal(text.slice(1)) : null;
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
        if (f0) { const old = this.sheet.get(r, c); this.write(this.sheet, r, c, { v: null, f: shiftFormula(f0, r - g.r1, c - g.c1), s: old?.s }); }
        else this.input(r, c, text);
      }
    });
  }

  clear(range: Range, what: 'all' | 'contents' | 'formats' = 'contents'): void {
    const g = norm(range);
    const s = this.sheet;
    this.change($L('Effacer'), () => {
      for (const key of [...s.cells.keys()]) {
        const r = Math.floor(key / 16384), c = key % 16384;
        if (r < g.r1 || r > g.r2 || c < g.c1 || c > g.c2) continue;
        const cell = s.cells.get(key)!;
        if (what === 'all') this.write(s, r, c, undefined, 'replace');
        else if (what === 'contents') this.write(s, r, c, cell.s ? { v: null, s: { ...cell.s } } : undefined);
        else this.write(s, r, c, { v: cell.v, f: cell.f });
      }
      if (what !== 'contents') this.structural(s, () => { s.merges = s.merges.filter((m) => m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2); });
    });
  }

  // ---------- Mise en forme ----------
  /** Applique une modification de style à la plage (les cellules vides reçoivent aussi le style). */
  style(range: Range, patch: Partial<Style> | ((s: Style) => Partial<Style>), label = $L('Mise en forme')): void {
    const g = norm(range);
    const s = this.sheet;
    // Colonnes ou lignes entières : seules les cellules existantes sont touchées (au-delà, cela ferait des millions de cellules).
    const whole = g.r2 - g.r1 > 5000 || g.c2 - g.c1 > 500;
    this.change(label, () => {
      const apply = (r: number, c: number) => {
        const cell = s.get(r, c);
        const cur = cell?.s ?? {};
        const p = typeof patch === 'function' ? patch(cur) : patch;
        const next: Style = { ...cur, ...p };
        for (const k of Object.keys(next) as (keyof Style)[]) if (next[k] === undefined) delete next[k];
        this.write(s, r, c, { v: cell?.v ?? null, f: cell?.f, s: Object.keys(next).length ? next : undefined });
      };
      if (whole) for (const key of [...s.cells.keys()]) { const r = Math.floor(key / 16384), c = key % 16384; if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) apply(r, c); }
      else for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) apply(r, c);
    });
  }

  /** Bordures : « all » (toutes), « outer » (contour), « none », ou un côté. */
  borders(range: Range, kind: 'all' | 'outer' | 'none' | 'bottom' | 'top' | 'left' | 'right' | 'thickOuter', color = '#000000'): void {
    const g = norm(range);
    const b = { style: kind === 'thickOuter' ? 'medium' : 'thin', color } as const;
    this.style(g, () => ({}), $L('Bordures'));
    this.change($L('Bordures'), () => {
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
        const cell = this.sheet.get(r, c);
        const st: Style = { ...(cell?.s ?? {}) };
        const top = r === g.r1, bottom = r === g.r2, left = c === g.c1, right = c === g.c2;
        if (kind === 'none') { delete st.bt; delete st.bb; delete st.bl; delete st.br; }
        else if (kind === 'all') { st.bt = st.bb = st.bl = st.br = b; }
        else if (kind === 'outer' || kind === 'thickOuter') { if (top) st.bt = b; if (bottom) st.bb = b; if (left) st.bl = b; if (right) st.br = b; }
        else if (kind === 'bottom' && bottom) st.bb = b;
        else if (kind === 'top' && top) st.bt = b;
        else if (kind === 'left' && left) st.bl = b;
        else if (kind === 'right' && right) st.br = b;
        this.write(this.sheet, r, c, { v: cell?.v ?? null, f: cell?.f, s: Object.keys(st).length ? st : undefined });
      }
    });
  }

  merge(range: Range, center = true): void {
    const g = norm(range);
    if (g.r1 === g.r2 && g.c1 === g.c2) return;
    const s = this.sheet;
    this.change($L('Fusionner'), () => {
      this.structural(s, () => {
        s.merges = s.merges.filter((m) => m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2);
        s.merges.push({ ...g });
      });
      // Seule la première valeur est gardée, comme dans Excel.
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
        if (r === g.r1 && c === g.c1) continue;
        const cell = s.get(r, c);
        if (cell && (cell.v !== null || cell.f)) this.write(s, r, c, cell.s ? { v: null, s: cell.s } : undefined);
      }
      if (center) { const cell = s.get(g.r1, g.c1); this.write(s, g.r1, g.c1, { v: cell?.v ?? null, f: cell?.f, s: { ...cell?.s, h: 'center' } }); }
    });
  }
  unmerge(range: Range): void {
    const g = norm(range);
    const s = this.sheet;
    this.change($L('Annuler la fusion'), () => this.structural(s, () => { s.merges = s.merges.filter((m) => m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2); }));
  }

  setColWidth(cols: number[], w: number): void {
    const s = this.sheet;
    this.change($L('Largeur de colonne'), () => this.structural(s, () => { const repin = pinPictures(s); for (const c of cols) { if (w === DEFAULT_COL_W) s.colW.delete(c); else s.colW.set(c, Math.max(0, Math.round(w))); if (w > 0) s.foldedCols.delete(c); } repin(); }, 'formatColumns'));
  }
  setRowHeight(rows: number[], h: number): void {
    const s = this.sheet;
    this.change($L('Hauteur de ligne'), () => this.structural(s, () => { const repin = pinPictures(s); for (const r of rows) { if (h === DEFAULT_ROW_H) s.rowH.delete(r); else s.rowH.set(r, Math.max(0, Math.round(h))); if (h > 0) s.foldedRows.delete(r); } repin(); }, 'formatRows'));
  }
  freeze(rows: number, cols: number): void {
    const s = this.sheet;
    this.change($L('Figer les volets'), () => this.structural(s, () => { s.frozenRows = rows; s.frozenCols = cols; }, 'view'));
  }
  setGridlines(on: boolean): void {
    const s = this.sheet;
    this.change($L('Quadrillage'), () => this.structural(s, () => { s.gridlines = on; }, 'view'));
  }

  // ---------- Lignes et colonnes ----------
  insert(axis: 'row' | 'col', at: number, count: number): void { this.shiftLines(axis, at, count, $L('Insérer')); }
  remove(axis: 'row' | 'col', at: number, count: number): void { this.shiftLines(axis, at, -count, $L('Supprimer')); }
  private shiftLines(axis: 'row' | 'col', at: number, count: number, label: string): void {
    const target = this.sheet;
    this.change(label, () => { this.need(target, axis === 'row' ? (count > 0 ? 'insertRows' : 'deleteRows') : count > 0 ? 'insertColumns' : 'deleteColumns'); this.allSheets(() => {
      const repin = pinPictures(target);
      // Toutes les formules du classeur qui visent cette feuille suivent.
      for (const s of this.wb.sheets) {
        for (const cell of s.cells.values()) if (cell.f !== undefined) cell.f = adjustFormula(cell.f, s.name, target.name, axis, at, count);
        for (const ch of s.charts) ch.data = adjustFormula(ch.data, s.name, target.name, axis, at, count);
        for (const v of s.validations) if (v.source) v.source = adjustFormula(v.source, s.name, target.name, axis, at, count);
        for (const p of s.pivots) p.source = adjustFormula(p.source, s.name, target.name, axis, at, count);
        for (const p of s.sparklines) p.data = adjustFormula(p.data, s.name, target.name, axis, at, count);
      }
      this.wb.names = this.wb.names.map((n) => ({ ...n, ref: adjustFormula(n.ref, n.sheet ?? '', target.name, axis, at, count) }));
      const shift = (x: number) => (x < at ? x : count > 0 || x >= at - count ? x + count : -1);
      target.sparklines = target.sparklines.flatMap((p) => { const n = shift(axis === 'row' ? p.r : p.c); return n < 0 ? [] : [axis === 'row' ? { ...p, r: n } : { ...p, c: n }]; });
      target.printArea = target.printArea.flatMap((a) => shiftRange(a, axis, at, count) ?? []);
      if (axis === 'row' && target.page.titleRows) { const t = shiftRange({ ...target.page.titleRows, c1: 0, c2: 0 }, axis, at, count); target.page = { ...target.page, titleRows: t ? { r1: t.r1, r2: t.r2 } : undefined }; }
      const levels = axis === 'row' ? target.rowLevel : target.colLevel, folded = axis === 'row' ? target.foldedRows : target.foldedCols;
      const nextLevels = new Map<number, number>();
      for (const [x, l] of levels) { const n = shift(x); if (n >= 0) nextLevels.set(n, l); }
      // Ligne insérée au milieu d'un groupe : elle en fait partie.
      if (count > 0) { const l = Math.min(levels.get(at - 1) ?? 0, levels.get(at) ?? 0); if (l) for (let k = 0; k < count; k++) nextLevels.set(at + k, l); }
      const nextFolded = new Set([...folded].map(shift).filter((x) => x >= 0));
      if (axis === 'row') { target.rowLevel = nextLevels; target.foldedRows = nextFolded; } else { target.colLevel = nextLevels; target.foldedCols = nextFolded; }
      // Règles, listes et filtre de la feuille suivent les lignes ou colonnes.
      const move = <T extends { range: Range }>(list: T[]) => list.flatMap((x) => { const g = shiftRange(x.range, axis, at, count); return g ? [{ ...x, range: g }] : []; });
      target.cond = move(target.cond);
      target.validations = move(target.validations);
      if (target.autoFilter) {
        const g = shiftRange(target.autoFilter.range, axis, at, count);
        if (!g) { target.autoFilter = undefined; target.filtered.clear(); }
        else {
          const cols: Record<number, FilterCrit> = {};
          for (const [k, v] of Object.entries(target.autoFilter.cols)) {
            const n = Number(k);
            if (axis === 'row' || n < at) cols[n] = v;
            else if (count > 0) cols[n + count] = v;
            else if (n >= at - count) cols[n + count] = v;
          }
          target.autoFilter = { range: g, cols };
        }
      }
      if (axis === 'row') {
        const next = new Set<number>();
        for (const r of target.filtered) { if (r < at) next.add(r); else if (count > 0 || r >= at - count) next.add(r + count); }
        target.filtered = next;
      }
      const moved = new Map<number, Cell>();
      for (const [key, cell] of target.cells) {
        let r = Math.floor(key / 16384), c = key % 16384;
        const x = axis === 'row' ? r : c;
        if (x >= at) {
          if (count < 0 && x < at - count) continue;
          if (axis === 'row') r += count; else c += count;
        }
        moved.set(Sheet.key(r, c), cell);
      }
      target.cells = moved;
      const sizes = axis === 'row' ? target.rowH : target.colW;
      const nextSizes = new Map<number, number>();
      for (const [x, v] of sizes) { if (x < at) nextSizes.set(x, v); else if (count > 0 || x >= at - count) nextSizes.set(x + count, v); }
      if (axis === 'row') target.rowH = nextSizes; else target.colW = nextSizes;
      target.merges = target.merges.flatMap((m) => {
        const a = axis === 'row' ? m.r1 : m.c1, b = axis === 'row' ? m.r2 : m.c2;
        let na = a, nb = b;
        if (count > 0) { if (a >= at) na += count; if (b >= at) nb += count; }
        else { const end = at - count; if (a >= at && b < end) return []; na = a < at ? a : a < end ? at : a + count; nb = b < at ? b : b < end ? at - 1 : b + count; }
        if (nb < na) return [];
        return [axis === 'row' ? { ...m, r1: na, r2: nb } : { ...m, c1: na, c2: nb }];
      });
      repin({ axis, at, count });
    }); });
  }

  // ---------- Feuilles ----------
  addSheet(at = this.wb.sheets.length, sheet?: Sheet): void {
    this.change($L('Nouvelle feuille'), () => this.allSheets(() => {
      this.wb.sheets.splice(at, 0, sheet ?? new Sheet(this.wb.nextSheetName()));
      this.active = at;
      this.sel = { r: 0, c: 0, range: { r1: 0, c1: 0, r2: 0, c2: 0 } };
    }));
  }
  renameSheet(i: number, name: string): string | null {
    name = name.trim();
    if (!name) return $L('Le nom ne peut pas être vide.');
    if (name.length > 31) return $L('Le nom est limité à 31 caractères.');
    if (/[\\/?*[\]:]/.test(name)) return $L('Le nom ne peut pas contenir \\ / ? * [ ] :');
    const other = this.wb.sheet(name);
    if (other && other !== this.wb.sheets[i]) return $L('Une autre feuille porte déjà ce nom.');
    const old = this.wb.sheets[i].name;
    this.change($L('Renommer la feuille'), () => this.allSheets(() => {
      for (const s of this.wb.sheets) {
        for (const cell of s.cells.values()) if (cell.f !== undefined) cell.f = renameSheetInFormula(cell.f, old, name);
        for (const ch of s.charts) ch.data = renameSheetInFormula(ch.data, old, name);
        for (const v of s.validations) if (v.source) v.source = renameSheetInFormula(v.source, old, name);
        for (const p of s.pivots) p.source = renameSheetInFormula(p.source, old, name);
        for (const p of s.sparklines) p.data = renameSheetInFormula(p.data, old, name);
      }
      this.wb.names = this.wb.names.map((n) => ({ ...n, ref: renameSheetInFormula(n.ref, old, name), ...(n.sheet?.toLowerCase() === old.toLowerCase() ? { sheet: name } : {}) }));
      this.wb.sheets[i].name = name;
    }));
    return null;
  }
  deleteSheet(i: number): void {
    if (this.wb.sheets.length < 2) return;
    this.change($L('Supprimer la feuille'), () => this.allSheets(() => {
      const [gone] = this.wb.sheets.splice(i, 1);
      this.wb.names = this.wb.names.filter((n) => n.sheet?.toLowerCase() !== gone.name.toLowerCase());
      this.active = Math.min(this.active, this.wb.sheets.length - 1);
    }));
  }
  moveSheet(i: number, to: number): void {
    if (to < 0 || to >= this.wb.sheets.length || to === i) return;
    this.change($L('Déplacer la feuille'), () => this.allSheets(() => {
      const [s] = this.wb.sheets.splice(i, 1);
      this.wb.sheets.splice(to, 0, s);
      this.active = to;
    }));
  }
  duplicateSheet(i: number): void {
    const copy = this.wb.sheets[i].clone();
    let n = 2;
    while (this.wb.sheet(`${this.wb.sheets[i].name} (${n})`)) n++;
    copy.name = `${this.wb.sheets[i].name} (${n})`.slice(0, 31);
    for (const x of [...copy.charts, ...copy.sparklines]) x.data = renameSheetInFormula(x.data, this.wb.sheets[i].name, copy.name);
    this.addSheet(i + 1, copy);
  }

  // ---------- Recopie ----------
  /**
   * Recopie incrémentée (poignée de recopie) : de `src` vers la plage agrandie `dst`.
   * Les nombres et dates en série continuent la suite ; les formules suivent ; « Lundi », « Janvier », « Article 1 » aussi.
   */
  fill(src: Range, dst: Range): void {
    const g = norm(src), d = norm(dst);
    const s = this.sheet;
    this.change($L('Recopier'), () => {
      const vertical = d.c1 === g.c1 && d.c2 === g.c2;
      const lines = vertical ? g.c2 - g.c1 + 1 : g.r2 - g.r1 + 1;
      const len = vertical ? g.r2 - g.r1 + 1 : g.c2 - g.c1 + 1;
      const forward = vertical ? d.r2 > g.r2 : d.c2 > g.c2;
      const total = vertical ? d.r2 - d.r1 + 1 : d.c2 - d.c1 + 1;
      for (let l = 0; l < lines; l++) {
        const srcCells = Array.from({ length: len }, (_, k) => (vertical ? s.get(g.r1 + k, g.c1 + l) : s.get(g.r1 + l, g.c1 + k)));
        const series = seriesOf(srcCells);
        for (let j = 0; j < total - len; j++) {
          // Position par rapport au début de la source (négative en remontant), et cellule source correspondante.
          const pos = forward ? len + j : -(j + 1);
          const si = forward ? (len + j) % len : len - 1 - (j % len);
          const from = srcCells[si];
          const r = vertical ? g.r1 + pos : g.r1 + l;
          const c = vertical ? g.c1 + l : g.c1 + pos;
          const srcR = vertical ? g.r1 + si : r;
          const srcC = vertical ? c : g.c1 + si;
          let cell: Cell | undefined;
          if (from?.f !== undefined) cell = { v: null, f: shiftFormula(from.f, r - srcR, c - srcC), s: from.s ? { ...from.s } : undefined };
          else if (series) cell = { v: series(pos), s: from?.s ? { ...from.s } : undefined };
          else cell = cloneCell(from);
          this.write(s, r, c, cell);
        }
      }
      this.sel = { r: this.sel.r, c: this.sel.c, range: { ...d } };
    });
  }

  /** Copie d'une plage vers une autre position (coller), formules décalées. */
  paste(cells: { dr: number; dc: number; cell?: Cell; srcR: number; srcC: number }[], at: { r: number; c: number }, mode: 'all' | 'values' | 'formats' = 'all'): void {
    const s = this.sheet;
    this.change($L('Coller'), () => {
      for (const p of cells) {
        const r = at.r + p.dr, c = at.c + p.dc;
        const src = p.cell;
        const old = s.get(r, c);
        if (mode === 'values') this.write(s, r, c, src ? { v: src.v, s: old?.s } : old?.s ? { v: null, s: old.s } : undefined);
        else if (mode === 'formats') this.write(s, r, c, { v: old?.v ?? null, f: old?.f, s: src?.s ? { ...src.s } : undefined });
        else this.write(s, r, c, src ? { ...cloneCell(src)!, f: src.f !== undefined ? shiftFormula(src.f, r - p.srcR, c - p.srcC) : undefined } : undefined, 'replace');
      }
    });
  }

  // ---------- Filtre automatique ----------
  /** Active (plage) ou retire (null) le filtre automatique de la feuille. */
  setAutoFilter(range: Range | null): void {
    const s = this.sheet;
    this.change(range ? $L('Filtrer') : $L('Retirer le filtre'), () => this.structural(s, () => {
      s.autoFilter = range ? { range: norm(range), cols: {} } : undefined;
      s.filtered.clear();
    }, 'autoFilter'));
  }
  /** Critère d'une colonne du filtre (null : tout afficher). */
  filterColumn(c: number, crit: FilterCrit | null, r2?: number): void {
    const s = this.sheet;
    if (!s.autoFilter) return;
    this.change($L('Filtrer'), () => this.structural(s, () => {
      const af = s.autoFilter!;
      if (r2 !== undefined && r2 > af.range.r2) af.range.r2 = r2;
      if (crit) af.cols[c] = crit; else delete af.cols[c];
      applyFilter(s);
    }, 'autoFilter'));
  }
  clearFilters(): void {
    const s = this.sheet;
    if (!s.autoFilter) return;
    this.change($L('Effacer les filtres'), () => this.structural(s, () => { s.autoFilter!.cols = {}; s.filtered.clear(); }, 'autoFilter'));
  }
  reapplyFilter(): void {
    const s = this.sheet;
    if (!s.autoFilter) return;
    this.change($L('Réappliquer le filtre'), () => this.structural(s, () => applyFilter(s), 'autoFilter'));
  }

  // ---------- Mise en forme conditionnelle ----------
  addCond(rule: CondRule): void {
    const s = this.sheet;
    this.change($L('Mise en forme conditionnelle'), () => this.structural(s, () => { s.cond.unshift(structuredClone(rule)); }));
  }
  setCond(rules: CondRule[]): void {
    const s = this.sheet;
    this.change($L('Gérer les règles'), () => this.structural(s, () => { s.cond = structuredClone(rules); }));
  }
  /** Efface les règles qui touchent la plage (ou toute la feuille). */
  clearCond(range?: Range): void {
    const s = this.sheet;
    const g = range && norm(range);
    const hit = (x: Range) => !g || (x.r1 <= g.r2 && x.r2 >= g.r1 && x.c1 <= g.c2 && x.c2 >= g.c1);
    if (!s.cond.some((x) => hit(x.range))) return;
    this.change($L('Effacer les règles'), () => this.structural(s, () => { s.cond = s.cond.filter((x) => !hit(x.range)); }));
  }

  // ---------- Validation des données ----------
  /** Remplace la validation sur la plage (null : la retire). */
  setValidation(range: Range, v: Omit<Validation, 'range'> | null): void {
    const s = this.sheet;
    const g = norm(range);
    this.change($L('Validation des données'), () => this.structural(s, () => {
      // On découpe les validations existantes qui recouvrent la plage.
      const out: Validation[] = [];
      for (const x of s.validations) {
        const r = x.range;
        if (r.r1 > g.r2 || r.r2 < g.r1 || r.c1 > g.c2 || r.c2 < g.c1) { out.push(x); continue; }
        const parts: Range[] = [];
        if (r.r1 < g.r1) parts.push({ r1: r.r1, c1: r.c1, r2: g.r1 - 1, c2: r.c2 });
        if (r.r2 > g.r2) parts.push({ r1: g.r2 + 1, c1: r.c1, r2: r.r2, c2: r.c2 });
        const top = Math.max(r.r1, g.r1), bot = Math.min(r.r2, g.r2);
        if (r.c1 < g.c1) parts.push({ r1: top, c1: r.c1, r2: bot, c2: g.c1 - 1 });
        if (r.c2 > g.c2) parts.push({ r1: top, c1: g.c2 + 1, r2: bot, c2: r.c2 });
        for (const p of parts) out.push({ ...x, range: p });
      }
      if (v) out.push({ ...structuredClone(v), range: g });
      s.validations = out;
    }));
  }

  // ---------- Graphiques ----------
  addChart(ch: Chart): void {
    const s = this.sheet;
    this.change($L('Insérer un graphique'), () => this.structural(s, () => { s.charts.push(structuredClone(ch)); }, 'objects'));
  }
  /** Modifie un graphique ou une image (position, taille, réglages). */
  updateChart(id: string, patch: Partial<Chart> | Partial<Picture>, label = $L('Modifier le graphique')): void {
    const s = this.sheet;
    const obj = s.charts.find((x) => x.id === id) ?? s.images.find((x) => x.id === id);
    if (!obj) return;
    this.change(label, () => this.structural(s, () => { Object.assign(obj, structuredClone(patch)); }, 'objects'));
  }
  removeChart(id: string): void {
    const s = this.sheet;
    const pic = s.images.some((x) => x.id === id);
    this.change(pic ? $L('Supprimer l’image') : $L('Supprimer le graphique'), () => this.structural(s, () => {
      s.charts = s.charts.filter((x) => x.id !== id);
      s.images = s.images.filter((x) => x.id !== id);
    }, 'objects'));
  }
  /** Modifie des images de tout le classeur en une seule étape (compression). */
  updatePictures(patches: Map<string, Partial<Picture>>, label: string): void {
    this.change(label, () => this.allSheets(() => {
      for (const s of this.wb.sheets) s.images = s.images.map((p) => (patches.has(p.id) ? { ...p, ...structuredClone(patches.get(p.id)!) } : p));
    }));
  }
  addImage(p: Picture): void {
    const s = this.sheet;
    this.change($L('Insérer une image'), () => this.structural(s, () => { s.images.push({ ...p }); }, 'objects'));
  }

  // ---------- Tableaux croisés dynamiques ----------
  /** Crée ou met à jour un tableau croisé sur la feuille donnée (la feuille active par défaut). Renvoie un message d'erreur ou null. */
  applyPivot(p: Pivot, target = this.sheet, label = $L('Tableau croisé dynamique')): string | null {
    const src = pivotSource(p, target, this.engine);
    if (!src) return $L('La source doit comporter une ligne de titres et au moins une ligne de données.');
    const out = computePivot(p, src);
    const g: Range = { r1: p.r, c1: p.c, r2: p.r + out.length - 1, c2: p.c + Math.max(...out.map((r) => r.length)) - 1 };
    // Le résultat ne doit pas recouvrir la source (sur la même feuille).
    const a = this.engine.areaOf(p.source, target);
    if (a && a.sheet === target && !(g.r2 < a.r1 || g.r1 > a.r2 || g.c2 < a.c1 || g.c1 > a.c2)) return $L('Le tableau croisé recouvrirait les données source : choisissez un autre emplacement.');
    const other = target.pivots.find((x) => x.id !== p.id && x.area && !(g.r2 < x.area.r1 || g.r1 > x.area.r2 || g.c2 < x.area.c1 || g.c1 > x.area.c2));
    if (other) return $L('Un autre tableau croisé occupe déjà cet emplacement.');
    this.change(label, () => this.structural(target, () => {
      const old = target.pivots.find((x) => x.id === p.id);
      if (old?.area) for (let r = old.area.r1; r <= old.area.r2; r++) for (let c = old.area.c1; c <= old.area.c2; c++) target.cells.delete(Sheet.key(r, c));
      out.forEach((row, i) => row.forEach((cell, j) => {
        const key = Sheet.key(p.r + i, p.c + j);
        if (cell.v === null && isEmptyStyle(cell.s)) target.cells.delete(key);
        else target.cells.set(key, { v: cell.v, ...(cell.s && !isEmptyStyle(cell.s) ? { s: { ...cell.s } } : {}) });
      }));
      // Colonnes élargies au besoin (jamais rétrécies).
      pivotWidths(out).forEach((w, j) => { if (w > target.colWidth(p.c + j)) target.colW.set(p.c + j, Math.round(w)); });
      const next = { ...structuredClone(p), area: g };
      target.pivots = old ? target.pivots.map((x) => (x.id === p.id ? next : x)) : [...target.pivots, next];
    }));
    return null;
  }
  /** Recalcule tous les tableaux croisés du classeur (après modification des données source). */
  refreshPivots(): number {
    let n = 0;
    this.change($L('Actualiser les tableaux croisés'), () => {
      for (const s of this.wb.sheets) for (const p of [...s.pivots]) if (!this.applyPivot(p, s)) n++;
    });
    return n;
  }
  removePivot(id: string, target = this.sheet): void {
    this.change($L('Supprimer le tableau croisé'), () => this.structural(target, () => {
      const p = target.pivots.find((x) => x.id === id);
      if (p?.area) for (let r = p.area.r1; r <= p.area.r2; r++) for (let c = p.area.c1; c <= p.area.c2; c++) target.cells.delete(Sheet.key(r, c));
      target.pivots = target.pivots.filter((x) => x.id !== id);
    }));
  }
  pivotAt(r: number, c: number, s = this.sheet): Pivot | undefined {
    return s.pivots.find((p) => p.area && r >= p.area.r1 && r <= p.area.r2 && c >= p.area.c1 && c <= p.area.c2);
  }

  // ---------- Noms ----------
  /** Crée ou modifie un nom ; `old` est le nom actuel (dont les formules suivent le changement). */
  setName(n: DefinedName, old?: DefinedName): void {
    this.change($L('Définir un nom'), () => this.allSheets(() => {
      const same = (a: DefinedName, b: DefinedName) => a.name.toLowerCase() === b.name.toLowerCase() && (a.sheet ?? '').toLowerCase() === (b.sheet ?? '').toLowerCase();
      const list = this.wb.names.filter((x) => !same(x, n) && !(old && same(x, old)));
      if (old && old.name !== n.name) {
        for (const s of this.wb.sheets) for (const cell of s.cells.values()) if (cell.f !== undefined) cell.f = renameName(cell.f, old.name, n.name);
        for (const x of list) x.ref = renameName(x.ref, old.name, n.name);
      }
      this.wb.names = [...list, { ...n }].sort((a, b) => a.name.localeCompare(b.name));
    }));
  }
  removeName(n: DefinedName): void {
    this.change($L('Supprimer le nom'), () => { this.wb.names = this.wb.names.filter((x) => !(x.name === n.name && x.sheet === n.sheet)); });
  }
  /** Référence absolue d'une plage (« Feuil1!$B$2:$B$9 »). */
  absolute(range: Range, s = this.sheet): string {
    const g = norm(range), cell = (r: number, c: number) => `$${colName(c)}$${r + 1}`;
    return `${quoteSheet(s.name)}!${cell(g.r1, g.c1)}${g.r1 === g.r2 && g.c1 === g.c2 ? '' : `:${cell(g.r2, g.c2)}`}`;
  }

  // ---------- Protection ----------
  setProtection(p: Protection | undefined, s = this.sheet): void {
    this.change(p ? $L('Protéger la feuille') : $L('Ôter la protection'), () => { this.free = true; this.structural(s, () => { s.protect = p && structuredClone(p); }); });
  }
  lockCells(range: Range, locked: boolean): void { this.style(range, { unlocked: locked ? undefined : true }, locked ? $L('Verrouiller les cellules') : $L('Déverrouiller les cellules')); }

  // ---------- Impression ----------
  setPrintArea(areas: Range[]): void {
    const s = this.sheet;
    this.change($L('Zone d’impression'), () => this.structural(s, () => { s.printArea = areas.map(norm); }, 'view'));
  }
  setPageLayout(patch: Partial<PageLayout>): void {
    const s = this.sheet;
    this.change($L('Mise en page'), () => this.structural(s, () => { s.page = { ...s.page, ...patch }; for (const k of Object.keys(s.page) as (keyof PageLayout)[]) if (s.page[k] === undefined) delete s.page[k]; }, 'view'));
  }

  // ---------- Plan (grouper, replier) ----------
  /** Groupes de lignes ou de colonnes, du plus large au plus fin. */
  outline(axis: 'row' | 'col', s = this.sheet): OutlineGroup[] {
    const levels = axis === 'row' ? s.rowLevel : s.colLevel, folded = axis === 'row' ? s.foldedRows : s.foldedCols;
    if (!levels.size) return [];
    const keys = [...levels.keys()].sort((a, b) => a - b), max = Math.max(...levels.values());
    const out: OutlineGroup[] = [];
    for (let l = 1; l <= max; l++) {
      let from = -1, prev = -2;
      const close = () => { if (from < 0) return; let f = true; for (let i = from; i <= prev; i++) if (!folded.has(i)) { f = false; break; } out.push({ from, to: prev, level: l, folded: f }); from = -1; };
      for (const k of keys) { if (levels.get(k)! < l) { close(); continue; } if (k !== prev + 1 || from < 0) { close(); from = k; } prev = k; }
      close();
    }
    return out;
  }
  group(axis: 'row' | 'col', from: number, to: number, delta: 1 | -1): void {
    const s = this.sheet;
    this.change(delta > 0 ? $L('Grouper') : $L('Dissocier'), () => this.structural(s, () => {
      const levels = axis === 'row' ? s.rowLevel : s.colLevel, folded = axis === 'row' ? s.foldedRows : s.foldedCols;
      for (let i = from; i <= to; i++) { const l = Math.min(7, Math.max(0, (levels.get(i) ?? 0) + delta)); if (l) levels.set(i, l); else { levels.delete(i); folded.delete(i); } }
    }));
  }
  /** Replie ou déplie un groupe. */
  fold(axis: 'row' | 'col', g: { from: number; to: number }, folded: boolean): void {
    const s = this.sheet;
    this.change(folded ? $L('Replier le groupe') : $L('Déplier le groupe'), () => this.structural(s, () => {
      const repin = pinPictures(s), set = axis === 'row' ? s.foldedRows : s.foldedCols;
      for (let i = g.from; i <= g.to; i++) if (folded) set.add(i); else set.delete(i);
      repin();
    }, 'view'));
  }
  /** Affiche le plan jusqu'à un niveau donné (0 : tout replier). */
  showLevel(axis: 'row' | 'col', level: number): void {
    const s = this.sheet;
    this.change($L('Afficher le niveau'), () => this.structural(s, () => {
      const repin = pinPictures(s), levels = axis === 'row' ? s.rowLevel : s.colLevel, set = axis === 'row' ? s.foldedRows : s.foldedCols;
      set.clear();
      for (const [i, l] of levels) if (l > level) set.add(i);
      repin();
    }, 'view'));
  }

  // ---------- Graphiques sparkline ----------
  setSparklines(list: Sparkline[], clear?: Range): void {
    const s = this.sheet;
    this.change($L('Graphiques sparkline'), () => this.structural(s, () => {
      const g = clear && norm(clear);
      s.sparklines = s.sparklines.filter((x) => !(g && x.r >= g.r1 && x.r <= g.r2 && x.c >= g.c1 && x.c <= g.c2) && !list.some((y) => y.r === x.r && y.c === x.c)).concat(structuredClone(list));
    }, 'objects'));
  }

  // ---------- Convertir (texte en colonnes) ----------
  /** Répartit le texte de la première colonne de la plage ; renvoie le nombre de colonnes remplies. */
  splitText(range: Range, cut: (t: string) => string[]): number {
    const g = norm(range), s = this.sheet;
    let width = 0;
    this.change($L('Convertir'), () => {
      for (let r = g.r1; r <= Math.min(g.r2, Math.max(s.used().rows, g.r1)); r++) {
        const cell = s.get(r, g.c1);
        if (!cell || cell.f !== undefined || cell.v === null || typeof cell.v !== 'string') continue;
        const parts = cut(cell.v);
        width = Math.max(width, parts.length);
        parts.forEach((p, j) => this.input(r, g.c1 + j, p.trim()));
      }
    });
    return width;
  }

  // ---------- Commentaires ----------
  setNote(r: number, c: number, text: string | null): void {
    const s = this.sheet;
    const old = s.get(r, c);
    const t = text?.replace(/\s+$/, '') || undefined;
    if ((old?.n ?? undefined) === t) return;
    this.change(t ? (old?.n ? $L('Modifier le commentaire') : $L('Nouveau commentaire')) : $L('Supprimer le commentaire'), () => this.write(s, r, c, { v: old?.v ?? null, f: old?.f, s: old?.s, n: t }));
  }
  clearNotes(range: Range): void {
    const g = norm(range), s = this.sheet;
    this.change($L('Supprimer les commentaires'), () => {
      for (const [k, cell] of [...s.cells]) {
        const r = Math.floor(k / 16384), c = k % 16384;
        if (cell.n !== undefined && r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) this.write(s, r, c, { ...cell, n: undefined });
      }
    });
  }

  // ---------- Données ----------
  /** Tri des lignes de la plage selon une colonne. */
  sort(range: Range, col: number, asc: boolean, header: boolean): void {
    const g = norm(range);
    const s = this.sheet;
    const r1 = g.r1 + (header ? 1 : 0);
    const rowsData: { r: number; cells: (Cell | undefined)[]; key: Cell["v"] }[] = [];
    for (let r = r1; r <= g.r2; r++) {
      const cells: (Cell | undefined)[] = [];
      for (let c = g.c1; c <= g.c2; c++) cells.push(cloneCell(s.get(r, c)));
      rowsData.push({ r, cells, key: s.get(r, col)?.v ?? null });
    }
    const rank = (v: unknown) => (v === null || v === '' ? 3 : typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
    rowsData.sort((a, b) => {
      const ra = rank(a.key), rb = rank(b.key);
      // Les cellules vides restent toujours à la fin.
      if (ra === 3 || rb === 3) return ra - rb;
      if (ra !== rb) return asc ? ra - rb : rb - ra;
      const d = typeof a.key === 'string' ? a.key.localeCompare(b.key as string, 'fr', { numeric: true, sensitivity: 'base' }) : Number(a.key) - Number(b.key);
      return asc ? d : -d;
    });
    this.change($L('Trier'), () => {
      rowsData.forEach((row, i) => {
        const r = r1 + i;
        row.cells.forEach((cell, j) => {
          const c = g.c1 + j;
          this.write(s, r, c, cell ? { ...cell, f: cell.f !== undefined ? shiftFormula(cell.f, r - row.r, 0) : undefined } : undefined, 'replace');
        });
      });
    });
  }

  /** Supprime les lignes en double de la plage (selon toutes ses colonnes). Renvoie le nombre de lignes retirées. */
  removeDuplicates(range: Range, header: boolean): number {
    const g = norm(range);
    const s = this.sheet;
    const seen = new Set<string>();
    const keep: (Cell | undefined)[][] = [];
    let removed = 0;
    for (let r = g.r1 + (header ? 1 : 0); r <= g.r2; r++) {
      const cells: (Cell | undefined)[] = [];
      for (let c = g.c1; c <= g.c2; c++) cells.push(cloneCell(s.get(r, c)));
      const k = JSON.stringify(cells.map((x) => (typeof x?.v === 'string' ? x.v.toLowerCase() : x?.v ?? null)));
      if (seen.has(k)) { removed++; continue; }
      seen.add(k);
      keep.push(cells);
    }
    if (!removed) return 0;
    this.change($L('Supprimer les doublons'), () => {
      const start = g.r1 + (header ? 1 : 0);
      for (let r = start; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
        const row = keep[r - start];
        this.write(s, r, c, row ? row[c - g.c1] : undefined, 'replace');
      }
    });
    return removed;
  }
}

/** Recopie le contenu mémorisé dans la feuille, sans changer son identité. */
function restoreSheet(ref: Sheet, data: Sheet, withName = true): void {
  const c = data.clone();
  ref.cells = c.cells; ref.colW = c.colW; ref.rowH = c.rowH; ref.merges = c.merges;
  ref.frozenRows = c.frozenRows; ref.frozenCols = c.frozenCols; ref.gridlines = c.gridlines;
  ref.autoFilter = c.autoFilter; ref.filtered = c.filtered; ref.cond = c.cond; ref.validations = c.validations; ref.charts = c.charts; ref.images = c.images; ref.pivots = c.pivots;
  ref.protect = c.protect; ref.printArea = c.printArea; ref.page = c.page; ref.sparklines = c.sparklines;
  ref.rowLevel = c.rowLevel; ref.colLevel = c.colLevel; ref.foldedRows = c.foldedRows; ref.foldedCols = c.foldedCols;
  if (withName) ref.name = c.name;
}

/** Suite logique d'une sélection (pour la recopie) : renvoie la valeur à la position k, ou null si on recopie à l'identique. */
function seriesOf(cells: (Cell | undefined)[]): ((k: number) => Cell['v']) | null {
  const vals = cells.map((c) => (c?.f === undefined ? c?.v ?? null : null));
  if (cells.some((c) => c?.f !== undefined)) return null;
  // Nombres : progression linéaire (une seule valeur : +1 pour une date, copie pour un nombre).
  if (vals.length && vals.every((v) => typeof v === 'number')) {
    const xs = vals as number[];
    if (xs.length === 1) return isDateFormat(cells[0]?.s?.fmt) ? (k) => xs[0] + k : null;
    const step = (xs[xs.length - 1] - xs[0]) / (xs.length - 1);
    // Mois : 01/01, 01/02… si les dates sont à un mois d'écart.
    if (isDateFormat(cells[0]?.s?.fmt) && xs.length >= 2) {
      const a = serialToParts(xs[0]), b = serialToParts(xs[1]);
      const dm = (b.y - a.y) * 12 + b.m - a.m;
      if (dm !== 0 && a.d === b.d) return (k) => dateToSerial(a.y, a.m + dm * k, a.d);
    }
    return (k) => parseFloat((xs[0] + step * k).toPrecision(15));
  }
  // Texte terminé par un nombre : « Article 1 », « Article 2 »…
  if (vals.length && vals.every((v) => typeof v === 'string' && /\d+$/.test(v))) {
    const m = /^(.*?)(\d+)$/.exec(vals[0] as string)!;
    const nums = (vals as string[]).map((v) => +/(\d+)$/.exec(v)![1]);
    const step = nums.length > 1 ? (nums[nums.length - 1] - nums[0]) / (nums.length - 1) : 1;
    return (k) => m[1] + String(Math.round(nums[0] + step * k)).padStart(m[2].length, '0');
  }
  // Jours et mois, en français ou en anglais.
  for (const list of LISTS) {
    if (!vals.length || !vals.every((v) => typeof v === 'string')) break;
    const idx = (vals as string[]).map((v) => list.findIndex((x) => x.toLowerCase() === v.toLowerCase()));
    if (idx.some((i) => i < 0)) continue;
    const sample = vals[0] as string;
    const cased = (s: string) => (sample === sample.toUpperCase() ? s.toUpperCase() : sample[0] === sample[0].toUpperCase() ? s[0].toUpperCase() + s.slice(1) : s);
    const step = idx.length > 1 ? idx[1] - idx[0] : 1;
    return (k) => cased(list[(((idx[0] + step * k) % list.length) + list.length) % list.length]);
  }
  return null;
}
const LISTS = [
  ['lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi', 'dimanche'],
  ['lun.', 'mar.', 'mer.', 'jeu.', 'ven.', 'sam.', 'dim.'],
  ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'],
  ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.'],
  ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'],
  ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'],
  ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
  ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  ['Quarter 1', 'Quarter 2', 'Quarter 3', 'Quarter 4'],
  ['trimestre 1', 'trimestre 2', 'trimestre 3', 'trimestre 4'],
];

/** Recalcule les lignes masquées par le filtre automatique. */
export function applyFilter(s: Sheet): void {
  s.filtered.clear();
  const af = s.autoFilter;
  if (!af) return;
  const crits = Object.entries(af.cols).map(([c, k]) => [Number(c), k] as const);
  if (!crits.length) return;
  for (let r = af.range.r1 + 1; r <= af.range.r2; r++) {
    for (const [c, k] of crits) {
      const cell = s.get(r, c);
      const text = cell ? formatValue(cell.v, cell.s?.fmt).text : '';
      if (!matchCrit(k, cell?.v ?? null, text)) { s.filtered.add(r); break; }
    }
  }
}

export { FormulaError };

/**
 * Images « déplacées avec les cellules » : on note la cellule sous leur coin haut gauche,
 * puis on les y replace après l'insertion, la suppression ou le redimensionnement de lignes ou colonnes.
 */
function pinPictures(s: Sheet): (shift?: { axis: 'row' | 'col'; at: number; count: number }) => void {
  const locate = (x: number, size: (i: number) => number) => { let i = 0, p = 0; while (i < 1_048_575 && p + size(i) <= x) { p += size(i); i++; } return { i, off: x - p }; };
  const pins = s.images.filter((p) => p.anchor !== 'fixed').map((p) => {
    const c = locate(p.x, (i) => s.colWidth(i)), r = locate(p.y, (i) => s.rowHeight(i));
    return { id: p.id, col: c.i, dx: c.off, row: r.i, dy: r.off };
  });
  return (shift) => {
    if (!pins.length) return;
    const sum = (n: number, size: (i: number) => number) => { let t = 0; for (let i = 0; i < n; i++) t += size(i); return t; };
    const byId = new Map(pins.map((a) => {
      if (shift) {
        const k = shift.axis === 'row' ? 'row' : 'col', off = shift.axis === 'row' ? 'dy' : 'dx';
        const v = a[k];
        if (v >= shift.at) {
          // Ligne ou colonne de l'image supprimée : elle se pose au début de la zone supprimée.
          if (shift.count < 0 && v < shift.at - shift.count) { a[k] = shift.at; a[off] = 0; } else a[k] = v + shift.count;
        }
      }
      return [a.id, { x: Math.round(sum(a.col, (i) => s.colWidth(i)) + Math.min(a.dx, s.colWidth(a.col))), y: Math.round(sum(a.row, (i) => s.rowHeight(i)) + Math.min(a.dy, s.rowHeight(a.row))) }] as const;
    }));
    s.images = s.images.map((p) => { const n = byId.get(p.id); return n ? { ...p, ...n } : p; });
  };
}
