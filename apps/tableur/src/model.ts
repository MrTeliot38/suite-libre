// Modèle du classeur : feuilles, cellules, styles. Indépendant de l'affichage et des formats de fichier.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import type { PicFx } from '@suite/ui';

/** Erreur de calcul, avec son code anglais (celui des fichiers) ; l'affichage la traduit. */
export class CellError {
  constructor(readonly code: '#DIV/0!' | '#VALUE!' | '#REF!' | '#NAME?' | '#N/A' | '#NUM!' | '#NULL!' | '#CIRC!' | '#SPILL!' | '#CALC!') {}
  toString(): string { return this.code; }
}
export type Scalar = number | string | boolean | CellError | null;

export type HAlign = 'left' | 'center' | 'right';
export type VAlign = 'top' | 'middle' | 'bottom';
export type BorderStyle = 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double';
export interface Border { style: BorderStyle; color: string }

/** Mise en forme d'une cellule. Toutes les propriétés sont facultatives (absentes = valeur par défaut). */
export interface Style {
  font?: string; size?: number; bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean;
  color?: string; fill?: string;
  h?: HAlign; v?: VAlign; wrap?: boolean; indent?: number;
  /** Code de format de nombre, à la manière d'Excel (« 0,00 » s'écrit 0.00 ici). */
  fmt?: string;
  bt?: Border; br?: Border; bb?: Border; bl?: Border;
  /** Cellule modifiable quand la feuille est protégée. */
  unlocked?: boolean;
}

export interface Cell {
  /** Valeur saisie (nombre, texte, booléen) ; pour une formule, la dernière valeur calculée. */
  v: Scalar;
  /** Formule en notation anglaise, sans le signe = (ex. « SUM(A1:A3) »). */
  f?: string;
  s?: Style;
  /** Commentaire (note) attaché à la cellule. */
  n?: string;
  /** Formule matricielle (résultat étalé sur plusieurs cellules, saisie par Ctrl+Maj+Entrée dans un ancien classeur). */
  a?: boolean;
  /** Valeur étalée par la formule d'une autre cellule (sa clé) : recalculée à chaque fois, jamais saisie. */
  sp?: number;
}

export const DEFAULT_COL_W = 72;
export const DEFAULT_ROW_H = 21;
export const DEFAULT_FONT = 'Calibri';
export const DEFAULT_SIZE = 11;

export interface Merge { r1: number; c1: number; r2: number; c2: number }

// ---------- Filtres, mise en forme conditionnelle, validation, graphiques ----------
/** Critère d'un filtre automatique sur une colonne : valeurs affichées gardées (texte tel qu'affiché). */
export interface FilterCrit { values?: string[]; op?: CondOp; a?: string; b?: string }
export interface AutoFilter { range: Range; cols: Record<number, FilterCrit> }

export type CondOp = 'gt' | 'ge' | 'lt' | 'le' | 'eq' | 'ne' | 'between' | 'notBetween' | 'contains' | 'notContains' | 'begins' | 'ends';
export type CondKind = 'cell' | 'text' | 'dup' | 'unique' | 'top' | 'bottom' | 'aboveAvg' | 'belowAvg' | 'blank' | 'notBlank' | 'formula' | 'scale' | 'bar' | 'date';
/** Règle de mise en forme conditionnelle (ordre du tableau = priorité). */
export interface CondRule {
  range: Range; kind: CondKind; op?: CondOp;
  /** Valeurs de comparaison (nombre ou texte ; formule anglaise si elle commence par =). */
  a?: string; b?: string;
  /** Pour « 10 premiers » : nombre d'éléments, en pourcentage ou non. */
  n?: number; percent?: boolean;
  /** Pour « date » : période (yesterday, today, tomorrow, last7, lastWeek, thisWeek, nextWeek, lastMonth, thisMonth, nextMonth). */
  period?: string;
  style?: Style;
  /** Échelle de couleurs (2 ou 3 couleurs) ou couleur de la barre de données. */
  colors?: string[];
  stop?: boolean;
}

export type ValidKind = 'list' | 'whole' | 'decimal' | 'date' | 'length' | 'any';
export interface Validation {
  range: Range; kind: ValidKind;
  /** Liste : éléments saisis, ou plage source (formule anglaise, ex. « $E$1:$E$5 »). */
  items?: string[]; source?: string;
  op?: CondOp; a?: string; b?: string;
  /** Arrêt (refuse la saisie) ou simple avertissement. */
  strict?: boolean;
  blank?: boolean;
  prompt?: string; error?: string;
}

// ---------- Protection, plan, impression, graphiques miniatures, noms ----------
/** Ce qui reste permis sur une feuille protégée (en plus de la saisie dans les cellules déverrouillées). */
export type Permission = 'formatCells' | 'formatColumns' | 'formatRows' | 'insertRows' | 'insertColumns' | 'deleteRows' | 'deleteColumns' | 'sort' | 'autoFilter' | 'objects';
export interface Protection {
  allow: Permission[];
  /** Empreinte du mot de passe (jamais le mot de passe lui-même). */
  hash?: { alg: string; hash: string; salt?: string; spin?: number };
  /** Empreinte pour les classeurs OpenDocument. */
  odf?: string;
}
/** Réglages d'impression de la feuille. */
export interface PageLayout { landscape?: boolean; fit?: 'none' | 'width' | 'page'; lines?: boolean; /** Lignes répétées en haut de chaque page. */ titleRows?: { r1: number; r2: number } }
/** Graphique miniature dans une cellule. */
export interface Sparkline { r: number; c: number; data: string; kind: 'line' | 'column' | 'winLoss'; color?: string; markers?: boolean }
/** Nom donné à une cellule, une plage ou une formule (référence anglaise, ex. « Feuil1!$B$4 »). */
export interface DefinedName { name: string; ref: string; /** Feuille où le nom est valable (tout le classeur par défaut). */ sheet?: string }
export type TrendKind = 'linear' | 'exp' | 'log' | 'poly' | 'avg';

export type ChartKind = 'col' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter';
export interface Chart {
  id: string; kind: ChartKind;
  /** Données : référence anglaise avec la feuille (ex. « Feuil1!$A$1:$C$6 »). */
  data: string;
  byRows?: boolean;
  title?: string;
  legend?: 'right' | 'bottom' | 'top' | 'none';
  labels?: boolean;
  stacked?: boolean;
  /** Graphique combiné : séries (0, 1…) dessinées en courbe sur un histogramme, et séries sur l'axe de droite. */
  lines?: number[];
  secondary?: number[];
  /** Courbe de tendance de chaque série. */
  trends?: Record<number, TrendKind>;
  /** Position et taille en pixels de feuille (zoom 100 %), depuis le coin de A1. */
  x: number; y: number; w: number; h: number;
}

/** Image posée sur la feuille (logo, photo…). */
export interface Picture {
  id: string;
  /** Image en adresse « data: » (PNG, JPEG, GIF, WebP ou SVG). */
  src: string;
  /** Texte de remplacement (lu par les lecteurs d'écran). */
  name?: string;
  x: number; y: number; w: number; h: number;
  /** Retouches : rognage, rotation, couleurs, bordure, ombre… (l'image d'origine reste intacte). */
  fx?: PicFx | null;
  /** « move » (par défaut) : suit sa cellule quand on insère ou redimensionne des lignes ou colonnes ; « fixed » : reste en place. */
  anchor?: 'move' | 'fixed';
}

// ---------- Tableaux croisés dynamiques ----------
export type PivotFn = 'sum' | 'count' | 'average' | 'max' | 'min';
/** Champ en ligne ou en colonne (index de colonne dans la source), avec regroupement des dates. */
export interface PivotField { col: number; group?: 'year' | 'quarter' | 'month' }
export interface PivotValue { col: number; fn: PivotFn }
export interface Pivot {
  id: string;
  /** Source : référence anglaise avec la feuille, la première ligne porte les noms des champs. */
  source: string;
  rows: PivotField[]; cols: PivotField[]; values: PivotValue[];
  /** Cellule de départ du résultat (sur la feuille qui porte le tableau). */
  r: number; c: number;
  /** Zone occupée par le dernier résultat (effacée avant chaque actualisation). */
  area?: Range;
}

export class Sheet {
  name: string;
  cells = new Map<number, Cell>();
  colW = new Map<number, number>();
  rowH = new Map<number, number>();
  merges: Merge[] = [];
  /** Lignes et colonnes figées (volets). */
  frozenRows = 0;
  frozenCols = 0;
  gridlines = true;
  autoFilter?: AutoFilter;
  /** Lignes masquées par le filtre automatique. */
  filtered = new Set<number>();
  cond: CondRule[] = [];
  validations: Validation[] = [];
  charts: Chart[] = [];
  images: Picture[] = [];
  pivots: Pivot[] = [];
  /** Protection de la feuille (absente : tout est modifiable). */
  protect?: Protection;
  /** Zones à imprimer (toute la feuille si la liste est vide) et mise en page. */
  printArea: Range[] = [];
  page: PageLayout = {};
  /** Plan : niveau de groupe des lignes et des colonnes, et celles que l'on a repliées. */
  rowLevel = new Map<number, number>();
  colLevel = new Map<number, number>();
  foldedRows = new Set<number>();
  foldedCols = new Set<number>();
  sparklines: Sparkline[] = [];
  constructor(name: string) { this.name = name; }

  static key(r: number, c: number): number { return r * 16384 + c; }
  get(r: number, c: number): Cell | undefined { return this.cells.get(Sheet.key(r, c)); }
  colWidth(c: number): number { return this.foldedCols.has(c) ? 0 : this.colW.get(c) ?? DEFAULT_COL_W; }
  rowHeight(r: number): number { return this.filtered.has(r) || this.foldedRows.has(r) ? 0 : this.rowH.get(r) ?? DEFAULT_ROW_H; }
  validationAt(r: number, c: number): Validation | undefined {
    for (let i = this.validations.length - 1; i >= 0; i--) { const v = this.validations[i]; if (inRange(v.range, r, c)) return v; }
    return undefined;
  }

  /** Étendue utilisée (dernière ligne et colonne non vides), -1 si la feuille est vide. */
  used(): { rows: number; cols: number } {
    let rows = -1, cols = -1;
    for (const k of this.cells.keys()) {
      const r = Math.floor(k / 16384), c = k % 16384;
      if (r > rows) rows = r;
      if (c > cols) cols = c;
    }
    for (const m of this.merges) { rows = Math.max(rows, m.r2); cols = Math.max(cols, m.c2); }
    return { rows, cols };
  }

  mergeAt(r: number, c: number): Merge | undefined {
    return this.merges.find((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2);
  }

  clone(): Sheet {
    const s = new Sheet(this.name);
    for (const [k, c] of this.cells) s.cells.set(k, { ...c, s: c.s ? { ...c.s } : undefined });
    s.colW = new Map(this.colW);
    s.rowH = new Map(this.rowH);
    s.merges = this.merges.map((m) => ({ ...m }));
    s.frozenRows = this.frozenRows;
    s.frozenCols = this.frozenCols;
    s.gridlines = this.gridlines;
    s.autoFilter = this.autoFilter ? structuredClone(this.autoFilter) : undefined;
    s.filtered = new Set(this.filtered);
    s.cond = structuredClone(this.cond);
    s.validations = structuredClone(this.validations);
    s.charts = structuredClone(this.charts);
    s.images = this.images.map((p) => ({ ...p }));
    s.pivots = structuredClone(this.pivots);
    s.protect = this.protect ? structuredClone(this.protect) : undefined;
    s.printArea = structuredClone(this.printArea);
    s.page = structuredClone(this.page);
    s.rowLevel = new Map(this.rowLevel);
    s.colLevel = new Map(this.colLevel);
    s.foldedRows = new Set(this.foldedRows);
    s.foldedCols = new Set(this.foldedCols);
    s.sparklines = structuredClone(this.sparklines);
    return s;
  }
}

export class Workbook {
  sheets: Sheet[] = [];
  /** Noms définis (gestionnaire de noms). */
  names: DefinedName[] = [];
  /** Nom valable sur cette feuille (un nom propre à la feuille passe avant un nom du classeur). */
  name(n: string, sheet?: Sheet): DefinedName | undefined {
    const k = n.toLowerCase();
    const list = this.names.filter((x) => x.name.toLowerCase() === k);
    return list.find((x) => x.sheet !== undefined && sheet && x.sheet.toLowerCase() === sheet.name.toLowerCase()) ?? list.find((x) => x.sheet === undefined);
  }
  constructor(empty = true) { if (empty) this.sheets.push(new Sheet($L('Feuil1'))); }
  sheet(name: string): Sheet | undefined {
    const n = name.toLowerCase();
    return this.sheets.find((s) => s.name.toLowerCase() === n);
  }
  /** Nom libre pour une nouvelle feuille : Feuil2, Feuil3… */
  nextSheetName(): string {
    for (let i = this.sheets.length + 1; ; i++) if (!this.sheet($L('Feuil{0}', i))) return $L('Feuil{0}', i);
  }
}

/** Pourquoi ce nom de cellule n'est pas permis, ou null s'il convient (règles d'Excel). */
export function nameProblem(n: string): string | null {
  if (!n) return $L('Le nom ne peut pas être vide.');
  if (/\s/.test(n)) return $L('Un nom ne contient pas d’espace : utilisez _ à la place.');
  if (!/^[A-Za-z_\u00c0-\u017f][\w.\u00c0-\u017f]*$/.test(n)) return $L('Un nom commence par une lettre et ne contient que des lettres, des chiffres, _ ou un point.');
  if (/^[A-Za-z]{1,3}\d+$/.test(n) || /^(R|C|L|RC|LC|R\d+C\d+|L\d+C\d+|VRAI|FAUX|TRUE|FALSE)$/i.test(n)) return $L('Ce nom ressemble à une adresse de cellule : choisissez-en un autre.');
  return null;
}

// ---------- Adresses ----------
export function colName(c: number): string {
  let s = '';
  for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}
export function colIndex(name: string): number {
  let n = 0;
  for (const ch of name.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}
export const cellName = (r: number, c: number) => `${colName(c)}${r + 1}`;
export function parseCellName(s: string): { r: number; c: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(s.trim());
  if (!m) return null;
  return { r: parseInt(m[2], 10) - 1, c: colIndex(m[1]) };
}

/** Plage rectangulaire (bornes incluses). */
export interface Range { r1: number; c1: number; r2: number; c2: number }
export const norm = (r: Range): Range => ({
  r1: Math.min(r.r1, r.r2), c1: Math.min(r.c1, r.c2), r2: Math.max(r.r1, r.r2), c2: Math.max(r.c1, r.c2),
});
export const inRange = (g: Range, r: number, c: number) => r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2;
/** Plage après insertion (count > 0) ou suppression (count < 0) de lignes ou colonnes ; null si elle disparaît. */
export function shiftRange(g: Range, axis: 'row' | 'col', at: number, count: number): Range | null {
  const [a, b] = axis === 'row' ? [g.r1, g.r2] : [g.c1, g.c2];
  let na = a, nb = b;
  if (count > 0) { if (a >= at) na += count; if (b >= at) nb += count; }
  else {
    const end = at - count;
    na = a < at ? a : a < end ? at : a + count;
    nb = b < at ? b : b < end ? at - 1 : b + count;
    if (nb < na) return null;
  }
  return axis === 'row' ? { ...g, r1: na, r2: nb } : { ...g, c1: na, c2: nb };
}
export const rangeName = (g: Range) => {
  const n = norm(g);
  return n.r1 === n.r2 && n.c1 === n.c2 ? cellName(n.r1, n.c1) : `${cellName(n.r1, n.c1)}:${cellName(n.r2, n.c2)}`;
};

/** Égalité de styles (pour regrouper les styles identiques à l'enregistrement). */
export const styleKey = (s?: Style) => (s ? JSON.stringify(Object.keys(s).sort().map((k) => [k, s[k as keyof Style]])) : '');
export const isEmptyStyle = (s?: Style) => !s || Object.values(s).every((v) => v === undefined);
