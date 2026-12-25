// Grille du tableur : dessin sur un canevas (rapide, même avec des milliers de cellules), sélection,
// saisie dans la cellule et dans la barre de formule, poignée de recopie, souris, clavier et écran tactile.
// SPDX-License-Identifier: MPL-2.0
import { $L, dec } from '@suite/ui/i18n';
import { displayPicture, h, pictureStyle } from '@suite/ui';
import { Sheet, colName, cellName, norm, rangeName, DEFAULT_FONT, DEFAULT_SIZE, type Range, type Style, type Cell } from './model';
import { formatValue, editValue } from './numfmt';
import { ARG_SEP, toLocal, refsOf, localName, FR_NAMES, FormulaError } from './formula';
import { FUNCTION_NAMES } from './calc';
import type { SpreadDoc } from './doc';
import { FUNC_HELP } from './funchelp';
import { evalCond, type CondLook } from './cond';
import { chartData, renderChart } from './charts';
import { drawSpark, sparkValues } from './sparks';

const FONT_STACK: Record<string, string> = {
  Calibri: 'Carlito, Calibri, "Segoe UI", sans-serif', Arial: 'Arimo, Arial, Helvetica, sans-serif', 'Times New Roman': 'Tinos, "Times New Roman", serif',
  Cambria: 'Caladea, Cambria, Georgia, serif', 'Courier New': 'Cousine, "Courier New", monospace', Verdana: 'Verdana, Arimo, sans-serif',
};
export const fontStack = (f?: string) => FONT_STACK[f ?? DEFAULT_FONT] ?? `"${f}", Carlito, sans-serif`;
const REF_COLORS = ['#1a73e8', '#d93025', '#8e24aa', '#188038', '#e37400', '#0097a7'];
const coarse = () => matchMedia('(pointer: coarse)').matches;

export interface GridHooks {
  doc(): SpreadDoc;
  /** Sélection ou contenu modifié : barre de formule, ruban, barre d'état. */
  onSelect(): void;
  /** Menu contextuel (clic droit, appui long). */
  onContextMenu(x: number, y: number, area: 'cell' | 'col' | 'row' | 'chart'): void;
  /** Formule mal formée à la validation. */
  onError(message: string): void;
  /** Toucher deux fois : modifier (renvoie faux si la cellule est protégée). */
  showFormulas(): boolean;
  /** Bouton de filtre d'une colonne (en-tête du filtre automatique). */
  onFilterButton(c: number, anchor: DOMRect): void;
  /** Bouton de liste déroulante de la cellule active. */
  onListButton(r: number, c: number, anchor: DOMRect): void;
  /** Vérifie une saisie (validation des données) ; renvoie faux pour la refuser. */
  validate(r: number, c: number, text: string): Promise<boolean> | boolean;
  /** Graphique : sélection (id ou null) et demande de modification (double-clic). */
  onChartSelect(id: string | null): void;
  onChartEdit(id: string): void;
  /** Saisie dans une cellule verrouillée d'une feuille protégée. */
  onLocked(): void;
}

/** Largeur d'un niveau du plan, en pixels. */
const PLAN = 15;

/** Axe (lignes ou colonnes) : positions cumulées avec des tailles par défaut et quelques exceptions. */
class Axis {
  private keys: number[] = [];
  private extra: number[] = [];
  constructor(private def: number, private map: Map<number, number>) {
    this.keys = [...map.keys()].sort((a, b) => a - b);
    let acc = 0;
    this.extra = this.keys.map((k) => (acc += map.get(k)! - def));
  }
  size(i: number): number { return this.map.get(i) ?? this.def; }
  /** Position du début de l'élément i. */
  pos(i: number): number {
    let lo = 0, hi = this.keys.length;
    while (lo < hi) { const m = (lo + hi) >> 1; if (this.keys[m] < i) lo = m + 1; else hi = m; }
    return i * this.def + (lo ? this.extra[lo - 1] : 0);
  }
  /** Élément situé à la position p. */
  index(p: number): number {
    let lo = 0, hi = 1_048_576;
    while (lo < hi) { const m = (lo + hi + 1) >> 1; if (this.pos(m) <= p) lo = m; else hi = m - 1; }
    return lo;
  }
}

interface EditState { r: number; c: number; mode: 'enter' | 'edit'; original: string; source: 'cell' | 'bar'; point?: { start: number; end: number; anchor: { r: number; c: number } } }

export class Grid {
  readonly el: HTMLElement;
  private scroller: HTMLElement;
  private canvas: HTMLCanvasElement;
  private ctx: CanvasRenderingContext2D;
  private spacer: HTMLElement;
  private colStrip: HTMLElement;
  private rowStrip: HTMLElement;
  private corner: HTMLElement;
  private handle: HTMLElement;
  readonly editor: HTMLTextAreaElement;
  private popup: HTMLElement;
  private hint: HTMLElement;
  zoom = 1;
  private rows!: Axis;
  private cols!: Axis;
  private extentR = 200;
  private extentC = 40;
  private frame = 0;
  edit: EditState | null = null;
  /** Plage copiée (pointillés), en attente d'être collée. */
  marquee: Range | null = null;
  private dpr = 1;
  private popupItems: { name: string; fr: string; ref?: string }[] = [];
  /** Boutons du plan (+ et –, niveaux), pour les clics. */
  private planHits: { x: number; y: number; w: number; h: number; run: () => void }[] = [];
  private planRow = 0;
  private planCol = 0;
  private listBtn: HTMLButtonElement;
  private chartLayer: HTMLElement;
  /** Graphique sélectionné. */
  chartSel: string | null = null;
  private pressedAt = 0;
  private chartKey = '';
  private noteTip: HTMLElement;
  /** Cellule survolée à la souris (pour afficher son commentaire). */
  private hover: { r: number; c: number } | null = null;
  private lastTouch = false;
  private condCache: { sheet: Sheet | null; rev: number; map: Map<number, CondLook> } = { sheet: null, rev: -1, map: new Map() };
  private popupIndex = 0;

  constructor(private hooks: GridHooks, readonly formulaInput: HTMLTextAreaElement) {
    this.canvas = h('canvas', { class: 'grid-canvas' });
    this.ctx = this.canvas.getContext('2d')!;
    this.spacer = h('div', { class: 'grid-spacer' });
    this.scroller = h('div', { class: 'grid-scroll' }, this.canvas, this.spacer);
    this.colStrip = h('div', { class: 'grid-colstrip' });
    this.rowStrip = h('div', { class: 'grid-rowstrip' });
    this.corner = h('div', { class: 'grid-corner', title: $L('Tout sélectionner (Ctrl+A)') });
    this.handle = h('div', { class: 'grid-handle', 'aria-hidden': 'true' });
    this.editor = h('textarea', { class: 'grid-editor', spellcheck: 'false', autocapitalize: 'off', autocomplete: 'off', 'aria-label': $L('Contenu de la cellule') });
    this.popup = h('div', { class: 'fn-popup', role: 'listbox', hidden: true });
    this.hint = h('div', { class: 'fn-hint', hidden: true });
    this.listBtn = h('button', { class: 'grid-dd', type: 'button', tabindex: '-1', 'aria-label': $L('Ouvrir la liste'), title: $L('Choisir dans la liste (Alt+Bas)'), hidden: true });
    this.listBtn.innerHTML = '<svg viewBox="0 0 10 10" width="10" height="10" aria-hidden="true"><path d="M1.5 3.5 5 7l3.5-3.5" fill="none" stroke="currentColor" stroke-width="1.6"/></svg>';
    this.chartLayer = h('div', { class: 'grid-charts' });
    this.noteTip = h('div', { class: 'grid-note', role: 'note', hidden: true });
    this.el = h('div', { class: 'grid', tabindex: '0', role: 'grid', 'aria-label': $L('Feuille de calcul') },
      this.scroller, this.chartLayer, this.colStrip, this.rowStrip, this.corner, this.handle, this.listBtn, this.noteTip, this.editor, this.popup, this.hint);
    this.layoutAxes();
    this.bind();
    new ResizeObserver(() => this.schedule()).observe(this.scroller);
    document.fonts?.ready.then(() => this.schedule());
  }

  private get doc() { return this.hooks.doc(); }
  private get sheet(): Sheet { return this.doc.sheet; }
  private get hw() { return this.planRow * PLAN + Math.round(Math.max(34, 9 + String(this.extentR).length * 8) * Math.min(1.2, Math.max(0.8, this.zoom))); }
  private get hh() { return this.planCol * PLAN + Math.round(21 * Math.min(1.2, Math.max(0.8, this.zoom))); }

  /** À appeler quand la feuille change (tailles, figeage, feuille active). */
  layoutAxes(): void {
    // Hauteur automatique (comme Excel) : une ligne sans hauteur imposée s'agrandit pour les grands caractères.
    const heights = new Map(this.sheet.rowH);
    for (const r of this.sheet.filtered) heights.set(r, 0);
    for (const [k, cell] of this.sheet.cells) {
      const size = cell.s?.size;
      if (!size || size <= 12) continue;
      const r = Math.floor(k / 16384);
      if (this.sheet.rowH.has(r) || this.sheet.filtered.has(r)) continue;
      heights.set(r, Math.max(heights.get(r) ?? 21, Math.ceil(size * (96 / 72) * 1.25 + 5)));
    }
    for (const r of this.sheet.foldedRows) heights.set(r, 0);
    let widths = this.sheet.colW;
    if (this.sheet.foldedCols.size) { widths = new Map(widths); for (const c of this.sheet.foldedCols) widths.set(c, 0); }
    this.rows = new Axis(21, heights);
    this.cols = new Axis(72, widths);
    this.planRow = this.sheet.rowLevel.size ? Math.max(...this.sheet.rowLevel.values()) + 1 : 0;
    this.planCol = this.sheet.colLevel.size ? Math.max(...this.sheet.colLevel.values()) + 1 : 0;
    const u = this.sheet.used();
    this.extentR = Math.max(this.extentR, u.rows + 60, 200);
    this.extentC = Math.max(this.extentC, u.cols + 15, 30);
    this.sizeSpacer();
  }
  private sizeSpacer(): void {
    this.spacer.style.width = `${this.hw + this.cols.pos(this.extentC) * this.zoom}px`;
    this.spacer.style.height = `${this.hh + this.rows.pos(this.extentR) * this.zoom}px`;
  }
  setZoom(z: number): void {
    const r = this.topLeft();
    this.zoom = Math.min(4, Math.max(0.25, Math.round(z * 100) / 100));
    this.sizeSpacer();
    this.scrollToCell(r.r, r.c, true);
    this.schedule();
  }
  /** Première cellule visible (partie défilante). */
  private topLeft(): { r: number; c: number } {
    const s = this.sheet;
    return {
      r: this.rows.index(this.rows.pos(s.frozenRows) + this.scroller.scrollTop / this.zoom),
      c: this.cols.index(this.cols.pos(s.frozenCols) + this.scroller.scrollLeft / this.zoom),
    };
  }

  schedule(): void {
    if (this.frame) return;
    this.frame = requestAnimationFrame(() => { this.frame = 0; this.draw(); });
  }
  refresh(): void { this.layoutAxes(); this.schedule(); this.placeEditor(); }

  // ---------- Coordonnées ----------
  private viewW() { return this.scroller.clientWidth; }
  private viewH() { return this.scroller.clientHeight; }
  /** Abscisse à l'écran du début de la colonne c (dans la grille). */
  x(c: number): number {
    const s = this.sheet, z = this.zoom;
    if (c < s.frozenCols) return this.hw + this.cols.pos(c) * z;
    return this.hw + this.cols.pos(c) * z - this.scroller.scrollLeft;
  }
  y(r: number): number {
    const s = this.sheet, z = this.zoom;
    if (r < s.frozenRows) return this.hh + this.rows.pos(r) * z;
    return this.hh + this.rows.pos(r) * z - this.scroller.scrollTop;
  }
  private frozenW() { return this.cols.pos(this.sheet.frozenCols) * this.zoom; }
  private frozenH() { return this.rows.pos(this.sheet.frozenRows) * this.zoom; }
  /** Cellule sous un point de la grille (coordonnées relatives à la grille). */
  hit(px: number, py: number): { r: number; c: number } {
    const s = this.sheet, z = this.zoom;
    const gx = px - this.hw, gy = py - this.hh;
    const c = gx < this.frozenW() ? this.cols.index(gx / z) : this.cols.index((gx + this.scroller.scrollLeft) / z);
    const r = gy < this.frozenH() ? this.rows.index(gy / z) : this.rows.index((gy + this.scroller.scrollTop) / z);
    return { r: Math.max(0, Math.min(r, 1_048_575)), c: Math.max(0, Math.min(c, 16_383)) };
    void s;
  }
  /** Rectangle à l'écran d'une cellule (fusion comprise). */
  cellRect(r: number, c: number): { x: number; y: number; w: number; h: number } {
    const m = this.sheet.mergeAt(r, c);
    const r1 = m?.r1 ?? r, c1 = m?.c1 ?? c, r2 = m?.r2 ?? r, c2 = m?.c2 ?? c;
    const x = this.x(c1), y = this.y(r1);
    return { x, y, w: (this.cols.pos(c2 + 1) - this.cols.pos(c1)) * this.zoom, h: (this.rows.pos(r2 + 1) - this.rows.pos(r1)) * this.zoom };
  }

  /** Fait défiler pour rendre la cellule visible. */
  scrollToCell(r: number, c: number, top = false): void {
    const s = this.sheet, z = this.zoom;
    const sc = this.scroller;
    if (r >= s.frozenRows) {
      const y0 = (this.rows.pos(r) - this.rows.pos(s.frozenRows)) * z, y1 = (this.rows.pos(r + 1) - this.rows.pos(s.frozenRows)) * z;
      const avail = this.viewH() - this.hh - this.frozenH();
      if (top || y0 < sc.scrollTop) sc.scrollTop = y0;
      else if (y1 > sc.scrollTop + avail) sc.scrollTop = y1 - avail;
    }
    if (c >= s.frozenCols) {
      const x0 = (this.cols.pos(c) - this.cols.pos(s.frozenCols)) * z, x1 = (this.cols.pos(c + 1) - this.cols.pos(s.frozenCols)) * z;
      const avail = this.viewW() - this.hw - this.frozenW();
      if (top || x0 < sc.scrollLeft) sc.scrollLeft = x0;
      else if (x1 > sc.scrollLeft + avail) sc.scrollLeft = x1 - avail;
    }
    this.grow(r, c);
  }
  private grow(r = 0, c = 0): void {
    let changed = false;
    const sc = this.scroller;
    if (r + 50 > this.extentR || sc.scrollTop + sc.clientHeight > sc.scrollHeight - 300) { this.extentR = Math.min(1_048_576, Math.max(this.extentR + 200, r + 100)); changed = true; }
    if (c + 10 > this.extentC || sc.scrollLeft + sc.clientWidth > sc.scrollWidth - 300) { this.extentC = Math.min(16_384, Math.max(this.extentC + 20, c + 20)); changed = true; }
    if (changed) this.sizeSpacer();
  }

  // ---------- Dessin ----------
  private draw(): void {
    const W = this.viewW(), H = this.viewH();
    const dpr = (this.dpr = window.devicePixelRatio || 1);
    if (this.canvas.width !== Math.round(W * dpr) || this.canvas.height !== Math.round(H * dpr)) {
      this.canvas.width = Math.round(W * dpr);
      this.canvas.height = Math.round(H * dpr);
      this.canvas.style.width = `${W}px`;
      this.canvas.style.height = `${H}px`;
    }
    const g = this.ctx;
    g.setTransform(dpr, 0, 0, dpr, 0, 0);
    g.fillStyle = '#ffffff';
    g.fillRect(0, 0, W, H);
    const s = this.sheet, z = this.zoom, hw = this.hw, hh = this.hh;
    const fw = this.frozenW(), fh = this.frozenH();
    // Lignes et colonnes visibles : partie figée, puis partie défilante.
    const visible = (axis: Axis, frozen: number, scroll: number, span: number, fsize: number): number[] => {
      const out: number[] = [];
      for (let i = 0; i < frozen; i++) out.push(i);
      const start = axis.index(axis.pos(frozen) + scroll / z);
      const end = axis.index(axis.pos(frozen) + (scroll + span - fsize) / z);
      for (let i = Math.max(frozen, start); i <= end + 1; i++) out.push(i);
      return out;
    };
    const rowsV = visible(this.rows, s.frozenRows, this.scroller.scrollTop, H - hh, fh);
    const colsV = visible(this.cols, s.frozenCols, this.scroller.scrollLeft, W - hw, fw);
    // Quatre zones : coin figé, lignes figées, colonnes figées, partie principale.
    const frR = rowsV.filter((r) => r < s.frozenRows), mainR = rowsV.filter((r) => r >= s.frozenRows);
    const frC = colsV.filter((c) => c < s.frozenCols), mainC = colsV.filter((c) => c >= s.frozenCols);
    const zones: [number[], number[], number, number, number, number][] = [
      [mainR, mainC, hw + fw, hh + fh, W, H],
      [frR, mainC, hw + fw, hh, W, hh + fh],
      [mainR, frC, hw, hh + fh, hw + fw, H],
      [frR, frC, hw, hh, hw + fw, hh + fh],
    ];
    for (const [rs, cs, x0, y0, x1, y1] of zones) {
      if (!rs.length || !cs.length || x1 <= x0 || y1 <= y0) continue;
      g.save();
      g.beginPath();
      g.rect(x0, y0, x1 - x0, y1 - y0);
      g.clip();
      this.drawCells(rs, cs, x1);
      this.drawSelection();
      g.restore();
    }
    // Séparation des volets figés.
    g.strokeStyle = '#9aa0a6';
    g.lineWidth = 1.5;
    if (s.frozenRows) { g.beginPath(); g.moveTo(0, hh + fh); g.lineTo(W, hh + fh); g.stroke(); }
    if (s.frozenCols) { g.beginPath(); g.moveTo(hw + fw, 0); g.lineTo(hw + fw, H); g.stroke(); }
    this.drawHeaders(rowsV, colsV, W, H);
    this.placeHandle();
    this.placeListButton();
    this.placeCharts(W, H);
    this.placeNote();
    this.placeStrips(W, H);
  }

  private font(st: Style | undefined): string {
    const size = (st?.size ?? DEFAULT_SIZE) * (96 / 72) * this.zoom;
    return `${st?.italic ? 'italic ' : ''}${st?.bold ? 'bold ' : ''}${size.toFixed(2)}px ${fontStack(st?.font)}`;
  }

  /** Aspect conditionnel des cellules (recalculé seulement après une modification). */
  private looks(): Map<number, CondLook> {
    const c = this.condCache;
    if (c.sheet !== this.sheet || c.rev !== this.doc.rev) this.condCache = { sheet: this.sheet, rev: this.doc.rev, map: evalCond(this.sheet, this.doc.engine) };
    return this.condCache.map;
  }
  /** Cellule telle qu'affichée : son style complété par la mise en forme conditionnelle. */
  private shown(cell: Cell, look?: CondLook): Cell {
    return look?.style ? { ...cell, s: { ...cell.s, ...look.style } } : cell;
  }

  private drawCells(rowsV: number[], colsV: number[], clipRight: number): void {
    const g = this.ctx, s = this.sheet, z = this.zoom;
    const looks = this.looks();
    const xs = new Map<number, number>(), ws = new Map<number, number>();
    for (const c of colsV) { xs.set(c, this.x(c)); ws.set(c, this.cols.size(c) * z); }
    const ys = new Map<number, number>(), hs = new Map<number, number>();
    for (const r of rowsV) { ys.set(r, this.y(r)); hs.set(r, this.rows.size(r) * z); }
    const c0 = colsV[0], c1 = colsV[colsV.length - 1], r0 = rowsV[0], r1 = rowsV[rowsV.length - 1];
    const merges = s.merges.filter((m) => m.r2 >= r0 && m.r1 <= r1 && m.c2 >= c0 && m.c1 <= c1);
    const covered = (r: number, c: number) => merges.some((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2);
    // 1. Quadrillage.
    if (s.gridlines) {
      g.strokeStyle = '#e1e3e6';
      g.lineWidth = 1;
      g.beginPath();
      for (const c of colsV) { const x = Math.round(xs.get(c)! + ws.get(c)!) - 0.5; g.moveTo(x, ys.get(r0)!); g.lineTo(x, ys.get(r1)! + hs.get(r1)!); }
      for (const r of rowsV) { const y = Math.round(ys.get(r)! + hs.get(r)!) - 0.5; g.moveTo(xs.get(c0)!, y); g.lineTo(xs.get(c1)! + ws.get(c1)!, y); }
      g.stroke();
    }
    // 2. Fonds de cellules.
    for (const r of rowsV) for (const c of colsV) {
      const cell = s.get(r, c);
      const look = looks.get(Sheet.key(r, c));
      const fill = look?.style?.fill ?? cell?.s?.fill;
      if (covered(r, c)) continue;
      if (fill) { g.fillStyle = fill; g.fillRect(xs.get(c)!, ys.get(r)!, ws.get(c)!, hs.get(r)!); }
      // Barre de données.
      if (look?.bar && hs.get(r)! > 4) {
        const x = xs.get(c)! + 2, y = ys.get(r)! + 2, w = (ws.get(c)! - 4) * look.bar.ratio, hh = hs.get(r)! - 5;
        const grad = g.createLinearGradient(x, 0, x + Math.max(1, w), 0);
        grad.addColorStop(0, look.bar.color); grad.addColorStop(1, look.bar.color + '30');
        g.fillStyle = grad; g.fillRect(x, y, w, hh);
        g.strokeStyle = look.bar.color; g.lineWidth = 1; g.strokeRect(x + 0.5, y + 0.5, Math.max(0, w - 1), hh - 1);
      }
    }
    for (const m of merges) {
      const rc = this.cellRect(m.r1, m.c1);
      g.fillStyle = s.get(m.r1, m.c1)?.s?.fill ?? '#ffffff';
      g.fillRect(rc.x, rc.y, rc.w - 1, rc.h - 1);
    }
    // Graphiques sparkline, derrière le texte.
    for (const sp of s.sparklines) {
      const rc = this.cellRect(sp.r, sp.c);
      if (rc.w > 4 && rc.h > 4 && rc.x + rc.w > this.hw && rc.y + rc.h > this.hh && rc.x < this.viewW() && rc.y < this.viewH()) drawSpark(g, sp, sparkValues(sp, s, this.doc.engine), rc.x, rc.y, rc.w, rc.h);
    }
    // 3. Textes.
    const showF = this.hooks.showFormulas();
    for (const r of rowsV) {
      for (const c of colsV) {
        if (this.edit && this.edit.r === r && this.edit.c === c) continue;
        const cell = s.get(r, c);
        if (!cell || (cell.v === null && cell.f === undefined)) continue;
        const m = merges.find((mm) => r >= mm.r1 && r <= mm.r2 && c >= mm.c1 && c <= mm.c2);
        if (m && (m.r1 !== r || m.c1 !== c)) continue;
        const rect = m ? this.cellRect(r, c) : { x: xs.get(c)!, y: ys.get(r)!, w: ws.get(c)!, h: hs.get(r)! };
        if (rect.h < 2) continue;
        this.drawText(this.shown(cell, looks.get(Sheet.key(r, c))), r, c, rect, showF, !!m, clipRight);
      }
    }
    // Fusions dont la première cellule est hors de l'écran (déjà dessinées si visibles).
    for (const m of merges) {
      if (rowsV.includes(m.r1) && colsV.includes(m.c1)) continue;
      const cell = s.get(m.r1, m.c1);
      if (cell) this.drawText(cell, m.r1, m.c1, this.cellRect(m.r1, m.c1), showF, true, clipRight);
    }
    // 4. Bordures.
    for (const r of rowsV) for (const c of colsV) {
      const st0 = s.get(r, c)?.s, lk = looks.get(Sheet.key(r, c))?.style;
      const st = lk ? { ...st0, ...lk } : st0;
      if (!st || !(st.bt || st.bb || st.bl || st.br)) continue;
      const x = xs.get(c)!, y = ys.get(r)!, w = ws.get(c)!, hgt = hs.get(r)!;
      const line = (b: NonNullable<Style['bt']>, x1: number, y1: number, x2: number, y2: number) => {
        g.strokeStyle = b.color || '#000';
        g.lineWidth = b.style === 'thick' ? 3 : b.style === 'medium' ? 2 : 1;
        g.setLineDash(b.style === 'dashed' ? [4, 2] : b.style === 'dotted' ? [1, 2] : []);
        g.beginPath();
        const o = g.lineWidth % 2 ? 0.5 : 0;
        if (y1 === y2) { g.moveTo(x1, Math.round(y1) - o); g.lineTo(x2, Math.round(y2) - o); }
        else { g.moveTo(Math.round(x1) - o, y1); g.lineTo(Math.round(x2) - o, y2); }
        g.stroke();
        if (b.style === 'double') { g.beginPath(); if (y1 === y2) { g.moveTo(x1, Math.round(y1) - 2.5); g.lineTo(x2, Math.round(y1) - 2.5); } else { g.moveTo(Math.round(x1) - 2.5, y1); g.lineTo(Math.round(x1) - 2.5, y2); } g.stroke(); }
      };
      if (st.bt) line(st.bt, x, y + (r === 0 ? 1 : 0), x + w, y + (r === 0 ? 1 : 0));
      if (st.bb) line(st.bb, x, y + hgt, x + w, y + hgt);
      if (st.bl) line(st.bl, x + (c === 0 ? 1 : 0), y, x + (c === 0 ? 1 : 0), y + hgt);
      if (st.br) line(st.br, x + w, y, x + w, y + hgt);
    }
    g.setLineDash([]);
    // Commentaires : petit triangle rouge dans le coin supérieur droit.
    g.fillStyle = '#d93025';
    for (const r of rowsV) for (const c of colsV) {
      if (s.get(r, c)?.n === undefined) continue;
      const m = s.mergeAt(r, c);
      const rc = m ? this.cellRect(r, c) : { x: xs.get(c)!, y: ys.get(r)!, w: ws.get(c)!, h: hs.get(r)! };
      if (rc.h < 4) continue;
      const t = Math.max(5, 6 * z), x = rc.x + rc.w - 1, y = rc.y;
      g.beginPath(); g.moveTo(x - t, y); g.lineTo(x, y); g.lineTo(x, y + t); g.closePath(); g.fill();
    }
    // 5. Boutons du filtre automatique.
    const af = s.autoFilter;
    if (af && rowsV.includes(af.range.r1)) {
      for (let c = af.range.c1; c <= af.range.c2; c++) {
        if (!colsV.includes(c)) continue;
        const b = this.filterButtonRect(c);
        const on = af.cols[c] !== undefined;
        g.fillStyle = on ? '#e6f4ef' : '#f8f9fa';
        g.fillRect(b.x, b.y, b.w, b.h);
        g.strokeStyle = on ? '#0F9D7A' : '#a7adb5'; g.lineWidth = 1;
        g.strokeRect(b.x + 0.5, b.y + 0.5, b.w - 1, b.h - 1);
        g.fillStyle = on ? '#0F9D7A' : '#4b5563';
        const cx = b.x + b.w / 2, cy = b.y + b.h / 2;
        g.beginPath();
        if (on) { // entonnoir
          g.moveTo(cx - 4.5 * z, cy - 4 * z); g.lineTo(cx + 4.5 * z, cy - 4 * z); g.lineTo(cx + 1 * z, cy); g.lineTo(cx + 1 * z, cy + 4.5 * z); g.lineTo(cx - 1 * z, cy + 3.5 * z); g.lineTo(cx - 1 * z, cy);
        } else { g.moveTo(cx - 4 * z, cy - 2 * z); g.lineTo(cx + 4 * z, cy - 2 * z); g.lineTo(cx, cy + 2.5 * z); }
        g.closePath(); g.fill();
      }
    }
  }
  /** Commentaire de la cellule survolée (souris) ou active (écran tactile), dans une bulle à droite. */
  private placeNote(): void {
    const s = this.sheet, d = this.doc;
    const at = this.edit || this.chartSel ? null : this.hover ?? (this.lastTouch ? { r: d.sel.r, c: d.sel.c } : null);
    const m = at ? s.mergeAt(at.r, at.c) : undefined;
    const r = m ? m.r1 : at?.r ?? 0, c = m ? m.c1 : at?.c ?? 0;
    const text = at ? s.get(r, c)?.n : undefined;
    if (!text) { this.noteTip.hidden = true; return; }
    const b = this.cellRect(r, c);
    if (b.x + b.w < this.hw || b.y + b.h < this.hh || b.x > this.viewW() || b.y > this.viewH()) { this.noteTip.hidden = true; return; }
    if (this.noteTip.textContent !== text) this.noteTip.textContent = text;
    this.noteTip.hidden = false;
    const tw = this.noteTip.offsetWidth, th = this.noteTip.offsetHeight;
    let x = b.x + b.w + 8, y = b.y;
    if (x + tw > this.viewW()) x = Math.max(this.hw, b.x - tw - 8);
    if (y + th > this.viewH()) y = Math.max(this.hh, this.viewH() - th - 4);
    Object.assign(this.noteTip.style, { left: `${x}px`, top: `${y}px` });
  }

  /** Bouton ▾ du filtre, à droite de la cellule d'en-tête. */
  filterButtonRect(c: number): { x: number; y: number; w: number; h: number } {
    const af = this.sheet.autoFilter!;
    const rc = this.cellRect(af.range.r1, c);
    const size = Math.min(rc.h - 3, 17 * this.zoom);
    return { x: rc.x + rc.w - size - 2, y: rc.y + rc.h - size - 2, w: size, h: size };
  }
  private filterHit(px: number, py: number): number | null {
    const af = this.sheet.autoFilter;
    if (!af) return null;
    const cell = this.hit(px, py);
    if (cell.r !== af.range.r1 || cell.c < af.range.c1 || cell.c > af.range.c2) return null;
    const b = this.filterButtonRect(cell.c);
    const pad = coarse() ? 6 : 1;
    return px >= b.x - pad && px <= b.x + b.w + pad && py >= b.y - pad && py <= b.y + b.h + pad ? cell.c : null;
  }

  /** Bouton de liste déroulante à droite de la cellule active (validation « liste »). */
  private placeListButton(): void {
    const d = this.doc;
    const v = this.edit ? undefined : this.sheet.validationAt(d.sel.r, d.sel.c);
    const show = !!v && v.kind === 'list';
    let visible = false;
    if (show) {
      const b = this.cellRect(d.sel.r, d.sel.c);
      const size = Math.max(18, Math.min(26, b.h));
      const x = b.x + b.w + 1, y = b.y + b.h - size;
      visible = x > this.hw && y >= this.hh - 2 && x < this.viewW() && y < this.viewH();
      Object.assign(this.listBtn.style, { left: `${x}px`, top: `${y}px`, width: `${size}px`, height: `${size}px` });
    }
    this.listBtn.hidden = !visible;
  }

  // ---------- Graphiques ----------
  /** Recrée les graphiques si les données ont changé, puis les place selon le défilement et le zoom. */
  private placeCharts(W: number, H: number): void {
    const s = this.sheet, z = this.zoom, layer = this.chartLayer;
    Object.assign(layer.style, { left: `${this.hw}px`, top: `${this.hh}px`, width: `${W - this.hw}px`, height: `${H - this.hh}px` });
    const key = `${this.doc.rev}|${s.name}|${s.charts.map((c) => c.id).join(',')}|${s.images.map((c) => c.id).join(',')}|${this.chartSel}`;
    if (key !== this.chartKey) {
      this.chartKey = key;
      const handles = (box: HTMLElement, id: string) => { if (id === this.chartSel) for (const k of ['nw', 'ne', 'sw', 'se']) box.append(h('div', { class: `grid-chart-h ${k}`, 'data-h': k })); };
      layer.replaceChildren(...s.images.map((p) => {
        const img = h('img', { src: p.src, alt: p.name ?? '', draggable: 'false' }) as HTMLImageElement;
        const box = h('div', { class: `grid-chart grid-pic${p.id === this.chartSel ? ' on' : ''}`, 'data-id': p.id, role: 'img', 'aria-label': p.name || 'Image' }, img);
        // Retouches (rognage, rotation, couleurs…) calculées à part, puis bordure, coins et ombre en CSS.
        if (p.fx) void displayPicture(p.src, p.fx).then((r) => { img.src = r.url; Object.assign(img.style, pictureStyle(p.fx, p.w, p.h)); });
        handles(box, p.id);
        return box;
      }), ...s.charts.map((ch) => {
        const box = h('div', { class: `grid-chart${ch.id === this.chartSel ? ' on' : ''}`, 'data-id': ch.id, role: 'img', 'aria-label': ch.title || $L('Graphique') });
        box.innerHTML = renderChart(ch, chartData(ch, s, this.doc.engine));
        const svg = box.firstElementChild as SVGElement;
        svg.setAttribute('width', '100%'); svg.setAttribute('height', '100%');
        svg.setAttribute('preserveAspectRatio', 'none');
        if (ch.id === this.chartSel) for (const k of ['nw', 'ne', 'sw', 'se']) box.append(h('div', { class: `grid-chart-h ${k}`, 'data-h': k }));
        return box;
      }));
    }
    const sx = this.scroller.scrollLeft, sy = this.scroller.scrollTop;
    for (const box of layer.children as HTMLCollectionOf<HTMLElement>) {
      const ch = s.charts.find((c) => c.id === box.dataset.id) ?? s.images.find((c) => c.id === box.dataset.id);
      if (!ch) continue;
      Object.assign(box.style, { left: `${ch.x * z - sx}px`, top: `${ch.y * z - sy}px`, width: `${ch.w * z}px`, height: `${ch.h * z}px` });
    }
  }
  /** Sélectionne un graphique (ou aucun). */
  selectChart(id: string | null): void {
    if (this.chartSel === id) return;
    this.chartSel = id;
    this.hooks.onChartSelect(id);
    this.schedule();
  }
  private chartDown(e: PointerEvent): void {
    const box = (e.target as HTMLElement).closest<HTMLElement>('.grid-chart');
    if (!box) return;
    e.preventDefault();
    e.stopPropagation();
    if (this.edit && !this.commitEdit()) return;
    const id = box.dataset.id!;
    this.selectChart(id);
    this.el.focus({ preventScroll: true });
    const pic = this.sheet.images.find((c) => c.id === id);
    const ch = pic ?? this.sheet.charts.find((c) => c.id === id)!;
    const handle = (e.target as HTMLElement).dataset.h;
    // Image : taille minimale réduite, proportions gardées par les poignées d'angle (sauf Maj).
    const minW = pic ? 16 : 120, minH = pic ? 16 : 90, ratio = ch.w / ch.h;
    const x0 = e.clientX, y0 = e.clientY, start = { x: ch.x, y: ch.y, w: ch.w, h: ch.h };
    const z = this.zoom;
    let moved = false;
    const target = e.target as HTMLElement;
    try { target.setPointerCapture(e.pointerId); } catch { /* pointeur déjà relâché */ }
    // Appui long au doigt : menu de l'image ou du graphique (comme le clic droit).
    let pressed = false;
    const press = e.pointerType === 'mouse' ? 0 : window.setTimeout(() => {
      if (moved) return;
      pressed = true;
      this.pressedAt = Date.now();
      try { target.releasePointerCapture(e.pointerId); } catch { /* déjà relâché */ }
      this.hooks.onContextMenu(x0, y0, 'chart');
    }, 520);
    const el = this.chartLayer.querySelector<HTMLElement>(`[data-id="${id}"]`)!;
    const sx = this.scroller.scrollLeft, sy = this.scroller.scrollTop;
    let next = { ...start };
    const move = (ev: PointerEvent) => {
      const dx = (ev.clientX - x0) / z, dy = (ev.clientY - y0) / z;
      if (pressed || (!moved && Math.hypot(dx, dy) < (e.pointerType === 'mouse' ? 3 : 8))) return;
      moved = true;
      clearTimeout(press);
      next = { ...start };
      if (!handle) { next.x = Math.max(0, start.x + dx); next.y = Math.max(0, start.y + dy); }
      else if (pic && !ev.shiftKey) {
        // Proportions gardées : la largeur suit le déplacement horizontal.
        const w = Math.max(minW, start.w + (handle.includes('e') ? dx : -dx));
        const hh = w / ratio;
        next.w = w; next.h = hh;
        if (handle.includes('w')) next.x = Math.max(0, start.x + start.w - w);
        if (handle.includes('n')) next.y = Math.max(0, start.y + start.h - hh);
      } else {
        if (handle.includes('e')) next.w = Math.max(minW, start.w + dx);
        if (handle.includes('s')) next.h = Math.max(minH, start.h + dy);
        if (handle.includes('w')) { const w = Math.max(minW, start.w - dx); next.x = Math.max(0, start.x + start.w - w); next.w = w; }
        if (handle.includes('n')) { const hh = Math.max(minH, start.h - dy); next.y = Math.max(0, start.y + start.h - hh); next.h = hh; }
      }
      Object.assign(el.style, { left: `${next.x * z - sx}px`, top: `${next.y * z - sy}px`, width: `${next.w * z}px`, height: `${next.h * z}px` });
    };
    const up = () => {
      clearTimeout(press);
      target.removeEventListener('pointermove', move);
      target.removeEventListener('pointerup', up);
      target.removeEventListener('pointercancel', up);
      const what = pic ? $L('l’image') : $L('le graphique');
      if (moved) this.doc.updateChart(id, { x: Math.round(next.x), y: Math.round(next.y), w: Math.round(next.w), h: Math.round(next.h) }, handle ? $L('Redimensionner {0}', what) : $L('Déplacer {0}', what));
    };
    target.addEventListener('pointermove', move);
    target.addEventListener('pointerup', up);
    target.addEventListener('pointercancel', up);
  }

  private drawText(cell: Cell, r: number, c: number, rect: { x: number; y: number; w: number; h: number }, showF: boolean, merged: boolean, clipRight: number): void {
    const g = this.ctx, s = this.sheet, z = this.zoom, st = cell.s;
    let text: string, color: string | undefined, numeric: boolean;
    if (showF && cell.f !== undefined) { text = '=' + toLocal(cell.f); color = undefined; numeric = false; }
    else { const f = formatValue(cell.v, st?.fmt); text = f.text; color = f.color; numeric = f.numeric; }
    if (!text) return;
    g.font = this.font(st);
    const pad = 3 * z;
    const isErr = typeof cell.v === 'object' && cell.v !== null;
    const align = st?.h ?? (numeric ? 'right' : typeof cell.v === 'boolean' || isErr ? 'center' : 'left');
    const indent = (st?.indent ?? 0) * 9 * z;
    let lines = [text];
    const avail = rect.w - 2 * pad - indent;
    if (st?.wrap) lines = wrapText(g, text, Math.max(10, avail));
    else if (text.includes('\n')) lines = text.split('\n');
    let width = Math.max(...lines.map((l) => g.measureText(l).width));
    // Nombre trop large : #### comme dans Excel.
    if (numeric && !st?.wrap && width > rect.w - 2 * pad) {
      const hashW = g.measureText('#').width;
      lines = ['#'.repeat(Math.max(1, Math.floor((rect.w - 2 * pad) / hashW)))];
      width = g.measureText(lines[0]).width;
    }
    // Débordement d'un texte sur les cellules vides voisines.
    let left = rect.x, right = rect.x + rect.w;
    if (!st?.wrap && !merged && !numeric && width > avail) {
      const empty = (cc: number) => { const n = s.get(r, cc); return !n || (n.v === null && n.f === undefined) || n.v === ''; };
      if (align !== 'right') for (let cc = c + 1; right - rect.x - 2 * pad < width && cc < c + 60 && empty(cc) && !s.mergeAt(r, cc); cc++) right += this.cols.size(cc) * z;
      if (align !== 'left') for (let cc = c - 1; cc >= 0 && right - left - 2 * pad < width && empty(cc) && !s.mergeAt(r, cc); cc--) left -= this.cols.size(cc) * z;
      right = Math.min(right, clipRight);
    }
    g.save();
    g.beginPath();
    g.rect(left + 1, rect.y + 1, right - left - 2, rect.h - 2);
    g.clip();
    g.fillStyle = color ?? st?.color ?? '#000000';
    g.textBaseline = 'alphabetic';
    const size = (st?.size ?? DEFAULT_SIZE) * (96 / 72) * z;
    const lineH = size * 1.22;
    const blockH = lines.length * lineH;
    const v = st?.v ?? 'bottom';
    let top = v === 'top' ? rect.y + 2 * z : v === 'middle' ? rect.y + (rect.h - blockH) / 2 : rect.y + rect.h - blockH - 2 * z;
    for (const line of lines) {
      const lw = g.measureText(line).width;
      const x = align === 'right' ? rect.x + rect.w - pad - lw - indent
        : align === 'center' ? (merged || st?.wrap ? rect.x + (rect.w - lw) / 2 : left + (right - left - lw) / 2) : rect.x + pad + indent;
      const base = top + lineH * 0.8;
      g.fillText(line, x, base);
      if (st?.underline) g.fillRect(x, base + 1.5 * z, lw, Math.max(1, z));
      if (st?.strike) g.fillRect(x, base - size * 0.3, lw, Math.max(1, z));
      top += lineH;
    }
    g.restore();
  }

  private drawSelection(): void {
    const g = this.ctx, d = this.doc;
    const accent = getComputedStyle(this.el).getPropertyValue('--accent').trim() || '#0F9D7A';
    // Références de la formule en cours de saisie, en couleurs.
    if (this.edit) {
      const text = this.editText();
      if (text.startsWith('=')) {
        refsOf(text.slice(1)).forEach((ref, i) => {
          if (ref.sheet && ref.sheet.toLowerCase() !== this.sheet.name.toLowerCase()) return;
          const a = this.cellRect(Math.min(ref.r1, ref.r2), Math.min(ref.c1, ref.c2));
          const b = this.cellRect(Math.max(ref.r1, ref.r2), Math.max(ref.c1, ref.c2));
          const col = REF_COLORS[i % REF_COLORS.length];
          g.fillStyle = col + '1f';
          g.fillRect(a.x, a.y, b.x + b.w - a.x, b.y + b.h - a.y);
          g.strokeStyle = col;
          g.lineWidth = 2;
          g.strokeRect(a.x + 1, a.y + 1, b.x + b.w - a.x - 2, b.y + b.h - a.y - 2);
        });
      }
    }
    // Zone remplie par la formule de la cellule active : contour bleu fin.
    const from = this.sheet.get(d.sel.r, d.sel.c)?.sp ?? Sheet.key(d.sel.r, d.sel.c);
    const spill = d.engine.spillOf(this.sheet, Math.floor(from / 16384), from % 16384);
    if (spill) {
      const p = this.cellRect(spill.r1, spill.c1), q = this.cellRect(spill.r2, spill.c2);
      g.strokeStyle = '#1a73e8'; g.lineWidth = 1;
      g.strokeRect(p.x + 0.5, p.y + 0.5, q.x + q.w - p.x - 1, q.y + q.h - p.y - 1);
    }
    const sel = norm(d.sel.range);
    const a = this.cellRect(sel.r1, sel.c1), b = this.cellRect(sel.r2, sel.c2);
    const x = a.x, y = a.y, w = b.x + b.w - a.x, hgt = b.y + b.h - a.y;
    if (sel.r1 !== sel.r2 || sel.c1 !== sel.c2) {
      // Teinte sur la sélection, sauf la cellule active (qui reste blanche, comme dans Excel).
      const act = this.cellRect(d.sel.r, d.sel.c);
      g.fillStyle = accent + '24';
      g.beginPath();
      g.rect(x, y, w, hgt);
      g.rect(act.x, act.y, act.w, act.h);
      g.fill('evenodd');
    }
    g.strokeStyle = accent;
    g.lineWidth = 2;
    g.strokeRect(x, y, w - 1, hgt - 1);
    if (!this.edit && !coarse()) {
      g.fillStyle = accent;
      g.fillRect(x + w - 4, y + hgt - 4, 7, 7);
      g.strokeStyle = '#ffffff';
      g.lineWidth = 1;
      g.strokeRect(x + w - 4.5, y + hgt - 4.5, 8, 8);
    }
    if (this.marquee) {
      const m = norm(this.marquee);
      const p = this.cellRect(m.r1, m.c1), q = this.cellRect(m.r2, m.c2);
      g.strokeStyle = accent;
      g.lineWidth = 2;
      g.setLineDash([5, 3]);
      g.strokeRect(p.x + 1, p.y + 1, q.x + q.w - p.x - 2, q.y + q.h - p.y - 2);
      g.setLineDash([]);
    }
  }

  private drawHeaders(rowsV: number[], colsV: number[], W: number, H: number): void {
    const g = this.ctx, s = this.sheet, z = this.zoom, hw = this.hw, hh = this.hh;
    const sel = norm(this.doc.sel.range);
    const accent = getComputedStyle(this.el).getPropertyValue('--accent').trim() || '#0F9D7A';
    const px = this.planRow * PLAN, py = this.planCol * PLAN;
    const fullCols = sel.r1 === 0 && sel.r2 >= 1_048_575, fullRows = sel.c1 === 0 && sel.c2 >= 16_383;
    g.font = `${Math.max(9, 11 * Math.min(1.2, z))}px ${fontStack('Calibri')}`;
    g.textBaseline = 'middle';
    g.textAlign = 'center';
    // En-têtes de colonnes.
    g.save();
    g.beginPath(); g.rect(hw, 0, W - hw, hh); g.clip();
    g.fillStyle = '#f3f4f6'; g.fillRect(hw, 0, W - hw, hh);
    for (const c of colsV) {
      const x = this.x(c), w = this.cols.size(c) * z;
      if (c >= s.frozenCols && x < hw + this.frozenW() - 1) continue;
      const on = c >= sel.c1 && c <= sel.c2;
      if (on) { g.fillStyle = fullCols ? accent + '55' : '#d7e9e2'; g.fillRect(x, py, w, hh - py); g.fillStyle = accent; g.fillRect(x, hh - 2, w, 2); }
      g.fillStyle = on ? '#0b5d48' : '#555b63';
      if (w > 8) g.fillText(colName(c), x + w / 2, (py + hh) / 2 + 1);
      g.fillStyle = '#d4d7dc'; g.fillRect(Math.round(x + w) - 1, py, 1, hh - py);
    }
    g.restore();
    // En-têtes de lignes.
    g.save();
    g.beginPath(); g.rect(0, hh, hw, H - hh); g.clip();
    g.fillStyle = '#f3f4f6'; g.fillRect(0, hh, hw, H - hh);
    for (const r of rowsV) {
      const y = this.y(r), hgt = this.rows.size(r) * z;
      if (r >= s.frozenRows && y < hh + this.frozenH() - 1) continue;
      const on = r >= sel.r1 && r <= sel.r2;
      if (on) { g.fillStyle = fullRows ? accent + '55' : '#d7e9e2'; g.fillRect(px, y, hw - px, hgt); g.fillStyle = accent; g.fillRect(hw - 2, y, 2, hgt); }
      g.fillStyle = on ? '#0b5d48' : '#555b63';
      if (hgt > 6) g.fillText(String(r + 1), (px + hw) / 2, y + hgt / 2 + 1);
      g.fillStyle = '#d4d7dc'; g.fillRect(px, Math.round(y + hgt) - 1, hw - px, 1);
    }
    g.restore();
    g.fillStyle = '#e8eaed'; g.fillRect(0, 0, hw, hh);
    g.fillStyle = '#b5bac1';
    g.beginPath(); g.moveTo(hw - 4, hh - 4); g.lineTo(hw - 4, hh - 13); g.lineTo(hw - 13, hh - 4); g.fill();
    g.fillStyle = '#c8ccd2'; g.fillRect(hw - 1, 0, 1, H); g.fillRect(0, hh - 1, W, 1);
    this.drawPlan(W, H);
    g.textAlign = 'start';
  }
  /** Plan : barres des groupes, boutons – et +, numéros de niveaux. */
  private drawPlan(W: number, H: number): void {
    this.planHits = [];
    if (!this.planRow && !this.planCol) return;
    const g = this.ctx, hw = this.hw, hh = this.hh;
    const button = (x: number, y: number, text: string, run: () => void) => {
      g.fillStyle = '#fff'; g.strokeStyle = '#8a9099'; g.lineWidth = 1;
      g.fillRect(x + 1.5, y + 1.5, 12, 12); g.strokeRect(x + 1.5, y + 1.5, 12, 12);
      g.fillStyle = '#3c4043'; g.font = '10px sans-serif'; g.fillText(text, x + 7.5, y + 8.5);
      this.planHits.push({ x: x - 3, y: y - 3, w: 21, h: 21, run });
    };
    for (const axis of ['row', 'col'] as const) {
      const depth = axis === 'row' ? this.planRow : this.planCol;
      if (!depth) continue;
      const row = axis === 'row', lo = row ? hh : hw, hi = row ? H : W;
      const pos = (i: number) => (row ? this.y(i) : this.x(i));
      g.save();
      g.beginPath(); if (row) g.rect(0, hh, depth * PLAN, H - hh); else g.rect(hw, 0, W - hw, depth * PLAN); g.clip();
      for (const gr of this.doc.outline(axis)) {
        const off = (gr.level - 1) * PLAN, a = pos(gr.from), b = pos(gr.to + 1);
        const size = (row ? this.rows.size(gr.to + 1) : this.cols.size(gr.to + 1)) * this.zoom, at = b + Math.min(2, Math.max(0, (size - PLAN) / 2));
        if (b < lo || a > hi) continue;
        if (!gr.folded) {
          g.strokeStyle = '#8a9099'; g.lineWidth = 1.5; g.beginPath();
          const m = off + 7.5, s0 = Math.max(a + 2, lo);
          if (row) { g.moveTo(m + 5, s0); g.lineTo(m, s0); g.lineTo(m, b); } else { g.moveTo(s0, m + 5); g.lineTo(s0, m); g.lineTo(b, m); }
          g.stroke();
        }
        const run = () => this.doc.fold(axis, gr, !gr.folded);
        // Groupe dont le bouton est lui-même replié : rien à dessiner.
        if (at >= lo - 4 && size > 0) button(row ? off : at, row ? at : off, gr.folded ? '+' : '–', run);
      }
      g.restore();
      for (let l = 1; l <= depth; l++) button(row ? (l - 1) * PLAN : hw - PLAN - 3, row ? hh - PLAN - 3 : (l - 1) * PLAN, String(l), () => this.doc.showLevel(axis, l - 1));
    }
  }
  private planClick(e: PointerEvent): boolean {
    const p = this.local(e);
    if (p.x >= this.planRow * PLAN && p.y >= this.planCol * PLAN) return false;
    const hit = this.planHits.find((b) => p.x >= b.x && p.x < b.x + b.w && p.y >= b.y && p.y < b.y + b.h);
    if (!hit) return p.y > this.hh ? p.x < this.planRow * PLAN : p.x > this.hw && p.y < this.planCol * PLAN;
    e.preventDefault();
    if (!this.edit || this.commitEdit()) hit.run();
    return true;
  }

  private placeStrips(W: number, H: number): void {
    Object.assign(this.colStrip.style, { left: `${this.hw}px`, width: `${W - this.hw}px`, height: `${this.hh}px` });
    Object.assign(this.rowStrip.style, { top: `${this.hh}px`, width: `${this.hw}px`, height: `${H - this.hh}px` });
    Object.assign(this.corner.style, { width: `${this.hw}px`, height: `${this.hh}px` });
  }
  /** Poignée tactile d'extension de la sélection (coin inférieur droit). */
  private placeHandle(): void {
    const sel = norm(this.doc.sel.range);
    const b = this.cellRect(sel.r2, sel.c2);
    const x = b.x + b.w, y = b.y + b.h;
    const show = coarse() && !this.edit && x > this.hw && y > this.hh && x < this.viewW() && y < this.viewH();
    this.handle.hidden = !show;
    if (show) this.handle.style.transform = `translate(${x - 11}px, ${y - 11}px)`;
  }

  // ---------- Sélection ----------
  /** Colonne où a commencé une saisie de ligne au Tab : Entrée y revient (comme Excel). */
  private tabStart: number | null = null;
  select(r: number, c: number, extend = false): void {
    const d = this.doc;
    this.tabStart = null;
    r = Math.max(0, Math.min(r, 1_048_575));
    c = Math.max(0, Math.min(c, 16_383));
    if (extend) d.sel.range = { r1: d.sel.r, c1: d.sel.c, r2: r, c2: c };
    else d.sel = { r, c, range: { r1: r, c1: c, r2: r, c2: c } };
    // Une fusion est toujours sélectionnée entière.
    d.sel.range = this.expandMerges(d.sel.range);
    this.scrollToCell(extend ? r : d.sel.r, extend ? c : d.sel.c);
    this.schedule();
    this.hooks.onSelect();
  }
  private expandMerges(range: Range): Range {
    let g = norm(range);
    for (let again = true; again;) {
      again = false;
      for (const m of this.sheet.merges) {
        if (m.r2 < g.r1 || m.r1 > g.r2 || m.c2 < g.c1 || m.c1 > g.c2) continue;
        const n = { r1: Math.min(g.r1, m.r1), c1: Math.min(g.c1, m.c1), r2: Math.max(g.r2, m.r2), c2: Math.max(g.c2, m.c2) };
        if (n.r1 !== g.r1 || n.c1 !== g.c1 || n.r2 !== g.r2 || n.c2 !== g.c2) { g = n; again = true; }
      }
    }
    // On garde le sens de la sélection d'origine.
    const o = range;
    return { r1: o.r1 <= o.r2 ? g.r1 : g.r2, r2: o.r1 <= o.r2 ? g.r2 : g.r1, c1: o.c1 <= o.c2 ? g.c1 : g.c2, c2: o.c1 <= o.c2 ? g.c2 : g.c1 };
  }
  selectRange(range: Range, active?: { r: number; c: number }): void {
    const d = this.doc;
    const n = norm(range);
    d.sel = { r: active?.r ?? n.r1, c: active?.c ?? n.c1, range: { ...range } };
    this.schedule();
    this.hooks.onSelect();
  }
  /** Déplacement de la cellule active (Entrée, Tab) à l'intérieur de la sélection si elle en a plusieurs. */
  private stepWithin(dr: number, dc: number): void {
    const d = this.doc, g = norm(d.sel.range);
    if (g.r1 === g.r2 && g.c1 === g.c2) { this.select(d.sel.r + dr, d.sel.c + dc); return; }
    let { r, c } = d.sel;
    if (dc) { c += dc; if (c > g.c2) { c = g.c1; r++; } else if (c < g.c1) { c = g.c2; r--; } if (r > g.r2) r = g.r1; if (r < g.r1) r = g.r2; }
    else { r += dr; if (r > g.r2) { r = g.r1; c++; } else if (r < g.r1) { r = g.r2; c--; } if (c > g.c2) c = g.c1; if (c < g.c1) c = g.c2; }
    d.sel.r = r; d.sel.c = c;
    this.scrollToCell(r, c);
    this.schedule();
    this.hooks.onSelect();
  }
  /** Ctrl+flèche : jusqu'au bord du bloc de données. */
  private jump(dr: number, dc: number): { r: number; c: number } {
    const s = this.sheet;
    let { r, c } = this.doc.sel.range.r2 !== undefined ? { r: this.doc.sel.range.r2, c: this.doc.sel.range.c2 } : this.doc.sel;
    const filled = (rr: number, cc: number) => { const x = s.get(rr, cc); return !!x && (x.v !== null || x.f !== undefined); };
    const u = s.used();
    const maxR = Math.max(u.rows, 0), maxC = Math.max(u.cols, 0);
    const step = () => { r += dr; c += dc; };
    const inside = () => r >= 0 && c >= 0 && r <= maxR && c <= maxC;
    const next = () => filled(r + dr, c + dc);
    if (filled(r, c) && next()) { while (inside() && next()) step(); }
    else { step(); while (inside() && !filled(r, c)) step(); }
    if (!inside()) { r = dr > 0 ? (r > maxR ? Math.max(this.doc.sel.r, maxR) : r) : dr < 0 ? 0 : r; c = dc > 0 ? (c > maxC ? Math.max(this.doc.sel.c, maxC) : c) : dc < 0 ? 0 : c; }
    return { r: Math.max(0, r), c: Math.max(0, c) };
  }

  // ---------- Saisie ----------
  private editText(): string { return this.edit?.source === 'bar' ? this.formulaInput.value : this.editor.value; }
  /** Texte affiché dans la barre de formule pour une cellule. */
  cellEditText(r: number, c: number): string {
    const cell = this.sheet.get(r, c);
    if (!cell) return '';
    if (cell.f !== undefined) return '=' + toLocal(cell.f);
    const t = editValue(cell.v, cell.s?.fmt);
    // Texte qui ressemblerait à un nombre ou une formule : on garde l'apostrophe, comme dans Excel.
    return typeof cell.v === 'string' && (cell.s?.fmt !== '@') && (/^[=+]/.test(t) || typeof (parseLike(t)) === 'number') ? "'" + t : t;
  }

  startEdit(initial: string | null, mode: 'enter' | 'edit', source: 'cell' | 'bar' = 'cell', focus = true): void {
    const d = this.doc;
    const { r, c } = d.sel;
    if (!d.editable(r, c)) { if (source === 'bar') this.el.focus({ preventScroll: true }); this.hooks.onLocked(); return; }
    const original = this.cellEditText(r, c);
    const text = initial ?? original;
    this.edit = { r, c, mode, original, source };
    this.editor.value = text;
    this.formulaInput.value = text;
    this.scrollToCell(r, c);
    this.placeEditor();
    this.editor.classList.add('on');
    if (focus) {
      const t = source === 'bar' ? this.formulaInput : this.editor;
      t.focus({ preventScroll: true });
      t.setSelectionRange(text.length, text.length);
    }
    this.updateAssist();
    this.schedule();
    this.hooks.onSelect();
  }
  /** Place l'éditeur sur la cellule et l'agrandit selon le texte. */
  private placeEditor(): void {
    if (!this.edit) { this.editor.classList.remove('on'); return; }
    const st = this.sheet.get(this.edit.r, this.edit.c)?.s;
    const rect = this.cellRect(this.edit.r, this.edit.c);
    const g = this.ctx;
    g.font = this.font(st);
    const lines = this.editor.value.split('\n');
    const textW = Math.max(...lines.map((l) => g.measureText(l).width)) + 14 * this.zoom;
    const maxW = Math.max(rect.w, this.viewW() - rect.x - 4);
    const w = Math.min(maxW, Math.max(rect.w + 1, textW));
    const lineH = (st?.size ?? DEFAULT_SIZE) * (96 / 72) * this.zoom * 1.22;
    const hgt = Math.max(rect.h + 1, lines.length * lineH + 6 * this.zoom);
    Object.assign(this.editor.style, {
      left: `${Math.max(this.hw, rect.x)}px`, top: `${Math.max(this.hh, rect.y)}px`, width: `${w}px`, height: `${hgt}px`,
      font: this.font(st), color: st?.color ?? '#000', background: st?.fill ?? '#fff',
      textAlign: st?.h === 'center' ? 'center' : st?.h === 'right' ? 'right' : 'left',
      whiteSpace: st?.wrap ? 'pre-wrap' : 'pre', padding: `${2 * this.zoom}px ${3 * this.zoom}px`,
    });
  }

  /** Valide la saisie. Renvoie faux si la formule est incorrecte (la saisie reste ouverte). */
  commitEdit(move: 'down' | 'up' | 'right' | 'left' | 'none' = 'none', all = false): boolean {
    const e = this.edit;
    if (!e) return true;
    let text = this.editText();
    // Parenthèses oubliées à la fin d'une formule : on les ferme, comme Excel.
    if (text.startsWith('=')) {
      const open = (text.match(/\(/g) ?? []).length - (text.match(/\)/g) ?? []).length;
      if (open > 0 && !/"[^"]*$/.test(text)) text += ')'.repeat(open);
    }
    if (this.validating) return false;
    if ((text !== e.original || all) && !this.validated) {
      const ok = this.hooks.validate(e.r, e.c, text);
      if (ok instanceof Promise) {
        // Avertissement : on attend la réponse de l'utilisateur avant d'enregistrer.
        this.validating = true;
        ok.then((yes) => {
          this.validating = false;
          if (!this.edit) return;
          if (yes) { this.validated = true; this.commitEdit(move, all); this.validated = false; }
          else this.focusEditor();
        });
        return false;
      }
      if (!ok) { this.focusEditor(); return false; }
    }
    if (text !== e.original || all) {
      try {
        if (all) this.doc.inputRange(this.doc.sel.range, text);
        else if (/^[=+-]/.test(text)) this.doc.input(e.r, e.c, text);
        else this.doc.change($L('Saisie'), () => { this.doc.input(e.r, e.c, text); this.widenFor(e.r, e.c); });
      } catch (err) {
        this.hooks.onError(err instanceof FormulaError ? $L('Cette formule contient une erreur : {0}.', err.message) : $L('Cette saisie n’a pas pu être enregistrée.'));
        return false;
      }
    }
    this.endEdit();
    this.afterMove(move);
    if (move === 'none') this.hooks.onSelect();
    return true;
  }
  /** Une date ou un montant qu'on vient de taper élargit sa colonne si besoin, comme dans Excel (sauf largeur déjà choisie). */
  private widenFor(r: number, c: number): void {
    const s = this.sheet, cell = s.get(r, c);
    if (typeof cell?.v !== 'number' || !cell.s?.fmt || cell.s.wrap || s.colW.has(c) || s.mergeAt(r, c)) return;
    this.ctx.font = this.font({ ...cell.s, size: cell.s.size ?? DEFAULT_SIZE });
    const w = this.ctx.measureText(formatValue(cell.v, cell.s.fmt).text).width / this.zoom + 10;
    if (w > s.colWidth(c)) this.doc.setColWidth([c], Math.ceil(w));
  }
  private afterMove(move: 'down' | 'up' | 'right' | 'left' | 'none'): void {
    const g = norm(this.doc.sel.range);
    const single = g.r1 === g.r2 && g.c1 === g.c2;
    if (move === 'down' && single && this.tabStart !== null) { const c = this.tabStart; this.select(this.doc.sel.r + 1, c); return; }
    if (move === 'right' && single) { const start = this.tabStart ?? this.doc.sel.c; this.stepWithin(0, 1); this.tabStart = start; return; }
    if (move === 'down') this.stepWithin(1, 0);
    else if (move === 'up') this.stepWithin(-1, 0);
    else if (move === 'right') this.stepWithin(0, 1);
    else if (move === 'left') this.stepWithin(0, -1);
  }
  private validating = false;
  private validated = false;
  focusEditor(): void { (this.edit?.source === 'bar' ? this.formulaInput : this.editor).focus({ preventScroll: true }); }
  cancelEdit(): void {
    if (!this.edit) return;
    this.endEdit();
    this.hooks.onSelect();
  }
  private endEdit(): void {
    this.edit = null;
    this.editor.classList.remove('on');
    this.editor.value = '';
    this.popup.hidden = true;
    this.hint.hidden = true;
    if (document.activeElement === this.editor || document.activeElement === this.formulaInput) this.el.focus({ preventScroll: true });
    this.schedule();
  }

  /** Point de saisie d'une formule où une référence peut être insérée en cliquant une cellule. */
  private pointable(): boolean {
    if (!this.edit) return false;
    const t = this.editText();
    if (!t.startsWith('=')) return false;
    const input = this.edit.source === 'bar' ? this.formulaInput : this.editor;
    const pos = input.selectionStart ?? t.length;
    if (this.edit.point && this.edit.point.end === pos) return true;
    const before = t.slice(0, pos).trimEnd();
    return /[=(;+\-*/^&<>:,{]$/.test(before);
  }
  private insertRef(range: Range, anchor: { r: number; c: number }): void {
    const e = this.edit!;
    const input = e.source === 'bar' ? this.formulaInput : this.editor;
    const t = input.value;
    const ref = rangeName(range);
    const start = e.point ? e.point.start : input.selectionStart ?? t.length;
    const end = e.point ? e.point.end : input.selectionEnd ?? t.length;
    const next = t.slice(0, start) + ref + t.slice(end);
    input.value = next;
    (input === this.editor ? this.formulaInput : this.editor).value = next;
    e.point = { start, end: start + ref.length, anchor };
    input.focus({ preventScroll: true });
    input.setSelectionRange(start + ref.length, start + ref.length);
    if (e.mode === 'enter') e.mode = 'edit';
    this.placeEditor();
    this.updateAssist();
    this.schedule();
  }

  // ---------- Aide à la saisie des formules ----------
  private updateAssist(): void {
    const e = this.edit;
    const input = e?.source === 'bar' ? this.formulaInput : this.editor;
    const t = input.value;
    this.popup.hidden = true;
    this.hint.hidden = true;
    if (!e || !t.startsWith('=')) return;
    const pos = input.selectionStart ?? t.length;
    const before = t.slice(0, pos);
    // Nom de fonction en cours de frappe.
    const m = /([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ0-9.]*)$/.exec(before);
    if (m && !/\d$/.test(m[1]) && !/^[A-Z]{1,3}\d/.test(m[1]) && (before.length === m[1].length + 1 || /[=(;+\-*/^&<>:,\s]$/.test(before.slice(0, -m[1].length)))) {
      const q = m[1].toUpperCase();
      const all = FUNCTION_NAMES.map((name) => ({ name, fr: localName(name) }));
      const seen = new Set<string>();
      this.popupItems = all.filter((f) => f.fr.startsWith(q) || f.name.startsWith(q))
        .sort((a, b) => a.fr.localeCompare(b.fr)).filter((f) => !seen.has(f.fr) && seen.add(f.fr)).slice(0, 8);
      // Noms du classeur, avant les fonctions.
      const names = this.doc.wb.names.filter((n) => n.name.toUpperCase().startsWith(q) && n.name.toUpperCase() !== q).slice(0, 4).map((n) => ({ name: '', fr: n.name, ref: toLocal(n.ref) }));
      this.popupItems = [...names, ...this.popupItems].slice(0, 8);
      if (this.popupItems.length) {
        this.popupIndex = 0;
        this.renderPopup(input);
        return;
      }
    }
    // Fonction dont on est en train d'écrire les arguments : on rappelle sa syntaxe.
    let depth = 0, inStr = false;
    for (let i = before.length - 1; i >= 0; i--) {
      const ch = before[i];
      if (ch === '"') inStr = !inStr;
      if (inStr) continue;
      if (ch === ')') depth++;
      else if (ch === '(') {
        if (depth === 0) {
          const nm = /([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ0-9.]*)$/.exec(before.slice(0, i));
          if (nm) {
            const fr = nm[1].toUpperCase();
            const en = Object.entries(FR_NAMES).find(([, f]) => f === fr)?.[0] ?? fr;
            const help = FUNC_HELP[en];
            if (help) {
              const argIndex = splitArgs(before.slice(i + 1)).length - 1;
              this.hint.replaceChildren(h('b', {}, localName(en)), '(', ...help.args.flatMap((a, k) => [k ? ARG_SEP + ' ' : '', k === Math.min(argIndex, help.args.length - 1) ? h('u', {}, a) : a]), ')',
                h('div', { class: 'fn-hint-desc' }, help.desc));
              this.hint.hidden = false;
              this.placeBelow(this.hint, input);
            }
          }
          return;
        }
        depth--;
      }
    }
  }
  private renderPopup(input: HTMLElement): void {
    this.popup.replaceChildren(...this.popupItems.map((f, i) => h('div', {
      class: `fn-item${i === this.popupIndex ? ' on' : ''}`, role: 'option',
      onpointerdown: (ev: Event) => { ev.preventDefault(); this.popupIndex = i; this.acceptPopup(); },
    }, h('b', {}, f.fr), h('span', {}, f.ref ?? FUNC_HELP[f.name]?.desc ?? ''))));
    this.popup.hidden = false;
    this.placeBelow(this.popup, input);
  }
  private placeBelow(el: HTMLElement, input: HTMLElement): void {
    const host = this.el.getBoundingClientRect();
    const r = input.getBoundingClientRect();
    const top = r.bottom - host.top + 2;
    el.style.left = `${Math.max(0, Math.min(r.left - host.left, host.width - 320))}px`;
    el.style.top = `${top}px`;
  }
  private acceptPopup(): void {
    const e = this.edit;
    if (!e) return;
    const f = this.popupItems[this.popupIndex];
    const input = e.source === 'bar' ? this.formulaInput : this.editor;
    const t = input.value, pos = input.selectionStart ?? t.length;
    const m = /([A-Za-zÀ-ÿ][A-Za-zÀ-ÿ0-9.]*)$/.exec(t.slice(0, pos))!;
    const start = pos - m[1].length;
    const insert = f.ref ? f.fr : f.fr + '(';
    input.value = t.slice(0, start) + insert + t.slice(pos);
    (input === this.editor ? this.formulaInput : this.editor).value = input.value;
    input.setSelectionRange(start + insert.length, start + insert.length);
    e.mode = 'edit';
    e.point = undefined;
    this.placeEditor();
    this.updateAssist();
  }

  // ---------- Événements ----------
  private bind(): void {
    const sc = this.scroller;
    sc.addEventListener('scroll', () => { this.grow(); this.schedule(); this.placeEditor(); }, { passive: true });
    // Molette sur les en-têtes : on fait défiler la grille.
    for (const strip of [this.colStrip, this.rowStrip]) strip.addEventListener('wheel', (e) => { sc.scrollBy(e.deltaX, e.deltaY); e.preventDefault(); }, { passive: false });
    this.canvas.addEventListener('pointerdown', (e) => { this.lastTouch = e.pointerType === 'touch'; if (this.lastTouch) this.hover = null; this.cellDown(e); });
    // Survol : bulle du commentaire.
    this.canvas.addEventListener('pointermove', (e) => {
      if (e.pointerType === 'touch' || e.buttons) return;
      this.lastTouch = false;
      const p = this.local(e);
      const cell = p.x > this.hw && p.y > this.hh ? this.hit(p.x, p.y) : null;
      const m = cell ? this.sheet.mergeAt(cell.r, cell.c) : undefined;
      const at = cell ? (m ? { r: m.r1, c: m.c1 } : cell) : null;
      const next = at && this.sheet.get(at.r, at.c)?.n !== undefined ? at : null;
      if (next?.r !== this.hover?.r || next?.c !== this.hover?.c) { this.hover = next; this.placeNote(); }
    });
    this.canvas.addEventListener('pointerleave', () => { if (this.hover) { this.hover = null; this.placeNote(); } });
    this.chartLayer.addEventListener('pointerdown', (e) => this.chartDown(e));
    this.chartLayer.addEventListener('contextmenu', (e) => {
      const box = (e.target as HTMLElement).closest<HTMLElement>('.grid-chart');
      if (!box) return;
      e.preventDefault();
      // Android envoie aussi « contextmenu » après un appui long : le menu est déjà ouvert.
      if (Date.now() - this.pressedAt < 1000) return;
      this.selectChart(box.dataset.id!);
      this.hooks.onContextMenu(e.clientX, e.clientY, 'chart');
    });
    this.chartLayer.addEventListener('dblclick', (e) => { const box = (e.target as HTMLElement).closest<HTMLElement>('.grid-chart'); if (box) this.hooks.onChartEdit(box.dataset.id!); });
    this.chartLayer.addEventListener('wheel', (e) => { if (!e.ctrlKey) { this.scroller.scrollBy(e.deltaX, e.deltaY); e.preventDefault(); } }, { passive: false });
    this.listBtn.addEventListener('pointerdown', (e) => { e.preventDefault(); e.stopPropagation(); });
    this.listBtn.addEventListener('click', () => {
      const d = this.doc, b = this.cellRect(d.sel.r, d.sel.c), r = this.el.getBoundingClientRect(), btn = this.listBtn.getBoundingClientRect();
      this.hooks.onListButton(d.sel.r, d.sel.c, new DOMRect(r.left + b.x, r.top + b.y, btn.right - (r.left + b.x), b.h));
    });
    this.canvas.addEventListener('dblclick', (e) => {
      const p = this.local(e);
      const cell = this.hit(p.x, p.y);
      if (cell.r === this.doc.sel.r && cell.c === this.doc.sel.c) this.startEdit(null, 'edit');
    });
    this.canvas.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      const p = this.local(e);
      const cell = this.hit(p.x, p.y);
      const g = norm(this.doc.sel.range);
      if (cell.r < g.r1 || cell.r > g.r2 || cell.c < g.c1 || cell.c > g.c2) this.select(cell.r, cell.c);
      this.hooks.onContextMenu(e.clientX, e.clientY, 'cell');
    });
    this.headerEvents(this.colStrip, 'col');
    this.headerEvents(this.rowStrip, 'row');
    this.corner.addEventListener('pointerdown', (e) => { e.preventDefault(); if (this.planClick(e)) return; this.commitEdit(); this.selectRange({ r1: 0, c1: 0, r2: 1_048_575, c2: 16_383 }, { r: 0, c: 0 }); this.el.focus({ preventScroll: true }); });
    this.handle.addEventListener('pointerdown', (e) => this.handleDrag(e));
    this.el.addEventListener('keydown', (e) => this.key(e));
    // Saisie dans la cellule ou dans la barre de formule : les deux restent identiques.
    const mirror = (from: HTMLTextAreaElement, to: HTMLTextAreaElement, source: 'cell' | 'bar') => {
      from.addEventListener('input', () => {
        if (!this.edit) this.startEdit(from.value, 'edit', source, false);
        // Cellule verrouillée : la saisie n'a pas commencé.
        if (!this.edit) { from.value = source === 'bar' ? this.cellEditText(this.doc.sel.r, this.doc.sel.c) : ''; return; }
        this.edit!.source = source;
        this.edit!.point = undefined;
        to.value = from.value;
        this.placeEditor();
        this.updateAssist();
        this.schedule();
      });
      from.addEventListener('keyup', (e) => { if (e.key.startsWith('Arrow') || e.key === 'Home' || e.key === 'End') this.updateAssist(); });
      from.addEventListener('click', () => { if (this.edit) { this.edit.mode = 'edit'; this.edit.source = source; this.updateAssist(); } });
    };
    mirror(this.editor, this.formulaInput, 'cell');
    mirror(this.formulaInput, this.editor, 'bar');
    this.formulaInput.addEventListener('focus', () => { if (!this.edit) this.startEdit(null, 'edit', 'bar', false); else this.edit.source = 'bar'; });
    this.formulaInput.addEventListener('keydown', (e) => this.editKey(e));
    this.editor.addEventListener('keydown', (e) => this.editKey(e));
    this.editor.addEventListener('blur', () => setTimeout(() => {
      // Saisie quittée en touchant ailleurs (sauf la barre de formule ou une liste) : on valide.
      const a = document.activeElement;
      if (this.edit && a !== this.editor && a !== this.formulaInput && !this.el.contains(a) && !(a as HTMLElement)?.closest?.('.ribbon, .ui-menu, .fn-popup, .ui-overlay')) this.commitEdit();
    }, 0));
    this.pinch();
  }
  private local(e: { clientX: number; clientY: number }): { x: number; y: number } {
    const r = this.el.getBoundingClientRect();
    return { x: e.clientX - r.left, y: e.clientY - r.top };
  }

  private cellDown(e: PointerEvent): void {
    const p = this.local(e);
    const cell = this.hit(p.x, p.y);
    if (e.button === 2) return;
    if (this.chartSel) this.selectChart(null);
    // Bouton de filtre dans l'en-tête.
    const fc = this.edit ? null : this.filterHit(p.x, p.y);
    if (fc !== null) {
      e.preventDefault();
      const b = this.filterButtonRect(fc), r = this.el.getBoundingClientRect();
      this.hooks.onFilterButton(fc, new DOMRect(r.left + b.x, r.top + b.y, b.w, b.h));
      return;
    }
    // Saisie d'une formule : cliquer une cellule insère sa référence.
    if (this.edit && this.pointable() && !(cell.r === this.edit.r && cell.c === this.edit.c)) {
      e.preventDefault();
      const anchor = cell;
      this.insertRef({ r1: cell.r, c1: cell.c, r2: cell.r, c2: cell.c }, anchor);
      if (e.pointerType !== 'touch') this.dragTrack(e, (c) => this.insertRef({ r1: anchor.r, c1: anchor.c, r2: c.r, c2: c.c }, anchor));
      return;
    }
    if (e.pointerType === 'touch') { this.touchTap(e, cell); return; }
    e.preventDefault();
    if (this.edit) { if (cell.r === this.edit.r && cell.c === this.edit.c) return; if (!this.commitEdit()) return; }
    this.el.focus({ preventScroll: true });
    // Poignée de recopie (coin inférieur droit de la sélection).
    const sel = norm(this.doc.sel.range);
    const br = this.cellRect(sel.r2, sel.c2);
    if (Math.abs(p.x - (br.x + br.w)) < 6 && Math.abs(p.y - (br.y + br.h)) < 6) { this.fillDrag(e, sel); return; }
    this.select(cell.r, cell.c, e.shiftKey);
    const anchor = e.shiftKey ? { r: this.doc.sel.r, c: this.doc.sel.c } : cell;
    this.dragTrack(e, (c) => this.selectRange(this.expandMerges({ r1: anchor.r, c1: anchor.c, r2: c.r, c2: c.c }), anchor));
  }

  /** Suit le glissement de la souris sur la grille, avec défilement automatique près des bords. */
  private dragTrack(e: PointerEvent, onCell: (c: { r: number; c: number }) => void, done?: () => void): void {
    const target = e.target as HTMLElement;
    target.setPointerCapture(e.pointerId);
    let last = this.local(e), raf = 0, lastKey = '', moved = false;
    const tick = () => {
      if (!moved) { raf = requestAnimationFrame(tick); return; }
      const W = this.viewW(), H = this.viewH();
      let dx = 0, dy = 0;
      if (last.x > W - 10) dx = 18; else if (last.x < this.hw + 4) dx = -18;
      if (last.y > H - 10) dy = 18; else if (last.y < this.hh + 4) dy = -18;
      if (dx || dy) { this.scroller.scrollBy(dx, dy); emit(); }
      raf = requestAnimationFrame(tick);
    };
    const emit = () => {
      const c = this.hit(Math.min(Math.max(last.x, this.hw + 1), this.viewW() - 2), Math.min(Math.max(last.y, this.hh + 1), this.viewH() - 2));
      const k = `${c.r},${c.c}`;
      if (k !== lastKey) { lastKey = k; onCell(c); }
    };
    const move = (ev: PointerEvent) => { last = this.local(ev); moved = true; emit(); };
    const up = () => {
      cancelAnimationFrame(raf);
      target.removeEventListener('pointermove', move);
      target.removeEventListener('pointerup', up);
      target.removeEventListener('pointercancel', up);
      done?.();
    };
    target.addEventListener('pointermove', move);
    target.addEventListener('pointerup', up);
    target.addEventListener('pointercancel', up);
    raf = requestAnimationFrame(tick);
  }

  private fillDrag(e: PointerEvent, src: Range): void {
    let dst = src;
    this.dragTrack(e, (c) => {
      // La recopie se fait dans une seule direction : celle où l'on s'éloigne le plus.
      const down = c.r - src.r2, up = src.r1 - c.r, right = c.c - src.c2, left = src.c1 - c.c;
      const m = Math.max(down, up, right, left);
      if (m <= 0) dst = src;
      else if (m === down) dst = { ...src, r2: c.r };
      else if (m === up) dst = { ...src, r1: c.r };
      else if (m === right) dst = { ...src, c2: c.c };
      else dst = { ...src, c1: c.c };
      this.doc.sel.range = dst;
      this.schedule();
    }, () => {
      if (dst !== src && (dst.r1 !== src.r1 || dst.r2 !== src.r2 || dst.c1 !== src.c1 || dst.c2 !== src.c2)) this.doc.fill(src, dst);
      else this.doc.sel.range = src;
      this.schedule();
      this.hooks.onSelect();
    });
  }

  private lastTap = { t: 0, r: -1, c: -1 };
  /** Écran tactile : toucher sélectionne, toucher deux fois modifie, appui long ouvre le menu ; glisser fait défiler. */
  private touchTap(e: PointerEvent, cell: { r: number; c: number }): void {
    const x0 = e.clientX, y0 = e.clientY, t0 = Date.now();
    let moved = false;
    const long = setTimeout(() => {
      if (moved) return;
      moved = true;
      const g = norm(this.doc.sel.range);
      if (cell.r < g.r1 || cell.r > g.r2 || cell.c < g.c1 || cell.c > g.c2) this.select(cell.r, cell.c);
      this.hooks.onContextMenu(x0, y0, 'cell');
    }, 550);
    const move = (ev: PointerEvent) => { if (Math.hypot(ev.clientX - x0, ev.clientY - y0) > 10) { moved = true; clearTimeout(long); } };
    const end = (ev: PointerEvent) => {
      clearTimeout(long);
      this.canvas.removeEventListener('pointermove', move);
      this.canvas.removeEventListener('pointerup', end);
      this.canvas.removeEventListener('pointercancel', end);
      if (moved || ev.type === 'pointercancel' || Date.now() - t0 > 500) return;
      if (this.edit) { if (cell.r === this.edit.r && cell.c === this.edit.c) return; if (!this.commitEdit()) return; }
      const now = Date.now();
      const again = now - this.lastTap.t < 400 && this.lastTap.r === cell.r && this.lastTap.c === cell.c;
      this.lastTap = { t: now, r: cell.r, c: cell.c };
      if (again || (cell.r === this.doc.sel.r && cell.c === this.doc.sel.c && norm(this.doc.sel.range).r1 === norm(this.doc.sel.range).r2 && now - this.lastTap.t < 10 && false)) {
        this.startEdit(null, 'edit');
        return;
      }
      this.select(cell.r, cell.c);
    };
    this.canvas.addEventListener('pointermove', move);
    this.canvas.addEventListener('pointerup', end);
    this.canvas.addEventListener('pointercancel', end);
  }

  /** Poignée tactile : agrandir la sélection en la faisant glisser. */
  private handleDrag(e: PointerEvent): void {
    e.preventDefault();
    e.stopPropagation();
    const anchor = { r: this.doc.sel.r, c: this.doc.sel.c };
    const start = norm(this.doc.sel.range);
    const a = { r: start.r1, c: start.c1 };
    this.dragTrack(e, (c) => this.selectRange(this.expandMerges({ r1: a.r, c1: a.c, r2: Math.max(c.r, a.r), c2: Math.max(c.c, a.c) }), anchor));
  }

  private headerEvents(strip: HTMLElement, axis: 'col' | 'row'): void {
    const size = (i: number) => (axis === 'col' ? this.cols.size(i) : this.rows.size(i)) * this.zoom;
    const start = (i: number) => (axis === 'col' ? this.x(i) : this.y(i));
    const edgeAt = (p: { x: number; y: number }, tol: number): number | null => {
      const cell = this.hit(p.x, p.y);
      const i = axis === 'col' ? cell.c : cell.r;
      const pos = axis === 'col' ? p.x : p.y;
      if (Math.abs(pos - (start(i) + size(i))) <= tol) return i;
      if (i > 0 && Math.abs(pos - start(i)) <= tol) return i - 1;
      return null;
    };
    strip.addEventListener('pointermove', (e) => {
      if (e.buttons) return;
      strip.style.cursor = edgeAt(this.local(e), 4) !== null ? (axis === 'col' ? 'col-resize' : 'row-resize') : axis === 'col' ? 's-resize' : 'e-resize';
    });
    strip.addEventListener('dblclick', (e) => {
      const i = edgeAt(this.local(e), 5);
      if (i !== null) this.autofit(axis, i);
    });
    strip.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      const p = this.local(e);
      const cell = this.hit(p.x, p.y);
      const g = norm(this.doc.sel.range);
      const i = axis === 'col' ? cell.c : cell.r;
      const inSel = axis === 'col' ? i >= g.c1 && i <= g.c2 && g.r1 === 0 && g.r2 >= 1_048_575 : i >= g.r1 && i <= g.r2 && g.c1 === 0 && g.c2 >= 16_383;
      if (!inSel) this.selectLines(axis, i, i);
      this.hooks.onContextMenu(e.clientX, e.clientY, axis);
    });
    strip.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      if (this.planClick(e)) return;
      if (this.edit && !this.commitEdit()) return;
      this.el.focus({ preventScroll: true });
      const p = this.local(e);
      const edge = edgeAt(p, e.pointerType === 'touch' ? 10 : 4);
      if (edge !== null) {
        // Redimensionner : on agit sur toutes les colonnes (lignes) sélectionnées si la colonne en fait partie.
        const g = norm(this.doc.sel.range);
        const lines = (axis === 'col' ? edge >= g.c1 && edge <= g.c2 && g.r2 >= 1_048_575 : edge >= g.r1 && edge <= g.r2 && g.c2 >= 16_383)
          ? Array.from({ length: (axis === 'col' ? g.c2 - g.c1 : g.r2 - g.r1) + 1 }, (_, k) => (axis === 'col' ? g.c1 : g.r1) + k) : [edge];
        const from = axis === 'col' ? p.x : p.y, base = size(edge) / this.zoom;
        const guide = h('div', { class: `grid-guide ${axis}` });
        this.el.append(guide);
        const show = (v: number) => {
          const at = start(edge) + v * this.zoom;
          if (axis === 'col') Object.assign(guide.style, { left: `${at}px` }); else Object.assign(guide.style, { top: `${at}px` });
          guide.dataset.label = axis === 'col' ? $L('Largeur : {0} ({1} pixels)', dec(((v - 5) / 7).toFixed(2)), Math.round(v)) : $L('Hauteur : {0} ({1} pixels)', dec((v * 0.75).toFixed(2)), Math.round(v));
        };
        let v = base;
        show(v);
        strip.setPointerCapture(e.pointerId);
        const move = (ev: PointerEvent) => { const q = this.local(ev); v = Math.max(0, base + ((axis === 'col' ? q.x : q.y) - from) / this.zoom); show(v); };
        const up = () => {
          strip.removeEventListener('pointermove', move);
          strip.removeEventListener('pointerup', up);
          strip.removeEventListener('pointercancel', up);
          guide.remove();
          if (Math.abs(v - base) > 0.5) { if (axis === 'col') this.doc.setColWidth(lines, v); else this.doc.setRowHeight(lines, v); }
        };
        strip.addEventListener('pointermove', move);
        strip.addEventListener('pointerup', up);
        strip.addEventListener('pointercancel', up);
        return;
      }
      const cell = this.hit(p.x, p.y);
      const i = axis === 'col' ? cell.c : cell.r;
      const g = norm(this.doc.sel.range);
      const anchor = e.shiftKey ? (axis === 'col' ? this.doc.sel.c : this.doc.sel.r) : i;
      if (e.shiftKey) this.selectLines(axis, anchor, i); else this.selectLines(axis, i, i);
      void g;
      strip.setPointerCapture(e.pointerId);
      const move = (ev: PointerEvent) => { const q = this.local(ev); const c = this.hit(q.x, q.y); this.selectLines(axis, anchor, axis === 'col' ? c.c : c.r); };
      const up = () => { strip.removeEventListener('pointermove', move); strip.removeEventListener('pointerup', up); strip.removeEventListener('pointercancel', up); };
      strip.addEventListener('pointermove', move);
      strip.addEventListener('pointerup', up);
      strip.addEventListener('pointercancel', up);
    });
  }
  selectLines(axis: 'col' | 'row', a: number, b: number): void {
    const top = this.topLeft();
    if (axis === 'col') this.selectRange({ r1: 0, c1: a, r2: 1_048_575, c2: b }, { r: Math.max(top.r, 0), c: a });
    else this.selectRange({ r1: a, c1: 0, r2: b, c2: 16_383 }, { r: a, c: Math.max(top.c, 0) });
    this.doc.sel.r = axis === 'col' ? 0 : a;
    this.doc.sel.c = axis === 'col' ? a : 0;
  }

  /** Largeur (hauteur) ajustée au contenu. */
  autofit(axis: 'col' | 'row', i: number, lines?: number[]): void {
    const s = this.sheet, g = this.ctx;
    const targets = lines ?? [i];
    if (axis === 'col') {
      let best = 0;
      for (const [key, cell] of s.cells) {
        const c = key % 16384;
        if (!targets.includes(c)) continue;
        const r = Math.floor(key / 16384);
        if (s.mergeAt(r, c)) continue;
        const text = this.hooks.showFormulas() && cell.f ? '=' + toLocal(cell.f) : formatValue(cell.v, cell.s?.fmt).text;
        if (!text) continue;
        g.font = this.font({ ...cell.s, size: cell.s?.size ?? DEFAULT_SIZE });
        best = Math.max(best, ...text.split('\n').map((l) => g.measureText(l).width / this.zoom));
      }
      this.doc.setColWidth(targets, best ? best + 10 : 72);
    } else {
      let best = 0;
      for (const [key, cell] of s.cells) {
        const r = Math.floor(key / 16384);
        if (!targets.includes(r)) continue;
        const size = (cell.s?.size ?? DEFAULT_SIZE) * (96 / 72);
        let n = 1;
        if (cell.s?.wrap) {
          g.font = this.font({ ...cell.s });
          const text = formatValue(cell.v, cell.s?.fmt).text;
          n = wrapText(g, text, Math.max(10, this.cols.size(key % 16384) * this.zoom - 6 * this.zoom)).length;
        } else n = String(cell.v ?? '').split('\n').length;
        best = Math.max(best, n * size * 1.22 + 6);
      }
      this.doc.setRowHeight(targets, Math.max(21, Math.ceil(best)));
    }
  }

  // ---------- Clavier ----------
  private key(e: KeyboardEvent): void {
    if (e.target !== this.el) return;
    // Graphique sélectionné : Suppr l'enlève, Échap revient aux cellules.
    if (this.chartSel) {
      if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); const id = this.chartSel; this.selectChart(null); this.doc.removeChart(id); return; }
      if (e.key === 'Escape') { e.preventDefault(); this.selectChart(null); return; }
      if (e.key === 'Enter') { e.preventDefault(); this.hooks.onChartEdit(this.chartSel); return; }
      if (!e.ctrlKey && !e.metaKey) this.selectChart(null);
    }
    // Alt+Bas : ouvre la liste déroulante de la cellule.
    if (e.altKey && e.key === 'ArrowDown' && !this.listBtn.hidden) { e.preventDefault(); this.listBtn.click(); return; }
    const d = this.doc;
    const mod = e.ctrlKey || e.metaKey;
    const sel = d.sel;
    const g = norm(sel.range);
    const move = (dr: number, dc: number) => {
      e.preventDefault();
      if (e.shiftKey) {
        // Maj+flèche : on agrandit à partir de la cellule active.
        const end = { r: sel.range.r2, c: sel.range.c2 };
        const tgt = mod ? this.jumpFrom(end, dr, dc) : { r: end.r + dr, c: end.c + dc };
        this.selectRange(this.expandMerges({ r1: sel.r, c1: sel.c, r2: Math.max(0, tgt.r), c2: Math.max(0, tgt.c) }), { r: sel.r, c: sel.c });
        this.scrollToCell(Math.max(0, tgt.r), Math.max(0, tgt.c));
        return;
      }
      if (mod) { const t = this.jumpFrom({ r: sel.r, c: sel.c }, dr, dc); this.select(t.r, t.c); return; }
      // Depuis une fusion, on en sort par le bon côté.
      const m = this.sheet.mergeAt(sel.r, sel.c);
      const r = dr > 0 && m ? m.r2 + 1 : dr < 0 && m ? m.r1 - 1 : sel.r + dr;
      const c = dc > 0 && m ? m.c2 + 1 : dc < 0 && m ? m.c1 - 1 : sel.c + dc;
      this.select(Math.max(0, r), Math.max(0, c));
    };
    switch (e.key) {
      case 'ArrowDown': return move(1, 0);
      case 'ArrowUp': return move(-1, 0);
      case 'ArrowRight': return move(0, 1);
      case 'ArrowLeft': return move(0, -1);
      case 'Enter': e.preventDefault(); this.afterMove(e.shiftKey ? 'up' : 'down'); return;
      case 'Tab': e.preventDefault(); this.afterMove(e.shiftKey ? 'left' : 'right'); return;
      case 'Home': e.preventDefault(); if (mod) this.select(0, 0); else this.select(sel.r, 0, e.shiftKey); return;
      case 'End': if (mod) { e.preventDefault(); const u = this.sheet.used(); this.select(Math.max(0, u.rows), Math.max(0, u.cols), e.shiftKey); } return;
      case 'PageDown': case 'PageUp': {
        e.preventDefault();
        if (e.altKey) { const n = Math.max(1, Math.floor((this.viewW() - this.hw) / (72 * this.zoom))); this.select(sel.r, Math.max(0, sel.c + (e.key === 'PageDown' ? n : -n)), e.shiftKey); return; }
        const n = Math.max(1, Math.floor((this.viewH() - this.hh) / (21 * this.zoom)) - 1);
        this.select(Math.max(0, sel.r + (e.key === 'PageDown' ? n : -n)), sel.c, e.shiftKey);
        return;
      }
      case 'F2': if (e.shiftKey) return; e.preventDefault(); this.startEdit(null, 'edit'); return;
      case 'Delete': e.preventDefault(); d.clear(g); return;
      case 'Backspace': e.preventDefault(); d.clear({ r1: sel.r, c1: sel.c, r2: sel.r, c2: sel.c }); this.startEdit('', 'enter'); return;
      case 'Escape': if (this.marquee) { this.marquee = null; this.schedule(); } return;
      case ' ':
        if (e.shiftKey && !mod) { e.preventDefault(); this.selectLines('row', g.r1, g.r2); return; }
        if (mod && !e.shiftKey) { e.preventDefault(); this.selectLines('col', g.c1, g.c2); return; }
        break;
    }
    if (mod && !e.altKey && e.key.toLowerCase() === 'a') { e.preventDefault(); this.selectRange({ r1: 0, c1: 0, r2: 1_048_575, c2: 16_383 }, { r: sel.r, c: sel.c }); return; }
    // Saisie directe : la touche remplace le contenu de la cellule.
    if (!mod && !e.altKey && e.key.length === 1) {
      e.preventDefault();
      this.startEdit(e.key, 'enter');
      return;
    }
    if (e.key === 'Dead') this.startEdit('', 'enter');
  }
  private jumpFrom(from: { r: number; c: number }, dr: number, dc: number): { r: number; c: number } {
    const save = this.doc.sel;
    this.doc.sel = { ...save, range: { r1: from.r, c1: from.c, r2: from.r, c2: from.c } };
    const t = this.jump(dr, dc);
    this.doc.sel = save;
    return t;
  }

  private editKey(e: KeyboardEvent): void {
    const ed = this.edit;
    if (!ed) return;
    const popupOpen = !this.popup.hidden;
    if (popupOpen && (e.key === 'ArrowDown' || e.key === 'ArrowUp')) {
      e.preventDefault();
      this.popupIndex = (this.popupIndex + (e.key === 'ArrowDown' ? 1 : -1) + this.popupItems.length) % this.popupItems.length;
      this.renderPopup(ed.source === 'bar' ? this.formulaInput : this.editor);
      return;
    }
    if (popupOpen && (e.key === 'Tab' || (e.key === 'Enter' && !e.shiftKey && !e.altKey))) { e.preventDefault(); this.acceptPopup(); return; }
    switch (e.key) {
      case 'Enter':
        if (e.altKey) {
          // Alt+Entrée : retour à la ligne dans la cellule.
          e.preventDefault();
          const t = e.target as HTMLTextAreaElement;
          const p = t.selectionStart;
          t.setRangeText('\n', p, t.selectionEnd, 'end');
          t.dispatchEvent(new Event('input'));
          return;
        }
        e.preventDefault();
        this.commitEdit(e.shiftKey ? 'up' : 'down', e.ctrlKey || e.metaKey);
        return;
      case 'Tab': e.preventDefault(); this.commitEdit(e.shiftKey ? 'left' : 'right'); return;
      case 'Escape': e.preventDefault(); this.cancelEdit(); return;
      case 'F2': e.preventDefault(); ed.mode = ed.mode === 'enter' ? 'edit' : 'enter'; return;
      case 'F4': {
        // A1 → $A$1 → A$1 → $A1 → A1, sur la référence où se trouve le curseur.
        e.preventDefault();
        const t = e.target as HTMLTextAreaElement;
        const pos = t.selectionStart;
        const re = /\$?[A-Za-z]{1,3}\$?\d+/g;
        let m: RegExpExecArray | null;
        while ((m = re.exec(t.value))) {
          if (pos < m.index || pos > m.index + m[0].length) continue;
          const p = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(m[0])!;
          const state = (p[1] ? 2 : 0) + (p[3] ? 1 : 0);
          const next = [[true, true], [false, true], [true, false], [false, false]][[3, 2, 1, 0].indexOf(state)];
          const ref = `${next[0] ? '$' : ''}${p[2]}${next[1] ? '$' : ''}${p[4]}`;
          t.setRangeText(ref, m.index, m.index + m[0].length, 'end');
          t.dispatchEvent(new Event('input'));
          return;
        }
        return;
      }
      case 'ArrowDown': case 'ArrowUp': case 'ArrowLeft': case 'ArrowRight':
        // Mode « Entrer » (saisie commencée en tapant) : les flèches valident et déplacent, comme dans Excel.
        if (ed.mode === 'enter' && ed.source === 'cell' && !this.pointable()) {
          e.preventDefault();
          this.commitEdit(({ ArrowDown: 'down', ArrowUp: 'up', ArrowLeft: 'left', ArrowRight: 'right' } as const)[e.key]);
        }
        return;
    }
  }

  // ---------- Zoom au pincement (écran tactile) ----------
  private pinch(): void {
    let d0 = 0, z0 = 1;
    const dist = (t: TouchList) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
    this.scroller.addEventListener('touchstart', (e) => { if (e.touches.length === 2) { d0 = dist(e.touches); z0 = this.zoom; } }, { passive: true });
    this.scroller.addEventListener('touchmove', (e) => {
      if (e.touches.length !== 2 || !d0) return;
      e.preventDefault();
      const z = z0 * dist(e.touches) / d0;
      if (Math.abs(z - this.zoom) > 0.02) { this.setZoom(z); this.el.dispatchEvent(new CustomEvent('zoom')); }
    }, { passive: false });
    this.scroller.addEventListener('touchend', (e) => { if (e.touches.length < 2) d0 = 0; });
    this.scroller.addEventListener('wheel', (e) => {
      if (!e.ctrlKey) return;
      e.preventDefault();
      this.setZoom(this.zoom * (e.deltaY < 0 ? 1.1 : 1 / 1.1));
      this.el.dispatchEvent(new CustomEvent('zoom'));
    }, { passive: false });
  }

  /** Nom de la sélection pour la zone Nom (« B3 » ou « 3L x 2C » pendant un glissement). */
  selectionName(): string {
    const g = norm(this.doc.sel.range);
    if (g.r1 === 0 && g.r2 >= 1_048_575 && g.c1 === 0 && g.c2 >= 16_383) return $L('Tout');
    return cellName(this.doc.sel.r, this.doc.sel.c);
  }
}

function wrapText(g: CanvasRenderingContext2D, text: string, width: number): string[] {
  const out: string[] = [];
  for (const para of text.split('\n')) {
    const words = para.split(/(\s+)/);
    let line = '';
    for (const w of words) {
      const test = line + w;
      if (g.measureText(test).width <= width || !line) line = test;
      else { out.push(line.trimEnd()); line = w.trimStart(); }
      // Mot plus long que la cellule : coupé.
      while (g.measureText(line).width > width && line.length > 1) {
        let k = line.length - 1;
        while (k > 1 && g.measureText(line.slice(0, k)).width > width) k--;
        out.push(line.slice(0, k));
        line = line.slice(k);
      }
    }
    out.push(line);
  }
  return out;
}

/** Découpe les arguments déjà tapés (pour savoir lequel est en cours). */
function splitArgs(s: string): string[] {
  const out = [''];
  let depth = 0, q = false;
  for (const ch of s) {
    if (ch === '"') q = !q;
    if (!q && ch === '(') depth++;
    if (!q && ch === ')') depth--;
    if (!q && depth === 0 && (ch === ';' || ch === ARG_SEP)) { out.push(''); continue; }
    out[out.length - 1] += ch;
  }
  return out;
}

function parseLike(t: string): unknown {
  const n = t.replace(/[\s\u00a0\u202f]/g, '').replace(',', '.');
  return n !== '' && !Number.isNaN(Number(n)) ? Number(n) : null;
}
