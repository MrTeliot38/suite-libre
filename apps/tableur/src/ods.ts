// Classeurs OpenDocument (.ods, LibreOffice) : lecture et écriture.
// SPDX-License-Identifier: MPL-2.0
import { $L, dec, many } from '@suite/ui/i18n';
import { bakePicture, hasFx, type PicFx } from '@suite/ui';
import { PIC_MARK } from './xlsx-extra';
import JSZip from 'jszip';
import { Sheet, Workbook, CellError, colName, colIndex, styleKey, parseCellName, type Cell, type Style, type Border, type BorderStyle, type Validation, type ValidKind, type CondOp, type FilterCrit, type Range, DEFAULT_COL_W, DEFAULT_ROW_H } from './model';
import { applyFilter } from './doc';
import { pivotsToJson, pivotsFromJson } from './pivot';
import { condXml, condStyleXml, readCond, chartObjectXml, readChartObject } from './ods-extra';
import { engineFor } from './xlsx-extra';
import { quoteSheet, parse, canSpill, type Node } from './formula';
import { esc, parseXml, kids, kid, all } from './xlsx';
import { nameProblem, type Permission, type DefinedName } from './model';
import { odfAddress, parseOdfAddress } from './ods-extra';
import { dateToSerial, serialToParts, isDateFormat } from './numfmt';
import type { ReadResult } from './xlsx';

const NS = {
  table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0', office: 'urn:oasis:names:tc:opendocument:xmlns:office:1.0',
  style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0', fo: 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
  text: 'urn:oasis:names:tc:opendocument:xmlns:text:1.0', number: 'urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0',
  svg: 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0', xlink: 'http://www.w3.org/1999/xlink',
  draw: 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0',
};
const a = (el: Element | undefined, ns: keyof typeof NS, name: string) => el?.getAttributeNS(NS[ns], name) ?? null;

/** Longueur ODF (« 2.258cm », « 0.178in », « 12pt ») en pixels. */
function lengthPx(v: string | null): number | null {
  if (!v) return null;
  const m = /^([\d.]+)(cm|mm|in|pt|pc|px)$/.exec(v.trim());
  if (!m) return null;
  const n = parseFloat(m[1]);
  const f = { cm: 96 / 2.54, mm: 96 / 25.4, in: 96, pt: 96 / 72, pc: 16, px: 1 }[m[2] as 'cm'];
  return Math.round(n * f);
}
const pxToCm = (px: number) => `${(px * 2.54 / 96).toFixed(3)}cm`;
/** Position d'un cadre en pixels de feuille (cellule d'ancrage éventuelle + décalage). */
function frameBox(s: Sheet, el: Element, r: number, c: number): { x: number; y: number; w: number; h: number } {
  let x = lengthPx(a(el, 'svg', 'x')) ?? 0, y = lengthPx(a(el, 'svg', 'y')) ?? 0;
  if (r >= 0) { for (let i = 0; i < c; i++) x += s.colWidth(i); for (let i = 0; i < r; i++) y += s.rowH.get(i) ?? DEFAULT_ROW_H; }
  return { x, y, w: Math.max(4, lengthPx(a(el, 'svg', 'width')) ?? 200), h: Math.max(4, lengthPx(a(el, 'svg', 'height')) ?? 150) };
}

function parseBorder(v: string | null): Border | undefined {
  if (!v || v === 'none') return undefined;
  const parts = v.split(/\s+/);
  const width = lengthPx(parts.find((p) => /\d/.test(p) && /(cm|mm|in|pt|px)$/.test(p)) ?? '') ?? 1;
  const kind = parts.find((p) => /^(solid|dashed|dotted|double|groove|ridge|inset|outset|dash-dot|dash-dot-dot)$/.test(p)) ?? 'solid';
  const color = parts.find((p) => p.startsWith('#')) ?? '#000000';
  const style: BorderStyle = kind === 'double' ? 'double' : kind === 'dotted' ? 'dotted' : kind.startsWith('dash') ? 'dashed' : width >= 3 ? 'thick' : width >= 2 ? 'medium' : 'thin';
  return { style, color };
}

// ---------- Lecture ----------
export async function readOds(data: ArrayBuffer): Promise<ReadResult> {
  const zip = await JSZip.loadAsync(data);
  const content = await zip.file('content.xml')?.async('string');
  if (!content) throw new Error($L('content.xml manquant'));
  const stylesXml = await zip.file('styles.xml')?.async('string');
  const doc = parseXml(content);
  const warnings: string[] = [];
  // Formats de nombre (styles de données), puis styles de cellules.
  const dataStyles = new Map<string, string>();
  const cellStyles = new Map<string, Style>();
  const colWidths = new Map<string, number>();
  const rowHeights = new Map<string, number>();
  const roots = [doc, ...(stylesXml ? [parseXml(stylesXml)] : [])];
  for (const root of roots) {
    for (const kind of ['number-style', 'percentage-style', 'currency-style', 'date-style', 'time-style', 'text-style', 'boolean-style']) {
      for (const el of all(root, kind)) {
        const name = a(el, 'style', 'name');
        if (name) dataStyles.set(name, dataStyleToCode(el, kind));
      }
    }
  }
  const parents = new Map<string, string>();
  for (const root of roots) for (const st of all(root, 'style')) {
    const name = a(st, 'style', 'name');
    const family = a(st, 'style', 'family');
    if (!name) continue;
    if (family === 'table-column') { const w = lengthPx(a(kid(st, 'table-column-properties'), 'style', 'column-width')); if (w !== null) colWidths.set(name, w); continue; }
    if (family === 'table-row') {
      const p = kid(st, 'table-row-properties');
      const h = lengthPx(a(p, 'style', 'row-height'));
      if (h !== null && a(p, 'style', 'use-optimal-row-height') !== 'true') rowHeights.set(name, h);
      continue;
    }
    if (family !== 'table-cell') continue;
    const parent = a(st, 'style', 'parent-style-name');
    if (parent) parents.set(name, parent);
    const s: Style = {};
    const tp = kid(st, 'text-properties');
    if (tp) {
      if (a(tp, 'fo', 'font-weight') === 'bold' || +(a(tp, 'fo', 'font-weight') ?? 0) >= 600) s.bold = true;
      if (a(tp, 'fo', 'font-style') === 'italic') s.italic = true;
      const u = a(tp, 'style', 'text-underline-style'); if (u && u !== 'none') s.underline = true;
      const l = a(tp, 'style', 'text-line-through-style'); if (l && l !== 'none') s.strike = true;
      const col = a(tp, 'fo', 'color'); if (col && col.toLowerCase() !== '#000000') s.color = col.toUpperCase();
      const size = a(tp, 'fo', 'font-size'); if (size && size.endsWith('pt') && parseFloat(size) !== 11 && parseFloat(size) !== 10) s.size = parseFloat(size);
      const font = a(tp, 'style', 'font-name') ?? a(tp, 'fo', 'font-family');
      if (font && !/^(Calibri|Liberation Sans|Arial)$/i.test(font)) s.font = font.replace(/^'|'$/g, '');
    }
    const cp = kid(st, 'table-cell-properties');
    if (cp) {
      const bg = a(cp, 'fo', 'background-color'); if (bg && bg !== 'transparent') s.fill = bg.toUpperCase();
      const all4 = parseBorder(a(cp, 'fo', 'border'));
      const bt = parseBorder(a(cp, 'fo', 'border-top')) ?? all4, bb = parseBorder(a(cp, 'fo', 'border-bottom')) ?? all4;
      const bl = parseBorder(a(cp, 'fo', 'border-left')) ?? all4, br = parseBorder(a(cp, 'fo', 'border-right')) ?? all4;
      if (bt) s.bt = bt; if (bb) s.bb = bb; if (bl) s.bl = bl; if (br) s.br = br;
      if (a(cp, 'fo', 'wrap-option') === 'wrap') s.wrap = true;
      if (a(cp, 'style', 'cell-protect') === 'none') s.unlocked = true;
      const va = a(cp, 'style', 'vertical-align'); if (va === 'middle') s.v = 'middle'; else if (va === 'top') s.v = 'top';
    }
    const pp = kid(st, 'paragraph-properties');
    const ta = a(pp, 'fo', 'text-align');
    if (ta === 'center') s.h = 'center'; else if (ta === 'end' || ta === 'right') s.h = 'right'; else if (ta === 'start' || ta === 'left') s.h = 'left';
    const ds = a(st, 'style', 'data-style-name');
    if (ds && dataStyles.get(ds) && dataStyles.get(ds) !== 'General') s.fmt = dataStyles.get(ds);
    cellStyles.set(name, s);
  }
  // Héritage des styles parents (styles nommés de styles.xml).
  const resolved = new Map<string, Style | undefined>();
  const resolve = (name: string | null, depth = 0): Style | undefined => {
    if (!name || depth > 10) return undefined;
    if (resolved.has(name)) return resolved.get(name);
    const own = cellStyles.get(name);
    const p = parents.get(name);
    const merged = { ...(p ? resolve(p, depth + 1) : {}), ...own };
    const out = Object.keys(merged).length ? merged : undefined;
    resolved.set(name, out);
    return out;
  };

  // Validations des données (listes, nombres…), appliquées ensuite aux cellules qui les citent.
  const validations = new Map<string, Omit<Validation, 'range'>>();
  for (const v of all(doc, 'content-validation')) {
    const name = a(v, 'table', 'name');
    const parsed = name ? parseValidation(a(v, 'table', 'condition') ?? '') : null;
    if (!name || !parsed) continue;
    parsed.blank = a(v, 'table', 'allow-empty-cell') !== 'false';
    const em = kid(v, 'error-message');
    parsed.strict = !em || (a(em, 'table', 'message-type') ?? 'stop') === 'stop';
    const msg = em ? kids(em, 'p').map(paraText).join('\n') : '';
    if (msg) parsed.error = msg;
    validations.set(name, parsed);
  }
  const wb = new Workbook(false);
  let unsupported = 0;
  for (const t of all(doc, 'table')) {
    if (t.parentElement?.localName !== 'spreadsheet') continue;
    const sheet = new Sheet((a(t, 'table', 'name') ?? $L('Feuil{0}', wb.sheets.length + 1)).slice(0, 31));
    const marks = new Map<string, Map<number, number[]>>();
    const mark = (name: string, r: number, c: number, n: number) => {
      let byCol = marks.get(name);
      if (!byCol) marks.set(name, (byCol = new Map()));
      for (let k = 0; k < n; k++) { let list = byCol.get(c + k); if (!list) byCol.set(c + k, (list = [])); list.push(r); }
    };
    if (a(t, 'table', 'protected') === 'true') {
      const key = a(t, 'table', 'protection-key'), opt = kids(t, 'table-protection')[0];
      const allow = ODF_PERMS.filter(([, n]) => opt && Array.from(opt.attributes).some((x) => x.localName === n && x.value === 'true')).map(([k]) => k);
      sheet.protect = { allow, ...(key ? { odf: key } : {}) };
    }
    for (const piece of (a(t, 'table', 'print-ranges') ?? '').match(/(?:'(?:[^']|'')*'|[^\s'])+/g) ?? []) { const p = parseOdfAddress(piece); if (p) sheet.printArea.push(p.g); }
    const depth = (el: Element, tag: string) => { let n = 0, folded = false; for (let p = el.parentElement; p && p !== t; p = p.parentElement) if (p.localName === tag) { n++; if (a(p, 'table', 'display') === 'false') folded = true; } return { n, folded }; };
    // Cellules remplies par une formule matricielle : clé → clé de la formule.
    const spilled = new Map<number, number>();
    const colStyles: (string | null)[] = [];
    let c0 = 0;
    for (const col of all(t, 'table-column')) {
      const n = Math.min(+(a(col, 'table', 'number-columns-repeated') ?? 1), 16384 - c0);
      const w = colWidths.get(a(col, 'table', 'style-name') ?? '');
      const plan = depth(col, 'table-column-group');
      const hidden = a(col, 'table', 'visibility') === 'collapse' && !plan.folded;
      for (let k = 0; k < n && c0 + k < 1024; k++) {
        if (plan.n) { sheet.colLevel.set(c0 + k, plan.n); if (plan.folded) sheet.foldedCols.add(c0 + k); }
        if (hidden) sheet.colW.set(c0 + k, 0);
        else if (w !== undefined && Math.abs(w - DEFAULT_COL_W) > 1 && n < 200) sheet.colW.set(c0 + k, w);
        colStyles[c0 + k] = a(col, 'table', 'default-cell-style-name');
      }
      c0 += n;
    }
    // Images et objets : dans <table:shapes> (position absolue) ou ancrés à une cellule (position relative).
    const frames: { el: Element; r: number; c: number }[] = kids(kid(t, 'shapes'), 'frame').map((el) => ({ el, r: -1, c: -1 }));
    let r = 0;
    const rows = all(t, 'table-row');
    for (const row of rows) {
      const repeat = +(a(row, 'table', 'number-rows-repeated') ?? 1);
      const h = rowHeights.get(a(row, 'table', 'style-name') ?? '');
      const cells = kids(row, 'table-cell').concat(kids(row, 'covered-table-cell')).length ? Array.from(row.children).filter((e) => e.localName === 'table-cell' || e.localName === 'covered-table-cell') : [];
      const hasContent = cells.some((e) => e.children.length || a(e, 'office', 'value-type') || a(e, 'table', 'formula') || a(e, 'table', 'content-validation-name')
        || a(e, 'table', 'number-columns-spanned') || a(e, 'table', 'number-rows-spanned') || (repeat <= 200 && resolve(a(e, 'table', 'style-name'))));
      // Les longues suites de lignes vides (jusqu'en bas de la feuille) ne sont pas recopiées.
      const times = hasContent ? Math.min(repeat, 1000) : 1;
      const plan = depth(row, 'table-row-group');
      if (plan.n) for (let k = 0; k < Math.min(repeat, 5000); k++) { sheet.rowLevel.set(r + k, plan.n); if (plan.folded) sheet.foldedRows.add(r + k); }
      if (row.parentElement?.localName === 'table-header-rows') sheet.page.titleRows = { r1: sheet.page.titleRows?.r1 ?? r, r2: r + repeat - 1 };
      for (let k = 0; k < times; k++) {
        if (a(row, 'table', 'visibility') === 'collapse' && !plan.folded) sheet.rowH.set(r + k, 0);
        else if (h !== undefined && Math.abs(h - DEFAULT_ROW_H) > 1 && (hasContent || repeat < 100)) sheet.rowH.set(r + k, h);
        if (hasContent) readRow(cells, sheet, r + k, colStyles, resolve, mark, k === 0 ? frames : null, spilled);
      }
      r += repeat;
      if (r > 1_048_576) break;
    }
    // Plages de validation : suites de lignes consécutives, regroupées par colonnes voisines identiques.
    for (const [name, byCol] of marks) {
      const v = validations.get(name);
      if (!v) continue;
      const runs: Range[] = [];
      for (const [c, rowsList] of [...byCol].sort((x, y) => x[0] - y[0])) {
        rowsList.sort((x, y) => x - y);
        let start = rowsList[0], prev = rowsList[0];
        const flush = () => {
          const last = runs.find((g) => g.r1 === start && g.r2 === prev && g.c2 === c - 1);
          if (last) last.c2 = c; else runs.push({ r1: start, c1: c, r2: prev, c2: c });
        };
        for (const rr of rowsList.slice(1)) { if (rr === prev + 1) { prev = rr; continue; } flush(); start = prev = rr; }
        flush();
      }
      for (const g of runs) sheet.validations.push({ ...structuredClone(v), range: g });
    }
    // Mise en forme conditionnelle (extension de LibreOffice).
    for (const g of all(t, 'sparkline-group')) {
      const val = (el: Element, n: string) => Array.from(el.attributes).find((x) => x.localName === n)?.value;
      const type = val(g, 'type');
      for (const sp of all(g, 'sparkline')) {
        const at = parseOdfAddress(val(sp, 'cell-address') ?? ''), d = parseOdfAddress(val(sp, 'data-range') ?? '');
        if (at && d) sheet.sparklines.push({ r: at.g.r1, c: at.g.c1, kind: type === 'column' ? 'column' : type === 'stacked' ? 'winLoss' : 'line', data: `${quoteSheet(d.sheet)}!${colName(d.g.c1)}${d.g.r1 + 1}:${colName(d.g.c2)}${d.g.r2 + 1}`,
          ...(val(g, 'color-series') ? { color: val(g, 'color-series') } : {}), ...(val(g, 'markers') === 'true' ? { markers: true } : {}) });
      }
    }
    try { readCond(t, sheet, resolve); } catch { warnings.push($L('certaines règles de la feuille « {0} » n’ont pas pu être lues', sheet.name)); }
    for (const f of frames) {
      // Graphique : objet intégré (l'image qui l'accompagne n'est qu'un aperçu).
      const obj = kid(f.el, 'object');
      if (obj) {
        const dir = (a(obj, 'xlink', 'href') ?? '').replace(/^\.\//, '').replace(/\/$/, '');
        const xml = dir ? await zip.file(`${dir}/content.xml`)?.async('string') : undefined;
        const ch = xml ? readChartObject(xml, sheet.name) : null;
        if (!ch) { unsupported++; continue; }
        const box = frameBox(sheet, f.el, f.r, f.c);
        sheet.charts.push({ ...ch, id: `ch${sheet.charts.length + 1}${Math.random().toString(36).slice(2, 6)}`, ...box, w: Math.max(120, box.w), h: Math.max(90, box.h) });
        continue;
      }
      const img = kid(f.el, 'image');
      const href = img ? a(img, 'xlink', 'href') : null;
      if (!href) { unsupported++; continue; }
      const path = href.replace(/^\.\//, '');
      const ext = path.split('.').pop()?.toLowerCase() ?? '';
      const type = ext === 'png' ? 'image/png' : ext === 'jpg' || ext === 'jpeg' ? 'image/jpeg' : ext === 'gif' ? 'image/gif' : ext === 'webp' ? 'image/webp' : ext === 'svg' ? 'image/svg+xml' : '';
      const data = type ? await zip.file(path)?.async('base64') : undefined;
      if (!data) { unsupported++; continue; }
      const box = frameBox(sheet, f.el, f.r, f.c);
      const t = kid(f.el, 'title')?.textContent ?? '', desc = kid(f.el, 'desc')?.textContent || undefined;
      const id = `img${sheet.images.length + 1}${Math.random().toString(36).slice(2, 6)}`;
      let meta: { fx?: PicFx; w?: number; h?: number; orig?: string; anchor?: 'fixed' } | null = null;
      if (t.startsWith(PIC_MARK)) { try { meta = JSON.parse(t.slice(PIC_MARK.length)); } catch { /* titre ordinaire */ } }
      const orig = meta?.orig ? await zip.file(`Pictures/${meta.orig}`)?.async('base64') : undefined;
      if (meta && orig) {
        // Image retouchée par le Tableur : image d'origine et réglages.
        const otype = /\.jpe?g$/.test(meta.orig!) ? 'image/jpeg' : meta.orig!.endsWith('.gif') ? 'image/gif' : 'image/png';
        sheet.images.push({ id, src: `data:${otype};base64,${orig}`, name: desc, ...box, w: meta.w ?? box.w, h: meta.h ?? box.h, fx: meta.fx ?? null, ...(meta.anchor ? { anchor: meta.anchor } : {}) });
      } else {
        // Image de LibreOffice : ancrée à la cellule (elle suit) ou à la page (elle reste fixe).
        const fixed = meta ? meta.anchor === 'fixed' : f.r < 0;
        sheet.images.push({ id, src: `data:${type};base64,${data}`, name: meta ? desc : desc ?? (t || undefined), ...box, ...(fixed ? { anchor: 'fixed' as const } : {}) });
      }
    }
    wb.sheets.push(sheet);
  }
  if (!wb.sheets.length) wb.sheets.push(new Sheet($L('Feuil1')));
  // Volets figés, quadrillage et feuille active (settings.xml).
  let active = 0;
  const setXml = await zip.file('settings.xml')?.async('string');
  if (setXml) {
    const items = (el: Element) => new Map(kids(el, 'config-item').map((x) => [Array.from(x.attributes).find((y) => y.localName === 'name')?.value ?? '', x.textContent ?? '']));
    const nameOf = (el: Element) => Array.from(el.attributes).find((y) => y.localName === 'name')?.value ?? '';
    for (const map of all(parseXml(setXml), 'config-item-map-named')) {
      if (nameOf(map) !== 'Tables') continue;
      for (const e of kids(map, 'config-item-map-entry')) {
        const sh = wb.sheet(nameOf(e)), it = items(e);
        if (!sh) continue;
        if (it.get('HorizontalSplitMode') === '2') sh.frozenCols = Number(it.get('HorizontalSplitPosition') ?? 0) || 0;
        if (it.get('VerticalSplitMode') === '2') sh.frozenRows = Number(it.get('VerticalSplitPosition') ?? 0) || 0;
        if (it.get('ShowGrid') === 'false') sh.gridlines = false;
      }
    }
    const act = all(parseXml(setXml), 'config-item').find((x) => nameOf(x) === 'ActiveTable')?.textContent;
    active = Math.max(0, wb.sheets.findIndex((s) => s.name === act));
  }
  // Noms définis.
  for (const el of [...all(doc, 'named-range'), ...all(doc, 'named-expression')]) {
    const name = a(el, 'table', 'name') ?? '', host = el.parentElement?.parentElement;
    const addr = a(el, 'table', 'cell-range-address'), expr = a(el, 'table', 'expression');
    const p = addr ? parseOdfAddress(addr) : null;
    const ref = p ? `${quoteSheet(p.sheet)}!$${colName(p.g.c1)}$${p.g.r1 + 1}${p.g.r1 === p.g.r2 && p.g.c1 === p.g.c2 ? '' : `:$${colName(p.g.c2)}$${p.g.r2 + 1}`}` : expr ? odfFormulaToEn(expr) : '';
    if (!name || !ref || nameProblem(name)) continue;
    wb.names.push({ name, ref, ...(host?.localName === 'table' ? { sheet: a(host, 'table', 'name') ?? undefined } : {}) });
  }
  const metaXml = await zip.file('meta.xml')?.async('string');
  const tcdMeta = metaXml ? all(parseXml(metaXml), 'user-defined').find((e) => e.getAttributeNS('urn:oasis:names:tc:opendocument:xmlns:meta:1.0', 'name') === 'TableurTCD') : undefined;
  if (tcdMeta?.textContent) pivotsFromJson(wb.sheets, tcdMeta.textContent);
  // Filtres automatiques (plages de base de données avec boutons).
  for (const dr of all(doc, 'database-range')) {
    if (a(dr, 'table', 'display-filter-buttons') !== 'true') continue;
    const addr = a(dr, 'table', 'target-range-address') ?? '';
    const m = /^\$?('(?:[^']|'')+'|[^.]+)\.\$?([A-Z]+)\$?(\d+):(?:\$?(?:'(?:[^']|'')+'|[^.]+)\.)?\$?([A-Z]+)\$?(\d+)$/.exec(addr);
    if (!m) continue;
    const sh = wb.sheet(m[1].replace(/^'(.*)'$/, '$1').replace(/''/g, "'"));
    if (!sh) continue;
    const range = { r1: +m[3] - 1, c1: colIndex(m[2]), r2: +m[5] - 1, c2: colIndex(m[4]) };
    const cols: Record<number, FilterCrit> = {};
    for (const fc of all(dr, 'filter-condition')) {
      const c = range.c1 + Number(a(fc, 'table', 'field-number') ?? 0);
      const op = a(fc, 'table', 'operator') ?? '=';
      const items = kids(fc, 'filter-set-item').map((x) => a(x, 'table', 'value') ?? '');
      const value = a(fc, 'table', 'value') ?? '';
      if (items.length || (op === '=' && !cols[c])) { cols[c] = { values: items.length ? items : [value] }; continue; }
      const OPS: Record<string, CondOp> = { '>': 'gt', '>=': 'ge', '<': 'lt', '<=': 'le', '=': 'eq', '!=': 'ne', contains: 'contains', '!contains': 'notContains', begins: 'begins', ends: 'ends' };
      const k = OPS[op];
      if (!k) continue;
      // Deux conditions sur la même colonne (≥ et ≤) : « entre ».
      const prev = cols[c];
      if (prev?.op === 'ge' && k === 'le') cols[c] = { op: 'between', a: prev.a, b: dec(value) };
      else cols[c] = { op: k, a: dec(value) };
    }
    sh.autoFilter = { range, cols };
    applyFilter(sh);
  }
  if (unsupported) warnings.push($L('{0} objet{1} (forme, image d’un format non pris en charge…) ne {2} pas affiché{3}', unsupported, many(unsupported) ? 's' : '', unsupported > 1 ? 'sont' : 'est', many(unsupported) ? 's' : ''));
  return { wb, warnings, active };
}

function readRow(cells: Element[], sheet: Sheet, r: number, colStyles: (string | null)[], resolve: (n: string | null) => Style | undefined,
  mark: (name: string, r: number, c: number, n: number) => void, frames: { el: Element; r: number; c: number }[] | null, spilled: Map<number, number>): void {
  let c = 0;
  for (const e of cells) {
    if (frames) for (const fr of kids(e, 'frame')) frames.push({ el: fr, r, c });
    const ann = kid(e, 'annotation');
    const note = ann ? kids(ann, 'p').map(paraText).join('\n').replace(/\s+$/, '') : '';
    const repeat = Math.min(+(a(e, 'table', 'number-columns-repeated') ?? 1), 16384 - c);
    const dv = a(e, 'table', 'content-validation-name');
    if (dv) mark(dv, r, c, Math.min(repeat, 256));
    const covered = e.localName === 'covered-table-cell';
    const type = a(e, 'office', 'value-type');
    const formula = a(e, 'table', 'formula');
    const styleName = a(e, 'table', 'style-name') ?? colStyles[c] ?? null;
    const style = resolve(styleName);
    let v: Cell['v'] = null;
    if (!covered) {
      if (type === 'float' || type === 'percentage' || type === 'currency') v = parseFloat(a(e, 'office', 'value') ?? '0');
      else if (type === 'date') v = odfDate(a(e, 'office', 'date-value') ?? '');
      else if (type === 'time') v = odfTime(a(e, 'office', 'time-value') ?? '');
      else if (type === 'boolean') v = a(e, 'office', 'boolean-value') === 'true';
      else if (type === 'string' || !type) {
        const sv = a(e, 'office', 'string-value');
        const txt = sv ?? kids(e, 'p').map(paraText).join('\n');
        v = txt === '' && !type ? null : txt;
      }
      if (typeof v === 'string' && formula && /^(Err:|#)/.test(v)) v = new CellError('#VALUE!');
    }
    const matrix = !!a(e, 'table', 'number-matrix-rows-spanned') && !!formula;
    if (matrix) for (let i = 0; i < Number(a(e, 'table', 'number-matrix-rows-spanned')); i++) for (let j = 0; j < Number(a(e, 'table', 'number-matrix-columns-spanned') ?? 1); j++) if (i || j) spilled.set(Sheet.key(r + i, c + j), Sheet.key(r, c));
    const f = formula && !covered ? odfFormulaToEn(formula) : undefined;
    const content = v !== null || f !== undefined || note || (style && repeat < 50);
    if (content) for (let k = 0; k < (v !== null || f !== undefined || note ? Math.min(repeat, 1000) : repeat); k++) {
      const cell: Cell = { v };
      if (f !== undefined) cell.f = f;
      if (matrix && !k) { if (!canSpill(safeParse(f!))) cell.a = true; }
      if (style) cell.s = { ...style };
      if (note) cell.n = note;
      const from = spilled.get(Sheet.key(r, c + k));
      if (from !== undefined && f === undefined) cell.sp = from;
      sheet.cells.set(Sheet.key(r, c + k), cell);
    }
    const cs = +(a(e, 'table', 'number-columns-spanned') ?? 1), rs = +(a(e, 'table', 'number-rows-spanned') ?? 1);
    if (!covered && (cs > 1 || rs > 1)) sheet.merges.push({ r1: r, c1: c, r2: r + rs - 1, c2: c + cs - 1 });
    c += repeat;
  }
}

function paraText(p: Element): string {
  let out = '';
  for (const n of Array.from(p.childNodes)) {
    if (n.nodeType === 3) out += n.textContent;
    else if (n.nodeType === 1) {
      const el = n as Element;
      if (el.localName === 's') out += ' '.repeat(+(a(el, 'text', 'c') ?? 1));
      else if (el.localName === 'tab') out += '\t';
      else if (el.localName === 'line-break') out += '\n';
      else out += paraText(el);
    }
  }
  return out;
}
function odfDate(s: string): number | string {
  const m = /^(-?\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d):(\d\d(?:\.\d+)?))?/.exec(s);
  if (!m) return s;
  return dateToSerial(+m[1], +m[2], +m[3]) + (m[4] ? (+m[4] * 3600 + +m[5] * 60 + parseFloat(m[6])) / 86400 : 0);
}
function odfTime(s: string): number {
  const m = /^-?PT?(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?$/.exec(s.replace(/^-?P(\d+D)?T/, 'PT'));
  if (!m) return 0;
  const days = /P(\d+)D/.exec(s)?.[1];
  return (+(days ?? 0)) + ((+(m[1] ?? 0)) * 3600 + (+(m[2] ?? 0)) * 60 + parseFloat(m[3] ?? '0')) / 86400;
}

/** Format de données ODF → code de format à la manière d'Excel. */
function dataStyleToCode(el: Element, kind: string): string {
  if (kind === 'boolean-style') return 'General';
  if (kind === 'text-style') return '@';
  let out = '';
  for (const ch of Array.from(el.children)) {
    const n = ch.localName;
    const long = a(ch, 'number', 'style') === 'long';
    if (n === 'number' || n === 'scientific-number' || n === 'fraction') {
      const dec = +(a(ch, 'number', 'decimal-places') ?? 0);
      const minInt = +(a(ch, 'number', 'min-integer-digits') ?? 1);
      const group = a(ch, 'number', 'grouping') === 'true';
      out += (group ? '#,##' : '') + '0'.repeat(Math.max(1, minInt)).slice(group ? 0 : 0) + (dec ? '.' + '0'.repeat(dec) : '');
      if (group) out = out.replace('#,##00', '#,##0');
      if (n === 'scientific-number') out += 'E+00';
    } else if (n === 'text') out += /^[\s%€$£.,:/-]*$/.test(ch.textContent ?? '') ? ch.textContent : `"${ch.textContent}"`;
    else if (n === 'currency-symbol') out += ch.textContent?.trim() ? (/^[€$£]$/.test(ch.textContent) ? ch.textContent : `"${ch.textContent}"`) : '';
    else if (n === 'day') out += long ? 'dd' : 'd';
    else if (n === 'month') out += a(ch, 'number', 'textual') === 'true' ? (long ? 'mmmm' : 'mmm') : long ? 'mm' : 'm';
    else if (n === 'year') out += long ? 'yyyy' : 'yy';
    else if (n === 'day-of-week') out += long ? 'dddd' : 'ddd';
    else if (n === 'hours') out += long ? 'hh' : 'h';
    else if (n === 'minutes') out += long ? 'mm' : 'mm';
    else if (n === 'seconds') out += long ? 'ss' : 'ss';
    else if (n === 'am-pm') out += 'AM/PM';
  }
  if (kind === 'time-style' && a(el, 'number', 'truncate-on-overflow') === 'false') out = out.replace(/^h+/, (h) => `[${h}]`);
  if (kind === 'percentage-style' && !out.includes('%')) out += '%';
  return out.trim() || 'General';
}

/** Fonctions récentes : nommées « COM.MICROSOFT.… » dans les fichiers OpenDocument. */
const MS_FUNCS = new Set(['IFS', 'SWITCH', 'CONCAT', 'TEXTJOIN', 'MAXIFS', 'MINIFS', 'XLOOKUP', 'UNIQUE', 'SORT', 'SORTBY', 'FILTER', 'SEQUENCE', 'LET', 'STDEV.S', 'STDEV.P', 'RANK.EQ', 'PERCENTILE.INC', 'QUARTILE.INC']);
const ODF_PERMS: [Permission, string][] = [['insertColumns', 'insert-columns'], ['insertRows', 'insert-rows'], ['deleteColumns', 'delete-columns'], ['deleteRows', 'delete-rows'], ['autoFilter', 'use-autofilter'],
  ['formatCells', 'format-cells'], ['formatColumns', 'format-columns'], ['formatRows', 'format-rows'], ['sort', 'sort'], ['objects', 'edit-objects']];
/** Adresse absolue (« $Feuil1.$E$2:$Feuil1.$E$5 ») : sans les $, un nom se décale selon la cellule qui l'utilise. */
const odfAbsolute = (ref: string, sheet: string) => {
  const p = parseOdfAddress(odfAddress(ref, sheet))!, name = /^\w+$/.test(p.sheet) ? p.sheet : `'${p.sheet.replace(/'/g, "''")}'`;
  const at = (r: number, c: number) => `$${name}.$${colName(c)}$${r + 1}`;
  return at(p.g.r1, p.g.c1) + (p.g.r1 === p.g.r2 && p.g.c1 === p.g.c2 ? '' : `:${at(p.g.r2, p.g.c2)}`);
};
/** « A9# » n'existe pas en OpenDocument : on écrit la plage réellement remplie. */
function spillRefs(f: string, s: Sheet, wb: Workbook): string {
  if (!/\d#/.test(f)) return f;
  return f.replace(/((?:'(?:[^']|'')+'|[\w.]+)!)?(\$?[A-Z]{1,3}\$?\d+)#/g, (all0, sh: string | undefined, a: string) => {
    const t = sh ? wb.sheet(sh.slice(0, -1).replace(/^'|'$/g, '').replace(/''/g, "'")) : s, p = parseCellName(a.replace(/\$/g, ''));
    if (!t || !p) return all0;
    let r2 = p.r, c2 = p.c;
    for (const [k, c] of t.cells) if (c.sp === Sheet.key(p.r, p.c)) { r2 = Math.max(r2, Math.floor(k / 16384)); c2 = Math.max(c2, k % 16384); }
    return `${sh ?? ''}${a}:$${colName(c2)}$${r2 + 1}`;
  });
}
const safeParse = (f: string): Node => { try { return parse(f, 'en'); } catch { return { k: 'missing' }; } };

/** « of:=SUM([.A1:.B3];[Feuille2.C4]) » → « SUM(A1:B3,Feuille2!C4) ». */
export function odfFormulaToEn(f: string): string {
  let s = f.replace(/^(of|oooc|msoxl):/, '').replace(/^=/, '');
  let out = '';
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (ch === '"') { const j = s.indexOf('"', i + 1); const end = j < 0 ? s.length : j; out += s.slice(i, end + 1); i = end; continue; }
    if (ch === '[') {
      const j = s.indexOf(']', i);
      out += odfRef(s.slice(i + 1, j < 0 ? s.length : j));
      i = j < 0 ? s.length : j;
      continue;
    }
    if (ch === ';') { out += ','; continue; }
    out += ch;
  }
  return out.replace(/\bCOM\.MICROSOFT\./g, '').replace(/\bORG\.OPENOFFICE\./g, '');
}
function odfRef(r: string): string {
  const parts = r.split(':');
  let sheet: string | null = null;
  const cells = parts.map((p) => {
    p = p.replace(/^\$/, '');
    const dot = p.lastIndexOf('.');
    const sh = dot > 0 ? p.slice(0, dot).replace(/^\$/, '').replace(/^'(.*)'$/, '$1').replace(/''/g, "'") : '';
    if (sh && sheet === null) sheet = sh;
    return dot >= 0 ? p.slice(dot + 1) : p;
  });
  if (cells.some((c) => /#REF!/i.test(c))) return '#REF!';
  return (sheet ? quoteSheet(sheet) + '!' : '') + cells.join(':');
}
/** Formule anglaise → notation ODF. */
export function enFormulaToOdf(f: string): string {
  const refRe = /^(?:('(?:[^']|'')+'|[A-Za-z_À-ÿ][\w.À-ÿ]*)!)?(\$?[A-Z]{1,3}\$?\d+|\$?[A-Z]{1,3}(?=:)|\$?\d+(?=:))(?::(\$?[A-Z]{1,3}\$?\d+|\$?[A-Z]{1,3}|\$?\d+))?(?![\w(])/;
  let out = '';
  for (let i = 0; i < f.length; i++) {
    const ch = f[i];
    if (ch === '"') { const j = f.indexOf('"', i + 1); const end = j < 0 ? f.length : j; out += f.slice(i, end + 1); i = end; continue; }
    const prev = f[i - 1] ?? '';
    if (!/[\w.$]/.test(prev)) {
      const m = refRe.exec(f.slice(i));
      if (m && !/^[A-Z]+\d*\(/.test(f.slice(i))) {
        const sh = m[1] ? m[1].replace(/^'(.*)'$/, '$1').replace(/''/g, "'") : '';
        const shq = sh ? (/^[\w]+$/.test(sh) ? sh : `'${sh.replace(/'/g, "''")}'`) : '';
        out += `[${shq}.${m[2]}${m[3] ? `:${shq}.${m[3]}` : ''}]`;
        i += m[0].length - 1;
        continue;
      }
    }
    const fn = /^([A-Z][A-Z0-9.]*)\(/.exec(f.slice(i));
    if (fn && !/[\w.$]/.test(prev)) { out += (MS_FUNCS.has(fn[1]) ? 'COM.MICROSOFT.' : '') + fn[1]; i += fn[1].length - 1; continue; }
    out += ch === ',' ? ';' : ch;
  }
  return 'of:=' + out;
}

// ---------- Validation des données ----------
const VOP: Record<string, CondOp> = { '>': 'gt', '>=': 'ge', '<': 'lt', '<=': 'le', '=': 'eq', '!=': 'ne' };
const VOP_OUT: Record<string, string> = { gt: '>', ge: '>=', lt: '<', le: '<=', eq: '=', ne: '!=' };
/** Valeur d'une borne ODF : nombre, texte, ou formule. */
function odfBound(t: string): string {
  t = t.trim();
  if (/^-?\d+(\.\d+)?$/.test(t)) return t;
  return '=' + odfFormulaToEn(t);
}
/** Condition ODF (« of:cell-content-is-in-list(...) ») → validation. */
export function parseValidation(cond: string): Omit<Validation, 'range'> | null {
  const c = cond.replace(/^(of|oooc):/, '').trim();
  const list = /^cell-content-is-in-list\((.*)\)$/s.exec(c);
  if (list) {
    const body = list[1].trim();
    if (body.startsWith('[') || !body.startsWith('"')) return { kind: 'list', source: odfFormulaToEn(body) };
    const items: string[] = [];
    for (const m of body.matchAll(/"((?:[^"]|"")*)"/g)) items.push(m[1].replace(/""/g, '"'));
    return { kind: 'list', items };
  }
  const kinds: [RegExp, ValidKind][] = [[/^cell-content-is-whole-number\(\)\s+and\s+/, 'whole'], [/^cell-content-is-decimal-number\(\)\s+and\s+/, 'decimal'], [/^cell-content-is-date\(\)\s+and\s+/, 'date']];
  let kind: ValidKind = 'decimal', rest = c;
  for (const [re, k] of kinds) if (re.test(c)) { kind = k; rest = c.replace(re, ''); }
  const between = /^cell-content(-text-length)?-is-(not-)?between\((.*);(.*)\)$/s.exec(rest);
  if (between) return { kind: between[1] ? 'length' : kind, op: between[2] ? 'notBetween' : 'between', a: odfBound(between[3]), b: odfBound(between[4]) };
  const cmp = /^cell-content(-text-length)?\(\)\s*(>=|<=|!=|>|<|=)\s*(.*)$/s.exec(rest);
  if (cmp) return { kind: cmp[1] ? 'length' : kind, op: VOP[cmp[2]], a: odfBound(cmp[3]) };
  return null;
}
function validationCondition(v: Validation): string {
  const bound = (x?: string) => (x === undefined ? '0' : x.startsWith('=') ? enFormulaToOdf(x.slice(1)).replace(/^of:=/, '') : x);
  if (v.kind === 'list') {
    if (v.source) return `of:cell-content-is-in-list(${enFormulaToOdf(v.source).replace(/^of:=/, '')})`;
    return `of:cell-content-is-in-list(${(v.items ?? []).map((x) => `"${x.replace(/"/g, '""')}"`).join(';')})`;
  }
  const len = v.kind === 'length';
  const prefix = v.kind === 'whole' ? 'cell-content-is-whole-number() and ' : v.kind === 'decimal' ? 'cell-content-is-decimal-number() and ' : v.kind === 'date' ? 'cell-content-is-date() and ' : '';
  const op = v.op ?? 'between';
  if (op === 'between' || op === 'notBetween') return `of:${prefix}cell-content${len ? '-text-length' : ''}-is-${op === 'notBetween' ? 'not-' : ''}between(${bound(v.a)};${bound(v.b)})`;
  return `of:${prefix}cell-content${len ? '-text-length' : ''}()${VOP_OUT[op] ?? '='}${bound(v.a)}`;
}
const odfAddr = (sheet: string, g: Range) => {
  const q = /^[\w]+$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
  return `${q}.${colName(g.c1)}${g.r1 + 1}:${q}.${colName(g.c2)}${g.r2 + 1}`;
};

// ---------- Écriture ----------
export async function writeOds(wb: Workbook): Promise<Blob> {
  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.spreadsheet', { compression: 'STORE' });
  const auto: string[] = [];
  const styleNames = new Map<string, string>();
  const dataNames = new Map<string, string>();
  const colNames = new Map<number, string>();
  const rowNames = new Map<number, string>();
  const dataStyle = (fmt: string): string => {
    let n = dataNames.get(fmt);
    if (n) return n;
    n = `N${dataNames.size + 1}`;
    dataNames.set(fmt, n);
    auto.push(codeToDataStyle(n, fmt));
    return n;
  };
  const cellStyle = (st?: Style): string | null => {
    if (!st) return null;
    const key = styleKey(st);
    let n = styleNames.get(key);
    if (n) return n;
    n = `ce${styleNames.size + 1}`;
    styleNames.set(key, n);
    const border = (b?: Border) => (b ? `${b.style === 'thick' ? '0.06cm' : b.style === 'medium' ? '0.035cm' : '0.018cm'} ${b.style === 'double' ? 'double' : b.style === 'dashed' ? 'dashed' : b.style === 'dotted' ? 'dotted' : 'solid'} ${b.color}` : 'none');
    const ds = st.fmt && st.fmt !== 'General' ? ` style:data-style-name="${dataStyle(st.fmt)}"` : '';
    auto.push(`<style:style style:name="${n}" style:family="table-cell" style:parent-style-name="Default"${ds}>` +
      `<style:table-cell-properties${st.fill ? ` fo:background-color="${st.fill}"` : ''}${st.wrap ? ' fo:wrap-option="wrap"' : ''}` +
      `${st.v ? ` style:vertical-align="${st.v}"` : ''}${st.unlocked ? ' style:cell-protect="none"' : ''} fo:border-top="${border(st.bt)}" fo:border-bottom="${border(st.bb)}" fo:border-left="${border(st.bl)}" fo:border-right="${border(st.br)}"/>` +
      (st.h ? `<style:paragraph-properties fo:text-align="${st.h === 'left' ? 'start' : st.h === 'right' ? 'end' : 'center'}"/>` : '') +
      `<style:text-properties${st.bold ? ' fo:font-weight="bold" style:font-weight-asian="bold" style:font-weight-complex="bold"' : ''}${st.italic ? ' fo:font-style="italic"' : ''}` +
      `${st.underline ? ' style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"' : ''}${st.strike ? ' style:text-line-through-style="solid"' : ''}` +
      `${st.color ? ` fo:color="${st.color}"` : ''}${st.size ? ` fo:font-size="${st.size}pt"` : ''}${st.font ? ` style:font-name="${esc(st.font)}" fo:font-family="${esc(st.font)}"` : ''}/>` +
      '</style:style>');
    return n;
  };
  // Validations : une par règle de chaque feuille.
  const dvXml: string[] = [];
  const dvName = new Map<Validation, string>();
  for (const s of wb.sheets) for (const v of s.validations) {
    if (v.kind === 'any') continue;
    const n = `val${dvName.size + 1}`;
    dvName.set(v, n);
    dvXml.push(`<table:content-validation table:name="${n}" table:condition="${esc(validationCondition(v))}" table:allow-empty-cell="${v.blank !== false}" ` +
      `table:base-cell-address="${esc(odfAddr(s.name, v.range).split(':')[0])}"${v.kind === 'list' ? ' table:display-list="unsorted"' : ''}>` +
      `<table:error-message table:message-type="${v.strict === false ? 'warning' : 'stop'}" table:display="true">${v.error ? `<text:p>${esc(v.error)}</text:p>` : ''}</table:error-message></table:content-validation>`);
  }
  // Filtres automatiques.
  const dbXml: string[] = [];
  const OPS_OUT: Record<string, string> = { gt: '>', ge: '>=', lt: '<', le: '<=', eq: '=', ne: '!=', contains: 'contains', notContains: '!contains', begins: 'begins', ends: 'ends' };
  wb.sheets.forEach((s, i) => {
    const af = s.autoFilter;
    if (!af) return;
    const conds: string[] = [];
    for (const [c, k] of Object.entries(af.cols)) {
      const field = Number(c) - af.range.c1;
      if (k.values) {
        conds.push(`<table:filter-condition table:field-number="${field}" table:value="${esc(k.values[0] ?? '')}" table:operator="=">${k.values.map((v) => `<table:filter-set-item table:value="${esc(v)}"/>`).join('')}</table:filter-condition>`);
      } else if (k.op) {
        const n = (x?: string) => (x ?? '').replace(/\s/g, '').replace(',', '.');
        const isNum = (x?: string) => /^-?\d+(\.\d+)?$/.test(n(x));
        const one = (op: string, v?: string) => `<table:filter-condition table:field-number="${field}" table:value="${esc(isNum(v) ? n(v) : v ?? '')}" table:operator="${op}"${isNum(v) ? ' table:data-type="number"' : ''}/>`;
        if (k.op === 'between') conds.push(one('>=', k.a), one('<=', k.b));
        else if (k.op !== 'notBetween') conds.push(one(OPS_OUT[k.op], k.a));
      }
    }
    const filter = conds.length ? `<table:filter>${conds.length > 1 ? `<table:filter-and>${conds.join('')}</table:filter-and>` : conds[0]}</table:filter>` : '';
    dbXml.push(`<table:database-range table:name="__Anonymous_Sheet_DB__${i}" table:target-range-address="${esc(odfAddr(s.name, af.range))}" table:display-filter-buttons="true">${filter}</table:database-range>`);
  });
  // Images : enregistrées dans Pictures/ et posées sur la feuille (<table:shapes>).
  const pictures: { path: string; type: string; data: string }[] = [];
  const objects: { dir: string; xml: string }[] = [];
  const engine = wb.sheets.some((s) => s.charts.length) ? engineFor(wb) : null;
  // Styles nommés de la mise en forme conditionnelle (dans styles.xml).
  const cfStyles = new Map<string, string>();
  const cfStyle = (st: Style) => {
    const key = styleKey(st);
    let n = cfStyles.get(key);
    if (!n) { n = `TableurCF${cfStyles.size + 1}`; cfStyles.set(key, n); cfXml.push(condStyleXml(n, st)); }
    return n;
  };
  const cfXml: string[] = [];
  // Images retouchées : effets appliqués aux pixels ; réglages et image d'origine gardés pour le Tableur.
  const baked = new Map<string, { url: string; w: number; h: number }>();
  for (const s of wb.sheets) for (const p of s.images) if (hasFx(p.fx)) baked.set(p.id, await bakePicture(p.src, p.fx, p.w, p.h));
  const addPicture = (src: string, base: string) => {
    const m = /^data:([^;,]+)(;base64)?,(.*)$/s.exec(src);
    if (!m) return null;
    const type = m[1], ext = type === 'image/jpeg' ? 'jpg' : type === 'image/gif' ? 'gif' : type === 'image/svg+xml' ? 'svg' : type === 'image/webp' ? 'webp' : 'png';
    const path = `Pictures/${base}${pictures.length + 1}.${ext}`;
    pictures.push({ path, type, data: m[2] ? m[3] : btoa(unescape(encodeURIComponent(decodeURIComponent(m[3])))) });
    return path;
  };
  const shapesOf = (s: Sheet) => {
    const frames = s.images.map((p, k) => {
      const b = baked.get(p.id);
      const path = addPicture(b?.url ?? p.src, 'image');
      if (!path) return '';
      const orig = b ? addPicture(p.src, 'tableur-orig-') : null;
      // Le titre garde aussi l'ancrage : LibreOffice place ces images sur la page, le Tableur sait qu'elles suivent leurs cellules.
      const title = PIC_MARK + JSON.stringify(orig ? { fx: p.fx, w: p.w, h: p.h, orig: orig.slice(9), anchor: p.anchor } : { anchor: p.anchor });
      const w = b?.w ?? p.w, hh = b?.h ?? p.h;
      return `<draw:frame draw:z-index="${k}" draw:name="${esc(`Image ${k + 1}`)}" svg:width="${pxToCm(w)}" svg:height="${pxToCm(hh)}" svg:x="${pxToCm(p.x)}" svg:y="${pxToCm(p.y)}">` +
        `<draw:image xlink:href="${path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>${title ? `<svg:title>${esc(title)}</svg:title>` : ''}${p.name ? `<svg:desc>${esc(p.name)}</svg:desc>` : ''}</draw:frame>`;
    }).join('') + s.charts.map((ch, k) => {
      // Graphique : objet OpenDocument intégré, relié aux cellules de la feuille.
      const dir = `Object ${objects.length + 1}`;
      objects.push({ dir, xml: chartObjectXml(ch, s, engine!) });
      return `<draw:frame draw:z-index="${s.images.length + k}" draw:name="${esc(ch.title || `Graphique ${k + 1}`)}" svg:width="${pxToCm(ch.w)}" svg:height="${pxToCm(ch.h)}" svg:x="${pxToCm(ch.x)}" svg:y="${pxToCm(ch.y)}">` +
        `<draw:object xlink:href="./${dir}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>`;
    }).join('');
    return frames ? `<table:shapes>${frames}</table:shapes>` : '';
  };
  const namesXml = (list: DefinedName[]) => (list.length ? '<table:named-expressions>' + list.map((n) => {
    const plain = /^(?:'(?:[^']|'')+'|[^!']+)!\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?$/.test(n.ref);
    const base = ` table:base-cell-address="${esc(`$${/^\w+$/.test(wb.sheets[0].name) ? wb.sheets[0].name : `'${wb.sheets[0].name.replace(/'/g, "''")}'`}.$A$1`)}"`;
    return plain ? `<table:named-range table:name="${esc(n.name)}"${base} table:cell-range-address="${esc(odfAbsolute(n.ref, wb.sheets[0].name))}"/>` : `<table:named-expression table:name="${esc(n.name)}"${base} table:expression="${esc(enFormulaToOdf(n.ref))}"/>`;
  }).join('') + '</table:named-expressions>' : '');
  const tables = wb.sheets.map((s) => {
    const u = s.used();
    // Les plages validées et filtrées sont écrites même vides (elles portent l'attribut de validation).
    for (const v of s.validations) { u.rows = Math.max(u.rows, Math.min(v.range.r2, 5000)); u.cols = Math.max(u.cols, Math.min(v.range.c2, 255)); }
    if (s.autoFilter) { u.rows = Math.max(u.rows, s.autoFilter.range.r2); u.cols = Math.max(u.cols, s.autoFilter.range.c2); }
    const ncols = Math.max(1, u.cols + 1);
    const colsXml: string[] = [];
    // Plan : groupes emboîtés de colonnes et de lignes.
    const nest = (list: string[], levels: Map<number, number>, folded: Set<number>, tag: string) => {
      if (!levels.size) return list.join('');
      let out = '', cur = 0;
      list.forEach((x, i) => {
        const l = levels.get(i) ?? 0;
        while (cur > l) { out += `</table:${tag}>`; cur--; }
        while (cur < l) { out += `<table:${tag}${folded.has(i) ? ' table:display="false"' : ''}>`; cur++; }
        out += x;
      });
      return out + `</table:${tag}>`.repeat(cur);
    };
    const extents = new Map<number, { r2: number; c2: number }>();
    for (const [k, cell] of s.cells) if (cell.sp !== undefined) { const r = Math.floor(k / 16384), c = k % 16384, e = extents.get(cell.sp); if (!e) extents.set(cell.sp, { r2: r, c2: c }); else { e.r2 = Math.max(e.r2, r); e.c2 = Math.max(e.c2, c); } }
    for (const r of s.rowLevel.keys()) u.rows = Math.max(u.rows, r);
    for (let c = 0; c < ncols; c++) {
      const w = s.colW.get(c) ?? DEFAULT_COL_W;
      let n = colNames.get(w);
      if (!n) { n = `co${colNames.size + 1}`; colNames.set(w, n); auto.push(`<style:style style:name="${n}" style:family="table-column"><style:table-column-properties fo:break-before="auto" style:column-width="${pxToCm(w)}"/></style:style>`); }
      colsXml.push(`<table:table-column table:style-name="${n}"${w === 0 || s.foldedCols.has(c) ? ' table:visibility="collapse"' : ''} table:default-cell-style-name="Default"/>`);
    }
    const covered = new Set<number>();
    for (const m of s.merges) for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(Sheet.key(r, c));
    const rowsXml: string[] = [];
    for (let r = 0; r <= u.rows; r++) {
      const h = s.rowH.get(r) ?? DEFAULT_ROW_H;
      let rn = rowNames.get(h);
      if (!rn) { rn = `ro${rowNames.size + 1}`; rowNames.set(h, rn); auto.push(`<style:style style:name="${rn}" style:family="table-row"><style:table-row-properties style:row-height="${pxToCm(h)}" fo:break-before="auto" style:use-optimal-row-height="false"/></style:style>`); }
      const cells: string[] = [];
      for (let c = 0; c < ncols; c++) {
        const k = Sheet.key(r, c);
        const cell = s.cells.get(k);
        if (covered.has(k)) { cells.push('<table:covered-table-cell/>'); continue; }
        const m = s.merges.find((mm) => mm.r1 === r && mm.c1 === c);
        const ext = extents.get(k);
        const span = (m ? ` table:number-columns-spanned="${m.c2 - m.c1 + 1}" table:number-rows-spanned="${m.r2 - m.r1 + 1}"` : '') +
          (cell?.f !== undefined && (ext || cell.a) ? ` table:number-matrix-columns-spanned="${ext ? ext.c2 - c + 1 : 1}" table:number-matrix-rows-spanned="${ext ? ext.r2 - r + 1 : 1}"` : '');
        const v = s.validationAt(r, c);
        const dv = v && dvName.get(v) ? ` table:content-validation-name="${dvName.get(v)}"` : '';
        let x = cellXml(cell, cellStyle(cell?.s), span + dv, s, wb);
        if (cell?.n !== undefined) {
          const ann = `<office:annotation>${cell.n.split('\n').map((l) => `<text:p>${esc(l)}</text:p>`).join('')}</office:annotation>`;
          x = x.endsWith('/>') ? `${x.slice(0, -2)}>${ann}</table:table-cell>` : x.replace(/^(<table:table-cell[^>]*>)/, `$1${ann}`);
        }
        cells.push(x);
      }
      const vis = s.filtered.has(r) ? ' table:visibility="filter"' : h === 0 || s.foldedRows.has(r) ? ' table:visibility="collapse"' : '';
      rowsXml.push(`<table:table-row table:style-name="${rn}"${vis}>${cells.join('')}</table:table-row>`);
    }
    if (!rowsXml.length) rowsXml.push('<table:table-row><table:table-cell/></table:table-row>');
    const titles = s.page.titleRows;
    if (titles && !s.rowLevel.size && titles.r2 < rowsXml.length) { rowsXml[titles.r1] = '<table:table-header-rows>' + rowsXml[titles.r1]; rowsXml[titles.r2] += '</table:table-header-rows>'; }
    const p = s.protect;
    const prot = p ? ` table:protected="true"${p.odf ? ` table:protection-key="${esc(p.odf)}" table:protection-key-digest-algorithm="http://www.w3.org/2000/09/xmldsig#sha256"` : ''}` : '';
    const area = s.printArea.length ? ` table:print-ranges="${esc(s.printArea.map((g) => odfAddr(s.name, g)).join(' '))}"` : '';
    const spark = s.sparklines.length ? '<calcext:sparkline-groups>' + s.sparklines.map((x) => `<calcext:sparkline-group calcext:type="${x.kind === 'winLoss' ? 'stacked' : x.kind}" calcext:color-series="${x.color ?? '#376092'}" calcext:display-empty-cells-as="gap"${x.markers ? ' calcext:markers="true"' : ''}><calcext:sparklines>` +
      `<calcext:sparkline calcext:cell-address="${esc(odfAddr(s.name, { r1: x.r, c1: x.c, r2: x.r, c2: x.c }).split(':')[0])}" calcext:data-range="${esc(odfAddress(x.data, s.name))}"/></calcext:sparklines></calcext:sparkline-group>`).join('') + '</calcext:sparkline-groups>' : '';
    return `<table:table table:name="${esc(s.name)}"${prot}${area}>${p ? `<loext:table-protection loext:select-protected-cells="true" loext:select-unprotected-cells="true"${ODF_PERMS.map(([k, n]) => (p.allow.includes(k) ? ` loext:${n}="true"` : '')).join('')}/>` : ''}${shapesOf(s)}` +
      `${nest(colsXml, s.colLevel, s.foldedCols, 'table-column-group')}${nest(rowsXml, s.rowLevel, s.foldedRows, 'table-row-group')}${namesXml(wb.names.filter((n) => n.sheet !== undefined && wb.sheet(n.sheet) === s))}${condXml(s, cfStyle)}${spark}</table:table>`;
  });
  const ns = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" ' +
    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ' +
    'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" ' +
    'xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" ' +
    'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" office:version="1.3"';
  // Configuration : volets figés et quadrillage (lus par LibreOffice).
  const settings = '<?xml version="1.0" encoding="UTF-8"?>\n<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ' +
    'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" office:version="1.3"><office:settings><config:config-item-set config:name="ooo:view-settings">' +
    '<config:config-item-map-indexed config:name="Views"><config:config-item-map-entry><config:config-item config:name="ViewId" config:type="string">view1</config:config-item>' +
    '<config:config-item-map-named config:name="Tables">' + wb.sheets.map((s) => `<config:config-item-map-entry config:name="${esc(s.name)}">` +
      (s.frozenCols ? `<config:config-item config:name="HorizontalSplitMode" config:type="short">2</config:config-item><config:config-item config:name="HorizontalSplitPosition" config:type="int">${s.frozenCols}</config:config-item><config:config-item config:name="PositionRight" config:type="int">${s.frozenCols}</config:config-item>` : '') +
      (s.frozenRows ? `<config:config-item config:name="VerticalSplitMode" config:type="short">2</config:config-item><config:config-item config:name="VerticalSplitPosition" config:type="int">${s.frozenRows}</config:config-item><config:config-item config:name="PositionBottom" config:type="int">${s.frozenRows}</config:config-item>` : '') +
      `<config:config-item config:name="ActiveSplitRange" config:type="short">${s.frozenRows && s.frozenCols ? 3 : s.frozenRows ? 2 : 1}</config:config-item>` +
      `<config:config-item config:name="ShowGrid" config:type="boolean">${s.gridlines}</config:config-item></config:config-item-map-entry>`).join('') +
    '</config:config-item-map-named></config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>';
  zip.file('content.xml', `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${ns}><office:font-face-decls/>` +
    `<office:automatic-styles>${auto.join('')}</office:automatic-styles><office:body><office:spreadsheet>${dvXml.length ? `<table:content-validations>${dvXml.join('')}</table:content-validations>` : ''}${tables.join('')}${namesXml(wb.names.filter((n) => n.sheet === undefined))}${dbXml.length ? `<table:database-ranges>${dbXml.join('')}</table:database-ranges>` : ''}</office:spreadsheet></office:body></office:document-content>`);
  zip.file('styles.xml', `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-styles ${ns}><office:styles>` +
    '<style:default-style style:family="table-cell"><style:text-properties style:font-name="Calibri" fo:font-family="Calibri" fo:font-size="11pt"/></style:default-style>' +
    '<style:style style:name="Default" style:family="table-cell"/>' + cfXml.join('') + '</office:styles></office:document-styles>');
  zip.file('settings.xml', settings);
  const tcd = pivotsToJson(wb.sheets);
  for (const p of pictures) zip.file(p.path, p.data, { base64: true });
  for (const o of objects) {
    zip.file(`${o.dir}/content.xml`, o.xml);
    zip.file(`${o.dir}/styles.xml`, '<?xml version="1.0" encoding="UTF-8"?>\n<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.3"><office:styles/></office:document-styles>');
  }
  zip.file('meta.xml', '<?xml version="1.0" encoding="UTF-8"?>\n<office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" ' +
    'xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" office:version="1.3"><office:meta><meta:generator>Tableur</meta:generator>' + (tcd ? `<meta:user-defined meta:name="TableurTCD" meta:value-type="string">${esc(tcd)}</meta:user-defined>` : '') + '</office:meta></office:document-meta>');
  zip.file('META-INF/manifest.xml', '<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">' +
    '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>' +
    ['content.xml', 'styles.xml', 'meta.xml', 'settings.xml'].map((p) => `<manifest:file-entry manifest:full-path="${p}" manifest:media-type="text/xml"/>`).join('') +
    pictures.map((p) => `<manifest:file-entry manifest:full-path="${p.path}" manifest:media-type="${p.type}"/>`).join('') +
    objects.map((o) => `<manifest:file-entry manifest:full-path="${o.dir}/" manifest:media-type="application/vnd.oasis.opendocument.chart"/>` +
      `<manifest:file-entry manifest:full-path="${o.dir}/content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="${o.dir}/styles.xml" manifest:media-type="text/xml"/>`).join('') +
    '</manifest:manifest>');
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.oasis.opendocument.spreadsheet', compression: 'DEFLATE' });
}

function cellXml(cell: Cell | undefined, style: string | null, span: string, s: Sheet, wb: Workbook): string {
  const st = style ? ` table:style-name="${style}"` : '';
  if (!cell || (cell.v === null && cell.f === undefined)) return `<table:table-cell${st}${span}/>`;
  const f = cell.f !== undefined ? ` table:formula="${esc(enFormulaToOdf(spillRefs(cell.f, s, wb)))}"` : '';
  const v = cell.v;
  const fmt = cell.s?.fmt;
  if (typeof v === 'number') {
    if (isDateFormat(fmt)) {
      const p = serialToParts(v);
      const iso = `${String(p.y).padStart(4, '0')}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}T${String(p.H).padStart(2, '0')}:${String(p.M).padStart(2, '0')}:${String(p.S).padStart(2, '0')}`;
      // Durée seule (heures) : valeur de type « time ».
      if (v < 1 && !/[dy]/i.test(fmt!.replace(/"[^"]*"/g, ''))) {
        const s = Math.round(v * 86400);
        return `<table:table-cell${st}${span}${f} office:value-type="time" office:time-value="PT${Math.floor(s / 3600)}H${Math.floor(s / 60) % 60}M${s % 60}S"/>`;
      }
      return `<table:table-cell${st}${span}${f} office:value-type="date" office:date-value="${iso}"/>`;
    }
    const type = fmt?.includes('%') ? 'percentage' : 'float';
    return `<table:table-cell${st}${span}${f} office:value-type="${type}" office:value="${v}"/>`;
  }
  if (typeof v === 'boolean') return `<table:table-cell${st}${span}${f} office:value-type="boolean" office:boolean-value="${v}"/>`;
  if (v instanceof CellError) return `<table:table-cell${st}${span}${f} office:value-type="string" office:string-value=""><text:p>${esc(v.code)}</text:p></table:table-cell>`;
  const lines = String(v ?? '').split('\n').map((l) => `<text:p>${esc(l).replace(/ {2,}/g, (m) => ` <text:s text:c="${m.length - 1}"/>`)}</text:p>`).join('');
  return `<table:table-cell${st}${span}${f} office:value-type="string">${lines}</table:table-cell>`;
}

/** Code de format (à la manière d'Excel) → style de données ODF. */
function codeToDataStyle(name: string, code: string): string {
  const sec = code.split(';')[0].replace(/\[(Red|Rouge|Blue|Green|Black|White|\$[^\]]*)\]/gi, '');
  if (code === '@') return `<number:text-style style:name="${name}"><number:text-content/></number:text-style>`;
  if (isDateFormat(code)) {
    const clean = sec.replace(/"[^"]*"/g, (m) => m);
    const parts: string[] = [];
    const re = /(yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM\/PM|\[h+\]|"[^"]*"|.)/gi;
    let lastWasHour = false;
    const tokens = [...clean.matchAll(re)].map((x) => x[0]);
    tokens.forEach((t, i) => {
      const lower = t.toLowerCase();
      const nextIsSec = tokens.slice(i + 1).find((x) => /[a-z]/i.test(x))?.toLowerCase().startsWith('s');
      if (lower === 'yyyy') parts.push('<number:year number:style="long"/>');
      else if (lower === 'yy') parts.push('<number:year/>');
      else if (lower === 'mmmm') parts.push('<number:month number:style="long" number:textual="true"/>');
      else if (lower === 'mmm') parts.push('<number:month number:textual="true"/>');
      else if (lower === 'mm' || lower === 'm') parts.push(lastWasHour || nextIsSec ? `<number:minutes${lower === 'mm' ? ' number:style="long"' : ''}/>` : `<number:month${lower === 'mm' ? ' number:style="long"' : ''}/>`);
      else if (lower === 'dddd') parts.push('<number:day-of-week number:style="long"/>');
      else if (lower === 'ddd') parts.push('<number:day-of-week/>');
      else if (lower === 'dd') parts.push('<number:day number:style="long"/>');
      else if (lower === 'd') parts.push('<number:day/>');
      else if (lower === 'hh' || lower === 'h' || /^\[h+\]$/.test(lower)) parts.push(`<number:hours${lower.length > 1 ? ' number:style="long"' : ''}/>`);
      else if (lower === 'ss' || lower === 's') parts.push(`<number:seconds${lower === 'ss' ? ' number:style="long"' : ''}/>`);
      else if (lower === 'am/pm') parts.push('<number:am-pm/>');
      else if (t.startsWith('"')) parts.push(`<number:text>${esc(t.slice(1, -1))}</number:text>`);
      else if (t !== '\\') parts.push(`<number:text>${esc(t)}</number:text>`);
      if (/^(hh?|\[h+\])$/.test(lower)) lastWasHour = true; else if (/[a-z]/i.test(t) && !/^mm?$/.test(lower)) lastWasHour = false;
    });
    const time = !/[dy]/i.test(sec.replace(/"[^"]*"/g, ''));
    const tag = time ? 'time-style' : 'date-style';
    const merged = parts.join('').replace(/<\/number:text><number:text>/g, '');
    return `<number:${tag} style:name="${name}"${/\[h/.test(sec) ? ' number:truncate-on-overflow="false"' : ''}>${merged}</number:${tag}>`;
  }
  const num = /([#0,]*0)(\.(0+))?/.exec(sec.replace(/"[^"]*"/g, ''));
  const dec = num?.[3]?.length ?? 0;
  const group = /#,##|0,0/.test(sec);
  const numberEl = `<number:number number:decimal-places="${dec}" number:min-decimal-places="${dec}" number:min-integer-digits="1"${group ? ' number:grouping="true"' : ''}/>`;
  if (sec.includes('%')) return `<number:percentage-style style:name="${name}">${numberEl}<number:text>%</number:text></number:percentage-style>`;
  const cur = /[€$£]/.exec(sec)?.[0];
  if (cur) {
    const [l, c] = { '€': ['fr', 'FR'], $: ['en', 'US'], '£': ['en', 'GB'] }[cur]!;
    const sym = `<number:currency-symbol number:language="${l}" number:country="${c}">${cur}</number:currency-symbol>`;
    return `<number:currency-style style:name="${name}">${sec.indexOf(cur) < sec.search(/[#0]/) ? sym + numberEl : `${numberEl}<number:text> </number:text>${sym}`}</number:currency-style>`;
  }
  if (/E\+/i.test(sec)) return `<number:number-style style:name="${name}"><number:scientific-number number:decimal-places="${dec}" number:min-integer-digits="1" number:min-exponent-digits="2"/></number:number-style>`;
  const suffix = /"([^"]*)"\s*$/.exec(sec)?.[1];
  return `<number:number-style style:name="${name}">${numberEl}${suffix ? `<number:text>${esc(' ' + suffix.trim())}</number:text>` : ''}</number:number-style>`;
}

void colName; void colIndex;
