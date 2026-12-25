// Classeurs Excel (.xlsx) : lecture et écriture.
// Valeurs, formules (y compris partagées), styles, formats de nombre, fusions, largeurs, volets figés.
// SPDX-License-Identifier: MPL-2.0
import { $L, lang, many } from '@suite/ui/i18n';
import { ACCOUNTING, DATE_CODE, DATE_TIME_CODE, MONEY, moneyCode } from './numfmt';
import JSZip from 'jszip';
import { Sheet, Workbook, CellError, colName, parseCellName, styleKey, type Cell, type Style, type Border, type BorderStyle, DEFAULT_COL_W, DEFAULT_ROW_H } from './model';
import { shiftFormula, parse, print, mapNodes, canSpill } from './formula';
import { pivotsToJson, pivotsFromJson } from './pivot';
import { bakePicture, hasFx } from '@suite/ui';
import { PIC_MARK, type PicExtra } from './xlsx-extra';
import { sheetExtras, dxfXml, chartXml, drawingXml, filterNames, readDxfs, readSheetExtras, readCharts, engineFor, pictureFile, commentsXml, readComments, readNames, protectionXml, readProtection, sparklinesXml, readSparklines } from './xlsx-extra';

// ---------- Outils XML ----------
export const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
  // Caractères de contrôle interdits en XML.
  .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
export const parseXml = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
/** Enfants directs portant ce nom local (indépendamment du préfixe d'espace de noms). */
export const kids = (el: Element | Document | null | undefined, name: string): Element[] =>
  el ? Array.from((el as Element).children ?? []).filter((c) => c.localName === name) : [];
export const kid = (el: Element | Document | null | undefined, name: string) => kids(el, name)[0];
/** Tous les descendants portant ce nom local. */
export const all = (el: Element | Document, name: string): Element[] => Array.from(el.getElementsByTagNameNS('*', name));
export const attr = (el: Element | undefined, name: string) => el?.getAttribute(name) ?? null;

// Palette du thème Office par défaut (lt1, dk1, lt2, dk2, accent1 à 6, lien, lien visité).
const THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];
const INDEXED = ('000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF ' +
  '800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF ' +
  '000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 ' +
  '3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333').split(' ');

function tint(hex: string, t: number): string {
  const ch = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
  const out = ch.map((v) => Math.round(t < 0 ? v * (1 + t) : v + (255 - v) * t));
  return out.map((v) => Math.max(0, Math.min(255, v)).toString(16).padStart(2, '0')).join('').toUpperCase();
}
export function readColor(el: Element | undefined): string | undefined {
  if (!el) return undefined;
  let hex: string | undefined;
  const rgb = attr(el, 'rgb');
  if (rgb) hex = rgb.length === 8 ? rgb.slice(2) : rgb;
  else if (attr(el, 'theme') !== null) hex = THEME[+attr(el, 'theme')!];
  else if (attr(el, 'indexed') !== null) { const i = +attr(el, 'indexed')!; if (i >= 64) return undefined; hex = INDEXED[i]; }
  if (!hex) return undefined;
  const t = parseFloat(attr(el, 'tint') ?? '0');
  if (t) hex = tint(hex, t);
  return '#' + hex.toUpperCase();
}
export const argb = (c: string) => 'FF' + c.replace('#', '').toUpperCase().padStart(6, '0');

// Formats de nombre intégrés d'Excel (affichés à la française).
const BUILTIN_FMT: Record<number, string> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 5: `${moneyCode(0)};-${moneyCode(0)}`, 6: `${moneyCode(0)};[Red]-${moneyCode(0)}`,
  7: `${MONEY};-${MONEY}`, 8: `${MONEY};[Red]-${MONEY}`, 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: DATE_CODE, 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'hh:mm', 21: 'hh:mm:ss',
  22: DATE_TIME_CODE, 37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
  44: lang === 'fr' ? '_-* #,##0.00 "€"_-;-* #,##0.00 "€"_-;_-* "-"?? "€"_-;_-@_-' : ACCOUNTING, 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0', 49: '@',
};
const BUILTIN_ID: Record<string, number> = { General: 0, '0': 1, '0.00': 2, '#,##0': 3, '#,##0.00': 4, '0%': 9, '0.00%': 10, '0.00E+00': 11, '@': 49 };

const BORDER_STYLES: Record<string, BorderStyle> = {
  thin: 'thin', hair: 'thin', medium: 'medium', thick: 'thick', dashed: 'dashed', mediumDashed: 'dashed', dashDot: 'dashed',
  mediumDashDot: 'dashed', dashDotDot: 'dotted', mediumDashDotDot: 'dashed', slantDashDot: 'dashed', dotted: 'dotted', double: 'double',
};

// Fonctions apparues après Excel 2007 : préfixe « _xlfn. » obligatoire dans le fichier.
const XLFN = new Set(['IFS', 'IFNA', 'SWITCH', 'XOR', 'CONCAT', 'TEXTJOIN', 'MAXIFS', 'MINIFS', 'XLOOKUP', 'ISOWEEKNUM', 'DAYS', 'ISFORMULA',
  'STDEV.S', 'STDEV.P', 'RANK.EQ', 'PERCENTILE.INC', 'QUARTILE.INC', 'UNIQUE', 'SORT', 'SORTBY', 'FILTER', 'SEQUENCE', 'LET', 'ANCHORARRAY', 'CEILING.MATH', 'FLOOR.MATH']);
const XLWS = new Set(['FILTER', 'SORT']);
export function toFileFormula(f: string): string {
  // Variables de LET (préfixe « _xlpm. ») et plages étalées (« A1# »).
  if (/\bLET\(|\d#/.test(f)) {
    try {
      f = print(mapNodes(parse(f, 'en'), (n) => {
        if (n.k !== 'fn') return n;
        if (n.name === 'ANCHORARRAY') return { ...n, name: '_xlfn.ANCHORARRAY' };
        if (n.name !== 'LET') return n;
        const vars = new Set(n.args.filter((a, i) => i % 2 === 0 && i < n.args.length - 1 && a.k === 'name').map((a) => (a as { v: string }).v.toLowerCase()));
        return { ...n, args: n.args.map((a) => mapNodes(a, (x) => (x.k === 'name' && vars.has(x.v.toLowerCase()) ? { ...x, v: `_xlpm.${x.v}` } : x))) };
      }), 'en');
    } catch { /* formule gardée telle quelle */ }
  }
  let out = '', q = false;
  for (let i = 0; i < f.length; i++) {
    const ch = f[i];
    if (ch === '"') { q = !q; out += ch; continue; }
    if (q) { out += ch; continue; }
    const m = /^([A-Z][A-Z0-9.]*)\(/.exec(f.slice(i));
    if (m && !/[A-Za-z0-9_.!$']/.test(f[i - 1] ?? '')) {
      out += (XLFN.has(m[1]) ? '_xlfn.' : '') + (XLWS.has(m[1]) ? '_xlws.' : '') + m[1];
      i += m[1].length - 1;
      continue;
    }
    out += ch;
  }
  return out;
}
export const fromFileFormula = (f: string) => f.replace(/_xlfn\.|_xlws\.|_xlpm\./gi, '');

// ---------- Lecture ----------
export interface ReadResult { wb: Workbook; warnings: string[]; active: number }

export async function readXlsx(data: ArrayBuffer): Promise<ReadResult> {
  const zip = await JSZip.loadAsync(data);
  const text = async (p: string) => { const f = zip.file(p.replace(/^\//, '')); return f ? f.async('string') : null; };
  const bin = async (p: string) => { const f = zip.file(p.replace(/^\//, '')); return f ? f.async('base64') : null; };
  const warnings: string[] = [];
  const wbXml = parseXml((await text('xl/workbook.xml')) ?? '');
  const rels = parseXml((await text('xl/_rels/workbook.xml.rels')) ?? '<Relationships/>');
  const relTarget = new Map(all(rels, 'Relationship').map((r) => [attr(r, 'Id')!, attr(r, 'Target')!]));
  const date1904 = attr(all(wbXml, 'workbookPr')[0], 'date1904') === '1' || attr(all(wbXml, 'workbookPr')[0], 'date1904') === 'true';

  // Textes partagés.
  const ssXml = await text('xl/sharedStrings.xml');
  const shared: string[] = ssXml ? kids(parseXml(ssXml).documentElement, 'si').map(richText) : [];

  // Styles.
  const stXml = parseXml((await text('xl/styles.xml')) ?? '<styleSheet/>');
  const root = stXml.documentElement;
  const numFmts = new Map<number, string>();
  for (const n of kids(kid(root, 'numFmts'), 'numFmt')) numFmts.set(+attr(n, 'numFmtId')!, attr(n, 'formatCode')!);
  const fonts = kids(kid(root, 'fonts'), 'font').map((f): Style => {
    const s: Style = {};
    const v = (n: string) => kid(f, n);
    if (v('b') && attr(v('b'), 'val') !== '0') s.bold = true;
    if (v('i') && attr(v('i'), 'val') !== '0') s.italic = true;
    if (v('strike') && attr(v('strike'), 'val') !== '0') s.strike = true;
    if (v('u') && attr(v('u'), 'val') !== 'none') s.underline = true;
    const sz = attr(v('sz'), 'val'); if (sz && +sz !== 11) s.size = +sz;
    const name = attr(v('name'), 'val'); if (name && name !== 'Calibri') s.font = name;
    const col = readColor(v('color')); if (col && col !== '#000000') s.color = col;
    return s;
  });
  const fills = kids(kid(root, 'fills'), 'fill').map((f): string | undefined => {
    const p = kid(f, 'patternFill');
    if (!p || !attr(p, 'patternType') || attr(p, 'patternType') === 'none') return undefined;
    return readColor(kid(p, 'fgColor')) ?? readColor(kid(p, 'bgColor'));
  });
  const borders = kids(kid(root, 'borders'), 'border').map((b): Style => {
    const s: Style = {};
    const side = (n: string): Border | undefined => {
      const e = kid(b, n);
      const st = attr(e, 'style');
      return st && BORDER_STYLES[st] ? { style: BORDER_STYLES[st], color: readColor(kid(e, 'color')) ?? '#000000' } : undefined;
    };
    const l = side('left') ?? side('start'), r = side('right') ?? side('end'), t = side('top'), bo = side('bottom');
    if (l) s.bl = l; if (r) s.br = r; if (t) s.bt = t; if (bo) s.bb = bo;
    return s;
  });
  const xfs = kids(kid(root, 'cellXfs'), 'xf').map((x): Style | undefined => {
    const s: Style = { ...fonts[+(attr(x, 'fontId') ?? 0)], ...borders[+(attr(x, 'borderId') ?? 0)] };
    const fill = fills[+(attr(x, 'fillId') ?? 0)]; if (fill) s.fill = fill;
    const nf = +(attr(x, 'numFmtId') ?? 0);
    const code = numFmts.get(nf) ?? BUILTIN_FMT[nf];
    if (code && code !== 'General') s.fmt = code;
    const al = kid(x, 'alignment');
    if (al) {
      const hz = attr(al, 'horizontal');
      if (hz === 'center' || hz === 'centerContinuous' || hz === 'distributed') s.h = 'center';
      else if (hz === 'right') s.h = 'right';
      else if (hz === 'left') s.h = 'left';
      else if (hz === 'justify' || hz === 'fill') s.h = 'left';
      const vt = attr(al, 'vertical');
      if (vt === 'center' || vt === 'distributed' || vt === 'justify') s.v = 'middle'; else if (vt === 'top') s.v = 'top';
      if (attr(al, 'wrapText') === '1' || attr(al, 'wrapText') === 'true') s.wrap = true;
      const ind = attr(al, 'indent'); if (ind && +ind) s.indent = +ind;
    }
    if (attr(kid(x, 'protection'), 'locked') === '0' || attr(kid(x, 'protection'), 'locked') === 'false') s.unlocked = true;
    return Object.keys(s).length ? s : undefined;
  });

  const dxfs = readDxfs(root);
  const wb = new Workbook(false);
  const sheetEls = all(wbXml, 'sheet');
  let images = 0, unsupported = 0;
  const order: (Sheet | undefined)[] = [];
  let active = +(attr(all(wbXml, 'workbookView')[0], 'activeTab') ?? 0);
  for (const se of sheetEls) {
    const name = attr(se, 'name') ?? $L('Feuil{0}', wb.sheets.length + 1);
    const rid = se.getAttribute('r:id') ?? Array.from(se.attributes).find((a) => a.localName === 'id')?.value ?? '';
    let target = relTarget.get(rid) ?? '';
    if (!target) { order.push(undefined); continue; }
    target = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
    const xml = await text(target);
    if (!xml) { warnings.push($L('feuille « {0} » illisible', name)); order.push(undefined); continue; }
    if (attr(se, 'state') === 'hidden' || attr(se, 'state') === 'veryHidden') warnings.push($L('la feuille masquée « {0} » est affichée', name));
    const sheet = new Sheet(name.slice(0, 31));
    const sheetDoc = parseXml(xml);
    readSheet(sheetDoc, sheet, shared, xfs, date1904);
    order.push(sheet);
    try { readSheetExtras(sheetDoc.documentElement, sheet, dxfs); readProtection(sheetDoc.documentElement, sheet); readSparklines(sheetDoc.documentElement, sheet); } catch { warnings.push($L('certaines règles de la feuille « {0} » n’ont pas pu être lues', name)); }
    // Graphiques et images (dessin relié à la feuille), commentaires.
    const dir = target.replace(/[^/]+$/, '');
    const srelsXml = await text(`${dir}_rels/${target.split('/').pop()}.rels`);
    const srels = srelsXml ? all(parseXml(srelsXml), 'Relationship') : [];
    const pathOf = (t: string) => t.startsWith('/') ? t.slice(1) : (dir + t).split('/').reduce<string[]>((acc, p) => { if (p === '..') acc.pop(); else if (p !== '.') acc.push(p); return acc; }, []).join('/');
    const drawingEl = kid(sheetDoc.documentElement, 'drawing');
    const drawingRid = drawingEl && Array.from(drawingEl.attributes).find((a) => a.localName === 'id')?.value;
    const drawingRel = drawingRid ? srels.find((r) => attr(r, 'Id') === drawingRid) : undefined;
    if (drawingRel && attr(drawingRel, 'Target')) {
      try { const r = await readCharts(sheet, pathOf(attr(drawingRel, 'Target')!), text, bin); images += r.images; unsupported += r.unsupported; } catch { unsupported++; }
    }
    for (const rel of srels) {
      if (!/\/comments$/.test(attr(rel, 'Type') ?? '')) continue;
      const cx = await text(pathOf(attr(rel, 'Target') ?? ''));
      if (cx) try { readComments(sheet, cx); } catch { warnings.push($L('les commentaires de la feuille « {0} » n’ont pas pu être lus', name)); }
    }
    wb.sheets.push(sheet);
  }
  if (!wb.sheets.length) wb.sheets.push(new Sheet($L('Feuil1')));
  readNames(wbXml, wb, order);
  const custom = await text('docProps/custom.xml');
  const tcdProp = custom ? all(parseXml(custom), 'property').find((p) => attr(p, 'name') === 'TableurTCD') : undefined;
  if (tcdProp?.textContent) pivotsFromJson(wb.sheets, tcdProp.textContent);
  if (unsupported) warnings.push($L('{0} objet{1} (graphique d’un type non pris en charge, forme…) ne {2} pas affiché{3}', unsupported, many(unsupported) ? 's' : '', unsupported > 1 ? 'sont' : 'est', many(unsupported) ? 's' : ''));
  if (images) warnings.push($L('{0} image{1} d’un format non pris en charge ne {2} pas affichée{3}', images, many(images) ? 's' : '', images > 1 ? 'sont' : 'est', many(images) ? 's' : ''));
  if (zip.file(/^xl\/pivotTables\//).length) warnings.push($L('les tableaux croisés dynamiques sont gardés comme simples valeurs'));
  active = Math.min(Math.max(0, active), wb.sheets.length - 1);
  return { wb, warnings, active };
}

/** Texte d'un élément <si> ou <is> (texte simple ou en morceaux mis en forme). */
function richText(si: Element): string {
  const t = kid(si, 't');
  if (t) return t.textContent ?? '';
  return kids(si, 'r').map((r) => kid(r, 't')?.textContent ?? '').join('');
}

function readSheet(doc: Document, s: Sheet, shared: string[], xfs: (Style | undefined)[], date1904: boolean): void {
  const root = doc.documentElement;
  const view = kid(kid(root, 'sheetViews'), 'sheetView');
  if (view && (attr(view, 'showGridLines') === '0' || attr(view, 'showGridLines') === 'false')) s.gridlines = false;
  const pane = kid(view, 'pane');
  if (pane && (attr(pane, 'state') === 'frozen' || attr(pane, 'state') === 'frozenSplit')) {
    s.frozenCols = Math.round(+(attr(pane, 'xSplit') ?? 0));
    s.frozenRows = Math.round(+(attr(pane, 'ySplit') ?? 0));
  }
  // Mise en page de l'impression.
  const setup = kid(root, 'pageSetup'), fitPage = attr(kid(kid(root, 'sheetPr'), 'pageSetUpPr'), 'fitToPage');
  if (attr(setup, 'orientation') === 'landscape') s.page.landscape = true;
  if (fitPage === '1' || fitPage === 'true') s.page.fit = attr(setup, 'fitToHeight') === '0' ? 'width' : 'page';
  if (attr(kid(root, 'printOptions'), 'gridLines') === '1') s.page.lines = true;
  for (const col of kids(kid(root, 'cols'), 'col')) {
    const min = +attr(col, 'min')! - 1, max = Math.min(+attr(col, 'max')! - 1, min + 300);
    const hidden = attr(col, 'hidden') === '1' || attr(col, 'hidden') === 'true';
    const w = attr(col, 'width');
    const level = Number(attr(col, 'outlineLevel') ?? 0);
    if (level) for (let c = min; c <= max; c++) { s.colLevel.set(c, level); if (hidden) s.foldedCols.add(c); }
    if (level && hidden) { const px = w ? Math.round(+w * 7 + 5) : DEFAULT_COL_W; if (px > 5 && px !== DEFAULT_COL_W) for (let c = min; c <= max; c++) s.colW.set(c, px); continue; }
    if (!hidden && (!w || attr(col, 'customWidth') === '0')) continue;
    const px = hidden ? 0 : Math.round(+w! * 7 + 5);
    for (let c = min; c <= max; c++) if (px !== DEFAULT_COL_W) s.colW.set(c, px);
  }
  const arrays: { key: number; r1: number; c1: number; r2: number; c2: number }[] = [];
  const spills = (f: string) => { try { return canSpill(parse(f, 'en')); } catch { return false; } };
  const masters = new Map<string, { f: string; r: number; c: number }>();
  let rowIndex = -1;
  for (const row of kids(kid(root, 'sheetData'), 'row')) {
    rowIndex = attr(row, 'r') ? +attr(row, 'r')! - 1 : rowIndex + 1;
    const r = rowIndex;
    const ht = attr(row, 'ht');
    const level = Number(attr(row, 'outlineLevel') ?? 0), hiddenRow = attr(row, 'hidden') === '1' || attr(row, 'hidden') === 'true';
    if (level) { s.rowLevel.set(r, level); if (hiddenRow) s.foldedRows.add(r); }
    if (hiddenRow && !level) s.rowH.set(r, 0);
    else if (ht && (attr(row, 'customHeight') === '1' || attr(row, 'customHeight') === 'true')) {
      const px = Math.round(+ht * 96 / 72);
      if (px !== DEFAULT_ROW_H) s.rowH.set(r, px);
    }
    let colIdx = -1;
    for (const c of kids(row, 'c')) {
      const ref = attr(c, 'r');
      const pos = ref ? parseCellName(ref) : null;
      colIdx = pos ? pos.c : colIdx + 1;
      const col = colIdx;
      const t = attr(c, 't') ?? 'n';
      const style = xfs[+(attr(c, 's') ?? 0)];
      const vEl = kid(c, 'v');
      const raw = vEl?.textContent ?? null;
      let v: Cell['v'] = null;
      if (t === 's') v = raw !== null ? shared[+raw] ?? '' : null;
      else if (t === 'inlineStr') v = kid(c, 'is') ? richText(kid(c, 'is')!) : '';
      else if (t === 'str') v = raw ?? '';
      else if (t === 'b') v = raw === '1' || raw === 'true';
      else if (t === 'e') v = new CellError((raw as CellError['code']) ?? '#VALUE!');
      else if (t === 'd') { const d = raw ? Date.parse(raw) : NaN; v = Number.isNaN(d) ? raw : d / 86400000 + 25569; }
      else if (raw !== null && raw !== '') { v = +raw; if (date1904) v += style?.fmt && /[dmyhs]/i.test(style.fmt) ? 1462 : 0; }
      let f: string | undefined, array = false;
      const fEl = kid(c, 'f');
      if (fEl) {
        const ft = attr(fEl, 't');
        const body = fEl.textContent ?? '';
        if (ft === 'shared') {
          const si = attr(fEl, 'si') ?? '';
          if (body) { masters.set(si, { f: fromFileFormula(body), r, c: col }); f = fromFileFormula(body); }
          else { const m = masters.get(si); if (m) f = shiftFormula(m.f, r - m.r, col - m.c); }
        } else if (body) f = fromFileFormula(body);
        // Formule matricielle : les autres cellules de sa plage sont recalculées, pas saisies.
        if (ft === 'array' && f !== undefined) {
          const [a, b] = (attr(fEl, 'ref') ?? '').split(':').map(parseCellName);
          if (a && b) arrays.push({ key: Sheet.key(r, col), r1: a.r, c1: a.c, r2: b.r, c2: b.c });
          if (!spills(f)) array = true;
        }
      }
      if (v === null && f === undefined && !style) continue;
      const cell: Cell = { v };
      if (f !== undefined) cell.f = f;
      if (array) cell.a = true;
      if (style) cell.s = { ...style };
      s.cells.set(Sheet.key(r, col), cell);
    }
  }
  for (const g of arrays) for (let r = g.r1; r <= Math.min(g.r2, g.r1 + 20000); r++) for (let c = g.c1; c <= g.c2; c++) {
    const cell = s.cells.get(Sheet.key(r, c));
    if (cell && cell.f === undefined && Sheet.key(r, c) !== g.key) cell.sp = g.key;
  }
  for (const m of kids(kid(root, 'mergeCells'), 'mergeCell')) {
    const [a, b] = (attr(m, 'ref') ?? '').split(':').map(parseCellName);
    if (a && b) s.merges.push({ r1: a.r, c1: a.c, r2: b.r, c2: b.c });
  }
}

// ---------- Écriture ----------
export async function writeXlsx(wb: Workbook, active = 0): Promise<Blob> {
  const zip = new JSZip();
  const sst: string[] = [];
  const sstIndex = new Map<string, number>();
  const strIdx = (s: string) => { let i = sstIndex.get(s); if (i === undefined) { i = sst.length; sst.push(s); sstIndex.set(s, i); } return i; };

  // Styles : une entrée par combinaison distincte.
  const fontList: string[] = ['<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>'];
  const fillList: string[] = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
  const borderList: string[] = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
  const fmtList: { id: number; code: string }[] = [];
  const xfList: string[] = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  const xfOf = new Map<string, number>([['', 0]]);
  const idx = (list: string[], xml: string) => { let i = list.indexOf(xml); if (i < 0) { i = list.length; list.push(xml); } return i; };
  const xfIndex = (st?: Style): number => {
    if (!st) return 0;
    const key = styleKey(st);
    const known = xfOf.get(key);
    if (known !== undefined) return known;
    const font = `<font>${st.bold ? '<b/>' : ''}${st.italic ? '<i/>' : ''}${st.strike ? '<strike/>' : ''}${st.underline ? '<u/>' : ''}` +
      `<sz val="${st.size ?? 11}"/>${st.color ? `<color rgb="${argb(st.color)}"/>` : '<color theme="1"/>'}<name val="${esc(st.font ?? 'Calibri')}"/><family val="2"/></font>`;
    const fontId = idx(fontList, font);
    const fillId = st.fill ? idx(fillList, `<fill><patternFill patternType="solid"><fgColor rgb="${argb(st.fill)}"/><bgColor indexed="64"/></patternFill></fill>`) : 0;
    const side = (n: string, b?: Border) => (b ? `<${n} style="${b.style}"><color rgb="${argb(b.color)}"/></${n}>` : `<${n}/>`);
    const borderId = st.bl || st.br || st.bt || st.bb
      ? idx(borderList, `<border>${side('left', st.bl)}${side('right', st.br)}${side('top', st.bt)}${side('bottom', st.bb)}<diagonal/></border>`) : 0;
    let numFmtId = 0;
    if (st.fmt && st.fmt !== 'General') {
      numFmtId = BUILTIN_ID[st.fmt] ?? fmtList.find((f) => f.code === st.fmt)?.id ?? -1;
      if (numFmtId < 0) { numFmtId = 164 + fmtList.length; fmtList.push({ id: numFmtId, code: st.fmt }); }
    }
    const al = st.h || st.v || st.wrap || st.indent
      ? `<alignment${st.h ? ` horizontal="${st.h}"` : ''}${st.v ? ` vertical="${st.v === 'middle' ? 'center' : st.v}"` : ''}${st.wrap ? ' wrapText="1"' : ''}${st.indent ? ` indent="${st.indent}"` : ''}/>` : '';
    const xf = `<xf numFmtId="${numFmtId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"` +
      `${numFmtId ? ' applyNumberFormat="1"' : ''}${fontId ? ' applyFont="1"' : ''}${fillId ? ' applyFill="1"' : ''}${borderId ? ' applyBorder="1"' : ''}${al ? ' applyAlignment="1"' : ''}${st.unlocked ? ' applyProtection="1"' : ''}` +
      (al || st.unlocked ? `>${al}${st.unlocked ? '<protection locked="0"/>' : ''}</xf>` : '/>');
    const i = idx(xfList, xf);
    xfOf.set(key, i);
    return i;
  };

  // Styles différentiels de la mise en forme conditionnelle.
  const dxfList: string[] = [];
  const dxfId = (st: Style) => idx(dxfList, dxfXml(st));
  const prio = { n: 1 };
  const meta = { used: false };
  // Graphiques : un dessin par feuille qui en contient, numérotés à la suite.
  const engine = wb.sheets.some((s) => s.charts.length) ? engineFor(wb) : null;
  // Images retouchées : effets appliqués aux pixels pour Excel et LibreOffice ; réglages et image d'origine gardés à part.
  const baked = new Map<string, { url: string; w: number; h: number }>();
  for (const s of wb.sheets) for (const p of s.images) if (hasFx(p.fx)) baked.set(p.id, await bakePicture(p.src, p.fx, p.w, p.h));
  let origNo = 1;
  let chartNo = 1, drawingNo = 1, imageNo = 1, commentNo = 1;
  const parts: string[] = [];
  const mediaTypes = new Map<string, string>();
  wb.sheets.forEach((s, i) => {
    let drawing = '';
    const srels: string[] = [];
    if ((s.charts.length && engine) || s.images.length) {
      const extra: PicExtra[] = [];
      const media = s.images.map((p) => {
        const b = baked.get(p.id);
        const f = pictureFile(b?.url ?? p.src);
        const name = `image${imageNo++}.${f.ext}`;
        zip.file(`xl/media/${name}`, f.data, { base64: true });
        mediaTypes.set(f.ext, f.type);
        let title: string | undefined;
        if (b) {
          const o = pictureFile(p.src);
          const orig = `tableur-orig-${origNo++}.${o.ext}`;
          zip.file(`xl/media/${orig}`, o.data, { base64: true });
          mediaTypes.set(o.ext, o.type);
          title = PIC_MARK + JSON.stringify({ fx: p.fx, w: p.w, h: p.h, orig });
        }
        extra.push({ w: b?.w ?? p.w, h: b?.h ?? p.h, title });
        return name;
      });
      const d = drawingXml(s, chartNo, media, extra);
      zip.file(`xl/drawings/drawing${drawingNo}.xml`, d.xml);
      zip.file(`xl/drawings/_rels/drawing${drawingNo}.xml.rels`, d.rels);
      srels.push(`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${drawingNo}.xml"/>`);
      parts.push(`<Override PartName="/xl/drawings/drawing${drawingNo}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
      if (engine) for (const ch of s.charts) {
        zip.file(`xl/charts/chart${chartNo}.xml`, chartXml(ch, s, engine));
        parts.push(`<Override PartName="/xl/charts/chart${chartNo}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);
        chartNo++;
      }
      drawingNo++;
      drawing = '<drawing r:id="rId1"/>';
    }
    const cm = commentsXml(s);
    if (cm) {
      zip.file(`xl/comments${commentNo}.xml`, cm.xml);
      zip.file(`xl/drawings/vmlDrawing${commentNo}.vml`, cm.vml);
      srels.push(`<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments${commentNo}.xml"/>`,
        `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing${commentNo}.vml"/>`);
      parts.push(`<Override PartName="/xl/comments${commentNo}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`);
      mediaTypes.set('vml', 'application/vnd.openxmlformats-officedocument.vmlDrawing');
      commentNo++;
      drawing += '<legacyDrawing r:id="rId3"/>';
    }
    if (srels.length) zip.file(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + srels.join('') + '</Relationships>');
    zip.file(`xl/worksheets/sheet${i + 1}.xml`, sheetXml(s, i === active, xfIndex, strIdx, sheetExtras(s, dxfId, prio), drawing, meta));
  });

  const tcd = pivotsToJson(wb.sheets);
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    [...mediaTypes].map(([ext, type]) => `<Default Extension="${ext}" ContentType="${type}"/>`).join('') +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    wb.sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') +
    parts.join('') +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
    (meta.used ? '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>' : '') +
    (tcd ? '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>' : '') +
    '</Types>');
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
    (tcd ? '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/>' : '') +
    '</Relationships>');
  if (tcd) zip.file('docProps/custom.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="TableurTCD"><vt:lpwstr>${esc(tcd)}</vt:lpwstr></property></Properties>`);
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  zip.file('docProps/core.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" ' +
    'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`);
  zip.file('docProps/app.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Tableur</Application></Properties>');
  zip.file('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    wb.sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
    `<Relationship Id="rId${wb.sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `<Relationship Id="rId${wb.sheets.length + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>` +
    (meta.used ? `<Relationship Id="rId${wb.sheets.length + 3}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>` : '') +
    '</Relationships>');
  zip.file('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<workbookPr/><bookViews><workbookView activeTab="${active}"/></bookViews><sheets>` +
    wb.sheets.map((s, i) => `<sheet name="${esc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') +
    `</sheets>${filterNames(wb)}<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`);
  if (meta.used) zip.file('xl/metadata.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">' +
    '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>' +
    '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>' +
    '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>');
  zip.file('xl/styles.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    (fmtList.length ? `<numFmts count="${fmtList.length}">${fmtList.map((f) => `<numFmt numFmtId="${f.id}" formatCode="${esc(f.code)}"/>`).join('')}</numFmts>` : '') +
    `<fonts count="${fontList.length}">${fontList.join('')}</fonts>` +
    `<fills count="${fillList.length}">${fillList.join('')}</fills>` +
    `<borders count="${borderList.length}">${borderList.join('')}</borders>` +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    `<cellXfs count="${xfList.length}">${xfList.join('')}</cellXfs>` +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    (dxfList.length ? `<dxfs count="${dxfList.length}">${dxfList.join('')}</dxfs>` : '') + '</styleSheet>');
  zip.file('xl/sharedStrings.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${sst.length}" uniqueCount="${sst.length}">` +
    sst.map((s) => `<si><t${/^\s|\s$|\n/.test(s) ? ' xml:space="preserve"' : ''}>${esc(s)}</t></si>`).join('') + '</sst>');
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', compression: 'DEFLATE' });
}

function sheetXml(s: Sheet, selected: boolean, xfIndex: (st?: Style) => number, strIdx: (s: string) => number,
  extras: { autoFilter: string; cond: string; validations: string }, drawing: string, meta: { used: boolean }): string {
  const u = s.used();
  const dim = u.rows < 0 ? 'A1' : `A1:${colName(Math.max(0, u.cols))}${u.rows + 1}`;
  const pane = s.frozenRows || s.frozenCols
    ? `<pane${s.frozenCols ? ` xSplit="${s.frozenCols}"` : ''}${s.frozenRows ? ` ySplit="${s.frozenRows}"` : ''} topLeftCell="${colName(s.frozenCols)}${s.frozenRows + 1}" ` +
      `activePane="${s.frozenRows && s.frozenCols ? 'bottomRight' : s.frozenRows ? 'bottomLeft' : 'topRight'}" state="frozen"/>` : '';
  const colOutline = (c: number) => (s.colLevel.has(c) ? ` outlineLevel="${s.colLevel.get(c)}"${s.foldedCols.has(c) ? ' hidden="1"' : ''}` : '') + (!s.foldedCols.has(c) && s.foldedCols.has(c - 1) ? ' collapsed="1"' : '');
  const colKeys = new Set([...s.colW.keys(), ...s.colLevel.keys(), ...[...s.foldedCols].map((c) => c + 1)]);
  const cols = [...colKeys].sort((a, b) => a - b).map((c): [number, number] => [c, s.colW.get(c) ?? DEFAULT_COL_W]).map(([c, w]) =>
    w === 0 ? `<col min="${c + 1}" max="${c + 1}" width="0" hidden="1" customWidth="1"/>`
      : `<col min="${c + 1}" max="${c + 1}" width="${Math.max(0, (w - 5) / 7).toFixed(2)}" customWidth="1"${colOutline(c)}/>`).join('');
  // Étendue des formules étalées (FILTRE, TRIER…).
  const extents = new Map<number, { r2: number; c2: number }>();
  for (const [k, cell] of s.cells) if (cell.sp !== undefined) { const r = Math.floor(k / 16384), c = k % 16384, e = extents.get(cell.sp); if (!e) extents.set(cell.sp, { r2: r, c2: c }); else { e.r2 = Math.max(e.r2, r); e.c2 = Math.max(e.c2, c); } }
  // Cellules regroupées par ligne, dans l'ordre.
  const byRow = new Map<number, [number, Cell][]>();
  for (const [k, cell] of s.cells) {
    const r = Math.floor(k / 16384);
    let list = byRow.get(r);
    if (!list) byRow.set(r, (list = []));
    list.push([k % 16384, cell]);
  }
  for (const r of s.rowH.keys()) if (!byRow.has(r)) byRow.set(r, []);
  for (const r of [...s.filtered, ...s.rowLevel.keys(), ...[...s.foldedRows].map((x) => x + 1)]) if (!byRow.has(r)) byRow.set(r, []);
  const rows = [...byRow.keys()].sort((a, b) => a - b).map((r) => {
    const h = s.filtered.has(r) ? 0 : s.rowH.get(r);
    const cells = byRow.get(r)!.sort((a, b) => a[0] - b[0]).map(([c, cell]) => cellXml(r, c, cell, xfIndex, strIdx, extents.get(Sheet.key(r, c)), meta)).join('');
    const level = s.rowLevel.get(r);
    const plan = (level ? ` outlineLevel="${level}"${s.foldedRows.has(r) && h !== 0 ? ' hidden="1"' : ''}` : '') + (!s.foldedRows.has(r) && s.foldedRows.has(r - 1) ? ' collapsed="1"' : '');
    const ht = h === undefined ? '' : h === 0 ? ' hidden="1"' : ` ht="${(h * 0.75).toFixed(2)}" customHeight="1"`;
    return `<row r="${r + 1}"${ht}${plan}>${cells}</row>`;
  }).join('');
  const merges = s.merges.length ? `<mergeCells count="${s.merges.length}">${s.merges.map((m) => `<mergeCell ref="${colName(m.c1)}${m.r1 + 1}:${colName(m.c2)}${m.r2 + 1}"/>`).join('')}</mergeCells>` : '';
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    (s.page.fit && s.page.fit !== 'none' ? '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' : '') +
    `<dimension ref="${dim}"/><sheetViews><sheetView${s.gridlines ? '' : ' showGridLines="0"'}${selected ? ' tabSelected="1"' : ''} workbookViewId="0">${pane}</sheetView></sheetViews>` +
    `<sheetFormatPr defaultColWidth="${((DEFAULT_COL_W - 5) / 7).toFixed(2)}" defaultRowHeight="${(DEFAULT_ROW_H * 0.75).toFixed(2)}" customHeight="1"${s.rowLevel.size ? ` outlineLevelRow="${Math.max(...s.rowLevel.values())}"` : ''}${s.colLevel.size ? ` outlineLevelCol="${Math.max(...s.colLevel.values())}"` : ''}/>` +
    (cols ? `<cols>${cols}</cols>` : '') + `<sheetData>${rows}</sheetData>${protectionXml(s)}${extras.autoFilter}${merges}${extras.cond}${extras.validations}` +
    (s.page.lines ? '<printOptions gridLines="1"/>' : '') + '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
    (s.page.landscape || s.page.fit ? `<pageSetup paperSize="9"${s.page.fit === 'width' ? ' fitToHeight="0"' : ''} orientation="${s.page.landscape ? 'landscape' : 'portrait'}"/>` : '') +
    `${drawing}${sparklinesXml(s)}</worksheet>`;
}

function cellXml(r: number, c: number, cell: Cell, xfIndex: (st?: Style) => number, strIdx: (s: string) => number, ext: { r2: number; c2: number } | undefined, meta: { used: boolean }): string {
  const ref = `${colName(c)}${r + 1}`;
  const si = xfIndex(cell.s);
  let sAttr = si ? ` s="${si}"` : '';
  const v = cell.v;
  if (cell.f !== undefined) {
    let dynamic = false;
    if (!cell.a) try { dynamic = canSpill(parse(cell.f, 'en')); } catch { /* formule illisible, gardée telle quelle */ }
    if (dynamic) { meta.used = true; sAttr += ' cm="1"'; }
    const f = `<f${dynamic || cell.a ? ` t="array" ref="${ref}${ext ? `:${colName(ext.c2)}${ext.r2 + 1}` : ''}"` : ''}>${esc(toFileFormula(cell.f))}</f>`;
    if (typeof v === 'number' && Number.isFinite(v)) return `<c r="${ref}"${sAttr}>${f}<v>${v}</v></c>`;
    if (typeof v === 'string') return `<c r="${ref}"${sAttr} t="str">${f}<v>${esc(v)}</v></c>`;
    if (typeof v === 'boolean') return `<c r="${ref}"${sAttr} t="b">${f}<v>${v ? 1 : 0}</v></c>`;
    if (v instanceof CellError) return `<c r="${ref}"${sAttr} t="e">${f}<v>${v.code === '#CIRC!' || v.code === '#SPILL!' || v.code === '#CALC!' ? '#VALUE!' : v.code}</v></c>`;
    return `<c r="${ref}"${sAttr}>${f}</c>`;
  }
  if (v === null || v === undefined) return `<c r="${ref}"${sAttr}/>`;
  if (typeof v === 'number') return `<c r="${ref}"${sAttr}><v>${v}</v></c>`;
  if (typeof v === 'boolean') return `<c r="${ref}"${sAttr} t="b"><v>${v ? 1 : 0}</v></c>`;
  if (v instanceof CellError) return `<c r="${ref}"${sAttr} t="e"><v>${v.code}</v></c>`;
  return `<c r="${ref}"${sAttr} t="s"><v>${strIdx(String(v))}</v></c>`;
}
