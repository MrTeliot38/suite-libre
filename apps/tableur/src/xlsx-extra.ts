// Fichiers Excel : filtre automatique, mise en forme conditionnelle, validation des données et graphiques.
// SPDX-License-Identifier: MPL-2.0
import { dec, locale } from '@suite/ui/i18n';
import { drawingMlFx, type PicFx } from '@suite/ui';
import {
  Sheet, colName, parseCellName, norm, type Range, type Style, type CondRule, type CondOp, type FilterCrit,
  type Validation, type ValidKind, type Chart, type ChartKind, type TrendKind, type Sparkline, type Permission, type DefinedName,
} from './model';
import { esc, kids, kid, all, attr, readColor, argb, toFileFormula, fromFileFormula, parseXml } from './xlsx';
import { applyFilter } from './doc';
import { quoteSheet } from './formula';
import { chartData, PALETTE, type ChartData } from './charts';
import { Engine } from './calc';
import type { Workbook } from './model';

const ref = (g: Range) => (g.r1 === g.r2 && g.c1 === g.c2 ? `${colName(g.c1)}${g.r1 + 1}` : `${colName(g.c1)}${g.r1 + 1}:${colName(g.c2)}${g.r2 + 1}`);
/** Plage écrite comme Excel la veut : colonnes ou lignes entières bornées aux limites de la feuille. */
const sqref = (g: Range) => ref({ r1: g.r1, c1: g.c1, r2: Math.min(g.r2, 1_048_575), c2: Math.min(g.c2, 16_383) });
function parseRef(t: string): Range | null {
  const [a, b] = t.replace(/\$/g, '').split(':');
  const p = parseCellName(a ?? ''), q = b ? parseCellName(b) : p;
  return p && q ? norm({ r1: p.r, c1: p.c, r2: q.r, c2: q.c }) : null;
}
const num = (s?: string) => s !== undefined && s !== '' && Number.isFinite(Number(s));

// ======================================================================
// Écriture
// ======================================================================
const CF_OP: Record<string, string> = { gt: 'greaterThan', ge: 'greaterThanOrEqual', lt: 'lessThan', le: 'lessThanOrEqual', eq: 'equal', ne: 'notEqual', between: 'between', notBetween: 'notBetween' };
const OP_OF = Object.fromEntries(Object.entries(CF_OP).map(([k, v]) => [v, k])) as Record<string, CondOp>;
const PERIOD_XL: Record<string, string> = { last7: 'last7Days' };

/** Valeur de comparaison telle qu'écrite dans une formule du fichier. */
const fval = (v?: string) => (v === undefined ? '0' : v.startsWith('=') ? toFileFormula(v.slice(1)) : num(v) ? v : `"${v.replace(/"/g, '""')}"`);

function periodFormula(p: string, a: string): string {
  const d = `FLOOR(${a},1)`, rd = `ROUNDDOWN(${a},0)`;
  switch (p) {
    case 'yesterday': return `${d}=TODAY()-1`;
    case 'tomorrow': return `${d}=TODAY()+1`;
    case 'last7': return `AND(TODAY()-${d}<=6,${d}<=TODAY())`;
    case 'thisWeek': return `AND(TODAY()-${rd}<=WEEKDAY(TODAY())-1,${rd}-TODAY()<=7-WEEKDAY(TODAY()))`;
    case 'lastWeek': return `AND(TODAY()-${rd}>=(WEEKDAY(TODAY())),TODAY()-${rd}<(WEEKDAY(TODAY())+7))`;
    case 'nextWeek': return `AND(${rd}-TODAY()>(7-WEEKDAY(TODAY())),${rd}-TODAY()<(15-WEEKDAY(TODAY())))`;
    case 'thisMonth': return `AND(MONTH(${a})=MONTH(TODAY()),YEAR(${a})=YEAR(TODAY()))`;
    case 'lastMonth': return `AND(MONTH(${a})=MONTH(EDATE(TODAY(),0-1)),YEAR(${a})=YEAR(EDATE(TODAY(),0-1)))`;
    case 'nextMonth': return `AND(MONTH(${a})=MONTH(EDATE(TODAY(),0+1)),YEAR(${a})=YEAR(EDATE(TODAY(),0+1)))`;
  }
  return `${d}=TODAY()`;
}

/** Style différentiel (dxf) d'une règle. */
export function dxfXml(st: Style): string {
  const font = st.bold || st.italic || st.color || st.underline || st.strike
    ? `<font>${st.bold ? '<b/>' : ''}${st.italic ? '<i/>' : ''}${st.strike ? '<strike/>' : ''}${st.underline ? '<u/>' : ''}${st.color ? `<color rgb="${argb(st.color)}"/>` : ''}</font>` : '';
  const fill = st.fill ? `<fill><patternFill><bgColor rgb="${argb(st.fill)}"/></patternFill></fill>` : '';
  return `<dxf>${font}${fill}</dxf>`;
}

/** Morceaux XML d'une feuille à placer après sheetData (ordre imposé par le format). */
export function sheetExtras(s: Sheet, dxfId: (st: Style) => number, prio: { n: number }): { autoFilter: string; cond: string; validations: string } {
  // Filtre automatique.
  let autoFilter = '';
  if (s.autoFilter) {
    const af = s.autoFilter;
    const cols = Object.entries(af.cols).map(([c, k]) => {
      const colId = Number(c) - af.range.c1;
      if (colId < 0) return '';
      if (k.values) {
        const blank = k.values.includes('');
        return `<filterColumn colId="${colId}"><filters${blank ? ' blank="1"' : ''}>${k.values.filter((v) => v !== '').map((v) => `<filter val="${esc(v)}"/>`).join('')}</filters></filterColumn>`;
      }
      if (k.op) {
        const one = (op: CondOp, v: string) => {
          switch (op) {
            case 'contains': return `<customFilter operator="equal" val="*${esc(v)}*"/>`;
            case 'notContains': return `<customFilter operator="notEqual" val="*${esc(v)}*"/>`;
            case 'begins': return `<customFilter operator="equal" val="${esc(v)}*"/>`;
            case 'ends': return `<customFilter operator="equal" val="*${esc(v)}"/>`;
          }
          return `<customFilter operator="${CF_OP[op]}" val="${esc(v)}"/>`;
        };
        const a = (k.a ?? '').replace(/\s/g, '').replace(',', '.');
        const b = (k.b ?? '').replace(/\s/g, '').replace(',', '.');
        if (k.op === 'between') return `<filterColumn colId="${colId}"><customFilters and="1"><customFilter operator="greaterThanOrEqual" val="${esc(a)}"/><customFilter operator="lessThanOrEqual" val="${esc(b)}"/></customFilters></filterColumn>`;
        if (k.op === 'notBetween') return `<filterColumn colId="${colId}"><customFilters><customFilter operator="lessThan" val="${esc(a)}"/><customFilter operator="greaterThan" val="${esc(b)}"/></customFilters></filterColumn>`;
        return `<filterColumn colId="${colId}"><customFilters>${one(k.op, ['contains', 'notContains', 'begins', 'ends'].includes(k.op) ? k.a ?? '' : a)}</customFilters></filterColumn>`;
      }
      return '';
    }).join('');
    autoFilter = `<autoFilter ref="${ref(af.range)}">${cols}</autoFilter>`;
  }
  // Mise en forme conditionnelle (une balise par règle, dans l'ordre de priorité).
  const cond = s.cond.map((r) => {
    const tl = `${colName(r.range.c1)}${r.range.r1 + 1}`;
    const p = prio.n++;
    const stop = r.stop ? ' stopIfTrue="1"' : '';
    const dx = () => ` dxfId="${dxfId(r.style ?? {})}"`;
    let rule = '';
    const text = (r.a ?? '').replace(/"/g, '""');
    switch (r.kind) {
      case 'cell': rule = `<cfRule type="cellIs"${dx()} priority="${p}"${stop} operator="${CF_OP[r.op ?? 'gt']}"><formula>${esc(fval(r.a))}</formula>${r.b !== undefined ? `<formula>${esc(fval(r.b))}</formula>` : ''}</cfRule>`; break;
      case 'text':
        if (r.op === 'notContains') rule = `<cfRule type="notContainsText"${dx()} priority="${p}"${stop} operator="notContains" text="${esc(r.a ?? '')}"><formula>${esc(`ISERROR(SEARCH("${text}",${tl}))`)}</formula></cfRule>`;
        else if (r.op === 'begins') rule = `<cfRule type="beginsWith"${dx()} priority="${p}"${stop} operator="beginsWith" text="${esc(r.a ?? '')}"><formula>${esc(`LEFT(${tl},LEN("${text}"))="${text}"`)}</formula></cfRule>`;
        else if (r.op === 'ends') rule = `<cfRule type="endsWith"${dx()} priority="${p}"${stop} operator="endsWith" text="${esc(r.a ?? '')}"><formula>${esc(`RIGHT(${tl},LEN("${text}"))="${text}"`)}</formula></cfRule>`;
        else rule = `<cfRule type="containsText"${dx()} priority="${p}"${stop} operator="containsText" text="${esc(r.a ?? '')}"><formula>${esc(`NOT(ISERROR(SEARCH("${text}",${tl})))`)}</formula></cfRule>`;
        break;
      case 'dup': rule = `<cfRule type="duplicateValues"${dx()} priority="${p}"${stop}/>`; break;
      case 'unique': rule = `<cfRule type="uniqueValues"${dx()} priority="${p}"${stop}/>`; break;
      case 'top': case 'bottom': rule = `<cfRule type="top10"${dx()} priority="${p}"${stop} rank="${r.n ?? 10}"${r.percent ? ' percent="1"' : ''}${r.kind === 'bottom' ? ' bottom="1"' : ''}/>`; break;
      case 'aboveAvg': rule = `<cfRule type="aboveAverage"${dx()} priority="${p}"${stop}/>`; break;
      case 'belowAvg': rule = `<cfRule type="aboveAverage"${dx()} priority="${p}"${stop} aboveAverage="0"/>`; break;
      case 'blank': rule = `<cfRule type="containsBlanks"${dx()} priority="${p}"${stop}><formula>LEN(TRIM(${tl}))=0</formula></cfRule>`; break;
      case 'notBlank': rule = `<cfRule type="notContainsBlanks"${dx()} priority="${p}"${stop}><formula>LEN(TRIM(${tl}))&gt;0</formula></cfRule>`; break;
      case 'date': rule = `<cfRule type="timePeriod"${dx()} priority="${p}"${stop} timePeriod="${PERIOD_XL[r.period ?? 'today'] ?? r.period ?? 'today'}"><formula>${esc(periodFormula(r.period ?? 'today', tl))}</formula></cfRule>`; break;
      case 'formula': rule = `<cfRule type="expression"${dx()} priority="${p}"${stop}><formula>${esc(toFileFormula(r.a ?? 'FALSE'))}</formula></cfRule>`; break;
      case 'scale': {
        const c = r.colors ?? ['#F8696B', '#FFEB84', '#63BE7B'];
        const vos = c.length >= 3 ? '<cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/>' : '<cfvo type="min"/><cfvo type="max"/>';
        rule = `<cfRule type="colorScale" priority="${p}"><colorScale>${vos}${c.map((x) => `<color rgb="${argb(x)}"/>`).join('')}</colorScale></cfRule>`;
        break;
      }
      case 'bar': rule = `<cfRule type="dataBar" priority="${p}"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="${argb(r.colors?.[0] ?? '#638EC6')}"/></dataBar></cfRule>`; break;
    }
    return rule ? `<conditionalFormatting sqref="${sqref(r.range)}">${rule}</conditionalFormatting>` : '';
  }).join('');
  // Validation des données.
  const TYPE: Record<ValidKind, string> = { list: 'list', whole: 'whole', decimal: 'decimal', date: 'date', length: 'textLength', any: 'none' };
  const dv = s.validations.filter((v) => v.kind !== 'any').map((v) => {
    const f = (x?: string) => (x === undefined ? '' : x.startsWith('=') ? toFileFormula(x.slice(1)) : x);
    let formulas = '';
    if (v.kind === 'list') formulas = `<formula1>${esc(v.source ? toFileFormula(v.source) : `"${(v.items ?? []).join(',').replace(/"/g, '""')}"`)}</formula1>`;
    else formulas = `<formula1>${esc(f(v.a))}</formula1>${v.b !== undefined ? `<formula2>${esc(f(v.b))}</formula2>` : ''}`;
    const op = v.kind !== 'list' && v.op && v.op !== 'between' ? ` operator="${CF_OP[v.op] ?? 'between'}"` : '';
    return `<dataValidation type="${TYPE[v.kind]}"${v.strict === false ? ' errorStyle="warning"' : ''}${op}${v.blank !== false ? ' allowBlank="1"' : ''} showInputMessage="1" showErrorMessage="1"` +
      `${v.error ? ` error="${esc(v.error)}"` : ''} sqref="${sqref(v.range)}">${formulas}</dataValidation>`;
  });
  const validations = dv.length ? `<dataValidations count="${dv.length}">${dv.join('')}</dataValidations>` : '';
  return { autoFilter, cond, validations };
}

// ---------- Graphiques ----------
const EMU = 9525; // EMU par pixel (96 ppp)
/** Cellule et décalage (en EMU) d'une position en pixels. */
function anchorOf(s: Sheet, x: number, y: number): { col: number; colOff: number; row: number; rowOff: number } {
  let c = 0, px = 0;
  while (c < 16_383 && px + s.colWidth(c) <= x) { px += s.colWidth(c); c++; }
  let r = 0, py = 0;
  while (r < 1_048_575 && py + (s.rowH.get(r) ?? 21) <= y) { py += s.rowH.get(r) ?? 21; r++; }
  return { col: c, colOff: Math.round((x - px) * EMU), row: r, rowOff: Math.round((y - py) * EMU) };
}

const C_NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

function richTitle(t: string, look?: { sz: number; ink: string }): string {
  const size = look?.sz ?? 1400, fill = look ? `<a:solidFill><a:srgbClr val="${look.ink}"/></a:solidFill>` : '';
  return `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}" b="0">${fill}</a:defRPr></a:pPr><a:r><a:rPr lang="${locale}" sz="${size}" b="0">${fill}</a:rPr><a:t>${esc(t)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
}

const TREND_OUT: Record<TrendKind, string> = { linear: 'linear', exp: 'exp', log: 'log', poly: 'poly', avg: 'movingAvg' };
const TREND_IN: Record<string, TrendKind> = { linear: 'linear', exp: 'exp', log: 'log', poly: 'poly', movingAvg: 'avg', power: 'exp' };
/** Réglages propres aux présentations : couleurs du thème, taille du texte en points, classeur joint. */
export interface ChartXmlLook { data: ChartData; palette: string[]; text: string; grid: string; size: number; font: string; tail?: string }
/** XML d'un graphique (DrawingML), avec les valeurs en cache pour les lecteurs qui ne recalculent pas. */
export function chartXml(ch: Chart, sheet: Sheet, engine: Engine, look?: ChartXmlLook): string {
  const data = look?.data ?? chartData(ch, sheet, engine), palette = look?.palette ?? PALETTE;
  const ink = (look?.text ?? '#595959').slice(1), gridInk = (look?.grid ?? '#D9D9D9').slice(1), sz = Math.round((look?.size ?? 9) * 100);
  const series = data?.series ?? [];
  const cats = data?.categories ?? [];
  const strCache = (vals: string[]) => `<c:strCache><c:ptCount val="${vals.length}"/>${vals.map((v, i) => `<c:pt idx="${i}"><c:v>${esc(v)}</c:v></c:pt>`).join('')}</c:strCache>`;
  const numCache = (vals: (number | null)[]) => `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${vals.length}"/>${vals.map((v, i) => (v === null ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('')}</c:numCache>`;
  const catXml = data?.catRef ? `<c:cat><c:strRef><c:f>${esc(data.catRef)}</c:f>${strCache(cats)}</c:strRef></c:cat>` : '';
  const pie = ch.kind === 'pie' || ch.kind === 'doughnut';
  const labels = ch.labels ?? pie;
  const dLbls = labels
    ? `<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:showLegendKey val="0"/><c:showVal val="${pie ? 0 : 1}"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="${pie ? 1 : 0}"/><c:showBubbleSize val="0"/>${pie ? '<c:showLeaderLines val="1"/>' : ''}</c:dLbls>`
    : '';
  const asLine = new Set(ch.kind === 'col' ? ch.lines ?? [] : []);
  const onRight = new Set(['col', 'line', 'area'].includes(ch.kind) && !ch.stacked ? (ch.secondary ?? []).filter((i) => i < series.length) : []);
  if (onRight.size === series.length) onRight.clear();
  const trend = (i: number, color: string) => {
    const t = ['col', 'line', 'area', 'scatter'].includes(ch.kind) && !(ch.stacked && ch.kind !== 'line') ? ch.trends?.[i] : undefined;
    return t ? `<c:trendline><c:spPr><a:ln w="19050" cap="rnd"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:prstDash val="sysDot"/></a:ln></c:spPr><c:trendlineType val="${TREND_OUT[t]}"/>${t === 'poly' ? '<c:order val="2"/>' : t === 'avg' ? '<c:period val="2"/>' : ''}<c:dispRSqr val="0"/><c:dispEq val="0"/></c:trendline>` : '';
  };
  const serList = series.map((s, i) => {
    const kind = asLine.has(i) ? 'line' : ch.kind;
    const tx = s.nameRef ? `<c:tx><c:strRef><c:f>${esc(s.nameRef)}</c:f>${strCache([s.name])}</c:strRef></c:tx>` : `<c:tx><c:v>${esc(s.name)}</c:v></c:tx>`;
    const color = s.color.replace('#', '').toUpperCase();
    let sp = `<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr>`;
    if (kind === 'line') sp = `<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:round/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr></c:marker>`;
    if (ch.kind === 'scatter') sp = `<c:spPr><a:ln w="25400"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr></c:marker>`;
    if (pie) sp = cats.map((_, k) => `<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${palette[k % palette.length].slice(1)}"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>`).join('');
    const val = `<c:numRef><c:f>${esc(s.ref ?? '')}</c:f>${numCache(s.values)}</c:numRef>`;
    if (ch.kind === 'scatter') {
      const xs = data?.xs ? `<c:xVal><c:numRef><c:f>${esc(data.catRef ?? '')}</c:f>${numCache(data.xs)}</c:numRef></c:xVal>` : '';
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${sp}${dLbls}${trend(i, color)}${xs}<c:yVal>${val}</c:yVal><c:smooth val="0"/></c:ser>`;
    }
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${sp}${kind === 'col' || kind === 'bar' ? '<c:invertIfNegative val="0"/>' : ''}${dLbls}${trend(i, color)}${catXml}<c:val>${val}</c:val>${kind === 'line' ? '<c:smooth val="0"/>' : ''}</c:ser>`;
  });
  const pick = (line: boolean, right: boolean) => serList.filter((_, i) => asLine.has(i) === line && onRight.has(i) === right).join('');
  const sers = pick(false, false);
  const axIds = '<c:axId val="500000001"/><c:axId val="500000002"/>', axIds2 = '<c:axId val="500000003"/><c:axId val="500000004"/>';
  const stacked = !!ch.stacked && ['col', 'bar', 'area'].includes(ch.kind);
  let plot = '';
  switch (ch.kind) {
    case 'col': case 'bar':
      plot = `<c:barChart><c:barDir val="${ch.kind === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${stacked ? 'stacked' : 'clustered'}"/><c:varyColors val="0"/>${sers}<c:gapWidth val="150"/>${stacked ? '<c:overlap val="100"/>' : ''}${axIds}</c:barChart>`; break;
    case 'line': plot = `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers}<c:marker val="1"/>${axIds}</c:lineChart>`; break;
    case 'area': plot = `<c:areaChart><c:grouping val="${stacked ? 'stacked' : 'standard'}"/><c:varyColors val="0"/>${sers}${axIds}</c:areaChart>`; break;
    case 'pie': plot = `<c:pieChart><c:varyColors val="1"/>${sers}<c:firstSliceAng val="0"/></c:pieChart>`; break;
    case 'doughnut': plot = `<c:doughnutChart><c:varyColors val="1"/>${sers}<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>`; break;
    case 'scatter': plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${sers}${axIds}</c:scatterChart>`; break;
  }
  const lineGroup = (list: string, ids: string) => (list ? `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${list}<c:marker val="1"/>${ids}</c:lineChart>` : '');
  if (asLine.size && !sers && !pick(false, true)) plot = '';
  plot += lineGroup(pick(true, false), axIds);
  const right = pick(false, true);
  if (right) plot += ch.kind === 'line' ? lineGroup(right, axIds2) : ch.kind === 'area' ? `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${right}${axIds2}</c:areaChart>`
    : `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${right}<c:gapWidth val="150"/>${axIds2}</c:barChart>`;
  plot += lineGroup(pick(true, true), axIds2);
  const grid = `<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="${gridInk}"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>`;
  const axLine = `<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="${look ? gridInk : 'BFBFBF'}"/></a:solidFill></a:ln></c:spPr>`;
  const txPr = `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${sz}"><a:solidFill><a:srgbClr val="${ink}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="${locale}"/></a:p></c:txPr>`;
  const fmt = data?.fmt ? `<c:numFmt formatCode="${esc(data.fmt)}" sourceLinked="1"/>` : '<c:numFmt formatCode="General" sourceLinked="1"/>';
  const horizontal = ch.kind === 'bar';
  const axes = pie ? '' : ch.kind === 'scatter'
    ? `<c:valAx><c:axId val="500000001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${axLine}${txPr}<c:crossAx val="500000002"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>` +
      `<c:valAx><c:axId val="500000002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>${grid}${fmt}<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr>${txPr}<c:crossAx val="500000001"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`
    : `<c:catAx><c:axId val="500000001"/><c:scaling><c:orientation val="${horizontal ? 'maxMin' : 'minMax'}"/></c:scaling><c:delete val="0"/><c:axPos val="${horizontal ? 'l' : 'b'}"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${axLine}${txPr}<c:crossAx val="500000002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` +
      `<c:valAx><c:axId val="500000002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${horizontal ? 'b' : 'l'}"/>${grid}${fmt}<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr>${txPr}<c:crossAx val="500000001"/><c:crosses val="${horizontal ? 'max' : 'autoZero'}"/><c:crossBetween val="between"/></c:valAx>`;
  const axes2 = onRight.size ? `<c:valAx><c:axId val="500000004"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="r"/>${fmt}<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr>${txPr}<c:crossAx val="500000003"/><c:crosses val="max"/><c:crossBetween val="between"/></c:valAx>` +
    '<c:catAx><c:axId val="500000003"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="b"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500000004"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>' : '';
  const legendPos = ch.legend ?? (pie || series.length > 1 ? 'bottom' : 'none');
  const legend = legendPos === 'none' ? '' : `<c:legend><c:legendPos val="${legendPos === 'right' ? 'r' : legendPos === 'top' ? 't' : 'b'}"/><c:overlay val="0"/>${txPr}</c:legend>`;
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<c:chartSpace ${C_NS}><c:roundedCorners val="0"/><c:chart>${ch.title ? richTitle(ch.title, look && { sz: Math.round(sz * 1.4), ink }) + '<c:autoTitleDeleted val="0"/>' : '<c:autoTitleDeleted val="1"/>'}` +
    `<c:plotArea><c:layout/>${plot}${axes}${axes2}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
    (look ? '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>' : '<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr>') +
    `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr${look ? ` sz="${sz}"` : ''}>${look ? `<a:solidFill><a:srgbClr val="${ink}"/></a:solidFill>` : ''}<a:latin typeface="${esc(look?.font ?? 'Calibri')}"/></a:defRPr></a:pPr><a:endParaRPr lang="${locale}"/></a:p></c:txPr>${look?.tail ?? ''}</c:chartSpace>`;
}

/** Dessin (ancrage des graphiques) d'une feuille ; firstChart = numéro du premier graphique. */
/** Extension et type d'une image « data: ». */
export function pictureFile(src: string): { ext: string; type: string; data: string } {
  const m = /^data:([^;,]+)(;base64)?,(.*)$/s.exec(src);
  const type = m?.[1] ?? 'image/png';
  const ext = type === 'image/jpeg' ? 'jpeg' : type === 'image/gif' ? 'gif' : type === 'image/svg+xml' ? 'svg' : type === 'image/webp' ? 'webp' : 'png';
  const data = m ? (m[2] ? m[3] : btoa(unescape(encodeURIComponent(decodeURIComponent(m[3]))))) : '';
  return { ext, type, data };
}

/** Dessin d'une feuille : graphiques (rId1…) puis images (à la suite). */
/** Préfixe du titre d'une image retouchée par le Tableur (réglages et image d'origine). */
export const PIC_MARK = 'tableur-img:';
/** Taille réelle (avec l'ombre) et titre de chaque image du dessin. */
export interface PicExtra { w: number; h: number; title?: string }
export function drawingXml(s: Sheet, firstChart: number, media: string[], extra: PicExtra[] = []): { xml: string; rels: string } {
  const from = (x: number, y: number, w: number, hh: number) => {
    const a = anchorOf(s, x, y), b = anchorOf(s, x + w, y + hh);
    return `<xdr:from><xdr:col>${a.col}</xdr:col><xdr:colOff>${a.colOff}</xdr:colOff><xdr:row>${a.row}</xdr:row><xdr:rowOff>${a.rowOff}</xdr:rowOff></xdr:from>` +
      `<xdr:to><xdr:col>${b.col}</xdr:col><xdr:colOff>${b.colOff}</xdr:colOff><xdr:row>${b.row}</xdr:row><xdr:rowOff>${b.rowOff}</xdr:rowOff></xdr:to>`;
  };
  const charts = s.charts.map((ch, i) => '<xdr:twoCellAnchor editAs="oneCell">' + from(ch.x, ch.y, ch.w, ch.h) +
      `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="Graphique ${i + 1}"${ch.title ? ` descr="${esc(ch.title)}"` : ''}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
      '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
      `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId${i + 1}"/></a:graphicData></a:graphic>` +
      '</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>');
  const pics = s.images.map((p, k) => {
    const id = s.charts.length + k + 2, rid = `rId${s.charts.length + k + 1}`;
    const e = extra[k], w = e?.w ?? p.w, hh = e?.h ?? p.h;
    // « Déplacer avec les cellules » (oneCell) ou « Ne pas déplacer » (absolute), comme dans Excel.
    return `<xdr:twoCellAnchor editAs="${p.anchor === 'fixed' ? 'absolute' : 'oneCell'}">` + from(p.x, p.y, w, hh) +
      `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="Image ${k + 1}"${p.name ? ` descr="${esc(p.name)}"` : ''}${e?.title ? ` title="${esc(e.title)}"` : ''}/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
      `<xdr:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
      `<xdr:spPr><a:xfrm><a:off x="${Math.round(p.x * EMU)}" y="${Math.round(p.y * EMU)}"/><a:ext cx="${Math.round(w * EMU)}" cy="${Math.round(hh * EMU)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
      '</xdr:pic><xdr:clientData/></xdr:twoCellAnchor>';
  });
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    charts.join('') + pics.join('') + '</xdr:wsDr>';
  const rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    s.charts.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${firstChart + i}.xml"/>`).join('') +
    media.map((m, k) => `<Relationship Id="rId${s.charts.length + k + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${m}"/>`).join('') +
    '</Relationships>';
  return { xml, rels };
}

/** Commentaires d'une feuille : la partie « comments » et le dessin VML qu'Excel utilise pour les afficher. */
export function commentsXml(s: Sheet): { xml: string; vml: string } | null {
  const notes = [...s.cells].filter(([, c]) => c.n !== undefined).sort((a, b) => a[0] - b[0]);
  if (!notes.length) return null;
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Tableur</author></authors><commentList>' +
    notes.map(([k, c]) => `<comment ref="${colName(k % 16384)}${Math.floor(k / 16384) + 1}" authorId="0"><text><t xml:space="preserve">${esc(c.n!)}</t></text></comment>`).join('') +
    '</commentList></comments>';
  const vml = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>' +
    '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>' +
    notes.map(([k], i) => {
      const r = Math.floor(k / 16384), c = k % 16384;
      return `<v:shape id="_x0000_s${1025 + i}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">` +
        '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>' +
        `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${c + 1}, 15, ${r}, 2, ${c + 3}, 15, ${r + 4}, 16</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${r}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`;
    }).join('') + '</xml>';
  return { xml, vml };
}

/** Lit les commentaires (anciens « notes » et fils de discussion récents, gardés comme texte). */
export function readComments(s: Sheet, xml: string): void {
  const doc = parseXml(xml);
  const authors = kids(kid(doc.documentElement, 'authors'), 'author').map((a) => a.textContent ?? '');
  for (const cm of all(doc, 'comment')) {
    const p = parseCellName(attr(cm, 'ref') ?? '');
    if (!p) continue;
    const t = kid(cm, 'text');
    let text = t ? (kid(t, 't')?.textContent ?? kids(t, 'r').map((r) => kid(r, 't')?.textContent ?? '').join('')) : '';
    // Excel préfixe souvent le texte du nom de l'auteur (« Marie : ») ; on le garde tel quel sauf la ligne vide finale.
    text = text.replace(/\s+$/, '');
    // Commentaires « à fil » d'Excel 365 : texte de remplacement « [Commentaire à thread]… » ; on garde le texte.
    void authors;
    if (!text) continue;
    const old = s.get(p.r, p.c);
    s.cells.set(Sheet.key(p.r, p.c), { ...(old ?? { v: null }), n: text });
  }
}

/** Noms définis requis par Excel pour les filtres automatiques. */
export function filterNames(wb: Workbook): string {
  const names = wb.sheets.map((s, i) => (s.autoFilter
    ? `<definedName name="_xlnm._FilterDatabase" localSheetId="${i}" hidden="1">${esc(quoteSheet(s.name))}!${absRef(s.autoFilter.range)}</definedName>` : '') +
    (s.printArea.length ? `<definedName name="_xlnm.Print_Area" localSheetId="${i}">${s.printArea.map((g) => `${esc(quoteSheet(s.name))}!${absRef(g)}`).join(',')}</definedName>` : '') +
    (s.page.titleRows ? `<definedName name="_xlnm.Print_Titles" localSheetId="${i}">${esc(quoteSheet(s.name))}!$${s.page.titleRows.r1 + 1}:$${s.page.titleRows.r2 + 1}</definedName>` : '')).join('') +
    wb.names.map((n) => { const local = n.sheet === undefined ? -1 : wb.sheets.findIndex((s) => s.name.toLowerCase() === n.sheet!.toLowerCase()); return `<definedName name="${esc(n.name)}"${local >= 0 ? ` localSheetId="${local}"` : ''}>${esc(toFileFormula(n.ref))}</definedName>`; }).join('');
  return names ? `<definedNames>${names}</definedNames>` : '';
}
/** Lit les noms définis, les zones et les titres à imprimer (les feuilles sont déjà lues, dans l'ordre). */
export function readNames(wbXml: Document, wb: Workbook, order: (Sheet | undefined)[]): void {
  for (const el of all(wbXml, 'definedName')) {
    const name = attr(el, 'name') ?? '', body = (el.textContent ?? '').trim();
    const sheet = attr(el, 'localSheetId') !== null ? order[Number(attr(el, 'localSheetId'))] : undefined;
    if (name === '_xlnm.Print_Area' && sheet) {
      for (const m of body.matchAll(/!(\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?)/g)) { const g = parseRef(m[1]); if (g) sheet.printArea.push(g); }
    } else if (name === '_xlnm.Print_Titles' && sheet) {
      const m = /!\$?(\d+):\$?(\d+)/.exec(body);
      if (m) sheet.page.titleRows = { r1: +m[1] - 1, r2: +m[2] - 1 };
    } else if (!name.startsWith('_xlnm.') && attr(el, 'hidden') !== '1' && body && !/#REF!|\[\d+\]/.test(body)) {
      const n: DefinedName = { name, ref: fromFileFormula(body) };
      if (attr(el, 'localSheetId') !== null && sheet) n.sheet = sheet.name;
      wb.names.push(n);
    }
  }
}

// ---------- Protection ----------
const PERMS: [Permission, string][] = [['formatCells', 'formatCells'], ['formatColumns', 'formatColumns'], ['formatRows', 'formatRows'], ['insertColumns', 'insertColumns'], ['insertRows', 'insertRows'],
  ['deleteColumns', 'deleteColumns'], ['deleteRows', 'deleteRows'], ['sort', 'sort'], ['autoFilter', 'autoFilter']];
export function protectionXml(s: Sheet): string {
  const p = s.protect;
  if (!p) return '';
  const h = p.hash;
  const hash = !h ? '' : h.alg === 'legacy' ? ` password="${esc(h.hash)}"` : ` algorithmName="${esc(h.alg)}" hashValue="${esc(h.hash)}" saltValue="${esc(h.salt ?? '')}" spinCount="${h.spin ?? 0}"`;
  // Dans le fichier, « 0 » veut dire permis pour ces options, et « 1 » protégé pour les objets.
  return `<sheetProtection${hash} sheet="1"${p.allow.includes('objects') ? '' : ' objects="1" scenarios="1"'}${PERMS.filter(([k]) => p.allow.includes(k)).map(([, a]) => ` ${a}="0"`).join('')}/>`;
}
export function readProtection(root: Element, s: Sheet): void {
  const el = kid(root, 'sheetProtection');
  const on = (n: string) => attr(el, n) === '1' || attr(el, n) === 'true';
  if (!el || !on('sheet')) return;
  const allow = PERMS.filter(([, a]) => attr(el, a) === '0' || attr(el, a) === 'false').map(([k]) => k);
  if (!on('objects')) allow.push('objects');
  s.protect = { allow };
  const alg = attr(el, 'algorithmName'), hash = attr(el, 'hashValue'), old = attr(el, 'password');
  if (alg && hash) s.protect.hash = { alg, hash, salt: attr(el, 'saltValue') ?? undefined, spin: Number(attr(el, 'spinCount') ?? 0) };
  else if (old) s.protect.hash = { alg: 'legacy', hash: old };
}

// ---------- Graphiques sparkline ----------
export function sparklinesXml(s: Sheet): string {
  if (!s.sparklines.length) return '';
  const groups = new Map<string, Sparkline[]>();
  for (const p of s.sparklines) { const k = `${p.kind}|${p.color ?? ''}|${p.markers ?? ''}`; groups.set(k, [...(groups.get(k) ?? []), p]); }
  const out = [...groups.values()].map((list) => {
    const { kind, color, markers } = list[0];
    return `<x14:sparklineGroup${kind === 'line' ? '' : ` type="${kind === 'column' ? 'column' : 'stacked'}"`} displayEmptyCellsAs="gap"${markers ? ' markers="1"' : ''}${kind === 'winLoss' ? ' negative="1"' : ''}>` +
      `<x14:colorSeries rgb="${argb(color ?? '#376092')}"/><x14:colorNegative rgb="FFD00000"/><x14:colorAxis rgb="FF000000"/><x14:colorMarkers rgb="${argb(color ?? '#376092')}"/>` +
      `<x14:sparklines>${list.map((p) => `<x14:sparkline><xm:f>${esc(p.data)}</xm:f><xm:sqref>${colName(p.c)}${p.r + 1}</xm:sqref></x14:sparkline>`).join('')}</x14:sparklines></x14:sparklineGroup>`;
  }).join('');
  return '<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
    `<x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${out}</x14:sparklineGroups></ext></extLst>`;
}
export function readSparklines(root: Element, s: Sheet): void {
  for (const g of all(root, 'sparklineGroup')) {
    const t = attr(g, 'type');
    const kind = t === 'column' ? 'column' : t === 'stacked' ? 'winLoss' : 'line';
    const color = readColor(kid(g, 'colorSeries'));
    for (const sp of all(g, 'sparkline')) {
      const data = kid(sp, 'f')?.textContent?.trim(), at = parseCellName(kid(sp, 'sqref')?.textContent ?? '');
      if (data && at) s.sparklines.push({ r: at.r, c: at.c, data, kind, ...(color ? { color } : {}), ...(attr(g, 'markers') === '1' ? { markers: true } : {}) });
    }
  }
}

const absRef = (g: Range) => `$${colName(g.c1)}$${g.r1 + 1}:$${colName(g.c2)}$${g.r2 + 1}`;

// ======================================================================
// Lecture
// ======================================================================
/** Styles différentiels (dxfs) du fichier, pour la mise en forme conditionnelle. */
export function readDxfs(styles: Element): Style[] {
  return kids(kid(styles, 'dxfs'), 'dxf').map((d) => {
    const st: Style = {};
    const f = kid(d, 'font');
    if (f) {
      if (kid(f, 'b') && attr(kid(f, 'b'), 'val') !== '0') st.bold = true;
      if (kid(f, 'i') && attr(kid(f, 'i'), 'val') !== '0') st.italic = true;
      if (kid(f, 'strike') && attr(kid(f, 'strike'), 'val') !== '0') st.strike = true;
      if (kid(f, 'u') && attr(kid(f, 'u'), 'val') !== 'none') st.underline = true;
      const c = readColor(kid(f, 'color')); if (c) st.color = c;
    }
    const p = kid(kid(d, 'fill'), 'patternFill');
    if (p) { const c = readColor(kid(p, 'bgColor')) ?? readColor(kid(p, 'fgColor')); if (c) st.fill = c; }
    return st;
  });
}

const PERIOD_OF: Record<string, string> = { last7Days: 'last7' };
/** Filtre, règles et validations d'une feuille déjà lue (les lignes masquées par le filtre sont recalculées). */
export function readSheetExtras(root: Element, s: Sheet, dxfs: Style[]): void {
  // Filtre automatique.
  const af = kid(root, 'autoFilter');
  const range = af && parseRef(attr(af, 'ref') ?? '');
  if (af && range) {
    const cols: Record<number, FilterCrit> = {};
    for (const fc of kids(af, 'filterColumn')) {
      const c = range.c1 + Number(attr(fc, 'colId') ?? 0);
      const filters = kid(fc, 'filters');
      const custom = kid(fc, 'customFilters');
      if (filters) {
        const values = kids(filters, 'filter').map((f) => attr(f, 'val') ?? '');
        if (attr(filters, 'blank') === '1' || attr(filters, 'blank') === 'true') values.push('');
        cols[c] = { values };
      } else if (custom) {
        const cf = kids(custom, 'customFilter');
        const and = attr(custom, 'and') === '1' || attr(custom, 'and') === 'true';
        const op0 = attr(cf[0], 'operator') ?? 'equal', v0 = attr(cf[0], 'val') ?? '';
        if (cf.length === 2 && and && op0 === 'greaterThanOrEqual' && attr(cf[1], 'operator') === 'lessThanOrEqual') cols[c] = { op: 'between', a: v0, b: attr(cf[1], 'val') ?? '' };
        else if (/^\*.*\*$/.test(v0)) cols[c] = { op: op0 === 'notEqual' ? 'notContains' : 'contains', a: v0.slice(1, -1) };
        else if (v0.endsWith('*') && op0 === 'equal') cols[c] = { op: 'begins', a: v0.slice(0, -1) };
        else if (v0.startsWith('*') && op0 === 'equal') cols[c] = { op: 'ends', a: v0.slice(1) };
        else cols[c] = { op: OP_OF[op0] ?? 'eq', a: dec(v0) };
      }
    }
    s.autoFilter = { range, cols };
    // Les lignes masquées par le filtre sont recalculées à partir des critères.
    for (let r = range.r1 + 1; r <= range.r2; r++) if (s.rowH.get(r) === 0) s.rowH.delete(r);
    applyFilter(s);
  }
  // Mise en forme conditionnelle.
  for (const cfEl of kids(root, 'conditionalFormatting')) {
    const ranges = (attr(cfEl, 'sqref') ?? '').split(/\s+/).map(parseRef).filter((g): g is Range => !!g);
    for (const ruleEl of kids(cfEl, 'cfRule')) {
      const rule = readRule(ruleEl, dxfs);
      if (!rule) continue;
      for (const g of ranges) s.cond.push({ ...structuredClone(rule), range: g, prio: Number(attr(ruleEl, 'priority') ?? 0) } as CondRule & { prio: number });
    }
  }
  s.cond.sort((a, b) => ((a as CondRule & { prio?: number }).prio ?? 0) - ((b as CondRule & { prio?: number }).prio ?? 0));
  for (const r of s.cond) delete (r as CondRule & { prio?: number }).prio;
  // Validation des données.
  const KIND: Record<string, ValidKind> = { list: 'list', whole: 'whole', decimal: 'decimal', date: 'date', textLength: 'length' };
  for (const dv of kids(kid(root, 'dataValidations'), 'dataValidation')) {
    const kind = KIND[attr(dv, 'type') ?? ''];
    if (!kind) continue;
    const f1 = kid(dv, 'formula1')?.textContent ?? '', f2 = kid(dv, 'formula2')?.textContent ?? undefined;
    const v: Omit<Validation, 'range'> = { kind, strict: (attr(dv, 'errorStyle') ?? 'stop') === 'stop', blank: attr(dv, 'allowBlank') === '1' || attr(dv, 'allowBlank') === 'true' };
    const err = attr(dv, 'error'); if (err) v.error = err;
    const bound = (t: string) => (num(t) ? t : '=' + fromFileFormula(t));
    if (kind === 'list') {
      if (f1.startsWith('"')) v.items = f1.slice(1, -1).replace(/""/g, '"').split(',').map((x) => x.trim()).filter(Boolean);
      else v.source = fromFileFormula(f1);
    } else {
      v.op = OP_OF[attr(dv, 'operator') ?? 'between'] ?? 'between';
      v.a = bound(f1);
      if (f2 !== undefined) v.b = bound(f2);
    }
    for (const g of (attr(dv, 'sqref') ?? '').split(/\s+/).map(parseRef)) if (g) s.validations.push({ ...structuredClone(v), range: g });
  }
}

function readRule(el: Element, dxfs: Style[]): Omit<CondRule, 'range'> | null {
  const type = attr(el, 'type');
  const style = dxfs[Number(attr(el, 'dxfId') ?? -1)] ?? undefined;
  const base = { style: style ? { ...style } : {}, stop: attr(el, 'stopIfTrue') === '1' || undefined };
  const formulas = kids(el, 'formula').map((f) => f.textContent ?? '');
  const val = (f?: string) => (f === undefined ? undefined : num(f) ? f : /^"(.*)"$/.test(f) ? f.slice(1, -1).replace(/""/g, '"') : '=' + fromFileFormula(f));
  switch (type) {
    case 'cellIs': return { ...base, kind: 'cell', op: OP_OF[attr(el, 'operator') ?? 'equal'] ?? 'eq', a: val(formulas[0]), b: val(formulas[1]) };
    case 'containsText': return { ...base, kind: 'text', op: 'contains', a: attr(el, 'text') ?? '' };
    case 'notContainsText': return { ...base, kind: 'text', op: 'notContains', a: attr(el, 'text') ?? '' };
    case 'beginsWith': return { ...base, kind: 'text', op: 'begins', a: attr(el, 'text') ?? '' };
    case 'endsWith': return { ...base, kind: 'text', op: 'ends', a: attr(el, 'text') ?? '' };
    case 'duplicateValues': return { ...base, kind: 'dup' };
    case 'uniqueValues': return { ...base, kind: 'unique' };
    case 'top10': return { ...base, kind: attr(el, 'bottom') === '1' ? 'bottom' : 'top', n: Number(attr(el, 'rank') ?? 10), percent: attr(el, 'percent') === '1' || undefined };
    case 'aboveAverage': return { ...base, kind: attr(el, 'aboveAverage') === '0' ? 'belowAvg' : 'aboveAvg' };
    case 'containsBlanks': return { ...base, kind: 'blank' };
    case 'notContainsBlanks': return { ...base, kind: 'notBlank' };
    case 'timePeriod': { const p = attr(el, 'timePeriod') ?? 'today'; return { ...base, kind: 'date', period: PERIOD_OF[p] ?? p }; }
    case 'expression': return formulas[0] ? { ...base, kind: 'formula', a: fromFileFormula(formulas[0]) } : null;
    case 'colorScale': {
      const colors = kids(kid(el, 'colorScale'), 'color').map((c) => readColor(c) ?? '#FFFFFF');
      return colors.length >= 2 ? { kind: 'scale', colors } : null;
    }
    case 'dataBar': return { kind: 'bar', colors: [readColor(kid(kid(el, 'dataBar'), 'color')) ?? '#638EC6'] };
  }
  return null;
}

/** Graphiques d'une feuille, à partir de son dessin. Renvoie le nombre d'images ignorées. */
export async function readCharts(s: Sheet, drawingPath: string, text: (p: string) => Promise<string | null>, bin?: (p: string) => Promise<string | null>): Promise<{ images: number; unsupported: number }> {
  const xml = await text(drawingPath);
  if (!xml) return { images: 0, unsupported: 0 };
  const dir = drawingPath.replace(/[^/]+$/, '');
  const relsXml = await text(`${dir}_rels/${drawingPath.split('/').pop()}.rels`);
  const rels = new Map(relsXml ? all(parseXml(relsXml), 'Relationship').map((r) => [attr(r, 'Id')!, resolve(dir, attr(r, 'Target')!)]) : []);
  const doc = parseXml(xml);
  let images = 0, unsupported = 0;
  const px = (axis: 'col' | 'row', i: number, off: number) => {
    let p = 0;
    for (let k = 0; k < i; k++) p += axis === 'col' ? s.colWidth(k) : s.rowH.get(k) ?? 21;
    return p + off / EMU;
  };
  for (const anchor of [...kids(doc.documentElement, 'twoCellAnchor'), ...kids(doc.documentElement, 'oneCellAnchor'), ...kids(doc.documentElement, 'absoluteAnchor')]) {
    const from = kid(anchor, 'from'), to = kid(anchor, 'to');
    const pos = (el: Element | undefined) => ({
      x: px('col', Number(kid(el, 'col')?.textContent ?? 0), Number(kid(el, 'colOff')?.textContent ?? 0)),
      y: px('row', Number(kid(el, 'row')?.textContent ?? 0), Number(kid(el, 'rowOff')?.textContent ?? 0)),
    });
    const box = () => {
      const pa = anchor.localName === 'absoluteAnchor' ? { x: Number(attr(kid(anchor, 'pos'), 'x') ?? 0) / EMU, y: Number(attr(kid(anchor, 'pos'), 'y') ?? 0) / EMU } : pos(from);
      let pb = to ? pos(to) : { x: pa.x + 480, y: pa.y + 290 };
      const ext = kid(anchor, 'ext');
      if (!to && ext) pb = { x: pa.x + Number(attr(ext, 'cx') ?? 0) / EMU, y: pa.y + Number(attr(ext, 'cy') ?? 0) / EMU };
      return { x: Math.round(pa.x), y: Math.round(pa.y), w: Math.max(4, Math.round(pb.x - pa.x)), h: Math.max(4, Math.round(pb.y - pa.y)) };
    };
    const pic = kid(anchor, 'pic');
    if (pic) {
      const blip = all(pic, 'blip')[0];
      const rid = blip && Array.from(blip.attributes).find((a) => a.localName === 'embed')?.value;
      const path = rid ? rels.get(rid) : undefined;
      const ext = path?.split('.').pop()?.toLowerCase() ?? '';
      const type = ext === 'png' ? 'image/png' : ext === 'jpg' || ext === 'jpeg' ? 'image/jpeg' : ext === 'gif' ? 'image/gif' : ext === 'webp' ? 'image/webp' : ext === 'svg' ? 'image/svg+xml' : '';
      const data = path && type && bin ? await bin(path) : null;
      if (!data) { images++; continue; }
      const nv = all(pic, 'cNvPr')[0];
      const descr = attr(nv, 'descr') ?? undefined;
      const id = `img${s.images.length + 1}${Math.random().toString(36).slice(2, 6)}`;
      const fixed = anchor.localName === 'absoluteAnchor' || attr(anchor, 'editAs') === 'absolute' ? { anchor: 'fixed' as const } : {};
      const title = attr(nv, 'title') ?? '';
      let meta: { fx?: PicFx; w?: number; h?: number; orig?: string } | null = null;
      if (title.startsWith(PIC_MARK)) { try { meta = JSON.parse(title.slice(PIC_MARK.length)); } catch { /* titre ordinaire */ } }
      const orig = meta?.orig && bin ? await bin(`xl/media/${meta.orig}`) : null;
      const otype = meta?.orig?.endsWith('jpeg') || meta?.orig?.endsWith('jpg') ? 'image/jpeg' : meta?.orig?.endsWith('gif') ? 'image/gif' : 'image/png';
      if (meta && orig) {
        // Image retouchée par le Tableur : on reprend l'image d'origine et ses réglages.
        const b = box();
        s.images.push({ id, src: `data:${otype};base64,${orig}`, name: descr, ...b, w: meta.w ?? b.w, h: meta.h ?? b.h, fx: meta.fx ?? null, ...fixed });
      } else {
        // Image d'Excel : rognage, rotation et couleurs repris ; un quart de tour échange largeur et hauteur.
        const fx = drawingMlFx(pic);
        let b = box();
        if (fx?.rot === 90 || fx?.rot === 270) b = { x: Math.max(0, Math.round(b.x + (b.w - b.h) / 2)), y: Math.max(0, Math.round(b.y + (b.h - b.w) / 2)), w: b.h, h: b.w };
        s.images.push({ id, src: `data:${type};base64,${data}`, name: descr, ...b, fx, ...fixed });
      }
      continue;
    }
    const chartEl = all(anchor, 'chart')[0];
    const rid = chartEl && Array.from(chartEl.attributes).find((a) => a.localName === 'id')?.value;
    if (!rid) { if (kid(anchor, 'graphicFrame')) unsupported++; continue; }
    const path = rels.get(rid);
    const cx = path ? await text(path) : null;
    if (!cx) { unsupported++; continue; }
    const ch = parseChart(cx, s);
    if (!ch) { unsupported++; continue; }
    const bx = box();
    s.charts.push({ ...ch, id: `ch${s.charts.length + 1}${Math.random().toString(36).slice(2, 6)}`, x: bx.x, y: bx.y, w: Math.max(120, bx.w), h: Math.max(90, bx.h) });
  }
  return { images, unsupported };
}
function resolve(dir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = (dir + target).split('/');
  const out: string[] = [];
  for (const p of parts) { if (p === '..') out.pop(); else if (p !== '.') out.push(p); }
  return out.join('/');
}

/** Lit le type, le titre et la plage de données d'un graphique Excel. */
function parseChart(xml: string, s: Sheet): Omit<Chart, 'id' | 'x' | 'y' | 'w' | 'h'> | null {
  const doc = parseXml(xml);
  const plot = all(doc, 'plotArea')[0];
  if (!plot) return null;
  const types: Record<string, ChartKind> = { barChart: 'col', bar3DChart: 'col', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area', pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter', bubbleChart: 'scatter', radarChart: 'line' };
  const typeEls = Array.from(plot.children).filter((c) => types[c.localName]);
  const typeEl = typeEls.find((c) => types[c.localName] === 'col') ?? typeEls[0];
  if (!typeEl) return null;
  let kind = types[typeEl.localName];
  if (kind === 'col' && attr(kid(typeEl, 'barDir'), 'val') === 'bar') kind = 'bar';
  const grouping = attr(kid(typeEl, 'grouping'), 'val');
  // Titre : texte riche, ou référence à une cellule.
  const titleEl = all(doc, 'chart')[0] ? kids(all(doc, 'chart')[0], 'title')[0] : undefined;
  let title = titleEl ? all(titleEl, 't').map((t) => t.textContent ?? '').join('') : '';
  if (titleEl && !title) title = all(titleEl, 'v')[0]?.textContent ?? '';
  const deleted = attr(all(doc, 'autoTitleDeleted')[0], 'val') === '1';
  // Plage de données : rectangle qui englobe les catégories, les noms et les valeurs des séries.
  const refs: { sheet?: string; g: Range }[] = [];
  let vertical = 0, horizontal = 0;
  // Séries en courbe, axe de droite et tendances (l'ordre des séries est celui du fichier).
  const lines: number[] = [], secondary: number[] = [], trends: Record<number, TrendKind> = {};
  const right = new Set(kids(plot, 'valAx').filter((a) => attr(kid(a, 'crosses'), 'val') === 'max' || attr(kid(a, 'axPos'), 'val') === 'r').map((a) => attr(kid(a, 'axId'), 'val')));
  const allSers = typeEls.flatMap((te) => kids(te, 'ser').map((ser) => ({ te, ser, n: Number(attr(kid(ser, 'order'), 'val') ?? attr(kid(ser, 'idx'), 'val') ?? 0) }))).sort((a, b) => a.n - b.n);
  if (kind === 'col' || kind === 'line' || kind === 'area' || kind === 'scatter') allSers.forEach(({ te, ser }, i) => {
    if (kind === 'col' && types[te.localName] === 'line') lines.push(i);
    if (kids(te, 'axId').some((a) => right.has(attr(a, 'val')))) secondary.push(i);
    const tr = TREND_IN[attr(kid(kid(ser, 'trendline'), 'trendlineType'), 'val') ?? ''];
    if (tr) trends[i] = tr;
  });
  for (const { ser } of allSers) {
    for (const f of all(ser, 'f')) {
      const t = (f.textContent ?? '').trim();
      const m = /^(?:'((?:[^']|'')+)'|([^!]+))!(.+)$/.exec(t);
      const g = parseRef(m ? m[3] : t);
      if (!g) continue;
      const sheet = m ? (m[1]?.replace(/''/g, "'") ?? m[2]) : undefined;
      refs.push({ sheet, g });
      const isVal = f.parentElement?.parentElement?.localName === 'val' || f.parentElement?.parentElement?.localName === 'yVal';
      if (isVal) { if (g.c1 === g.c2 && g.r2 > g.r1) vertical++; else if (g.r1 === g.r2 && g.c2 > g.c1) horizontal++; }
    }
  }
  if (!refs.length) return null;
  const sheetName = refs[0].sheet ?? s.name;
  const same = refs.filter((x) => (x.sheet ?? s.name) === sheetName);
  const box = same.reduce((acc, x) => ({ r1: Math.min(acc.r1, x.g.r1), c1: Math.min(acc.c1, x.g.c1), r2: Math.max(acc.r2, x.g.r2), c2: Math.max(acc.c2, x.g.c2) }), { ...same[0].g });
  const legendEl = all(doc, 'legend')[0];
  const lp = attr(kid(legendEl, 'legendPos'), 'val');
  const dl = all(typeEl, 'dLbls')[0];
  const labels = !!dl && (attr(kid(dl, 'showVal'), 'val') === '1' || attr(kid(dl, 'showPercent'), 'val') === '1');
  return {
    kind, title: title && !deleted ? title : title || undefined,
    data: `${quoteSheet(sheetName)}!$${colName(box.c1)}$${box.r1 + 1}:$${colName(box.c2)}$${box.r2 + 1}`,
    byRows: horizontal > vertical || undefined,
    legend: !legendEl ? 'none' : lp === 'r' ? 'right' : lp === 't' ? 'top' : 'bottom',
    labels: labels || undefined,
    ...(lines.length ? { lines } : {}), ...(secondary.length && secondary.length < allSers.length ? { secondary } : {}), ...(Object.keys(trends).length ? { trends } : {}),
    stacked: grouping === 'stacked' || grouping === 'percentStacked' || undefined,
  };
}

/** Pour les graphiques, le classeur doit être calculé : petit moteur dédié. */
export const engineFor = (wb: Workbook) => { const e = new Engine(wb); e.recalc(); return e; };
