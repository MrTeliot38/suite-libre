// Graphiques des diapositives : dessin (avec le code de Tableur), données, écriture et lecture PowerPoint / OpenDocument.
// SPDX-License-Identifier: MPL-2.0
import { $L, dec, locale } from '@suite/ui/i18n';
import { renderChart, chartData, CHART_KINDS, type ChartData, type ChartLook } from '../../tableur/src/charts';
import { Sheet, Workbook, type Chart, type ChartKind } from '../../tableur/src/model';
import { parseNumber } from '../../tableur/src/numfmt';
import { fontStack, type Theme } from './design';
import type { ChartEl } from './model';
import { mix, shade } from './render';

export { CHART_KINDS, type ChartKind };

const PT = 96 / 72;
const kindLabel = (k: ChartKind) => CHART_KINDS.find((c) => c.kind === k)!.label;

/** Couleurs des séries : celles du thème, puis des nuances. */
export const chartPalette = (t: Pick<Theme, 'accents'>): string[] => [...t.accents.slice(0, 6), ...t.accents.slice(0, 6).map((c) => shade(c, -0.35))];
const isDark = (c: string) => { const n = parseInt(c.replace('#', ''), 16); return 0.299 * (n >> 16) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255) < 140; };

function look(e: ChartEl, t: Theme): ChartLook {
  const text = e.color ?? t.text, back = isDark(text) ? '#ffffff' : '#000000';
  return { bg: null, strong: text, text: mix(text, back, 0.12), grid: mix(text, back, 0.75), axis: mix(text, back, 0.5), palette: chartPalette(t), font: fontStack(t.body) };
}

export function dataOf(e: ChartEl, palette: string[]): ChartData {
  const d: ChartData = { categories: e.cats, series: e.series.map((s, i) => ({ name: s.name || $L('Série {0}', i + 1), values: e.cats.map((_, k) => s.values[k] ?? null), color: s.color ?? palette[i % palette.length] })), fmt: e.fmt };
  if (e.kind === 'scatter') { const xs = e.cats.map((c) => parseNumber(c)); if (xs.some((v) => v !== null)) d.xs = xs; }
  return d;
}
const asChart = (e: ChartEl, w = e.w, h = e.h): Chart => ({ id: e.id, kind: e.kind, data: '', title: e.title, legend: e.legend, labels: e.labels, stacked: e.stacked, x: 0, y: 0, w, h });

/** Dessin SVG ; la taille du texte (en points) règle l'échelle de tous les textes du graphique. */
export function chartSvg(e: ChartEl, t: Theme): string {
  const k = ((e.size ?? 14) * PT) / 11, w = Math.max(60, e.w / k), h = Math.max(45, e.h / k), l = look(e, t);
  return renderChart(asChart(e, w, h), dataOf(e, l.palette), w, h, l).replace(/ width="[\d.]+" height="[\d.]+" font-family/, ' width="100%" height="100%" preserveAspectRatio="none" font-family');
}

/** Résumé lu par les lecteurs d'écran quand aucune description n'est donnée. */
export function chartSummary(e: ChartEl): string {
  const names = e.series.map((s) => s.name).filter(Boolean).join(', ');
  return `${kindLabel(e.kind)}${e.title ? ` : ${e.title}` : ''}. ${e.series.length === 1 && e.cats.length <= 8
    ? e.cats.map((c, i) => `${c} ${e.series[0].values[i] ?? $L('vide')}`).join(', ') : $L('{0}, de {1} à {2}', names, e.cats[0] ?? '', e.cats.at(-1) ?? '')}.`;
}

/** Données d'exemple d'un nouveau graphique, à remplacer. */
export function sampleChart(kind: ChartKind): Pick<ChartEl, 'cats' | 'series'> {
  if (kind === 'pie' || kind === 'doughnut') return { cats: [$L('Part 1'), $L('Part 2'), $L('Part 3'), $L('Part 4')], series: [{ name: $L('Répartition'), values: [45, 25, 20, 10] }] };
  if (kind === 'scatter') return { cats: ['1', '2', '3', '4', '5'], series: [{ name: $L('Mesures'), values: [2, 3.5, 3, 5, 6.5] }] };
  return { cats: [$L('Trim. 1'), $L('Trim. 2'), $L('Trim. 3'), $L('Trim. 4')], series: [{ name: $L('Série 1'), values: [4.3, 2.5, 3.5, 4.5] }, { name: $L('Série 2'), values: [2.4, 4.4, 1.8, 2.8] }] };
}

// ---------- Grille de saisie ----------
const numText = (v: number | null) => (v === null ? '' : dec(v));
export const toGrid = (e: Pick<ChartEl, 'cats' | 'series'>): string[][] => [['', ...e.series.map((s) => s.name)], ...e.cats.map((c, i) => [c, ...e.series.map((s) => numText(s.values[i] ?? null))])];
/** Relit la grille ; les lignes et les colonnes vides à la fin sont ignorées, « 12,5 % » et « 1 200 € » sont acceptés. */
export function fromGrid(rows: string[][], old: ChartEl['series'] = []): Pick<ChartEl, 'cats' | 'series'> {
  let R = rows.length, C = Math.max(...rows.map((r) => r.length));
  while (R > 2 && rows[R - 1].every((c) => !c.trim())) R--;
  while (C > 2 && rows.every((r) => !(r[C - 1] ?? '').trim())) C--;
  const val = (s: string) => { const pct = /%\s*$/.test(s), n = parseNumber(s.replace(/[%€$£]/g, '')); return n === null ? null : pct ? n / 100 : n; };
  return {
    cats: rows.slice(1, R).map((r) => r[0].trim()),
    series: Array.from({ length: C - 1 }, (_, j) => ({ name: (rows[0][j + 1] ?? '').trim() || $L('Série {0}', j + 1), values: rows.slice(1, R).map((r) => val(r[j + 1] ?? '')), ...(old[j]?.color ? { color: old[j].color } : {}) })),
  };
}

// ---------- Reprise d'un classeur ----------
export interface ChartSource { label: string; make: () => Pick<ChartEl, 'kind' | 'cats' | 'series' | 'title' | 'legend' | 'labels' | 'stacked' | 'fmt'> | null }
/** Graphiques et feuilles d'un classeur .xlsx, .ods ou .csv, prêts à poser sur une diapositive. */
export async function chartSources(name: string, data: ArrayBuffer): Promise<ChartSource[]> {
  const ext = name.toLowerCase().split('.').pop();
  const { Engine } = await import('../../tableur/src/calc');
  const { wb } = ext === 'ods' ? await (await import('../../tableur/src/ods')).readOds(data)
    : ext === 'xlsx' || ext === 'xlsm' ? await (await import('../../tableur/src/xlsx')).readXlsx(data)
    : (await import('../../tableur/src/csv')).readCsv(data, name.replace(/\.[^.]+$/, ''));
  const engine = new Engine(wb);
  engine.recalc?.();
  const from = (ch: Chart, s: Sheet, own: boolean) => () => {
    const d = chartData(ch, s, engine);
    if (!d || !d.series.some((x) => x.values.some((v) => v !== null))) return null;
    // Sans titres de colonnes, un texte seul n'est pas une série : on garde les colonnes de nombres.
    const series = d.series.filter((x) => x.values.some((v) => v !== null)).map((x) => ({ name: x.name, values: x.values }));
    return { kind: ch.kind, cats: ch.kind === 'scatter' && d.xs ? d.xs.map(numText) : d.categories, series, title: ch.title, legend: ch.legend, labels: ch.labels, stacked: ch.stacked, fmt: own ? d.fmt : d.fmt };
  };
  const out: ChartSource[] = [];
  for (const s of wb.sheets) s.charts.forEach((ch, i) => out.push({ label: $L('Graphique « {0} » ({1})', ch.title || `${kindLabel(ch.kind)} ${i + 1}`, s.name), make: from(ch, s, true) }));
  for (const s of wb.sheets) {
    const u = s.used();
    if (u.rows < 1 || u.cols < 0) continue;
    const { colName, quote } = { colName: (await import('../../tableur/src/model')).colName, quote: (n: string) => `'${n.replace(/'/g, "''")}'` };
    out.push({ label: $L('Données de la feuille « {0} »', s.name), make: from({ id: 'x', kind: 'col', data: `${quote(s.name)}!$A$1:$${colName(u.cols)}$${u.rows + 1}`, x: 0, y: 0, w: 1, h: 1 }, s, false) });
  }
  return out;
}

// ---------- Écriture ----------
/** Classeur joint au graphique : c'est lui que PowerPoint ouvre avec « Modifier les données ». */
async function workbook(e: ChartEl, sheetName: string) {
  const { Engine } = await import('../../tableur/src/calc');
  const wb = new Workbook(false), s = new Sheet(sheetName);
  wb.sheets.push(s);
  const put = (r: number, c: number, v: string | number | null) => { if (v !== null && v !== '') s.cells.set(Sheet.key(r, c), { v, s: typeof v === 'number' && e.fmt ? { fmt: e.fmt } : undefined }); };
  e.series.forEach((x, j) => put(0, j + 1, x.name || $L('Série {0}', j + 1)));
  e.cats.forEach((c, i) => { put(i + 1, 0, e.kind === 'scatter' ? parseNumber(c) ?? c : c); e.series.forEach((x, j) => put(i + 1, j + 1, x.values[i] ?? null)); });
  return { wb, sheet: s, engine: new Engine(wb) };
}
function dataWithRefs(e: ChartEl, palette: string[], sheet: string): ChartData {
  const d = dataOf(e, palette), n = Math.max(1, e.cats.length), col = (j: number) => { let s = ''; for (let k = j + 1; k > 0; k = Math.floor((k - 1) / 26)) s = String.fromCharCode(65 + ((k - 1) % 26)) + s; return s; };
  const range = (c: string) => `${sheet}!$${c}$2${n > 1 ? `:$${c}$${n + 1}` : ''}`;
  d.catRef = range('A');
  d.series.forEach((s, j) => { s.ref = range(col(j + 1)); s.nameRef = `${sheet}!$${col(j + 1)}$1`; });
  return d;
}
const xmlLook = (e: ChartEl, t: Theme) => { const l = look(e, t); return { palette: l.palette, text: l.strong.toUpperCase(), grid: l.grid.toUpperCase(), size: e.size ?? 14, font: t.body }; };

export async function chartPptx(e: ChartEl, t: Theme): Promise<{ xml: string; xlsx: Blob }> {
  const [{ chartXml }, { writeXlsx }] = await Promise.all([import('../../tableur/src/xlsx-extra'), import('../../tableur/src/xlsx')]);
  const { wb, sheet, engine } = await workbook(e, $L('Feuil1')), l = xmlLook(e, t);
  const xml = chartXml({ ...asChart(e), data: `${$L('Feuil1')}!$A$1` }, sheet, engine, { ...l, data: dataWithRefs(e, l.palette, $L('Feuil1')), tail: '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>' });
  return { xml, xlsx: await writeXlsx(wb) };
}

export async function chartOdf(e: ChartEl, t: Theme): Promise<string> {
  const { chartObjectXml } = await import('../../tableur/src/ods-extra');
  const { sheet, engine } = await workbook(e, 'local-table'), l = xmlLook(e, t);
  const n = e.cats.length + 1, m = e.series.length;
  return chartObjectXml({ ...asChart(e), data: `'local-table'!$A$1:$${String.fromCharCode(65 + Math.min(25, m))}$${n}` }, sheet, engine, { ...l, data: dataWithRefs(e, l.palette, "'local-table'") })
    .replace(/&apos;local-table&apos;|&#39;local-table&#39;|'local-table'/g, 'local-table');
}

/** Image du graphique, pour les logiciels qui ne savent pas le redessiner. */
export async function chartPng(e: ChartEl, t: Theme): Promise<Uint8Array | null> {
  try {
    const img = new Image();
    img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(chartSvg(e, t).replace('width="100%" height="100%"', `width="${e.w}" height="${e.h}"`))}`;
    await img.decode();
    const cv = document.createElement('canvas');
    cv.width = Math.round(e.w * 2); cv.height = Math.round(e.h * 2);
    cv.getContext('2d')!.drawImage(img, 0, 0, cv.width, cv.height);
    const b = await new Promise<Blob | null>((ok) => cv.toBlob(ok, 'image/png'));
    return b && new Uint8Array(await b.arrayBuffer());
  } catch { return null; }
}

// ---------- Lecture ----------
type Read = Pick<ChartEl, 'kind' | 'cats' | 'series' | 'title' | 'legend' | 'labels' | 'stacked' | 'fmt' | 'size' | 'color'> & { mixed?: boolean };
const kids = (el: Element | null | undefined, n: string) => (el ? [...el.children].filter((c) => c.localName === n) : []);
const kid = (el: Element | null | undefined, ...names: string[]) => { let c: Element | undefined = el ?? undefined; for (const n of names) c = kids(c, n)[0]; return c; };
const val = (el: Element | undefined) => el?.getAttribute('val') ?? undefined;

/** Graphique PowerPoint, relu d'après les valeurs qu'il garde en mémoire. */
export function readChartPart(doc: Document, colorOf: (holder: Element | undefined) => string | undefined): Read | null {
  const chart = kid(doc.documentElement, 'chart'), plot = kid(chart, 'plotArea');
  const KINDS: Record<string, ChartKind> = { barChart: 'col', bar3DChart: 'col', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area', pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter', bubbleChart: 'scatter', radarChart: 'line' };
  const groups = [...(plot?.children ?? [])].filter((c) => KINDS[c.localName] && kids(c, 'ser').length);
  if (!groups.length) return null;
  const g0 = groups[0];
  let kind = KINDS[g0.localName];
  if (kind === 'col' && val(kid(g0, 'barDir')) === 'bar') kind = 'bar';
  const points = (el: Element | undefined): { n: number; get: Map<number, string>; fmt?: string } => {
    const ref = kid(el, 'strRef') ?? kid(el, 'numRef') ?? kid(el, 'multiLvlStrRef');
    const c = kid(ref, 'strCache') ?? kid(ref, 'numCache') ?? kid(el, 'strLit') ?? kid(el, 'numLit') ?? kid(ref, 'multiLvlStrCache');
    const holder = kid(c, 'lvl') ?? c;
    return { n: Number(val(kid(c, 'ptCount')) ?? 0), get: new Map(kids(holder, 'pt').map((p) => [Number(p.getAttribute('idx')), kid(p, 'v')?.textContent ?? ''])), fmt: kid(c, 'formatCode')?.textContent ?? undefined };
  };
  const sers = groups.flatMap((g) => kids(g, 'ser'));
  const pie = kind === 'pie' || kind === 'doughnut';
  const catsOf = points(kid(sers[0], 'cat') ?? kid(sers[0], 'xVal'));
  let fmt: string | undefined, n = catsOf.n;
  const series = sers.map((s, i) => {
    const v = points(kid(s, 'val') ?? kid(s, 'yVal'));
    n = Math.max(n, v.n);
    if (v.fmt && v.fmt !== 'General') fmt ??= v.fmt;
    const sp = kid(s, 'spPr');
    const color = pie ? undefined : colorOf(kind === 'line' ? kid(sp, 'ln', 'solidFill') ?? kid(sp, 'solidFill') : kind === 'scatter' ? kid(s, 'marker', 'spPr', 'solidFill') : kid(sp, 'solidFill'));
    return { name: points(kid(s, 'tx')).get.get(0) ?? kid(s, 'tx', 'v')?.textContent ?? $L('Série {0}', i + 1), raw: v.get, color };
  });
  const isDate = catsOf.fmt && /[dmy]/i.test(catsOf.fmt.replace(/"[^"]*"|\[[^\]]*\]/g, '')) && !/^(General|Standard)$/i.test(catsOf.fmt);
  const cat = (i: number) => { const c = catsOf.get.get(i); if (c === undefined) return catsOf.n ? '' : String(i + 1); return isDate && Number.isFinite(Number(c)) ? new Date(Date.UTC(1899, 11, 30) + Number(c) * 864e5).toLocaleDateString(locale, { timeZone: 'UTC' }) : kind === 'scatter' ? dec(c) : c; };
  const lbl = kid(sers[0], 'dLbls') ?? kid(g0, 'dLbls');
  const shown = ['showVal', 'showPercent'].some((k) => val(kid(lbl, k)) === '1');
  const lp = val(kid(chart, 'legend', 'legendPos'));
  const rich = kid(chart, 'title', 'tx', 'rich');
  const def = kid(doc.documentElement, 'txPr', 'p', 'pPr', 'defRPr') ?? kid(kids(plot, 'catAx')[0], 'txPr', 'p', 'pPr', 'defRPr') ?? kid(chart, 'legend', 'txPr', 'p', 'pPr', 'defRPr');
  const sz = Number(kids(plot, 'catAx').concat(kids(plot, 'valAx')).map((a) => kid(a, 'txPr', 'p', 'pPr', 'defRPr')?.getAttribute('sz')).find(Boolean) ?? def?.getAttribute('sz') ?? 0);
  return {
    kind, cats: Array.from({ length: n }, (_, i) => cat(i)),
    series: series.map((s) => ({ name: s.name, values: Array.from({ length: n }, (_, i) => { const v = s.raw.get(i); return v === undefined || v === '' || !Number.isFinite(Number(v)) ? null : Number(v); }), ...(s.color ? { color: s.color } : {}) })),
    title: rich ? [...rich.getElementsByTagName('*')].filter((x) => x.localName === 't').map((x) => x.textContent).join('').trim() || undefined : val(kid(chart, 'autoTitleDeleted')) !== '1' && kid(chart, 'title') && series.length === 1 ? series[0].name : undefined,
    legend: !kid(chart, 'legend') ? 'none' : lp === 'r' || lp === 'tr' || lp === 'l' ? 'right' : lp === 't' ? 'top' : 'bottom',
    labels: shown || (pie ? false : undefined), stacked: /stacked/i.test(val(kid(g0, 'grouping')) ?? '') || undefined, fmt, size: sz ? sz / 100 : undefined, color: colorOf(kid(def, 'solidFill')),
    mixed: groups.length > 1 && new Set(groups.map((g) => g.localName)).size > 1 || undefined,
  };
}

/** Graphique OpenDocument, relu d'après sa table locale. */
export async function readChartOdf(xml: string): Promise<Read | null> {
  const { readChartObject } = await import('../../tableur/src/ods-extra');
  const base = readChartObject(xml, 'local-table');
  if (!base) return null;
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const all = (n: string) => [...doc.getElementsByTagName('*')].filter((e) => e.localName === n);
  const at = (e: Element | undefined, n: string) => (e ? [...e.attributes].find((a) => a.localName === n)?.value : undefined);
  const table = all('table').find((e) => at(e, 'name') === 'local-table') ?? all('table')[0];
  if (!table) return null;
  const rows = [...table.getElementsByTagName('*')].filter((e) => e.localName === 'table-row').map((r) => kids(r, 'table-cell').flatMap((c) => {
    const v = at(c, 'value-type') === 'float' || at(c, 'value-type') === 'percentage' ? Number(at(c, 'value')) : kid(c, 'p')?.textContent ?? '';
    return Array<string | number>(Math.min(100, Number(at(c, 'number-columns-repeated') ?? 1))).fill(v);
  }));
  if (rows.length < 2) return null;
  const m = Math.max(...rows.map((r) => r.length)), style = (n?: string) => all('style').find((e) => at(e, 'name') === n);
  const sers = all('series'), pie = base.kind === 'pie' || base.kind === 'doughnut';
  const num = (v: string | number | undefined) => (typeof v === 'number' && Number.isFinite(v) ? v : null);
  const text = kid(style(at(all('axis')[0], 'style-name')), 'text-properties') ?? kid(style(at(all('legend')[0], 'style-name')), 'text-properties');
  const { data: _data, byRows: _byRows, ...rest } = base;
  // Le nuage de points de LibreOffice range ses abscisses dans la première colonne de nombres.
  const shift = base.kind === 'scatter' && rows.slice(1).every((r) => typeof r[0] !== 'number') && m > 2 ? 1 : 0;
  return { ...rest, cats: rows.slice(1).map((r) => { const c = r[shift] ?? ''; return typeof c === 'number' ? numText(c) : c; }),
    series: Array.from({ length: m - 1 - shift }, (_, j) => {
      const c = at(kid(style(at(sers[j], 'style-name')), 'graphic-properties'), base.kind === 'line' || base.kind === 'scatter' ? 'stroke-color' : 'fill-color');
      return { name: String(rows[0][j + 1 + shift] ?? '') || $L('Série {0}', j + 1), values: rows.slice(1).map((r) => num(r[j + 1 + shift])), ...(c && !pie ? { color: c.toUpperCase() } : {}) };
    }), labels: base.labels ?? (pie ? false : undefined), size: parseFloat(at(text, 'font-size') ?? '') || undefined, color: at(text, 'color')?.toUpperCase() };
}
