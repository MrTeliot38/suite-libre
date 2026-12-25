// Classeurs OpenDocument : mise en forme conditionnelle (extension calcext de LibreOffice) et graphiques (objets intégrés).
// SPDX-License-Identifier: MPL-2.0
import { Sheet, colName, colIndex, type CondRule, type CondOp, type Style, type Chart, type ChartKind, type TrendKind, type Range } from './model';
import { esc, parseXml, kids, kid, all } from './xlsx';
import { enFormulaToOdf, odfFormulaToEn } from './ods';
import { quoteSheet } from './formula';
import { chartData, PALETTE } from './charts';
import type { ChartXmlLook } from './xlsx-extra';
import type { Engine } from './calc';

export const NS_CALCEXT = 'urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0';
const NS = {
  calcext: NS_CALCEXT, chart: 'urn:oasis:names:tc:opendocument:xmlns:chart:1.0', table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0',
  style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0', svg: 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0',
};
const at = (el: Element | undefined, ns: keyof typeof NS, name: string) => el?.getAttributeNS(NS[ns], name) ?? null;

// ---------- Adresses ----------
const qName = (s: string) => (/^[\p{L}\p{N}_]+$/u.test(s) ? s : `'${s.replace(/'/g, "''")}'`);
/** « Feuil1!$A$1:$C$7 » → « Feuil1.A1:Feuil1.C7 ». */
export function odfAddress(ref: string, fallbackSheet: string): string {
  const m = /^(?:('(?:[^']|'')+'|[^!]+)!)?\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(ref.trim());
  if (!m) return '';
  const sh = qName(m[1] ? m[1].replace(/^'(.*)'$/, '$1').replace(/''/g, "'") : fallbackSheet);
  return `${sh}.${m[2].toUpperCase()}${m[3]}${m[4] ? `:${sh}.${m[4].toUpperCase()}${m[5]}` : ''}`;
}
/** « Feuil1.A1:Feuil1.C7 » (ou « $Feuil1.$A$1:.$C$7 ») → feuille et plage. */
export function parseOdfAddress(addr: string): { sheet: string; g: Range } | null {
  const first = addr.trim().split(/\s+/)[0];
  const m = /^\$?((?:'(?:[^']|'')+')|[^.]+)\.\$?([A-Z]+)\$?(\d+)(?::(?:\$?(?:(?:'(?:[^']|'')+')|[^.]+))?\.\$?([A-Z]+)\$?(\d+))?$/i.exec(first);
  if (!m) return null;
  const sheet = m[1].replace(/^'(.*)'$/, '$1').replace(/''/g, "'");
  const r1 = +m[3] - 1, c1 = colIndex(m[2].toUpperCase());
  const r2 = m[5] ? +m[5] - 1 : r1, c2 = m[4] ? colIndex(m[4].toUpperCase()) : c1;
  return { sheet, g: { r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2) } };
}
const englishRef = (sheet: string, g: Range) => `${quoteSheet(sheet)}!$${colName(g.c1)}$${g.r1 + 1}:$${colName(g.c2)}$${g.r2 + 1}`;

// ---------- Mise en forme conditionnelle ----------
const OP_OUT: Partial<Record<CondOp, string>> = { gt: '>', ge: '>=', lt: '<', le: '<=', eq: '=', ne: '!=' };
const PERIOD_OUT: Record<string, string> = { yesterday: 'yesterday', today: 'today', tomorrow: 'tomorrow', last7: 'last7days', lastWeek: 'lastweek', thisWeek: 'thisweek', nextWeek: 'nextweek', lastMonth: 'lastmonth', thisMonth: 'thismonth', nextMonth: 'nextmonth' };
const PERIOD_IN = Object.fromEntries(Object.entries(PERIOD_OUT).map(([k, v]) => [v, k]));
const isNum = (s?: string) => s !== undefined && s !== '' && Number.isFinite(Number(s));
const odfValue = (v?: string) => (v === undefined ? '0' : v.startsWith('=') ? enFormulaToOdf(v.slice(1)).replace(/^of:=/, '') : isNum(v) ? v : `"${v.replace(/"/g, '""')}"`);
const odfText = (v?: string) => `"${(v ?? '').replace(/"/g, '""')}"`;

/** Propriétés ODF d'un style de mise en forme conditionnelle (fond, police, bordures). */
export function condStyleXml(name: string, st: Style): string {
  const border = (b?: Style['bt']) => (b ? `${b.style === 'thick' ? '0.06cm' : b.style === 'medium' ? '0.035cm' : '0.018cm'} ${b.style === 'double' ? 'double' : b.style === 'dashed' ? 'dashed' : b.style === 'dotted' ? 'dotted' : 'solid'} ${b.color}` : '');
  const cell = [st.fill ? `fo:background-color="${st.fill}"` : '', ...(['bt', 'bb', 'bl', 'br'] as const).map((k) => (st[k] ? `fo:border-${{ bt: 'top', bb: 'bottom', bl: 'left', br: 'right' }[k]}="${border(st[k])}"` : ''))].filter(Boolean).join(' ');
  const text = [st.bold ? 'fo:font-weight="bold"' : '', st.italic ? 'fo:font-style="italic"' : '', st.underline ? 'style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"' : '',
    st.strike ? 'style:text-line-through-style="solid"' : '', st.color ? `fo:color="${st.color}"` : ''].filter(Boolean).join(' ');
  return `<style:style style:name="${name}" style:family="table-cell" style:parent-style-name="Default">` +
    (cell ? `<style:table-cell-properties ${cell}/>` : '') + (text ? `<style:text-properties ${text}/>` : '') + '</style:style>';
}

/** Règles d'une feuille → <calcext:conditional-formats> (une balise par plage, règles dans l'ordre de priorité). */
export function condXml(s: Sheet, styleName: (st: Style) => string): string {
  const groups: { range: Range; rules: CondRule[] }[] = [];
  for (const r of s.cond) {
    const g = groups.find((x) => x.range.r1 === r.range.r1 && x.range.c1 === r.range.c1 && x.range.r2 === r.range.r2 && x.range.c2 === r.range.c2);
    if (g) g.rules.push(r); else groups.push({ range: r.range, rules: [r] });
  }
  const out = groups.map(({ range, rules }) => {
    const target = odfAddress(englishRef(s.name, range), s.name);
    const base = odfAddress(`${quoteSheet(s.name)}!${colName(range.c1)}${range.r1 + 1}`, s.name);
    const tl = `${colName(range.c1)}${range.r1 + 1}`;
    const entries = rules.map((r) => {
      const cond = (value: string) => `<calcext:condition calcext:apply-style-name="${styleName(r.style ?? {})}" calcext:value="${esc(value)}" calcext:base-cell-address="${base}"/>`;
      switch (r.kind) {
        case 'cell':
          if (r.op === 'between' || r.op === 'notBetween') return cond(`${r.op === 'between' ? 'between' : 'not-between'}(${odfValue(r.a)},${odfValue(r.b)})`);
          return cond(`${OP_OUT[r.op ?? 'gt'] ?? '>'}${odfValue(r.a)}`);
        case 'text':
          return cond(`${r.op === 'notContains' ? 'not-contains-text' : r.op === 'begins' ? 'begins-with' : r.op === 'ends' ? 'ends-with' : 'contains-text'}(${odfText(r.a)})`);
        case 'dup': return cond('duplicate');
        case 'unique': return cond('unique');
        case 'top': case 'bottom': return cond(`${r.kind}-${r.percent ? 'percent' : 'elements'}(${r.n ?? 10})`);
        case 'aboveAvg': return cond('above-average');
        case 'belowAvg': return cond('below-average');
        case 'blank': return cond(`formula-is(${enFormulaToOdf(`LEN(TRIM(${tl}))=0`).replace(/^of:=/, '')})`);
        case 'notBlank': return cond(`formula-is(${enFormulaToOdf(`LEN(TRIM(${tl}))>0`).replace(/^of:=/, '')})`);
        case 'formula': return cond(`formula-is(${enFormulaToOdf((r.a ?? 'FALSE').replace(/^=/, '')).replace(/^of:=/, '')})`);
        case 'date': return `<calcext:date-is calcext:date="${PERIOD_OUT[r.period ?? 'today'] ?? 'today'}" calcext:style="${styleName(r.style ?? {})}"/>`;
        case 'scale': {
          const c = r.colors ?? ['#F8696B', '#FFEB84', '#63BE7B'];
          const types = c.length >= 3 ? [['minimum', '0'], ['percentile', '50'], ['maximum', '0']] : [['minimum', '0'], ['maximum', '0']];
          return `<calcext:color-scale>${c.slice(0, types.length).map((x, i) => `<calcext:color-scale-entry calcext:value="${types[i][1]}" calcext:type="${types[i][0]}" calcext:color="${x}"/>`).join('')}</calcext:color-scale>`;
        }
        case 'bar': return `<calcext:data-bar calcext:positive-color="${r.colors?.[0] ?? '#638EC6'}" calcext:negative-color="#FF0000" calcext:axis-color="#000000">` +
          '<calcext:formatting-entry calcext:value="0" calcext:type="auto-minimum"/><calcext:formatting-entry calcext:value="0" calcext:type="auto-maximum"/></calcext:data-bar>';
        default: return '';
      }
    }).join('');
    return entries ? `<calcext:conditional-format calcext:target-range-address="${esc(target)}">${entries}</calcext:conditional-format>` : '';
  }).join('');
  return out ? `<calcext:conditional-formats>${out}</calcext:conditional-formats>` : '';
}

/** <calcext:conditional-formats> d'une table → règles de la feuille. */
export function readCond(table: Element, s: Sheet, styleOf: (name: string | null) => Style | undefined): void {
  const box = kids(table, 'conditional-formats')[0];
  if (!box) return;
  for (const cf of kids(box, 'conditional-format')) {
    const addr = at(cf, 'calcext', 'target-range-address');
    const t = addr ? parseOdfAddress(addr) : null;
    if (!t) continue;
    const range = t.g;
    for (const e of Array.from(cf.children)) {
      const style = () => ({ ...(styleOf(at(e, 'calcext', 'apply-style-name') ?? at(e, 'calcext', 'style')) ?? {}) });
      if (e.localName === 'color-scale') {
        const colors = kids(e, 'color-scale-entry').map((x) => at(x, 'calcext', 'color') ?? '#FFFFFF');
        s.cond.push({ range, kind: 'scale', colors });
      } else if (e.localName === 'data-bar') {
        s.cond.push({ range, kind: 'bar', colors: [at(e, 'calcext', 'positive-color') ?? '#638EC6'] });
      } else if (e.localName === 'date-is') {
        s.cond.push({ range, kind: 'date', period: PERIOD_IN[at(e, 'calcext', 'date') ?? 'today'] ?? 'today', style: style() });
      } else if (e.localName === 'condition') {
        const rule = parseCondition(at(e, 'calcext', 'value') ?? '');
        if (rule) s.cond.push({ range, ...rule, style: style() });
      }
    }
  }
}
const backValue = (v: string): string => {
  v = v.trim();
  if (isNum(v)) return v;
  if (/^"(.*)"$/s.test(v)) return v.slice(1, -1).replace(/""/g, '"');
  return '=' + odfFormulaToEn(v);
};
/** Découpe les arguments au premier niveau (séparés par , ou ;). */
const args = (s: string) => {
  const out: string[] = [];
  let depth = 0, q = false, cur = '';
  for (const ch of s) {
    if (ch === '"') q = !q;
    if (!q && (ch === '(' || ch === '[')) depth++;
    if (!q && (ch === ')' || ch === ']')) depth--;
    if (!q && depth === 0 && (ch === ',' || ch === ';')) { out.push(cur); cur = ''; continue; }
    cur += ch;
  }
  out.push(cur);
  return out;
};
function parseCondition(v: string): Omit<CondRule, 'range'> | null {
  v = v.trim();
  const fn = /^([a-z-]+)\((.*)\)$/s.exec(v);
  if (fn) {
    const [name, inner] = [fn[1], fn[2]];
    const a = args(inner);
    switch (name) {
      case 'between': return { kind: 'cell', op: 'between', a: backValue(a[0]), b: backValue(a[1] ?? '0') };
      case 'not-between': return { kind: 'cell', op: 'notBetween', a: backValue(a[0]), b: backValue(a[1] ?? '0') };
      case 'contains-text': return { kind: 'text', op: 'contains', a: backValue(inner) };
      case 'not-contains-text': return { kind: 'text', op: 'notContains', a: backValue(inner) };
      case 'begins-with': return { kind: 'text', op: 'begins', a: backValue(inner) };
      case 'ends-with': return { kind: 'text', op: 'ends', a: backValue(inner) };
      case 'top-elements': return { kind: 'top', n: Number(inner) || 10 };
      case 'top-percent': return { kind: 'top', n: Number(inner) || 10, percent: true };
      case 'bottom-elements': return { kind: 'bottom', n: Number(inner) || 10 };
      case 'bottom-percent': return { kind: 'bottom', n: Number(inner) || 10, percent: true };
      case 'formula-is': {
        const f = odfFormulaToEn(inner);
        if (/^LEN\(TRIM\(\$?[A-Z]+\$?\d+\)\)=0$/i.test(f)) return { kind: 'blank' };
        if (/^LEN\(TRIM\(\$?[A-Z]+\$?\d+\)\)>0$/i.test(f)) return { kind: 'notBlank' };
        return { kind: 'formula', a: f };
      }
      default: return null;
    }
  }
  if (v === 'duplicate') return { kind: 'dup' };
  if (v === 'unique') return { kind: 'unique' };
  if (v === 'above-average' || v === 'above-equal-average') return { kind: 'aboveAvg' };
  if (v === 'below-average' || v === 'below-equal-average') return { kind: 'belowAvg' };
  const cmp = /^(>=|<=|!=|>|<|=)(.*)$/s.exec(v);
  if (cmp) {
    const op = ({ '>': 'gt', '>=': 'ge', '<': 'lt', '<=': 'le', '=': 'eq', '!=': 'ne' } as Record<string, CondOp>)[cmp[1]];
    return { kind: 'cell', op, a: backValue(cmp[2]) };
  }
  return null;
}

// ---------- Graphiques (objets OpenDocument intégrés) ----------
const CLASS: Record<ChartKind, string> = { col: 'bar', bar: 'bar', line: 'line', area: 'area', pie: 'circle', doughnut: 'ring', scatter: 'scatter' };
const REGRESSION: Record<TrendKind, string> = { linear: 'linear', exp: 'exponential', log: 'logarithmic', poly: 'polynomial', avg: 'moving-average' };
const pxCm = (px: number) => `${(px * 2.54 / 96).toFixed(3)}cm`;

/** Contenu de l'objet graphique (Object N/content.xml) : plages de la feuille et données en cache. */
export function chartObjectXml(ch: Chart, s: Sheet, engine: Engine, look?: ChartXmlLook): string {
  const data = look?.data ?? chartData(ch, s, engine), palette = look?.palette ?? PALETTE, ink = look ? ` fo:color="${look.text}"` : '';
  const series = data?.series ?? [];
  const cats = data?.categories ?? [];
  const pie = ch.kind === 'pie' || ch.kind === 'doughnut';
  const labels = ch.labels ?? pie;
  const stacked = !!ch.stacked && ['col', 'bar', 'area'].includes(ch.kind);
  const legendPos = ch.legend ?? (pie || series.length > 1 ? 'bottom' : 'none');
  const addr = (ref?: string) => (ref ? odfAddress(ref, s.name) : '');
  const styles: string[] = [
    `<style:style style:name="ch0" style:family="chart"><style:graphic-properties draw:stroke="none" ${look ? 'draw:fill="none"' : 'draw:fill="solid" draw:fill-color="#ffffff"'}/></style:style>`,
    `<style:style style:name="pa" style:family="chart"><style:chart-properties chart:vertical="${ch.kind === 'bar'}"${stacked ? ' chart:stacked="true"' : ''} chart:symbol-type="${ch.kind === 'line' || ch.kind === 'scatter' ? 'automatic' : 'none'}"${ch.kind === 'line' ? ' chart:lines="true"' : ''}${ch.kind === 'scatter' ? ' chart:lines="false"' : ''}/></style:style>`,
    `<style:style style:name="ax" style:family="chart"><style:chart-properties chart:display-label="true"/><style:graphic-properties svg:stroke-color="${look?.grid ?? '#b3b3b3'}"/><style:text-properties fo:font-size="${look?.size ?? 9}pt"${ink}/></style:style>`,
    `<style:style style:name="gr" style:family="chart"><style:graphic-properties svg:stroke-color="${look?.grid ?? '#e0e0e0'}"/></style:style>`,
    `<style:style style:name="ti" style:family="chart"><style:text-properties fo:font-size="${look ? Math.round(look.size * 1.4) : 13}pt"${ink}/></style:style>`,
    ...(look ? [`<style:style style:name="le" style:family="chart"><style:text-properties fo:font-size="${look.size}pt"${ink}/></style:style>`] : []),
  ];
  const label = labels ? ` chart:data-label-number="${pie ? 'percentage' : 'value'}"` : '';
  series.forEach((sr, i) => {
    styles.push(`<style:style style:name="s${i}" style:family="chart"><style:chart-properties${label}${ch.kind === 'scatter' ? ' chart:symbol-type="automatic"' : ''}/>` +
      `<style:graphic-properties draw:fill="solid" draw:fill-color="${sr.color}" svg:stroke-color="${ch.kind === 'line' || ch.kind === 'scatter' ? sr.color : pie ? '#ffffff' : sr.color}"${ch.kind === 'line' ? ' svg:stroke-width="0.07cm"' : ''}${ch.kind === 'scatter' ? ' draw:stroke="none"' : ''}/></style:style>`);
  });
  if (pie) cats.forEach((_, k) => styles.push(`<style:style style:name="p${k}" style:family="chart"><style:graphic-properties draw:fill="solid" draw:fill-color="${palette[k % palette.length]}" svg:stroke-color="#ffffff"/></style:style>`));
  const catAddr = addr(data?.catRef);
  // Secteurs et anneau : les catégories passent aussi par un axe (sinon PowerPoint ignore le graphique).
  const axes = pie ? `<chart:axis chart:dimension="x">${catAddr ? `<chart:categories table:cell-range-address="${esc(catAddr)}"/>` : ''}</chart:axis><chart:axis chart:dimension="y"/>` :
    `<chart:axis chart:dimension="x" chart:name="primary-x" chart:style-name="ax">${catAddr && ch.kind !== 'scatter' ? `<chart:categories table:cell-range-address="${esc(catAddr)}"/>` : ''}</chart:axis>` +
    '<chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="ax"><chart:grid chart:class="major" chart:style-name="gr"/></chart:axis>';
  const asLine = new Set(ch.kind === 'col' ? ch.lines ?? [] : []);
  const onRight = new Set(['col', 'line', 'area'].includes(ch.kind) && !ch.stacked ? (ch.secondary ?? []).filter((i) => i < series.length) : []);
  const axes2 = onRight.size ? '<chart:axis chart:dimension="y" chart:name="secondary-y" chart:style-name="ax"/>' : '';
  const trend = (i: number) => {
    const t = pie ? undefined : ch.trends?.[i];
    if (!t) return '';
    styles.push(`<style:style style:name="t${i}" style:family="chart"><style:chart-properties chart:regression-type="${REGRESSION[t]}"${t === 'poly' ? ' loext:regression-max-degree="2" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"' : ''}/><style:graphic-properties svg:stroke-color="${series[i].color}" svg:stroke-width="0.05cm"/></style:style>`);
    return `<chart:regression-curve chart:style-name="t${i}"/>`;
  };
  const sers = series.map((sr, i) => `<chart:series chart:style-name="s${i}"${axes2 ? ` chart:attached-axis="${onRight.has(i) ? 'secondary-y' : 'primary-y'}"` : ''} chart:values-cell-range-address="${esc(addr(sr.ref))}"${sr.nameRef ? ` chart:label-cell-address="${esc(addr(sr.nameRef))}"` : ''} chart:class="chart:${asLine.has(i) ? 'line' : CLASS[ch.kind]}">` +
    (ch.kind === 'scatter' && catAddr ? `<chart:domain table:cell-range-address="${esc(catAddr)}"/>` : '') +
    (pie ? cats.map((_, k) => `<chart:data-point chart:style-name="p${k}"/>`).join('') : trend(i) + `<chart:data-point chart:repeated="${Math.max(1, cats.length)}"/>`) +
    '</chart:series>').join('');
  // Table locale : copie des données (utilisée si le classeur n'est pas disponible).
  const cell = (v: string | number | null) => (typeof v === 'number' ? `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>` : `<table:table-cell office:value-type="string"><text:p>${esc(String(v ?? ''))}</text:p></table:table-cell>`);
  const local = '<table:table table:name="local-table"><table:table-header-columns><table:table-column/></table:table-header-columns>' +
    `<table:table-columns><table:table-column table:number-columns-repeated="${Math.max(1, series.length)}"/></table:table-columns>` +
    `<table:table-header-rows><table:table-row>${cell('')}${series.map((sr) => cell(sr.name)).join('')}</table:table-row></table:table-header-rows>` +
    `<table:table-rows>${cats.map((c, k) => `<table:table-row>${cell(ch.kind === 'scatter' ? data?.xs?.[k] ?? null : c)}${series.map((sr) => cell(sr.values[k])).join('')}</table:table-row>`).join('')}</table:table-rows></table:table>`;
  const range = odfAddress(ch.data, s.name);
  return '<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" ' +
    'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" ' +
    'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" office:version="1.3">' +
    `<office:automatic-styles>${styles.join('')}</office:automatic-styles><office:body><office:chart>` +
    `<chart:chart svg:width="${pxCm(ch.w)}" svg:height="${pxCm(ch.h)}" chart:class="chart:${CLASS[ch.kind]}" chart:style-name="ch0">` +
    (ch.title ? `<chart:title chart:style-name="ti"><text:p>${esc(ch.title)}</text:p></chart:title>` : '') +
    (legendPos === 'none' ? '' : `<chart:legend chart:legend-position="${legendPos === 'right' ? 'end' : legendPos}" style:legend-expansion="balanced"${look ? ' chart:style-name="le"' : ''}/>`) +
    `<chart:plot-area chart:style-name="pa" table:cell-range-address="${esc(range)}" chart:data-source-has-labels="both" chart:table-number-list="0">` +
    axes + axes2 + sers + '</chart:plot-area>' + local + '</chart:chart></office:chart></office:body></office:document-content>';
}

/** Objet graphique ODF → graphique de la feuille (type, titre, plage de données). */
export function readChartObject(xml: string, fallbackSheet: string): Omit<Chart, 'id' | 'x' | 'y' | 'w' | 'h'> | null {
  const doc = parseXml(xml);
  const chart = all(doc, 'chart').find((e) => e.namespaceURI === NS.chart && e.localName === 'chart');
  if (!chart) return null;
  const cls = (at(chart, 'chart', 'class') ?? '').replace(/^chart:/, '');
  const styleProps = (name: string | null) => {
    const st = name ? all(doc, 'style').find((e) => at(e, 'style', 'name') === name) : undefined;
    return kid(st, 'chart-properties');
  };
  const plot = kids(chart, 'plot-area')[0];
  const pp = styleProps(at(plot, 'chart', 'style-name'));
  const vertical = at(pp, 'chart', 'vertical') === 'true';
  const stacked = at(pp, 'chart', 'stacked') === 'true' || at(pp, 'chart', 'percentage') === 'true';
  const kinds: Record<string, ChartKind> = { bar: vertical ? 'bar' : 'col', line: 'line', area: 'area', circle: 'pie', ring: 'doughnut', scatter: 'scatter', bubble: 'scatter', radar: 'line', filled_radar: 'area', stock: 'line' };
  const kind = kinds[cls];
  if (!kind) return null;
  // Plage : celle du graphique, sinon l'enveloppe des séries, des noms et des catégories.
  let addr = at(plot, 'table', 'cell-range-address');
  const parts: { sheet: string; g: Range }[] = [];
  if (addr) for (const piece of addr.split(/\s+/)) { const p = parseOdfAddress(piece); if (p) parts.push(p); }
  if (!parts.length) {
    for (const sr of kids(plot, 'series')) for (const a of [at(sr, 'chart', 'values-cell-range-address'), at(sr, 'chart', 'label-cell-address')]) { const p = a ? parseOdfAddress(a) : null; if (p) parts.push(p); }
    for (const c of all(plot, 'categories')) { const p = parseOdfAddress(at(c, 'table', 'cell-range-address') ?? ''); if (p) parts.push(p); }
    for (const c of all(plot, 'domain')) { const p = parseOdfAddress(at(c, 'table', 'cell-range-address') ?? ''); if (p) parts.push(p); }
  }
  if (!parts.length) return null;
  const sheet = parts[0].sheet || fallbackSheet;
  const g = parts.filter((p) => p.sheet === sheet).reduce((acc, p) => ({ r1: Math.min(acc.r1, p.g.r1), c1: Math.min(acc.c1, p.g.c1), r2: Math.max(acc.r2, p.g.r2), c2: Math.max(acc.c2, p.g.c2) }), parts[0].g);
  addr = null;
  const title = kids(chart, 'title')[0]?.textContent?.trim() || undefined;
  const legendEl = kids(chart, 'legend')[0];
  const lp = legendEl ? at(legendEl, 'chart', 'legend-position') : null;
  // Séries en lignes si chaque série est une ligne de la plage.
  const first = kids(plot, 'series')[0];
  const fv = first ? parseOdfAddress(at(first, 'chart', 'values-cell-range-address') ?? '') : null;
  const byRows = !!fv && fv.g.r1 === fv.g.r2 && fv.g.c2 > fv.g.c1;
  const sp = first ? styleProps(at(first, 'chart', 'style-name')) : undefined;
  const dl = at(sp, 'chart', 'data-label-number');
  // Graphique combiné, axe de droite et tendances.
  const list = kids(plot, 'series'), lines: number[] = [], secondary: number[] = [], trends: Record<number, TrendKind> = {};
  list.forEach((sr, i) => {
    if (kind === 'col' && at(sr, 'chart', 'class') === 'chart:line') lines.push(i);
    if (at(sr, 'chart', 'attached-axis') === 'secondary-y') secondary.push(i);
    const rc = kids(sr, 'regression-curve')[0], type = rc && at(styleProps(at(rc, 'chart', 'style-name')), 'chart', 'regression-type');
    const t = Object.entries(REGRESSION).find(([, v]) => v === type)?.[0];
    if (t) trends[i] = t as TrendKind;
  });
  return {
    ...(lines.length ? { lines } : {}), ...(secondary.length && secondary.length < list.length ? { secondary } : {}), ...(Object.keys(trends).length ? { trends } : {}),
    kind, data: englishRef(sheet, g), byRows: byRows || undefined, title, stacked: stacked || undefined,
    legend: !legendEl ? 'none' : lp === 'end' ? 'right' : lp === 'top' ? 'top' : 'bottom',
    labels: dl && dl !== 'none' ? true : undefined,
  };
}
