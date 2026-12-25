// Graphiques : lecture des données d'une plage et dessin en SVG (affichage, impression, export).
// SPDX-License-Identifier: MPL-2.0
import { $L, pct } from '@suite/ui/i18n';
import { Sheet, type Chart, type ChartKind, type TrendKind } from './model';
import { formatValue } from './numfmt';
import type { Engine } from './calc';

export const PALETTE = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#264478', '#9E480E', '#636363', '#997300'];
export const CHART_KINDS: { kind: ChartKind; label: string }[] = [
  { kind: 'col', label: $L('Histogramme') }, { kind: 'bar', label: $L('Barres') }, { kind: 'line', label: $L('Courbes') },
  { kind: 'area', label: $L('Aires') }, { kind: 'pie', label: $L('Secteurs') }, { kind: 'doughnut', label: $L('Anneau') }, { kind: 'scatter', label: $L('Nuage de points') },
];

export interface Series { name: string; values: (number | null)[]; color: string; ref?: string; nameRef?: string }
export interface ChartData { categories: string[]; xs?: (number | null)[]; series: Series[]; fmt?: string; catRef?: string }

/** Apparence : le Tableur dessine sur fond blanc, Diapo reprend les couleurs et les polices du thème. */
export interface ChartLook {
  /** Fond ; null = transparent. */
  bg: string | null;
  /** Titre et étiquettes de données. */ strong: string;
  /** Légende et axes. */ text: string;
  grid: string; axis: string;
  palette: string[]; font: string;
}
export const SHEET_LOOK: ChartLook = { bg: '#fff', strong: '#404040', text: '#595959', grid: '#d9d9d9', axis: '#bfbfbf', palette: PALETTE, font: "Carlito, Calibri, 'Segoe UI', sans-serif" };

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** Lit les données d'un graphique : séries en colonnes (ou en lignes), titres et catégories détectés comme dans Excel. */
export function chartData(ch: Chart, sheet: Sheet, engine: Engine): ChartData | null {
  const a = engine.areaOf(ch.data, sheet);
  if (!a) return null;
  const u = a.sheet.used();
  const r2 = Math.min(a.r2, Math.max(a.r1, u.rows)), c2 = Math.min(a.c2, Math.max(a.c1, u.cols));
  const R = r2 - a.r1 + 1, C = c2 - a.c1 + 1;
  if (R < 1 || C < 1 || R * C > 200_000) return null;
  // Lecture en « séries en colonnes » ; on transpose pour les séries en lignes.
  const byRows = !!ch.byRows;
  const nOuter = byRows ? R : C, nInner = byRows ? C : R;
  const at = (series: number, item: number) => (byRows ? { r: a.r1 + series, c: a.c1 + item } : { r: a.r1 + item, c: a.c1 + series });
  const cell = (s: number, i: number) => { const p = at(s, i); return a.sheet.get(p.r, p.c); };
  const val = (s: number, i: number) => cell(s, i)?.v ?? null;
  const text = (s: number, i: number) => { const c = cell(s, i); return c ? formatValue(c.v, c.s?.fmt).text : ''; };
  // Ligne de titres : la première rangée ne contient que du texte (ou est vide).
  const headRow = nInner > 1 && Array.from({ length: nOuter }, (_, s) => val(s, 0)).every((v) => v === null || typeof v === 'string')
    && Array.from({ length: nOuter }, (_, s) => val(s, 0)).some((v) => typeof v === 'string');
  // Colonne de catégories : la première série n'est pas numérique, ou c'est une colonne de dates.
  const first = Array.from({ length: nInner - (headRow ? 1 : 0) }, (_, i) => cell(0, i + (headRow ? 1 : 0)));
  const isDate = first.some((c) => c?.s?.fmt && /[dmy]/i.test(c.s.fmt.replace(/"[^"]*"/g, '')) && !/^[#0]/.test(c.s.fmt));
  const catCol = nOuter > 1 && (ch.kind === 'scatter' || isDate || first.every((c) => !c || c.v === null || typeof c.v === 'string'));
  const i0 = headRow ? 1 : 0, s0 = catCol ? 1 : 0;
  // Comme Excel : les lignes (ou colonnes) masquées par un filtre ne sont pas représentées.
  const hiddenItem = (i: number) => { const p = at(0, i); return byRows ? a.sheet.colWidth(p.c) === 0 : a.sheet.rowHeight(p.r) === 0; };
  const items = Array.from({ length: nInner - i0 }, (_, k) => k + i0).filter((i) => !hiddenItem(i));
  const ref = (s1: number, i1: number, s2: number, i2: number) => {
    const p = at(s1, i1), q = at(s2, i2);
    const q1 = `$${colLetters(p.c)}$${p.r + 1}`, q2 = `$${colLetters(q.c)}$${q.r + 1}`;
    return `${quote(a.sheet.name)}!${q1}${q1 === q2 ? '' : ':' + q2}`;
  };
  const categories = items.map((i, k) => (catCol ? text(0, i) : String(k + 1)));
  const series: Series[] = [];
  let fmt: string | undefined;
  for (let s = s0; s < nOuter; s++) {
    const values = items.map((i) => { const v = val(s, i); return typeof v === 'number' ? v : null; });
    fmt ??= items.map((i) => cell(s, i)?.s?.fmt).find((f) => f);
    series.push({
      name: headRow ? text(s, 0) || $L('Série {0}', s - s0 + 1) : $L('Série {0}', s - s0 + 1),
      values, color: PALETTE[(s - s0) % PALETTE.length],
      ref: ref(s, i0, s, nInner - 1), nameRef: headRow ? ref(s, 0, s, 0) : undefined,
    });
  }
  const out: ChartData = { categories, series, fmt, catRef: catCol ? ref(0, i0, 0, nInner - 1) : undefined };
  if (ch.kind === 'scatter' && catCol) out.xs = items.map((i) => { const v = val(0, i); return typeof v === 'number' ? v : null; });
  return out;
}
const colLetters = (c: number) => { let s = ''; for (let n = c + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
const quote = (n: string) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);

/** Graduations « rondes » d'un axe. */
function niceTicks(min: number, max: number, target = 5): number[] {
  if (min === max) { if (min === 0) max = 1; else if (min > 0) min = 0; else max = 0; }
  const span = max - min;
  const raw = span / target;
  const mag = Math.pow(10, Math.floor(Math.log10(raw)));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((s) => span / s <= target + 1) ?? 10 * mag;
  const lo = Math.floor(min / step) * step, hi = Math.ceil(max / step) * step;
  const out: number[] = [];
  for (let v = lo; v <= hi + step / 2; v += step) out.push(Math.abs(v) < step / 1e6 ? 0 : +v.toPrecision(12));
  return out;
}

export const TRENDS: { kind: TrendKind; label: string }[] = [
  { kind: 'linear', label: $L('Linéaire') }, { kind: 'exp', label: $L('Exponentielle') }, { kind: 'log', label: $L('Logarithmique') },
  { kind: 'poly', label: $L('Polynomiale') }, { kind: 'avg', label: $L('Moyenne mobile') },
];
/** Courbe de tendance : fonction de x ajustée aux points, ou null s'il n'y a pas assez de points. */
export function trendOf(kind: TrendKind, pts: [number, number][]): ((x: number) => number) | null {
  if (pts.length < 2) return null;
  const line = (p: [number, number][]) => {
    const n = p.length, sx = p.reduce((a, [x]) => a + x, 0), sy = p.reduce((a, [, y]) => a + y, 0);
    const sxx = p.reduce((a, [x]) => a + x * x, 0), sxy = p.reduce((a, [x, y]) => a + x * y, 0), d = n * sxx - sx * sx;
    if (!d) return null;
    const m = (n * sxy - sx * sy) / d;
    return { m, b: (sy - m * sx) / n };
  };
  if (kind === 'linear') { const l = line(pts); return l && ((x) => l.m * x + l.b); }
  if (kind === 'exp') { if (pts.some(([, y]) => y <= 0)) return null; const l = line(pts.map(([x, y]) => [x, Math.log(y)])); return l && ((x) => Math.exp(l.m * x + l.b)); }
  if (kind === 'log') { if (pts.some(([x]) => x <= 0)) return null; const l = line(pts.map(([x, y]) => [Math.log(x), y])); return l && ((x) => (x > 0 ? l.m * Math.log(x) + l.b : NaN)); }
  if (kind === 'poly') {
    if (pts.length < 3) return trendOf('linear', pts);
    // Parabole des moindres carrés (x centré pour la précision).
    const mx = pts.reduce((a, [x]) => a + x, 0) / pts.length;
    const sum = (f: (x: number, y: number) => number) => pts.reduce((a, [x, y]) => a + f(x - mx, y), 0);
    const M = [[pts.length, sum((x) => x), sum((x) => x * x), sum((_, y) => y)], [sum((x) => x), sum((x) => x * x), sum((x) => x ** 3), sum((x, y) => x * y)], [sum((x) => x * x), sum((x) => x ** 3), sum((x) => x ** 4), sum((x, y) => x * x * y)]];
    for (let i = 0; i < 3; i++) {
      const p = M.slice(i).reduce((b, r, k) => (Math.abs(r[i]) > Math.abs(M[b][i]) ? i + k : b), i);
      [M[i], M[p]] = [M[p], M[i]];
      if (!M[i][i]) return null;
      for (let r = 0; r < 3; r++) if (r !== i) { const k = M[r][i] / M[i][i]; for (let c = i; c < 4; c++) M[r][c] -= k * M[i][c]; }
    }
    const [c, b, a] = M.map((r, i) => r[3] / r[i]);
    return (x) => a * (x - mx) ** 2 + b * (x - mx) + c;
  }
  return null;
}
/** Points de la tendance (repères x, y) : moyenne mobile sur deux points, ou courbe ajustée. */
function trendPoints(kind: TrendKind, pts: [number, number][]): [number, number][] {
  if (kind === 'avg') return pts.slice(1).map(([x, y], i) => [x, (y + pts[i][1]) / 2]);
  const f = trendOf(kind, pts);
  if (!f) return [];
  const x0 = Math.min(...pts.map((p) => p[0])), x1 = Math.max(...pts.map((p) => p[0])), n = kind === 'linear' ? 1 : 40;
  return Array.from({ length: n + 1 }, (_, i) => { const x = x0 + ((x1 - x0) * i) / n; return [x, f(x)] as [number, number]; }).filter((p) => Number.isFinite(p[1]));
}

/** Dessine le graphique en SVG (taille w × h). */
export function renderChart(ch: Chart, data: ChartData | null, w = ch.w, h = ch.h, look: ChartLook = SHEET_LOOK): string {
  const font = `font-family="${look.font.replace(/"/g, "'")}"`;
  const parts: string[] = [`<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${w} ${h}" width="${w}" height="${h}" ${font}>`, ...(look.bg ? [`<rect width="${w}" height="${h}" fill="${look.bg}"/>`] : [])];
  if (!data || !data.series.length) {
    parts.push(`<text x="${w / 2}" y="${h / 2}" text-anchor="middle" font-size="13" fill="${look.text}">${$L('Aucune donnée numérique à représenter')}</text></svg>`);
    return parts.join('');
  }
  const fmtNum = (v: number) => formatValue(v, data.fmt && !/[dmyhs]/i.test(data.fmt.replace(/"[^"]*"/g, '')) ? data.fmt : undefined).text;
  let top = 10;
  if (ch.title) { parts.push(`<text x="${w / 2}" y="26" text-anchor="middle" font-size="16" fill="${look.strong}">${esc(ch.title)}</text>`); top = 40; }
  const pie = ch.kind === 'pie' || ch.kind === 'doughnut';
  // Légende.
  const legend = ch.legend ?? (pie || data.series.length > 1 ? 'bottom' : 'none');
  const entries = pie ? data.categories.map((c, i) => ({ name: c, color: look.palette[i % look.palette.length] })) : data.series.map((s) => ({ name: s.name, color: s.color }));
  let left = 10, right = w - 10, bottom = h - 10;
  if (legend !== 'none' && entries.length) {
    if (legend === 'right') {
      const lw = Math.min(w * 0.35, 30 + Math.max(...entries.map((e) => e.name.length)) * 6.5);
      entries.forEach((e, i) => {
        const y = top + 10 + i * 18;
        if (y > h - 10) return;
        parts.push(`<rect x="${w - lw}" y="${y - 9}" width="10" height="10" fill="${e.color}"/><text x="${w - lw + 15}" y="${y}" font-size="11" fill="${look.text}">${esc(e.name)}</text>`);
      });
      right = w - lw - 10;
    } else {
      const y = legend === 'top' ? top + 6 : h - 12;
      let total = 0;
      const widths = entries.map((e) => 20 + e.name.length * 6 + 12);
      for (const x of widths) total += x;
      let x = Math.max(10, (w - total) / 2);
      entries.forEach((e, i) => {
        if (x + widths[i] > w) return;
        parts.push(`<rect x="${x}" y="${y - 9}" width="10" height="10" fill="${e.color}"/><text x="${x + 15}" y="${y}" font-size="11" fill="${look.text}">${esc(e.name)}</text>`);
        x += widths[i];
      });
      if (legend === 'top') top += 22; else bottom = h - 30;
    }
  }
  if (pie) return drawPie(ch, data, parts, left, top, right, bottom, fmtNum, look);

  const horizontal = ch.kind === 'bar';
  const stacked = !!ch.stacked && ch.kind !== 'scatter' && ch.kind !== 'line';
  const n = data.categories.length;
  // Graphique combiné : séries en courbe et séries sur l'axe de droite.
  const asLine = new Set(ch.kind === 'col' ? ch.lines ?? [] : []);
  const onRight = new Set(['col', 'line', 'area'].includes(ch.kind) && !stacked ? (ch.secondary ?? []).filter((i) => i < data.series.length) : []);
  if (onRight.size === data.series.length) onRight.clear();
  const leftSeries = data.series.filter((_, i) => !onRight.has(i));
  // Étendue des valeurs.
  let min = 0, max = 0;
  if (stacked) for (let i = 0; i < n; i++) {
    let pos = 0, neg = 0;
    data.series.forEach((s, k) => { const v = s.values[i] ?? 0; if (asLine.has(k)) { max = Math.max(max, v); min = Math.min(min, v); } else if (v >= 0) pos += v; else neg += v; });
    max = Math.max(max, pos); min = Math.min(min, neg);
  } else for (const s of leftSeries) for (const v of s.values) if (v !== null) { max = Math.max(max, v); min = Math.min(min, v); }
  if (ch.kind === 'line' || ch.kind === 'scatter') {
    const all = leftSeries.flatMap((s) => s.values.filter((v): v is number => v !== null));
    if (all.length) { const lo = Math.min(...all), hi = Math.max(...all); if (lo > 0 && lo > (hi - lo)) { min = lo - (hi - lo) * 0.1; max = hi; } }
  }
  const ticks = niceTicks(min, max);
  const t0 = ticks[0], t1 = ticks[ticks.length - 1];
  const labelW = Math.max(...ticks.map((t) => fmtNum(t).length)) * 6.2 + 8;
  const catLabelH = 18;
  // Zone de tracé.
  let px0 = left + (horizontal ? Math.min(w * 0.3, Math.max(...data.categories.map((c) => c.length)) * 6 + 10) : labelW);
  let py0 = top + 6, px1 = right - 6, py1 = bottom - (horizontal ? catLabelH : catLabelH + 4);
  if (px1 - px0 < 40 || py1 - py0 < 30) { px0 = left; py0 = top; px1 = right; py1 = bottom; }
  // Second axe des valeurs, à droite.
  const rv = data.series.filter((_, i) => onRight.has(i)).flatMap((s) => s.values.filter((v): v is number => v !== null));
  const rticks = onRight.size && rv.length ? niceTicks(Math.min(0, ...rv), Math.max(0, ...rv)) : null;
  if (rticks) px1 -= Math.max(...rticks.map((t) => fmtNum(t).length)) * 6.2 + 8;
  const pw = px1 - px0, ph = py1 - py0;
  const vpos = (v: number) => (horizontal ? px0 + ((v - t0) / (t1 - t0)) * pw : py1 - ((v - t0) / (t1 - t0)) * ph);
  const rpos = rticks ? (v: number) => py1 - ((v - rticks[0]) / (rticks[rticks.length - 1] - rticks[0])) * ph : vpos;
  const posOf = (k: number) => (onRight.has(k) ? rpos : vpos);
  const trendLine = (k: number, pts: [number, number][], xOf: (x: number) => number) => {
    const kind = ch.trends?.[k];
    if (!kind) return;
    const line = trendPoints(kind, pts).map(([x, y]) => `${xOf(x).toFixed(1)},${posOf(k)(y).toFixed(1)}`);
    if (line.length > 1) parts.push(`<polyline points="${line.join(' ')}" fill="none" stroke="${data.series[k].color}" stroke-width="1.75" stroke-dasharray="3 3"><title>${esc($L('Tendance de {0}', data.series[k].name))}</title></polyline>`);
  };
  const catPoints = (vals: (number | null)[]) => vals.flatMap((v, i): [number, number][] => (v === null ? [] : [[i + 1, v]]));
  if (rticks) for (const t of rticks) parts.push(`<text x="${px1 + 6}" y="${rpos(t) + 3.5}" font-size="10" fill="${look.text}">${esc(fmtNum(t))}</text>`);
  // Quadrillage et graduations.
  for (const t of ticks) {
    const p = vpos(t);
    if (horizontal) parts.push(`<line x1="${p}" y1="${py0}" x2="${p}" y2="${py1}" stroke="${look.grid}"/><text x="${p}" y="${py1 + 14}" text-anchor="middle" font-size="10" fill="${look.text}">${esc(fmtNum(t))}</text>`);
    else parts.push(`<line x1="${px0}" y1="${p}" x2="${px1}" y2="${p}" stroke="${look.grid}"/><text x="${px0 - 6}" y="${p + 3.5}" text-anchor="end" font-size="10" fill="${look.text}">${esc(fmtNum(t))}</text>`);
  }
  const zero = vpos(Math.max(t0, Math.min(t1, 0)));
  if (ch.kind === 'scatter') {
    const xs = data.xs ?? data.categories.map((_, i) => i + 1);
    const xv = xs.filter((x): x is number => x !== null);
    const xt = niceTicks(Math.min(...xv), Math.max(...xv));
    const xp = (x: number) => px0 + ((x - xt[0]) / (xt[xt.length - 1] - xt[0])) * pw;
    for (const t of xt) parts.push(`<line x1="${xp(t)}" y1="${py0}" x2="${xp(t)}" y2="${py1}" stroke="${look.grid}"/><text x="${xp(t)}" y="${py1 + 14}" text-anchor="middle" font-size="10" fill="${look.text}">${esc(formatValue(t).text)}</text>`);
    for (const s of data.series) s.values.forEach((v, i) => { const x = xs[i]; if (v !== null && x !== null) parts.push(`<circle cx="${xp(x)}" cy="${vpos(v)}" r="4" fill="${s.color}"/>`); });
    data.series.forEach((s, k) => trendLine(k, s.values.flatMap((v, i): [number, number][] => (v === null || xs[i] === null || xs[i] === undefined ? [] : [[xs[i] as number, v]])), xp));
    parts.push(`<line x1="${px0}" y1="${py1}" x2="${px1}" y2="${py1}" stroke="${look.axis}"/>`);
    parts.push('</svg>');
    return parts.join('');
  }
  // Étiquettes des catégories (on en saute si elles se chevauchent).
  const band = (horizontal ? ph : pw) / Math.max(1, n);
  const every = Math.max(1, Math.ceil((horizontal ? 14 : Math.max(...data.categories.map((c) => c.length)) * 6 + 6) / band));
  data.categories.forEach((c, i) => {
    if (i % every) return;
    const mid = (horizontal ? py0 : px0) + band * (i + 0.5);
    const label = c.length > 28 ? c.slice(0, 27) + '…' : c;
    if (horizontal) parts.push(`<text x="${px0 - 6}" y="${mid + 3.5}" text-anchor="end" font-size="10" fill="${look.text}">${esc(label)}</text>`);
    else parts.push(`<text x="${mid}" y="${py1 + 14}" text-anchor="middle" font-size="10" fill="${look.text}">${esc(label)}</text>`);
  });
  const bars = data.series.map((_, k) => k).filter((k) => !asLine.has(k)), S = Math.max(1, bars.length);
  if (ch.kind === 'col' || ch.kind === 'bar') {
    const groupW = band * 0.7, bw = stacked ? groupW : groupW / S;
    const acc = new Array(n).fill(0), accN = new Array(n).fill(0);
    bars.forEach((si, k) => data.series[si].values.forEach((v, i) => {
      const s = data.series[si], vpos = posOf(si);
      if (v === null) return;
      const base = stacked ? (v >= 0 ? acc[i] : accN[i]) : 0;
      const a = vpos(base), b = vpos(base + v);
      if (stacked) { if (v >= 0) acc[i] += v; else accN[i] += v; }
      const off = (horizontal ? py0 : px0) + band * i + (band - groupW) / 2 + (stacked ? 0 : k * bw);
      const rect = horizontal
        ? `x="${Math.min(a, b)}" y="${off}" width="${Math.abs(b - a)}" height="${bw - 1}"`
        : `x="${off}" y="${Math.min(a, b)}" width="${bw - 1}" height="${Math.abs(b - a)}"`;
      parts.push(`<rect ${rect} fill="${s.color}"><title>${esc(`${s.name} — ${data.categories[i]} : ${fmtNum(v)}`)}</title></rect>`);
      if (ch.labels) parts.push(horizontal
        ? `<text x="${Math.max(a, b) + 3}" y="${off + bw / 2 + 3.5}" font-size="10" fill="${look.strong}">${esc(fmtNum(v))}</text>`
        : `<text x="${off + bw / 2}" y="${Math.min(a, b) - 3}" text-anchor="middle" font-size="10" fill="${look.strong}">${esc(fmtNum(v))}</text>`);
    }));
    // Séries en courbe, par-dessus les barres.
    const xMid = (i: number) => px0 + band * (i + 0.5);
    for (const k of asLine) {
      const s = data.series[k];
      if (!s) continue;
      const pts = s.values.flatMap((v, i) => (v === null ? [] : [{ i, v, x: xMid(i), y: posOf(k)(v) }]));
      parts.push(`<polyline points="${pts.map((p) => `${p.x},${p.y}`).join(' ')}" fill="none" stroke="${s.color}" stroke-width="2.5" stroke-linejoin="round"/>`,
        ...pts.map((p) => `<circle cx="${p.x}" cy="${p.y}" r="3.5" fill="${s.color}"><title>${esc(`${s.name} — ${data.categories[p.i]} : ${fmtNum(p.v)}`)}</title></circle>`),
        ...(ch.labels ? pts.map((p) => `<text x="${p.x}" y="${p.y - 7}" text-anchor="middle" font-size="10" fill="${look.strong}">${esc(fmtNum(p.v))}</text>`) : []));
    }
    if (!horizontal && !stacked) data.series.forEach((s, k) => trendLine(k, catPoints(s.values), (x) => px0 + band * (x - 0.5)));
  } else {
    const acc = new Array(n).fill(0);
    const xAt = (i: number) => px0 + band * (i + 0.5);
    const areas: string[] = [], tags: string[] = [];
    data.series.forEach((s, k) => {
      const vpos = posOf(k);
      const pts = s.values.map((v, i) => {
        if (v === null) return null;
        const y = stacked ? (acc[i] += v) : v;
        return [xAt(i), vpos(y)] as const;
      });
      if (ch.kind === 'area') {
        const valid = pts.filter((p): p is readonly [number, number] => !!p);
        // Aires empilées : la suivante part du haut de la précédente ; on dessine donc de la dernière à la première.
        if (valid.length) areas.push(`<path d="M${valid[0][0]},${zero} ${valid.map((p) => `L${p[0]},${p[1]}`).join(' ')} L${valid[valid.length - 1][0]},${zero} Z" fill="${s.color}" fill-opacity="${stacked ? 1 : 0.75}"/>`);
      } else {
        let d = '';
        pts.forEach((p) => { if (p) d += `${d && !d.endsWith('M') ? 'L' : 'M'}${p[0]},${p[1]} `; else d += 'M'; });
        parts.push(`<path d="${d.replace(/M\s*M/g, 'M').replace(/M\s*$/, '').trim()}" fill="none" stroke="${s.color}" stroke-width="2.25" stroke-linejoin="round"/>`);
        pts.forEach((p, i) => { if (p) parts.push(`<circle cx="${p[0]}" cy="${p[1]}" r="3.5" fill="${s.color}"><title>${esc(`${s.name} — ${data.categories[i]} : ${fmtNum(s.values[i]!)}`)}</title></circle>`); });
      }
      if (ch.labels) pts.forEach((p, i) => { if (p) tags.push(`<text x="${p[0]}" y="${p[1] - 7}" text-anchor="middle" font-size="10" fill="${look.strong}">${esc(fmtNum(s.values[i]!))}</text>`); });
    });
    parts.push(...(stacked ? areas.reverse() : areas), ...tags);
    if (!stacked) data.series.forEach((s, k) => trendLine(k, catPoints(s.values), (x) => px0 + band * (x - 0.5)));
  }
  // Axe de base.
  parts.push(horizontal ? `<line x1="${zero}" y1="${py0}" x2="${zero}" y2="${py1}" stroke="${look.axis}"/>` : `<line x1="${px0}" y1="${zero}" x2="${px1}" y2="${zero}" stroke="${look.axis}"/>`);
  parts.push('</svg>');
  return parts.join('');
}

function drawPie(ch: Chart, data: ChartData, parts: string[], left: number, top: number, right: number, bottom: number, fmtNum: (v: number) => string, look: ChartLook): string {
  const s = data.series[0];
  const vals = s.values.map((v) => (v !== null && v > 0 ? v : 0));
  const total = vals.reduce((a, b) => a + b, 0);
  const cx = (left + right) / 2, cy = (top + bottom) / 2, R = Math.max(10, Math.min(right - left, bottom - top) / 2 - 6);
  const inner = ch.kind === 'doughnut' ? R * 0.5 : 0;
  let a0 = -Math.PI / 2;
  if (!total) { parts.push('</svg>'); return parts.join(''); }
  vals.forEach((v, i) => {
    if (!v) return;
    const a1 = a0 + (v / total) * Math.PI * 2;
    const large = a1 - a0 > Math.PI ? 1 : 0;
    const p = (r: number, a: number) => `${cx + r * Math.cos(a)},${cy + r * Math.sin(a)}`;
    const color = look.palette[i % look.palette.length];
    const title = `<title>${esc(`${data.categories[i]} : ${fmtNum(v)} (${Math.round((v / total) * 100)}${pct('')})`)}</title>`;
    if (v === total) parts.push(inner
      ? `<path d="M${p(R, 0)} A${R},${R} 0 1 1 ${p(R, Math.PI)} A${R},${R} 0 1 1 ${p(R, 0)} M${p(inner, 0)} A${inner},${inner} 0 1 0 ${p(inner, Math.PI)} A${inner},${inner} 0 1 0 ${p(inner, 0)}Z" fill="${color}" fill-rule="evenodd">${title}</path>`
      : `<circle cx="${cx}" cy="${cy}" r="${R}" fill="${color}">${title}</circle>`);
    else parts.push(inner
      ? `<path d="M${p(R, a0)} A${R},${R} 0 ${large} 1 ${p(R, a1)} L${p(inner, a1)} A${inner},${inner} 0 ${large} 0 ${p(inner, a0)} Z" fill="${color}" stroke="${look.bg ?? 'none'}" stroke-width="1.5">${title}</path>`
      : `<path d="M${cx},${cy} L${p(R, a0)} A${R},${R} 0 ${large} 1 ${p(R, a1)} Z" fill="${color}" stroke="${look.bg ?? 'none'}" stroke-width="1.5">${title}</path>`);
    if (ch.labels !== false && v / total > 0.04) {
      const am = (a0 + a1) / 2, rl = inner ? (R + inner) / 2 : R * 0.65;
      parts.push(`<text x="${cx + rl * Math.cos(am)}" y="${cy + rl * Math.sin(am) + 4}" text-anchor="middle" font-size="11" fill="#fff" font-weight="bold">${Math.round((v / total) * 100)} %</text>`);
    }
    a0 = a1;
  });
  parts.push('</svg>');
  return parts.join('');
}
