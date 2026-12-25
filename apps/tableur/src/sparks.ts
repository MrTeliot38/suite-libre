// Graphiques sparkline : un petit graphique dans une cellule (courbe, histogramme, positif ou négatif).
// SPDX-License-Identifier: MPL-2.0
import type { Sheet, Sparkline } from './model';
import type { Engine } from './calc';

export const SPARK_COLOR = '#376092';
export function sparkValues(sp: Sparkline, sheet: Sheet, engine: Engine): (number | null)[] {
  const a = engine.areaOf(sp.data, sheet);
  if (!a) return [];
  const out: (number | null)[] = [];
  for (let r = a.r1; r <= Math.min(a.r2, a.r1 + 2000); r++) for (let c = a.c1; c <= Math.min(a.c2, a.c1 + 2000); c++) { const v = a.sheet.get(r, c)?.v; out.push(typeof v === 'number' ? v : null); }
  return out;
}
/** Rectangles et points à dessiner dans une cellule de taille w × h. */
export function sparkShapes(sp: Sparkline, vals: (number | null)[], w: number, h: number): { rects: { x: number; y: number; w: number; h: number; neg: boolean }[]; line: [number, number][] } {
  const n = vals.length, nums = vals.filter((v): v is number => v !== null), pad = Math.min(3, w / 10, h / 6);
  if (!nums.length || w < 6 || h < 6) return { rects: [], line: [] };
  const W = w - 2 * pad, H = h - 2 * pad;
  if (sp.kind === 'line') {
    const lo = Math.min(...nums), hi = Math.max(...nums), step = n > 1 ? W / (n - 1) : 0;
    return { rects: [], line: vals.flatMap((v, i): [number, number][] => (v === null ? [] : [[pad + i * step, pad + (hi === lo ? H / 2 : (1 - (v - lo) / (hi - lo)) * H)]])) };
  }
  const bw = W / n, gap = Math.min(2, bw * 0.2);
  const lo = Math.min(0, ...nums), hi = Math.max(0, ...nums), k = hi === lo ? 0 : H / (hi - lo), zero = pad + hi * k;
  return { line: [], rects: vals.flatMap((v, i) => {
    if (!v) return [];
    const x = pad + i * bw + gap / 2, bar = Math.max(1, bw - gap);
    if (sp.kind === 'winLoss') return [{ x, w: bar, y: v > 0 ? pad : pad + H / 2, h: H / 2, neg: v < 0 }];
    return [{ x, w: bar, y: v > 0 ? zero - v * k : zero, h: Math.max(1, Math.abs(v) * k), neg: v < 0 }];
  }) };
}
export function drawSpark(g: CanvasRenderingContext2D, sp: Sparkline, vals: (number | null)[], x: number, y: number, w: number, h: number): void {
  const s = sparkShapes(sp, vals, w, h), color = sp.color ?? SPARK_COLOR;
  for (const b of s.rects) { g.fillStyle = b.neg ? '#D00000' : color; g.fillRect(x + b.x, y + b.y, b.w, b.h); }
  if (!s.line.length) return;
  g.strokeStyle = color; g.lineWidth = Math.max(1.25, Math.min(2, h / 16)); g.lineJoin = 'round';
  g.beginPath();
  s.line.forEach(([px, py], i) => { if (i) g.lineTo(x + px, y + py); else g.moveTo(x + px, y + py); });
  g.stroke();
  if (sp.markers || s.line.length === 1) { g.fillStyle = color; for (const [px, py] of s.line) { g.beginPath(); g.arc(x + px, y + py, 2, 0, 7); g.fill(); } }
}
/** Le même dessin en SVG (impression). */
export function sparkSvg(sp: Sparkline, vals: (number | null)[], w: number, h: number): string {
  const s = sparkShapes(sp, vals, w, h), color = sp.color ?? SPARK_COLOR;
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}">` +
    s.rects.map((b) => `<rect x="${b.x}" y="${b.y}" width="${b.w}" height="${b.h}" fill="${b.neg ? '#D00000' : color}"/>`).join('') +
    (s.line.length ? `<polyline points="${s.line.map((p) => p.join(',')).join(' ')}" fill="none" stroke="${color}" stroke-width="1.25"/>` : '') +
    (sp.markers || s.line.length === 1 ? s.line.map((p) => `<circle cx="${p[0]}" cy="${p[1]}" r="1.8" fill="${color}"/>`).join('') : '') + '</svg>';
}
