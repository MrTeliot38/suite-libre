// Géométrie des formes (tracés SVG), avec les mêmes noms que PowerPoint (prstGeom) pour l'échange de fichiers.
// SPDX-License-Identifier: MPL-2.0
import { $L, $LX } from '@suite/ui/i18n';
import type { ShapeKind } from './model';

export interface ShapeItem { kind: ShapeKind; label: string; elbow?: boolean }
export const SHAPE_GROUPS: { label: string; items: ShapeItem[] }[] = [
  { label: $LX('Lignes', 'Lines'), items: [{ kind: 'line', label: $L('Ligne') }, { kind: 'arrow', label: $L('Flèche') }, { kind: 'doubleArrow', label: $L('Double flèche') },
    { kind: 'line', elbow: true, label: $L('Connecteur en angle') }, { kind: 'arrow', elbow: true, label: $L('Connecteur en angle fléché') }] },
  { label: 'Rectangles', items: [{ kind: 'rect', label: 'Rectangle' }, { kind: 'roundRect', label: $L('Rectangle à coins arrondis') }] },
  { label: $L('Formes de base'), items: [
    { kind: 'ellipse', label: 'Ellipse' }, { kind: 'triangle', label: 'Triangle' }, { kind: 'rtTriangle', label: $L('Triangle rectangle') },
    { kind: 'diamond', label: $L('Losange') }, { kind: 'parallelogram', label: $L('Parallélogramme') }, { kind: 'trapezoid', label: $L('Trapèze') },
    { kind: 'pentagon', label: $L('Pentagone') }, { kind: 'hexagon', label: $L('Hexagone') }, { kind: 'octagon', label: $L('Octogone') },
    { kind: 'plus', label: $L('Croix') }, { kind: 'heart', label: $L('Cœur') }, { kind: 'cloud', label: $L('Nuage') }, { kind: 'star5', label: $L('Étoile à 5 branches') }] },
  { label: $L('Flèches pleines'), items: [
    { kind: 'rightArrow', label: $L('Flèche droite') }, { kind: 'leftArrow', label: $L('Flèche gauche') }, { kind: 'upArrow', label: $L('Flèche haut') },
    { kind: 'downArrow', label: $L('Flèche bas') }, { kind: 'leftRightArrow', label: $L('Flèche gauche-droite') }, { kind: 'chevron', label: 'Chevron' },
    { kind: 'homePlate', label: $L('Pentagone (étape)') }] },
  { label: $L('Bulles'), items: [{ kind: 'wedgeRectCallout', label: $L('Bulle rectangulaire') }, { kind: 'wedgeEllipseCallout', label: $L('Bulle ovale') }] },
];
export const shapeLabel = (k: ShapeKind) => SHAPE_GROUPS.flatMap((g) => g.items).find((i) => i.kind === k)?.label ?? $L('Forme');
export const isLine = (k: ShapeKind) => k === 'line' || k === 'arrow' || k === 'doubleArrow';

const poly = (pts: [number, number][]) => `M${pts.map(([x, y]) => `${r(x)},${r(y)}`).join('L')}Z`;
const r = (n: number) => Math.round(n * 100) / 100;

/** Tracé d'un trait : droit, ou en angle avec un premier segment horizontal (h) ou vertical (v). */
export const linePath = (w: number, h: number, elbow?: 'h' | 'v') => (elbow === 'h' ? `M0,0H${r(w / 2)}V${r(h)}H${r(w)}` : elbow === 'v' ? `M0,0V${r(h / 2)}H${r(w)}V${r(h)}` : `M0,0L${r(w)},${r(h)}`);

/** Tracé d'une forme libre, étiré dans un rectangle w × h. */
export function freePath(f: { w: number; h: number; d: string }, w: number, h: number): string {
  let k = 0;
  return f.d.replace(/[MLCZ]|-?\d+(?:\.\d+)?/g, (m) => (/[A-Z]/.test(m) ? ((k = 0), m) : String(r((Number(m) * (k++ % 2 ? h : w)) / ((k - 1) % 2 ? f.h || 1 : f.w || 1)))));
}

/** Tracé SVG d'une forme dans un rectangle w × h. */
export function shapePath(k: ShapeKind, w: number, h: number): string {
  const m = Math.min(w, h);
  switch (k) {
    case 'rect': return poly([[0, 0], [w, 0], [w, h], [0, h]]);
    case 'roundRect': { const c = m * 0.1667; return `M${c},0H${w - c}A${c},${c} 0 0 1 ${w},${c}V${h - c}A${c},${c} 0 0 1 ${w - c},${h}H${c}A${c},${c} 0 0 1 0,${h - c}V${c}A${c},${c} 0 0 1 ${c},0Z`; }
    case 'ellipse': return `M0,${h / 2}A${w / 2},${h / 2} 0 1 1 ${w},${h / 2}A${w / 2},${h / 2} 0 1 1 0,${h / 2}Z`;
    case 'triangle': return poly([[w / 2, 0], [w, h], [0, h]]);
    case 'rtTriangle': return poly([[0, 0], [w, h], [0, h]]);
    case 'diamond': return poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]);
    case 'parallelogram': { const d = m * 0.25; return poly([[d, 0], [w, 0], [w - d, h], [0, h]]); }
    case 'trapezoid': { const d = m * 0.25; return poly([[d, 0], [w - d, 0], [w, h], [0, h]]); }
    case 'pentagon': return poly([[w / 2, 0], [w, h * 0.382], [w * 0.809, h], [w * 0.191, h], [0, h * 0.382]]);
    case 'hexagon': { const d = w * 0.25; return poly([[d, 0], [w - d, 0], [w, h / 2], [w - d, h], [d, h], [0, h / 2]]); }
    case 'octagon': { const d = m * 0.29; return poly([[d, 0], [w - d, 0], [w, d], [w, h - d], [w - d, h], [d, h], [0, h - d], [0, d]]); }
    case 'plus': { const d = m * 0.25; return poly([[d, 0], [w - d, 0], [w - d, d], [w, d], [w, h - d], [w - d, h - d], [w - d, h], [d, h], [d, h - d], [0, h - d], [0, d], [d, d]].map(([x, y]) => [x === d || x === w - d ? (x === d ? w / 2 - (w / 2 - d) * 0.5 : w / 2 + (w / 2 - d) * 0.5) : x, y === d || y === h - d ? (y === d ? h / 2 - (h / 2 - d) * 0.5 : h / 2 + (h / 2 - d) * 0.5) : y]) as [number, number][]); }
    case 'star5': {
      const pts: [number, number][] = [];
      for (let i = 0; i < 10; i++) {
        const a = -Math.PI / 2 + (i * Math.PI) / 5, rr = i % 2 ? 0.382 : 1;
        pts.push([w / 2 + (w / 2) * rr * Math.cos(a), h * 0.525 + (h * 0.525) * rr * Math.sin(a)]);
      }
      return poly(pts);
    }
    case 'heart': return `M${w / 2},${h * 0.25}C${w / 2},${h * 0.05} ${w * 0.05},0 ${w * 0.02},${h * 0.3}C0,${h * 0.55} ${w * 0.3},${h * 0.75} ${w / 2},${h}C${w * 0.7},${h * 0.75} ${w},${h * 0.55} ${w * 0.98},${h * 0.3}C${w * 0.95},0 ${w / 2},${h * 0.05} ${w / 2},${h * 0.25}Z`;
    case 'cloud': return `M${w * 0.2},${h * 0.85}C${w * 0.02},${h * 0.85} 0,${h * 0.55} ${w * 0.15},${h * 0.5}C${w * 0.08},${h * 0.2} ${w * 0.35},${h * 0.08} ${w * 0.45},${h * 0.25}C${w * 0.52},0 ${w * 0.85},${h * 0.05} ${w * 0.8},${h * 0.35}C${w},${h * 0.35} ${w},${h * 0.85} ${w * 0.8},${h * 0.85}Z`;
    case 'rightArrow': { const t = h * 0.25, d = Math.min(w, h); return poly([[0, t], [w - d / 2, t], [w - d / 2, 0], [w, h / 2], [w - d / 2, h], [w - d / 2, h - t], [0, h - t]]); }
    case 'leftArrow': { const t = h * 0.25, d = Math.min(w, h); return poly([[w, t], [d / 2, t], [d / 2, 0], [0, h / 2], [d / 2, h], [d / 2, h - t], [w, h - t]]); }
    case 'upArrow': { const t = w * 0.25, d = Math.min(w, h); return poly([[t, h], [t, d / 2], [0, d / 2], [w / 2, 0], [w, d / 2], [w - t, d / 2], [w - t, h]]); }
    case 'downArrow': { const t = w * 0.25, d = Math.min(w, h); return poly([[t, 0], [t, h - d / 2], [0, h - d / 2], [w / 2, h], [w, h - d / 2], [w - t, h - d / 2], [w - t, 0]]); }
    case 'leftRightArrow': { const t = h * 0.25, d = Math.min(w / 2, h) / 2; return poly([[0, h / 2], [d, 0], [d, t], [w - d, t], [w - d, 0], [w, h / 2], [w - d, h], [w - d, h - t], [d, h - t], [d, h]]); }
    case 'chevron': { const d = Math.min(w / 2, h / 2); return poly([[0, 0], [w - d, 0], [w, h / 2], [w - d, h], [0, h], [d, h / 2]]); }
    case 'homePlate': { const d = Math.min(w / 2, h / 2); return poly([[0, 0], [w - d, 0], [w, h / 2], [w - d, h], [0, h]]); }
    case 'wedgeRectCallout': return poly([[0, 0], [w, 0], [w, h * 0.75], [w * 0.42, h * 0.75], [w * 0.2, h * 1.12], [w * 0.25, h * 0.75], [0, h * 0.75]]);
    case 'wedgeEllipseCallout': return `M${w * 0.3},${h * 0.72}L${w * 0.2},${h * 1.12}L${w * 0.45},${h * 0.76}A${w / 2},${h * 0.38} 0 1 0 ${w * 0.3},${h * 0.72}Z`;
    case 'line': case 'arrow': case 'doubleArrow': return `M0,0L${w},${h}`;
  }
}

/** Zone du texte dans la forme (fractions), pour que le texte reste à l'intérieur des formes rondes ou pointues. */
export function textInset(k: ShapeKind): [number, number, number, number] {
  switch (k) {
    case 'ellipse': case 'wedgeEllipseCallout': return [0.15, 0.15, 0.15, 0.15];
    case 'triangle': return [0.25, 0.5, 0.25, 0];
    case 'diamond': return [0.25, 0.25, 0.25, 0.25];
    case 'star5': return [0.3, 0.35, 0.3, 0.2];
    case 'wedgeRectCallout': return [0, 0, 0, 0.25];
    case 'rightArrow': case 'leftArrow': return [0.05, 0.25, 0.05, 0.25];
    case 'chevron': case 'homePlate': return [0.1, 0, 0.15, 0];
    default: return [0, 0, 0, 0];
  }
}
