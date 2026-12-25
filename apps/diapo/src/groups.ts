// Groupes d'objets, et connecteurs accrochés aux objets : ils suivent leurs déplacements.
// SPDX-License-Identifier: MPL-2.0
import { uid, type Anchor, type El, type ShapeEl, type Slide } from './model';
import { isLine } from './shapes';

export interface Pt { x: number; y: number }
export interface Box { x: number; y: number; w: number; h: number }
export type Side = Anchor['side'];

export const isConnector = (e: El): e is ShapeEl => e.type === 'shape' && isLine(e.shape);
/** Groupe extérieur d'un objet. */
export const outer = (e: El): string | undefined => e.group?.[0];

const rotate = (p: Pt, c: Pt, deg: number): Pt => {
  const a = (deg * Math.PI) / 180, dx = p.x - c.x, dy = p.y - c.y;
  return { x: c.x + dx * Math.cos(a) - dy * Math.sin(a), y: c.y + dx * Math.sin(a) + dy * Math.cos(a) };
};
/** Boîte englobante, rotations comprises. */
export function bounds(els: El[]): Box {
  let x1 = Infinity, y1 = Infinity, x2 = -Infinity, y2 = -Infinity;
  for (const e of els) {
    const c = { x: e.x + e.w / 2, y: e.y + e.h / 2 };
    for (const [px, py] of [[e.x, e.y], [e.x + e.w, e.y], [e.x, e.y + e.h], [e.x + e.w, e.y + e.h]]) {
      const p = e.rot ? rotate({ x: px, y: py }, c, e.rot) : { x: px, y: py };
      x1 = Math.min(x1, p.x); y1 = Math.min(y1, p.y); x2 = Math.max(x2, p.x); y2 = Math.max(y2, p.y);
    }
  }
  return Number.isFinite(x1) ? { x: x1, y: y1, w: x2 - x1, h: y2 - y1 } : { x: 0, y: 0, w: 0, h: 0 };
}

// ---------- Groupes ----------
/** Sélection élargie aux groupes entiers. */
export function withGroups(els: El[], ids: string[]): string[] {
  const groups = new Set(els.filter((e) => ids.includes(e.id)).map(outer).filter(Boolean));
  return els.filter((e) => ids.includes(e.id) || (outer(e) && groups.has(outer(e)))).map((e) => e.id);
}
/** Le groupe entièrement et seul sélectionné, s'il y en a un. */
export function wholeGroup(els: El[], ids: string[]): string | undefined {
  const sel = els.filter((e) => ids.includes(e.id));
  const g = sel.length > 1 ? outer(sel[0]) : undefined;
  return g && sel.every((e) => outer(e) === g) && els.filter((e) => outer(e) === g).length === sel.length ? g : undefined;
}
/** Tableaux et espaces réservés (titre, contenu) ne se groupent pas, comme dans PowerPoint. */
export const groupable = (e: El) => e.type !== 'table' && !(e.type === 'text' && e.ph) && !(e.type === 'image' && e.ph);
/** Groupe des objets : ils deviennent voisins, à la hauteur du plus haut d'entre eux. */
export function group(s: Slide, ids: string[]): string | null {
  const sel = s.elements.filter((e) => ids.includes(e.id) && groupable(e));
  if (sel.length < 2) return null;
  const g = uid('g'), top = s.elements.indexOf(sel.at(-1)!);
  const after = s.elements.slice(top + 1), before = s.elements.slice(0, top + 1).filter((e) => !sel.includes(e));
  for (const e of sel) e.group = [g, ...(e.group ?? [])];
  s.elements = [...before, ...sel, ...after];
  return g;
}
export function ungroup(s: Slide, ids: string[]): string[] {
  const gone = new Set(s.elements.filter((e) => ids.includes(e.id)).map(outer).filter(Boolean) as string[]);
  const out: string[] = [];
  for (const e of s.elements) if (outer(e) && gone.has(outer(e)!)) {
    e.group = e.group!.slice(1);
    if (!e.group.length) delete e.group;
    out.push(e.id);
  }
  for (const g of gone) if (s.diagrams?.[g]) delete s.diagrams[g];
  if (s.diagrams && !Object.keys(s.diagrams).length) delete s.diagrams;
  return out;
}

export interface GroupNode { id: string; nodes: Node[]; els: El[] }
export type Node = El | GroupNode;
export const isGroup = (n: Node): n is GroupNode => 'nodes' in n;
/** Objets en arbre, dans l'ordre d'empilement, pour les formats de fichier. Un groupe d'un seul objet disparaît. */
export function tree(els: El[], depth = 0): Node[] {
  const out: Node[] = [], done = new Set<string>();
  for (const e of els) {
    const g = e.group?.[depth];
    if (!g) { out.push(e); continue; }
    if (done.has(g)) continue;
    done.add(g);
    const inside = els.filter((x) => x.group?.[depth] === g), nodes = tree(inside, depth + 1);
    if (inside.length > 1) out.push({ id: g, nodes, els: inside }); else out.push(...nodes);
  }
  return out;
}

/** Copies d'objets : nouveaux identifiants, groupes et connecteurs raccordés entre copies. */
export function copyEls(els: El[], diagrams?: Slide['diagrams']): { els: El[]; ids: Map<string, string>; diagrams?: Slide['diagrams'] } {
  const ids = new Map(els.map((e) => [e.id, uid()])), groups = new Map<string, string>();
  const gid = (g: string) => { if (!groups.has(g)) groups.set(g, uid('g')); return groups.get(g)!; };
  const copies = els.map((e) => {
    const c = structuredClone(e);
    c.id = ids.get(e.id)!;
    if (c.group) c.group = c.group.map(gid);
    if (c.type === 'shape') for (const k of ['from', 'to'] as const) {
      const a = c[k];
      if (!a) continue;
      if (ids.has(a.id)) a.id = ids.get(a.id)!; else delete c[k];
    }
    return c;
  });
  const d = Object.entries(diagrams ?? {}).filter(([g]) => groups.has(g)).map(([g, v]) => [groups.get(g)!, { ...v }]);
  return { els: copies, ids, diagrams: d.length ? Object.fromEntries(d) : undefined };
}

// ---------- Connecteurs ----------
/** Milieu d'un côté d'un objet, rotation comprise. */
export function anchorPt(e: El, side: Side): Pt {
  const c = { x: e.x + e.w / 2, y: e.y + e.h / 2 };
  const p = side === 0 ? { x: c.x, y: e.y } : side === 1 ? { x: e.x, y: c.y } : side === 2 ? { x: c.x, y: e.y + e.h } : { x: e.x + e.w, y: c.y };
  return e.rot ? rotate(p, c, e.rot) : p;
}
export function connectorEnds(e: ShapeEl): [Pt, Pt] {
  const p1 = { x: e.flipH ? e.x + e.w : e.x, y: e.flipV ? e.y + e.h : e.y }, p2 = { x: e.flipH ? e.x : e.x + e.w, y: e.flipV ? e.y : e.y + e.h };
  if (!e.rot) return [p1, p2];
  const c = { x: e.x + e.w / 2, y: e.y + e.h / 2 };
  return [rotate(p1, c, e.rot), rotate(p2, c, e.rot)];
}
/** Pose un connecteur entre deux points. */
export function setEnds(e: ShapeEl, a: Pt, b: Pt): void {
  e.x = Math.round(Math.min(a.x, b.x)); e.y = Math.round(Math.min(a.y, b.y));
  e.w = Math.round(Math.max(a.x, b.x)) - e.x; e.h = Math.round(Math.max(a.y, b.y)) - e.y;
  if (Math.round(b.x) < Math.round(a.x)) e.flipH = true; else delete e.flipH;
  if (Math.round(b.y) < Math.round(a.y)) e.flipV = true; else delete e.flipV;
  delete e.rot;
}
/** Replace les connecteurs accrochés ; une accroche dont l'objet a disparu est oubliée. */
export function reroute(s: Slide): void {
  let map: Map<string, El> | null = null;
  for (const e of s.elements) {
    if (e.type !== 'shape' || (!e.from && !e.to)) continue;
    map ??= new Map(s.elements.map((x) => [x.id, x]));
    const f = e.from && map.get(e.from.id), t = e.to && map.get(e.to.id);
    if (!f) delete e.from;
    if (!t) delete e.to;
    if (!f && !t) continue;
    const [p1, p2] = connectorEnds(e);
    setEnds(e, f ? anchorPt(f, e.from!.side) : p1, t ? anchorPt(t, e.to!.side) : p2);
    if (e.elbow && e.from) e.elbow = e.from.side === 1 || e.from.side === 3 ? 'h' : 'v';
  }
}
/** Côtés à relier pour aller au plus court d'un objet à l'autre. */
export function bestSides(a: El, b: El): [Side, Side] {
  const dx = b.x + b.w / 2 - (a.x + a.w / 2), dy = b.y + b.h / 2 - (a.y + a.h / 2);
  // Écart entre les bords plutôt qu'entre les centres : deux objets larges l'un sous l'autre se relient par le bas.
  const gx = Math.abs(dx) - (a.w + b.w) / 2, gy = Math.abs(dy) - (a.h + b.h) / 2;
  return gx >= gy ? (dx >= 0 ? [3, 1] : [1, 3]) : dy >= 0 ? [2, 0] : [0, 2];
}
/** Côté libre le plus proche d'un point, parmi les objets de la diapositive. */
export function nearestAnchor(s: Slide, p: Pt, reach: number, skip: (e: El) => boolean): Anchor | null {
  let best: Anchor | null = null, d = reach;
  for (const e of s.elements) {
    if (isConnector(e) || skip(e)) continue;
    for (const side of [0, 1, 2, 3] as Side[]) {
      const q = anchorPt(e, side), k = Math.hypot(q.x - p.x, q.y - p.y);
      if (k < d) { d = k; best = { id: e.id, side }; }
    }
  }
  return best;
}
/** Accroche, à la lecture d'un fichier, l'extrémité d'un connecteur au côté le plus proche de l'objet qu'il touche. */
export function attach(e: ShapeEl, key: 'from' | 'to', o: El | undefined): void {
  if (!o || isConnector(o)) return;
  const p = connectorEnds(e)[key === 'from' ? 0 : 1];
  const near = ([0, 1, 2, 3] as Side[]).map((side) => { const q = anchorPt(o, side); return { side, d: Math.hypot(q.x - p.x, q.y - p.y) }; }).sort((a, b) => a.d - b.d)[0];
  if (near.d < 12) e[key] = { id: o.id, side: near.side };
}
