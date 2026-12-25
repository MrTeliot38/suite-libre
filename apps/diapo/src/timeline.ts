// Déroulé des animations d'une diapositive : entrées, sorties et trajectoires dans un seul ordre,
// et mise en mouvement des objets (diaporama, aperçu, vidéo).
// SPDX-License-Identifier: MPL-2.0
import { bounds, outer } from './groups';
import { SIZES, type Anim, type Cue, type El, type Motion, type Slide, type SlideSize } from './model';

export type CueKind = 'anim' | 'exit' | 'motion';
export const CUES: CueKind[] = ['anim', 'exit', 'motion'];
export interface Item { e: El; kind: CueKind; cue: Cue }
export interface Group { items: Item[] }

/** Toutes les animations de la diapositive, dans l'ordre où elles se jouent. */
export function timeline(s: Slide): Item[] {
  const out: Item[] = [];
  for (const e of s.elements) for (const kind of CUES) { const cue = e[kind]; if (cue) out.push({ e, kind, cue }); }
  return out.sort((a, b) => a.cue.order - b.cue.order);
}
/** Animations regroupées par clic. */
export function animGroups(s: Slide): Group[] {
  const groups: Group[] = [];
  for (const it of timeline(s)) {
    if (!groups.length || (it.cue.trigger ?? 'click') === 'click') groups.push({ items: [] });
    groups.at(-1)!.items.push(it);
  }
  return groups;
}
export const durOf = (c: Cue) => c.dur ?? 500;
/** Départ de chaque animation d'un groupe (ms) : « avec » part avec la précédente, « après » à sa fin. */
export function starts(items: { cue: Cue }[]): number[] {
  const out: number[] = [];
  items.forEach((it, i) => {
    const p = i ? out[i - 1] : 0;
    out.push(!i ? 0 : it.cue.trigger === 'after' ? p + durOf(items[i - 1].cue) : p);
  });
  return out;
}
/** Un objet est caché au départ s'il entre avant de sortir. */
export const hiddenFirst = (e: El) => !!e.anim && !(e.exit && e.exit.order < e.anim.order);
/** Un objet est caché à la fin si sa dernière animation est une sortie. */
export const hiddenLast = (e: El) => !!e.exit && !(e.anim && e.anim.order > e.exit.order);
/** Remet les numéros d'ordre à la suite : 1, 2, 3… */
export function renumber(s: Slide): void { timeline(s).forEach((it, i) => { it.cue.order = i + 1; }); }

// ---------- Trajectoires ----------
type P = [number, number];
interface Seg { p: P[] }
function segments(path: string): Seg[] {
  const tok = path.match(/[MLCZE]|-?\d*\.?\d+(?:e-?\d+)?/gi) ?? [];
  const out: Seg[] = [];
  let i = 0, cmd = '', cur: P = [0, 0], start: P = [0, 0];
  const isNum = () => i < tok.length && !/^[a-z]$/i.test(tok[i]);
  while (i < tok.length) {
    let rel = false;
    if (!isNum()) { cmd = tok[i++]; if (/[ze]/i.test(cmd)) { if (/z/i.test(cmd) && (cur[0] !== start[0] || cur[1] !== start[1])) { out.push({ p: [cur, start] }); cur = start; } continue; } }
    rel = cmd === cmd.toLowerCase();
    const pt = (): P => { const a = parseFloat(tok[i++]) || 0, b = parseFloat(tok[i++]) || 0; return rel ? [cur[0] + a, cur[1] + b] : [a, b]; };
    const up = cmd.toUpperCase();
    if (!isNum()) continue;
    if (up === 'M') { cur = start = pt(); cmd = rel ? 'l' : 'L'; }
    else if (up === 'L') { const q = pt(); out.push({ p: [cur, q] }); cur = q; }
    else if (up === 'C') { const a = pt(), b = pt(), c = pt(); out.push({ p: [cur, a, b, c] }); cur = c; }
    else i++;
  }
  return out;
}
const at = ({ p }: Seg, t: number): P => {
  const u = 1 - t;
  return p.length === 2 ? [p[0][0] * u + p[1][0] * t, p[0][1] * u + p[1][1] * t]
    : [0, 1].map((k) => u * u * u * p[0][k] + 3 * u * u * t * p[1][k] + 3 * u * t * t * p[2][k] + t * t * t * p[3][k]) as P;
};
/** Points régulièrement espacés d'une trajectoire, en pixels de la diapositive. */
export function samplePath(path: string, size: SlideSize, n = 40): P[] {
  const { w, h } = SIZES[size], fine: P[] = [], len: number[] = [0];
  for (const s of segments(path)) for (let k = fine.length ? 1 : 0; k <= 24; k++) { const [x, y] = at(s, k / 24); fine.push([x * w, y * h]); }
  if (!fine.length) return [[0, 0]];
  for (let i = 1; i < fine.length; i++) len.push(len[i - 1] + Math.hypot(fine[i][0] - fine[i - 1][0], fine[i][1] - fine[i - 1][1]));
  const total = len.at(-1)!;
  if (!total) return [fine[0]];
  const out: P[] = [];
  let j = 0;
  for (let k = 0; k <= n; k++) {
    const d = (total * k) / n;
    while (j < len.length - 2 && len[j + 1] < d) j++;
    const t = len[j + 1] > len[j] ? (d - len[j]) / (len[j + 1] - len[j]) : 0;
    out.push([fine[j][0] + (fine[j + 1][0] - fine[j][0]) * t, fine[j][1] + (fine[j + 1][1] - fine[j][1]) * t]);
  }
  return out;
}
/** Position le long d'une trajectoire (t de 0 à 1). */
export function pathAt(path: string, size: SlideSize, t: number): P {
  const pts = samplePath(path, size), k = Math.max(0, Math.min(1, t)) * (pts.length - 1), i = Math.min(pts.length - 1, Math.floor(k)), b = pts[Math.min(pts.length - 1, i + 1)];
  return [pts[i][0] + (b[0] - pts[i][0]) * (k - i), pts[i][1] + (b[1] - pts[i][1]) * (k - i)];
}
/** Déplace l'arrivée d'une trajectoire : tout le chemin tourne et s'étire avec elle. */
export function reshape(path: string, size: SlideSize, to: P): string {
  const { w, h } = SIZES[size], end = samplePath(path, size).at(-1)!, d2 = end[0] ** 2 + end[1] ** 2;
  if (d2 < 4) return `M 0 0 L ${num(to[0] / w)} ${num(to[1] / h)}`;
  const a = (to[0] * end[0] + to[1] * end[1]) / d2, b = (to[1] * end[0] - to[0] * end[1]) / d2;
  const map = ([x, y]: P): P => { const px = x * w, py = y * h; return [(px * a - py * b) / w, (px * b + py * a) / h]; };
  const segs = segments(path);
  if (!segs.length) return path;
  const f = (p: P) => map(p).map(num).join(' ');
  return `M ${f(segs[0].p[0])} ${segs.map((s) => (s.p.length === 2 ? `L ${f(s.p[1])}` : `C ${f(s.p[1])} ${f(s.p[2])} ${f(s.p[3])}`)).join(' ')}`;
}
const num = (v: number) => String(Math.round(v * 1e5) / 1e5);
/** Une trajectoire fermée revient à son point de départ. */
export const isLoop = (path: string, size: SlideSize) => { const e = samplePath(path, size).at(-1)!; return Math.hypot(e[0], e[1]) < 2; };

const C = 0.55228;
/** Trajectoires proposées (le cercle tient compte des proportions de la diapositive). */
export function presetPath(kind: 'right' | 'left' | 'up' | 'down' | 'arc' | 'circle', size: SlideSize): string {
  const k = SIZES[size].w / SIZES[size].h;
  switch (kind) {
    case 'right': return 'M 0 0 L 0.25 0';
    case 'left': return 'M 0 0 L -0.25 0';
    case 'up': return 'M 0 0 L 0 -0.25';
    case 'down': return 'M 0 0 L 0 0.25';
    case 'arc': return 'M 0 0 C 0.05 -0.2 0.2 -0.2 0.25 0';
    case 'circle': {
      const rx = 0.09, ry = rx * k, cx = rx * C, cy = ry * C;
      return ['M 0 0', `C ${cx} 0 ${rx} ${ry - cy} ${rx} ${ry}`, `C ${rx} ${ry + cy} ${cx} ${2 * ry} 0 ${2 * ry}`, `C ${-cx} ${2 * ry} ${-rx} ${ry + cy} ${-rx} ${ry}`, `C ${-rx} ${ry - cy} ${-cx} 0 0 0`]
        .map((s) => s.replace(/-?\d+\.\d+/g, (m) => num(Number(m)))).join(' ');
    }
  }
}

// ---------- Mouvement ----------
export interface Pose { hidden: boolean; dx: number; dy: number; scale: number; alpha: number; /** Part visible, du bas vers le haut. */ reveal: number }
export const REST: Pose = { hidden: false, dx: 0, dy: 0, scale: 1, alpha: 1, reveal: 1 };
const easeOut = (t: number) => 1 - (1 - t) ** 2;
const easeInOut = (t: number) => (t < 0.5 ? 2 * t * t : 1 - (-2 * t + 2) ** 2 / 2);
/** Aspect d'un objet pendant son entrée (t de 0 à 1). */
function entering(a: Anim, t: number, size: SlideSize): Partial<Pose> {
  if (t >= 1) return {};
  const k = easeOut(Math.max(0, t)), { w, h } = SIZES[size];
  switch (a.effect) {
    case 'fade': return { alpha: k };
    case 'flyBottom': return { dy: h * (1 - k), alpha: k };
    case 'flyTop': return { dy: -h * (1 - k), alpha: k };
    case 'flyLeft': return { dx: -w * (1 - k), alpha: k };
    case 'flyRight': return { dx: w * (1 - k), alpha: k };
    case 'zoom': return { scale: 0.2 + 0.8 * k, alpha: k };
    case 'wipe': return { reveal: k };
    default: return {};
  }
}
/** Aspect d'un objet à un instant du déroulé ; `when` donne le départ de chaque animation (ms), ou rien si elle n'a pas eu lieu. */
export function poseAt(e: El, now: number, size: SlideSize, when: (kind: CueKind) => number | undefined): Pose {
  const pose: Pose = { ...REST, hidden: hiddenFirst(e) };
  const its = CUES.filter((k) => e[k]).map((k) => ({ k, at: when(k), c: e[k]! })).filter((x) => x.at !== undefined && now >= x.at!).sort((a, b) => a.c.order - b.c.order);
  for (const { k, at: t0, c } of its) {
    const t = Math.min(1, (now - t0!) / Math.max(1, k !== 'motion' && (c as Anim).effect === 'appear' ? 1 : durOf(c)));
    if (k === 'anim') Object.assign(pose, { ...REST, dx: pose.dx, dy: pose.dy }, add(pose, entering(c as Anim, t, size)));
    else if (k === 'exit') { if (t >= 1) pose.hidden = true; else Object.assign(pose, add(pose, entering(c as Anim, 1 - t, size))); }
    else { const [x, y] = pathAt((c as Motion).path, size, easeInOut(t)); pose.dx += x; pose.dy += y; }
  }
  return pose;
}
const add = (p: Pose, q: Partial<Pose>): Partial<Pose> => ({ ...q, dx: p.dx + (q.dx ?? 0), dy: p.dy + (q.dy ?? 0) });

/** Centre d'un zoom : celui du groupe pour ses membres, dans le repère de l'objet. */
function origin(e: El, s: Slide): string {
  const g = outer(e);
  if (!g) return '';
  const b = bounds(s.elements.filter((x) => outer(x) === g));
  return `${b.x + b.w / 2 - e.x}px ${b.y + b.h / 2 - e.y}px`;
}
/** Joue une animation sur un objet affiché ; à la fin, il reste dans son dernier état. */
export function animate(n: HTMLElement, it: Item, s: Slide, size: SlideSize): Animation {
  const dur = durOf(it.cue);
  if (it.kind === 'motion') {
    const pts = samplePath((it.cue as Motion).path, size), end = pts.at(-1)!, from = n.style.translate || '0px 0px';
    const [ox, oy] = from.split(' ').map((v) => parseFloat(v) || 0);
    n.style.translate = `${ox + end[0]}px ${oy + end[1]}px`;
    return n.animate(pts.map(([x, y]) => ({ translate: `${ox + x}px ${oy + y}px` })), { duration: dur, easing: 'ease-in-out', fill: 'backwards' });
  }
  const a = it.cue as Anim, out = it.kind === 'exit', { w, h } = SIZES[size];
  n.classList.remove('anim-hidden');
  const base = n.style.transform || '';
  const fly = (x: number, y: number) => [{ transform: `translate(${x}px, ${y}px) ${base}`, opacity: 0 }, { transform: base || 'none', opacity: 1 }];
  let frames: Keyframe[];
  switch (a.effect) {
    case 'fade': frames = [{ opacity: 0 }, { opacity: 1 }]; break;
    case 'flyBottom': frames = fly(0, h); break;
    case 'flyTop': frames = fly(0, -h); break;
    case 'flyLeft': frames = fly(-w, 0); break;
    case 'flyRight': frames = fly(w, 0); break;
    case 'zoom': { const o = origin(e(it), s); frames = [{ scale: '.2', opacity: 0, ...(o ? { transformOrigin: o } : {}) }, { scale: '1', opacity: 1, ...(o ? { transformOrigin: o } : {}) }]; break; }
    case 'wipe': frames = [{ clipPath: 'inset(100% 0 0 0)' }, { clipPath: 'inset(0 0 0 0)' }]; break;
    default: frames = [{ opacity: 1 }, { opacity: 1 }];
  }
  const an = n.animate(frames, { duration: a.effect === 'appear' ? 1 : dur, easing: out ? 'ease-in' : 'ease-out', fill: 'backwards', direction: out ? 'reverse' : 'normal' });
  if (out) an.addEventListener('finish', () => n.classList.add('anim-hidden'));
  return an;
}
const e = (it: Item) => it.e;
