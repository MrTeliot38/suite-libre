// Diagrammes : un plan en quelques lignes devient des formes et des connecteurs groupés
// (organigramme, processus, étapes, cycle, pyramide, blocs). Ce sont de vraies formes : tout programme les affiche.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { bestSides, reroute, type Box, type Side } from './groups';
import { uid, type DiagramData, type DiagramKind, type El, type ShapeEl, type ShapeKind, type Slide } from './model';
import type { Theme } from './design';
import { parasToHtml } from './richtext';

export const DIAGRAMS: { kind: DiagramKind; label: string; hint: string; sample: string }[] = [
  { kind: 'org', label: $L('Organigramme'), hint: $L('Une ligne par personne ou service. Décalez une ligne (Tab) pour la placer sous la précédente.'), sample: $L('Secrétariat\n\tTrésorerie\n\t\tAdhésions\n\t\tComptes\n\tFormation\n\tCommunication\n\t\tJournal\n\t\tSite') },
  { kind: 'process', label: $L('Processus'), hint: $L('Une ligne par étape. Décalez une ligne (Tab) pour ajouter un détail.'), sample: $L('Préparer\n\tRéunir les demandes\nNégocier\nConsulter\n\tVote des adhérents\nSigner') },
  { kind: 'steps', label: $L('Étapes en chevrons'), hint: $L('Une ligne par étape. Décalez une ligne (Tab) pour ajouter un détail.'), sample: $L('Janvier\n\tEnquête\nFévrier\n\tRédaction\nMars\n\tDiffusion') },
  { kind: 'cycle', label: $L('Cycle'), hint: $L('Une ligne par étape du cycle, de 3 à 8.'), sample: $L('Observer\nDécider\nAgir\nÉvaluer') },
  { kind: 'pyramid', label: $L('Pyramide'), hint: $L('Une ligne par niveau, du sommet vers la base.'), sample: $L('Objectif\nMoyens\nÉquipe\nAdhérents') },
  { kind: 'blocks', label: $L('Blocs'), hint: $L('Une ligne par bloc. Décalez une ligne (Tab) pour ajouter un détail.'), sample: $L('Salaires\n\tGrille revue\nHoraires\n\tPlanning affiché\nSanté\n\tMutuelle\nFormation\n\tDroit au congé') },
];

export interface DNode { text: string; kids: DNode[] }
/** Plan → arbre. Un niveau = une tabulation ou deux espaces ; un saut de niveau est ramené au suivant. */
export function outline(text: string): DNode[] {
  const root: DNode = { text: '', kids: [] }, stack = [root];
  for (const raw of text.split('\n')) {
    if (!raw.trim()) continue;
    const m = /^(\t| {2})*/.exec(raw)![0].replace(/ {2}/g, '\t').length, lvl = Math.min(m, stack.length - 1);
    const n: DNode = { text: raw.trim().replace(/^[-•]\s+/, ''), kids: [] };
    stack.length = lvl + 1;
    stack[lvl].kids.push(n);
    stack.push(n);
  }
  return root.kids;
}
const flat = (ns: DNode[]): string[] => ns.flatMap((n) => [n.text, ...flat(n.kids)]);

/** Taille de texte (points) qui tient dans un cadre. */
function fit(lines: string[], w: number, h: number, max = 20): number {
  for (let s = max; s > 8; s--) {
    const px = (s * 96) / 72, per = Math.max(1, Math.floor((w - 20) / (px * 0.56)));
    const word = Math.max(...lines.flatMap((l) => l.split(/\s+/)).map((v) => v.length), 1);
    if (word <= per && lines.reduce((n, l) => n + Math.max(1, Math.ceil(l.length / per)), 0) * px * 1.25 <= h - 10) return s;
  }
  return 8;
}
/** La même taille pour toutes les cases, chacune ayant son propre texte. */
const fitAll = (cells: string[], w: number, h: number, max = 20): number => Math.min(...cells.map((c) => fit([c], w, h, max)));
const lum = (c: string) => { const [r, g, b] = [1, 3, 5].map((i) => parseInt(c.slice(i, i + 2), 16)); return 0.299 * r + 0.587 * g + 0.114 * b; };

/** Construit les objets d'un diagramme dans un cadre. */
export function buildDiagram(d: DiagramData, b: Box, t: Theme): El[] {
  const tree = outline(d.text), out: El[] = [], ink = lum(t.accents[0]) > 165 ? '#1F1F1F' : '#FFFFFF';
  // Un plan à une seule tête (celui d'un organigramme, par exemple) : hors organigramme, chaque ligne est une étape.
  const nodes = d.kind !== 'org' && tree.length === 1 && tree[0].kids.length ? flat(tree).map((text): DNode => ({ text, kids: [] })) : tree;
  if (!nodes.length) return out;
  const shape = (kind: ShapeKind, x: number, y: number, w: number, h: number, title: string, subs: string[], size: number, more: Partial<ShapeEl> = {}): ShapeEl => {
    const e: ShapeEl = { id: uid(), type: 'shape', shape: kind, x: Math.round(x), y: Math.round(y), w: Math.round(w), h: Math.round(h), line: null, size, color: ink, align: 'center', valign: 'middle', autofit: true, name: title.slice(0, 40),
      html: parasToHtml([{ level: 0, list: null, runs: [{ text: title, b: subs.length > 0 || undefined }] }, ...subs.map((s) => ({ level: 0, list: null, runs: [{ text: s, size: Math.max(8, Math.round(size * 0.8)) }] }))]), ...more };
    out.push(e);
    return e;
  };
  const link = (a: ShapeEl, c: ShapeEl, sides: [Side, Side], more: Partial<ShapeEl> = {}) =>
    out.push({ id: uid(), type: 'shape', shape: 'line', x: 0, y: 0, w: 0, h: 0, html: '', line: { color: '#7F7F7F', width: 2 }, from: { id: a.id, side: sides[0] }, to: { id: c.id, side: sides[1] }, name: $L('Connecteur'), ...more });

  if (d.kind === 'org') {
    // Beaucoup de monde : les derniers niveaux s'empilent en colonne sous leur responsable.
    const leaves = (n: DNode): number => (n.kids.length ? n.kids.reduce((s, k) => s + leaves(k), 0) : 1);
    const total = nodes.reduce((s, n) => s + leaves(n), 0), pile = total > 6;
    const piled = (n: DNode) => pile && n.kids.length > 1 && n.kids.every((k) => !k.kids.length);
    const span = (n: DNode): number => (n.kids.length && !piled(n) ? n.kids.reduce((s, k) => s + span(k), 0) : 1);
    const depth = (n: DNode): number => 1 + (n.kids.length ? (piled(n) ? n.kids.length * 0.72 : Math.max(...n.kids.map(depth))) : 0);
    const cols = nodes.reduce((s, n) => s + span(n), 0), rows = Math.max(...nodes.map(depth));
    const cw = b.w / cols, bw = Math.min(cw * 0.9, 240), rh = b.h / rows, bh = Math.min(rh * 0.62, 90), size = fitAll(flat(nodes), bw, bh);
    const step = Math.min(rh, bh * 1.75);
    const place = (n: DNode, x: number, y: number, up?: ShapeEl) => {
      const w = span(n) * cw, e = shape('roundRect', x + w / 2 - bw / 2, y, bw, bh, n.text, [], size);
      if (up) link(up, e, [2, 0], { elbow: 'v' });
      if (piled(n)) {
        const ph = Math.min(step * 0.72, bh) - 6;
        n.kids.forEach((k, i) => {
          const c = shape('rect', x + w / 2 - bw * 0.45, y + step + i * (ph + 6), bw * 0.9, ph, k.text, [], Math.min(size, fitAll(n.kids.map((x) => x.text), bw * 0.9, ph)), { fill: null, line: { color: t.accents[0], width: 1.5 }, color: t.text });
          if (!i) link(e, c, [2, 0]);
        });
        return;
      }
      let cx = x;
      for (const k of n.kids) { place(k, cx, y + step, e); cx += span(k) * cw; }
    };
    let x = b.x;
    for (const n of nodes) { place(n, x, b.y); x += span(n) * cw; }
  } else if (d.kind === 'process') {
    const n = nodes.length, per = n > 5 ? Math.ceil(n / 2) : n, rows = Math.ceil(n / per), gap = Math.min(60, b.w / per / 4);
    const w = (b.w - gap * (per - 1)) / per, rh = b.h / rows, h = Math.min(rh * 0.7, w * 0.8, 200);
    const size = Math.min(...nodes.map((k) => fit([k.text, ...flat(k.kids)], w, h, 24)));
    let prev: ShapeEl | null = null;
    nodes.forEach((k, i) => {
      // Deuxième ligne en sens inverse : la suite se lit sans sauter d'un bord à l'autre.
      const row = Math.floor(i / per), col = row % 2 ? per - 1 - (i % per) : i % per;
      const e = shape('roundRect', b.x + col * (w + gap), b.y + row * rh + (rh - h) / 2, w, h, k.text, flat(k.kids), size);
      if (prev) link(prev, e, bestSides(prev, e), { shape: 'arrow', line: { color: '#7F7F7F', width: 3 } });
      prev = e;
    });
  } else if (d.kind === 'steps') {
    const n = nodes.length, subs = nodes.some((k) => k.kids.length), h = Math.min(b.h * (subs ? 0.45 : 0.8), 130), over = Math.min(h / 2, b.w / n / 2) - 8;
    const w = (b.w + over * (n - 1)) / n, y = subs ? b.y : b.y + (b.h - h) / 2, size = fitAll(nodes.map((k) => k.text), w - h, h, 24);
    nodes.forEach((k, i) => {
      const x = b.x + i * (w - over);
      shape(i ? 'chevron' : 'homePlate', x, y, w, h, k.text, [], size);
      if (k.kids.length) {
        const lines = flat(k.kids);
        shape('rect', x + (i ? h / 4 : 0), y + h + 10, w - over - 8, Math.min(b.h - h - 10, lines.length * 60 + 20), lines[0], [], Math.min(18, fit(lines, w - over - 8, b.h - h - 10, 18)), { fill: null, color: t.text, valign: 'top', align: 'left',
          html: parasToHtml(lines.map((s) => ({ level: 0, list: 'bullet' as const, runs: [{ text: s }] }))) });
      }
    });
  } else if (d.kind === 'cycle') {
    const n = nodes.length, cx = b.x + b.w / 2, cy = b.y + b.h / 2;
    const s = Math.min(b.h * 0.34, (Math.PI * b.h) / (n * 1.9), 180), w = Math.min(s * 1.35, b.w * 0.3), rx = Math.min((b.w - w) / 2, (b.h - s) * 0.85), ry = (b.h - s) / 2, size = Math.min(...nodes.map((k) => fit([k.text, ...flat(k.kids)], w * 0.72, s * 0.8)));
    const made = nodes.map((k, i) => { const a = (2 * Math.PI * i) / n - Math.PI / 2; return shape('ellipse', cx + rx * Math.cos(a) - w / 2, cy + ry * Math.sin(a) - s / 2, w, s, k.text, flat(k.kids), size); });
    if (n > 1) made.forEach((e, i) => { const k = made[(i + 1) % n]; if (n > 2 || !i) link(e, k, bestSides(e, k), { shape: 'arrow', line: { color: '#7F7F7F', width: 3 } }); });
  } else if (d.kind === 'pyramid') {
    const n = nodes.length, w = Math.min(b.w, b.h * 1.5), h = b.h / n, x0 = b.x + (b.w - w) / 2, size = fitAll(nodes.map((k) => k.text), (w / n) * Math.max(1, n / 2), h, 24);
    nodes.forEach((k, i) => {
      const top = (w * i) / n, bot = (w * (i + 1)) / n, gap = i ? 5 : 0, hh = h - gap, tw = top + ((bot - top) * gap) / h, m = (bot - tw) / 2;
      const f = (v: number) => Math.round(v * 100) / 100;
      const d0 = i ? `M${f(m)} 0L${f(bot - m)} 0L${f(bot)} ${f(hh)}L0 ${f(hh)}Z` : `M${f(bot / 2)} 0L${f(bot)} ${f(hh)}L0 ${f(hh)}Z`;
      // Le sommet est trop étroit pour son texte : il se place en bas, plus petit.
      shape(i ? 'trapezoid' : 'triangle', x0 + (w - bot) / 2, b.y + i * h + gap, bot, hh, k.text, flat(k.kids), i ? size : Math.min(size, fit([k.text], bot * 0.62, hh * 0.5, 24)), { free: { w: f(bot), h: f(hh), d: d0 }, ...(i ? {} : { valign: 'bottom' as const }) });
    });
  } else {
    const n = nodes.length, cols = n <= 3 ? n : n === 4 ? 2 : n <= 9 ? 3 : 4, rows = Math.ceil(n / cols), g = 18, w = (b.w - g * (cols - 1)) / cols, h = Math.min((b.h - g * (rows - 1)) / rows, 220);
    const size = Math.min(...nodes.map((k) => fit([k.text, ...flat(k.kids)], w, h, 24)));
    nodes.forEach((k, i) => {
      const row = Math.floor(i / cols), left = row === rows - 1 ? (b.w - ((n - row * cols) * (w + g) - g)) / 2 : 0;
      shape('roundRect', b.x + left + (i % cols) * (w + g), b.y + row * (h + g), w, h, k.text, flat(k.kids), size);
    });
  }
  // Les connecteurs passent sous les formes.
  const els = [...out.filter((e) => e.type === 'shape' && (e.from || e.to)), ...out.filter((e) => !(e.type === 'shape' && (e.from || e.to)))];
  reroute({ elements: els } as unknown as Slide);
  return els;
}
