// Objets insérables : notes de bas de page, formes, zones de dessin.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { Node, ResizableNodeView, mergeAttributes } from '@tiptap/core';
import type { Node as PMNode } from '@tiptap/pm/model';

declare module '@tiptap/core' {
  interface Commands<ReturnType> {
    footnote: { insertFootnote: (text: string, end?: boolean) => ReturnType };
    shape: { insertShape: (kind: ShapeKind) => ReturnType };
    ink: { insertInk: () => ReturnType };
  }
}

// ---------- Notes de bas de page ----------
let onFootnoteClick: (pos: number) => void = () => {};
export const setFootnoteHandler = (fn: (pos: number) => void) => { onFootnoteClick = fn; };

/** Appel de note : le texte de la note est porté par le nœud, il s'affiche en bas de la page. */
export const Footnote = Node.create({
  name: 'footnote',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: true,
  // `end` : note de fin, affichée après le texte et numérotée i, ii, iii…
  addAttributes: () => ({ text: { default: '', rendered: false }, end: { default: false, parseHTML: (el) => el.hasAttribute('data-end'), renderHTML: (a) => (a.end ? { 'data-end': '' } : {}) } }),
  parseHTML: () => [{ tag: 'sup[data-footnote]', getAttrs: (el) => ({ text: (el as HTMLElement).getAttribute('data-footnote') ?? '' }) }],
  renderHTML: ({ HTMLAttributes, node }) => ['sup', mergeAttributes(HTMLAttributes, { 'data-footnote': node.attrs.text, class: 'fn-ref' }), '*'],
  addCommands() {
    return { insertFootnote: (text, end = false) => ({ commands }) => commands.insertContent({ type: this.name, attrs: { text, end } }) };
  },
  addNodeView() {
    return ({ getPos, node }) => {
      const dom = document.createElement('sup');
      dom.className = 'fn-ref';
      dom.textContent = '•';
      dom.title = node.attrs.end ? $L('Note de fin (cliquez pour modifier)') : $L('Note de bas de page (cliquez pour modifier)');
      dom.addEventListener('click', () => { const p = getPos(); if (typeof p === 'number') onFootnoteClick(p); });
      return { dom, ignoreMutation: () => true };
    };
  },
});

// ---------- Formes ----------
export type ShapeKind = 'rect' | 'rounded' | 'ellipse' | 'triangle' | 'diamond' | 'arrow' | 'star' | 'line' | 'callout';
export const SHAPES: { kind: ShapeKind; label: string }[] = [
  { kind: 'rect', label: 'Rectangle' }, { kind: 'rounded', label: $L('Rectangle arrondi') }, { kind: 'ellipse', label: 'Ellipse' },
  { kind: 'triangle', label: 'Triangle' }, { kind: 'diamond', label: $L('Losange') }, { kind: 'arrow', label: $L('Flèche') },
  { kind: 'star', label: $L('Étoile') }, { kind: 'callout', label: $L('Bulle') }, { kind: 'line', label: $L('Trait') },
];

export interface ShapeAttrs { kind: ShapeKind; width: number; height: number; fill: string; stroke: string; strokeWidth: number; text: string; textColor: string }

/** Dessin SVG d'une forme (utilisé à l'écran et pour l'export en image). */
export function shapeSvg(a: ShapeAttrs): string {
  const { width: w, height: h, strokeWidth: sw } = a;
  const i = sw / 2 + 0.5;
  const fill = a.kind === 'line' ? 'none' : a.fill;
  let d = '';
  switch (a.kind) {
    case 'rect': d = `<rect x="${i}" y="${i}" width="${w - 2 * i}" height="${h - 2 * i}"/>`; break;
    case 'rounded': d = `<rect x="${i}" y="${i}" width="${w - 2 * i}" height="${h - 2 * i}" rx="${Math.min(w, h) * 0.18}"/>`; break;
    case 'ellipse': d = `<ellipse cx="${w / 2}" cy="${h / 2}" rx="${w / 2 - i}" ry="${h / 2 - i}"/>`; break;
    case 'triangle': d = `<polygon points="${w / 2},${i} ${w - i},${h - i} ${i},${h - i}"/>`; break;
    case 'diamond': d = `<polygon points="${w / 2},${i} ${w - i},${h / 2} ${w / 2},${h - i} ${i},${h / 2}"/>`; break;
    case 'arrow': d = `<polygon points="${i},${h * 0.3} ${w * 0.62},${h * 0.3} ${w * 0.62},${i} ${w - i},${h / 2} ${w * 0.62},${h - i} ${w * 0.62},${h * 0.7} ${i},${h * 0.7}"/>`; break;
    case 'star': {
      const pts: string[] = [];
      for (let k = 0; k < 10; k++) {
        const ang = -Math.PI / 2 + (k * Math.PI) / 5, r = k % 2 ? 0.4 : 1;
        pts.push(`${w / 2 + Math.cos(ang) * (w / 2 - i) * r},${h / 2 + 0.05 * h + Math.sin(ang) * (h / 2 - i) * r}`);
      }
      d = `<polygon points="${pts.join(' ')}"/>`;
      break;
    }
    case 'callout': d = `<path d="M${i + 8},${i} H${w - i - 8} Q${w - i},${i} ${w - i},${i + 8} V${h * 0.72 - 8} Q${w - i},${h * 0.72} ${w - i - 8},${h * 0.72} H${w * 0.4} L${w * 0.22},${h - i} L${w * 0.26},${h * 0.72} H${i + 8} Q${i},${h * 0.72} ${i},${h * 0.72 - 8} V${i + 8} Q${i},${i} ${i + 8},${i} Z"/>`; break;
    case 'line': d = `<line x1="${i}" y1="${h / 2}" x2="${w - i}" y2="${h / 2}" stroke-linecap="round"/>`; break;
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><g fill="${fill}" stroke="${a.stroke}" stroke-width="${sw}" stroke-linejoin="round">${d}</g></svg>`;
}

export const Shape = Node.create({
  name: 'shape',
  group: 'inline',
  inline: true,
  atom: true,
  draggable: true,
  addAttributes: () => ({
    kind: { default: 'rect' }, width: { default: 160 }, height: { default: 100 },
    fill: { default: '#4361EE' }, stroke: { default: '#2f45b5' }, strokeWidth: { default: 2 },
    text: { default: '' }, textColor: { default: '#ffffff' },
  }),
  parseHTML: () => [{ tag: 'span[data-shape]', getAttrs: (el) => JSON.parse((el as HTMLElement).getAttribute('data-shape') || '{}') }],
  renderHTML: ({ node }) => ['span', { 'data-shape': JSON.stringify(node.attrs), class: 'shape' }],
  addCommands() {
    return {
      insertShape: (kind) => ({ commands }) => commands.insertContent({ type: this.name, attrs: kind === 'line'
        ? { kind, width: 200, height: 20, fill: 'none', strokeWidth: 3, stroke: '#333333' } : { kind } }),
    };
  },
  addNodeView() {
    return ({ node, getPos, editor }) => {
      const el = document.createElement('span');
      el.className = 'shape';
      const paint = (n: PMNode) => {
        const a = n.attrs as ShapeAttrs;
        el.innerHTML = shapeSvg(a);
        if (a.text) {
          const t = document.createElement('span');
          t.className = 'shape-text';
          t.textContent = a.text;
          t.style.color = a.textColor;
          el.append(t);
        }
        el.style.width = `${a.width}px`;
        el.style.height = `${a.height}px`;
      };
      paint(node);
      const view = new ResizableNodeView({
        element: el, node, editor, getPos,
        onResize: (w, h) => { el.style.width = `${w}px`; el.style.height = `${h}px`; },
        onCommit: (w, h) => {
          const p = getPos();
          if (typeof p === 'number') editor.view.dispatch(editor.state.tr.setNodeMarkup(p, undefined, { ...editor.state.doc.nodeAt(p)!.attrs, width: Math.round(w), height: Math.round(h) }));
        },
        onUpdate: (n) => { if (n.type.name !== 'shape') return false; paint(n); return true; },
        options: { min: { width: 16, height: 8 }, preserveAspectRatio: false },
      });
      return view;
    };
  },
});

// ---------- Zone de dessin (encre) ----------
export interface InkStroke { c: string; w: number; o: number; p: number[] }
/** Dernière utilisation du stylet (rejet de la paume). */
let lastPen = 0;
export const drawState = { active: false, color: '#1a1a1a', width: 2.5, tool: 'pen' as 'pen' | 'highlighter' | 'eraser' };

function strokePath(p: number[]): string {
  if (p.length < 4) return '';
  if (p.length === 2 || p.length === 4) return `M${p[0]},${p[1]} L${p[p.length - 2] + 0.1},${p[p.length - 1]}`;
  let d = `M${p[0]},${p[1]}`;
  for (let k = 2; k < p.length - 2; k += 2) {
    const mx = (p[k] + p[k + 2]) / 2, my = (p[k + 1] + p[k + 3]) / 2;
    d += ` Q${p[k]},${p[k + 1]} ${mx},${my}`;
  }
  return `${d} L${p[p.length - 2]},${p[p.length - 1]}`;
}
export function inkSvg(strokes: InkStroke[], w: number, h: number): string {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}">` +
    strokes.map((s) => `<path d="${strokePath(s.p.length === 2 ? [...s.p, ...s.p] : s.p)}" fill="none" stroke="${s.c}" stroke-width="${s.w}" stroke-opacity="${s.o}" stroke-linecap="round" stroke-linejoin="round"/>`).join('') +
    '</svg>';
}

export const Ink = Node.create({
  name: 'ink',
  group: 'block',
  atom: true,
  addAttributes: () => ({ strokes: { default: '[]' }, height: { default: 220 } }),
  parseHTML: () => [{ tag: 'div[data-ink]', getAttrs: (el) => ({ strokes: (el as HTMLElement).getAttribute('data-ink'), height: Number((el as HTMLElement).dataset.height) || 220 }) }],
  renderHTML: ({ node }) => ['div', { 'data-ink': node.attrs.strokes, 'data-height': node.attrs.height, class: 'ink-box' }],
  addCommands() {
    return { insertInk: () => ({ commands }) => commands.insertContent({ type: this.name }) };
  },
  addNodeView() {
    return ({ node, getPos, editor }) => {
      let current = node;
      const dom = document.createElement('div');
      dom.className = 'ink-box';
      dom.contentEditable = 'false';
      const surface = document.createElement('div');
      surface.className = 'ink-surface';
      const handle = document.createElement('div');
      handle.className = 'ink-resize';
      handle.title = $L('Faites glisser pour changer la hauteur');
      dom.append(surface, handle);
      let strokes: InkStroke[] = JSON.parse(node.attrs.strokes || '[]');
      let live: InkStroke | null = null;
      const draw = () => {
        const w = dom.clientWidth || 600;
        surface.innerHTML = inkSvg(live ? [...strokes, live] : strokes, w, current.attrs.height);
        dom.style.height = `${current.attrs.height}px`;
      };
      const commit = (attrs: Record<string, unknown>) => {
        const p = getPos();
        if (typeof p === 'number') editor.view.dispatch(editor.state.tr.setNodeMarkup(p, undefined, { ...current.attrs, ...attrs }));
      };
      const pt = (e: PointerEvent) => { const r = surface.getBoundingClientRect(); const z = r.width / (surface.offsetWidth || r.width); return [Math.round((e.clientX - r.left) / z * 10) / 10, Math.round((e.clientY - r.top) / z * 10) / 10]; };
      const erase = (x: number, y: number) => {
        const before = strokes.length;
        strokes = strokes.filter((s) => { for (let k = 0; k < s.p.length; k += 2) if (Math.hypot(s.p[k] - x, s.p[k + 1] - y) < 10) return false; return true; });
        if (strokes.length !== before) draw();
      };
      // Safari (iPad) : sans cela, l'Apple Pencil fait défiler la page au lieu de dessiner.
      // `touch-action` ne distingue pas le doigt du stylet ; Touch.touchType, propre à Safari, si.
      surface.addEventListener('touchstart', (e) => {
        if ([...e.touches].some((t) => (t as Touch & { touchType?: string }).touchType === 'stylus') && editor.isEditable) e.preventDefault();
      }, { passive: false });
      surface.addEventListener('pointerdown', (e) => {
        if (e.pointerType === 'pen') lastPen = Date.now();
        // Paume posée sur l'écran pendant l'écriture au stylet : ignorée.
        else if (e.pointerType === 'touch' && (live || Date.now() - lastPen < 1500)) return;
        // Le stylet dessine toujours ; le doigt et la souris seulement en mode dessin.
        if (!(drawState.active || e.pointerType === 'pen') || !editor.isEditable) return;
        e.preventDefault();
        e.stopPropagation();
        surface.setPointerCapture(e.pointerId);
        const [x, y] = pt(e);
        if (drawState.tool === 'eraser') { erase(x, y); live = { c: '', w: 0, o: 0, p: [] }; return; }
        const hl = drawState.tool === 'highlighter';
        const pressure = e.pointerType === 'pen' && e.pressure > 0 ? 0.6 + e.pressure * 0.8 : 1;
        live = { c: hl ? '#FFE600' : drawState.color, w: (hl ? 14 : drawState.width) * pressure, o: hl ? 0.45 : 1, p: [x, y] };
        draw();
      });
      surface.addEventListener('pointermove', (e) => {
        if (!live) return;
        if (e.pointerType === 'pen') lastPen = Date.now();
        for (const ev of e.getCoalescedEvents?.() ?? [e]) {
          const [x, y] = pt(ev);
          if (drawState.tool === 'eraser') erase(x, y); else live.p.push(x, y);
        }
        if (drawState.tool !== 'eraser') draw();
      });
      const end = () => {
        if (!live) return;
        if (live.p.length) strokes.push(live);
        live = null;
        commit({ strokes: JSON.stringify(strokes) });
      };
      surface.addEventListener('pointerup', end);
      surface.addEventListener('pointercancel', end);
      handle.addEventListener('pointerdown', (e) => {
        e.preventDefault(); e.stopPropagation();
        handle.setPointerCapture(e.pointerId);
        const y0 = e.clientY, h0 = current.attrs.height as number;
        const move = (ev: PointerEvent) => { dom.style.height = `${Math.max(60, h0 + ev.clientY - y0)}px`; };
        const up = (ev: PointerEvent) => {
          handle.removeEventListener('pointermove', move);
          handle.removeEventListener('pointerup', up);
          commit({ height: Math.round(Math.max(60, h0 + ev.clientY - y0)) });
        };
        handle.addEventListener('pointermove', move);
        handle.addEventListener('pointerup', up);
      });
      const ro = new ResizeObserver(() => draw());
      ro.observe(dom);
      requestAnimationFrame(draw);
      return {
        dom,
        update: (n: PMNode) => {
          if (n.type.name !== 'ink') return false;
          current = n;
          strokes = JSON.parse(n.attrs.strokes || '[]');
          draw();
          return true;
        },
        stopEvent: (e: Event) => e.type.startsWith('pointer') && (drawState.active || (e as PointerEvent).pointerType === 'pen'),
        ignoreMutation: () => true,
        destroy: () => ro.disconnect(),
      };
    };
  },
});

/** Convertit un SVG en image PNG (pour l'export vers Word, OpenDocument, RTF). */
export function svgToPng(svg: string, w: number, h: number, scale = 2): Promise<string> {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement('canvas');
      c.width = Math.max(1, Math.round(w * scale));
      c.height = Math.max(1, Math.round(h * scale));
      const ctx = c.getContext('2d')!;
      ctx.drawImage(img, 0, 0, c.width, c.height);
      resolve(c.toDataURL('image/png'));
    };
    img.onerror = () => resolve('');
    img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
  });
}

/** Image PNG d'une forme, avec son texte éventuel. */
export async function shapeToPng(a: ShapeAttrs): Promise<string> {
  let svg = shapeSvg(a);
  if (a.text) {
    const esc = a.text.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[c]!);
    svg = svg.replace('</svg>', `<text x="${a.width / 2}" y="${a.height / 2}" text-anchor="middle" dominant-baseline="middle" font-family="Arial, Arimo, sans-serif" font-size="14" fill="${a.textColor}">${esc}</text></svg>`);
  }
  return svgToPng(svg, a.width, a.height);
}
export async function inkToPng(strokesJson: string, width: number, height: number): Promise<string> {
  return svgToPng(inkSvg(JSON.parse(strokesJson || '[]'), width, height), width, height);
}
