// Affichage d'une diapositive en HTML : le même rendu sert à l'édition, aux miniatures, au diaporama,
// à l'impression et à l'export en images.
// SPDX-License-Identifier: MPL-2.0
import { $L, locale } from '@suite/ui/i18n';
import { displayPicture, h, pictureStyle } from '@suite/ui';
import { PROMPTS, bgCss, fontStack, linkColor, masterEls, slideBg, themeOf, type Theme } from './design';
import { chartSummary, chartSvg } from './chart';
import { SIZES, emptyHtml, type ChartEl, type El, type Line, type MediaEl, type PicEl, type Presentation, type ShapeEl, type Slide, type TableEl, type TextEl } from './model';
import { freePath, isLine, linePath, shapePath, textInset } from './shapes';

export interface RenderOpts {
  /** Mode édition : les espaces réservés vides montrent leur invite. */
  edit?: boolean;
  /** Numéro de la diapositive (1, 2, 3…), pour le pied de page. */
  number?: number;
}

const PT = 96 / 72;
const SVG = 'http://www.w3.org/2000/svg';
const svg = (tag: string, attrs: Record<string, string | number>) => {
  const n = document.createElementNS(SVG, tag);
  for (const [k, v] of Object.entries(attrs)) n.setAttribute(k, String(v));
  return n;
};

export const isTitlePh = (e: El) => e.type === 'text' && (e.ph === 'title' || e.ph === 'ctrTitle');

/** Couleur et police par défaut d'un texte, d'après le thème et l'emplacement. */
export function textDefaults(e: TextEl | ShapeEl, slide: Slide, t: Theme): { color: string; font: string } {
  const onTitle = slide.layout === 'title' && !slide.bg;
  if (e.type === 'shape') return { color: '#FFFFFF', font: t.body };
  const title = isTitlePh(e);
  const own = e.ph ? t.master?.layouts[slide.layout]?.frames.find((f) => f.ph === e.ph) : undefined;
  const color = title ? (onTitle && t.titleOnTitle ? t.titleOnTitle : t.title) : (onTitle && t.textOnTitle ? t.textOnTitle : t.text);
  return { color: own?.color ?? color, font: own?.font ?? (title ? t.heading : t.body) };
}

export function renderSlide(slide: Slide, pres: Presentation, opts: RenderOpts = {}): HTMLElement {
  const t = themeOf(pres);
  const { w, h: hh } = SIZES[pres.size];
  const root = h('div', { class: 'slide', 'data-slide': slide.id, style: `width:${w}px;height:${hh}px;background:${bgCss(slideBg(slide, t))};--slide-link:${linkColor(t)}` });
  const isTitle = slide.layout === 'title';
  // Décor du thème, sous les objets.
  if (!slide.bg || slide.bg.type !== 'image') for (const d of t.decor) {
    if ((d.on === 'title' && !isTitle) || (d.on === 'content' && isTitle) || !d.opacity && d.opacity !== undefined) continue;
    const s = svg('svg', { class: 'decor', width: d.w * w, height: d.h * hh, style: `left:${d.x * w}px;top:${d.y * hh}px` });
    s.append(svg('path', { d: shapePath(d.shape, d.w * w, d.h * hh), fill: d.color, 'fill-opacity': d.opacity ?? 1 }));
    root.append(s);
  }
  for (const e of [...masterEls(slide, pres), ...(slide.under ?? [])]) {
    const n = renderEl(e, slide, t, {});
    n.removeAttribute('data-id');
    n.classList.add('under');
    root.append(n);
  }
  for (const e of slide.elements) root.append(renderEl(e, slide, t, opts));
  // Pied de page, numéro, date.
  const f = pres.footer;
  if (f && !(isTitle && f.notOnTitle)) {
    const style = `color:${t.text};opacity:.75;font-family:${fontStack(t.body).replace(/"/g, "'")};font-size:${12 * PT}px`;
    const y = hh - 50;
    if (f.date) root.append(h('div', { class: 'el foot', style: `${style};left:${w * 0.069}px;top:${y}px;width:${w * 0.225}px` },
      new Intl.DateTimeFormat(locale).format(new Date())));
    if (f.text) root.append(h('div', { class: 'el foot', style: `${style};left:${w * 0.33}px;top:${y}px;width:${w * 0.34}px;text-align:center` }, f.text));
    if (f.number && opts.number) root.append(h('div', { class: 'el foot', style: `${style};left:${w * 0.706}px;top:${y}px;width:${w * 0.225}px;text-align:right` }, String(opts.number)));
  }
  return root;
}

function box(e: El): HTMLElement {
  const tr = [e.rot ? `rotate(${e.rot}deg)` : '', e.type === 'shape' && (e.flipH || e.flipV) && !isLine(e.shape) ? '' : ''].filter(Boolean).join(' ');
  return h('div', { class: `el el-${e.type}`, 'data-id': e.id,
    style: `left:${e.x}px;top:${e.y}px;width:${Math.max(1, e.w)}px;height:${Math.max(1, e.h)}px${tr ? `;transform:${tr}` : ''}` });
}

export function renderEl(e: El, slide: Slide, t: Theme, opts: RenderOpts = {}): HTMLElement {
  const n = renderKind(e, slide, t, opts);
  if (e.link) n.classList.add('linked');
  return n;
}
function renderKind(e: El, slide: Slide, t: Theme, opts: RenderOpts): HTMLElement {
  switch (e.type) {
    case 'text': return renderText(e, slide, t, opts);
    case 'shape': return renderShape(e, slide, t);
    case 'image': return renderPic(e);
    case 'table': return renderTable(e, t);
    case 'media': return renderMedia(e);
    case 'chart': return renderChartEl(e, t);
  }
}

/** Zone de texte (titre, contenu, zone libre) : HTML mis en forme, aligné verticalement. */
function textBlock(e: TextEl | ShapeEl, slide: Slide, t: Theme, inset: [number, number, number, number] = [0, 0, 0, 0], prompt?: string): HTMLElement {
  const d = textDefaults(e, slide, t);
  const body = h('div', { class: 'txt' });
  body.innerHTML = prompt ?? e.html;
  const wrap = h('div', { class: `el-text${prompt ? ' prompt' : ''}${e.autofit ? ' fit' : ''}`, 'data-valign': e.valign ?? (e.type === 'shape' ? 'middle' : 'top'),
    style: [
      `font-family:${fontStack(e.font ?? d.font).replace(/"/g, "'")}`, `font-size:${(e.size ?? 18) * PT}px`, `color:${e.color ?? d.color}`,
      e.bold ? 'font-weight:700' : '', `text-align:${e.align ?? (e.type === 'shape' ? 'center' : 'left')}`,
      `left:${inset[0] * 100}%;top:${inset[1] * 100}%;right:${inset[2] * 100}%;bottom:${inset[3] * 100}%`,
    ].filter(Boolean).join(';') }, body);
  if (isTitlePh(e)) wrap.classList.add('is-title');
  return wrap;
}

function lineCss(l: Line | null | undefined): string {
  if (!l) return '';
  return `${l.width}px ${l.dash === 'dash' ? 'dashed' : l.dash === 'dot' ? 'dotted' : 'solid'} ${l.color}`;
}

function renderText(e: TextEl, slide: Slide, t: Theme, opts: RenderOpts): HTMLElement {
  const el = box(e);
  if (e.fill) el.style.background = e.fill;
  if (e.line) el.style.border = lineCss(e.line);
  const empty = emptyHtml(e.html);
  if (empty && e.ph) {
    el.classList.add('ph-empty');
    if (!opts.edit) return el;
    const p = PROMPTS[e.ph] ?? '';
    const listy = /<(ul|ol)>/.test(e.html);
    el.append(textBlock(e, slide, t, undefined, listy ? `<ul><li><p>${p}</p></li></ul>` : `<p>${p}</p>`));
    return el;
  }
  el.append(textBlock(e, slide, t));
  return el;
}

function renderShape(e: ShapeEl, slide: Slide, t: Theme): HTMLElement {
  const el = box(e);
  const w = Math.max(1, e.w), hh = Math.max(1, e.h);
  const fill = e.fill === undefined ? t.accents[0] : e.fill;
  const line = e.line === undefined ? (isLine(e.shape) ? { color: t.accents[0], width: 2 } : { color: shade(t.accents[0], -0.25), width: 1.5 }) : e.line;
  const s = svg('svg', { class: 'shape-svg', width: w, height: hh, viewBox: `0 0 ${w} ${hh}`, overflow: 'visible' });
  const flip = [e.flipH ? `translate(${w},0) scale(-1,1)` : '', e.flipV ? `translate(0,${hh}) scale(1,-1)` : ''].filter(Boolean).join(' ');
  const g = svg('g', flip ? { transform: flip } : {});
  if (e.shadow) s.style.filter = 'drop-shadow(3px 4px 4px rgba(0,0,0,.35))';
  if (isLine(e.shape)) {
    const lw = line?.width ?? 2, col = line?.color ?? '#000';
    const lx = e.w, ly = e.h, d = linePath(lx, ly, e.elbow);
    const ln = svg('path', { class: 'ln', d, stroke: col, fill: 'none', 'stroke-width': lw, 'stroke-linecap': 'round', 'stroke-linejoin': 'round' });
    if (line?.dash && line.dash !== 'solid') ln.setAttribute('stroke-dasharray', line.dash === 'dash' ? `${lw * 4} ${lw * 3}` : `${lw} ${lw * 2}`);
    g.append(ln);
    // Zone cliquable plus large que le trait.
    g.append(svg('path', { class: 'hit', d, stroke: 'transparent', fill: 'none', 'stroke-width': Math.max(14, lw + 10) }));
    const head = (x: number, y: number, ang: number) => {
      const L = Math.max(8, lw * 4), a = Math.PI / 7;
      g.append(svg('path', { d: `M${x},${y}L${x - L * Math.cos(ang - a)},${y - L * Math.sin(ang - a)}L${x - L * Math.cos(ang + a)},${y - L * Math.sin(ang + a)}Z`, fill: col }));
    };
    const ang = e.elbow === 'h' ? 0 : e.elbow === 'v' ? Math.PI / 2 : Math.atan2(ly, lx);
    if (e.shape === 'arrow' || e.shape === 'doubleArrow') head(lx, ly, ang);
    if (e.shape === 'doubleArrow') head(0, 0, ang + Math.PI);
    // Une ligne horizontale ou verticale garde une zone cliquable.
    el.classList.add('is-line');
  } else {
    const p = svg('path', { d: e.free ? freePath(e.free, w, hh) : shapePath(e.shape, w, hh), fill: fill ?? 'none', stroke: line ? line.color : 'none', 'stroke-width': line?.width ?? 0 });
    if (line?.dash && line.dash !== 'solid') p.setAttribute('stroke-dasharray', line.dash === 'dash' ? `${line.width * 4} ${line.width * 3}` : `${line.width} ${line.width * 2}`);
    g.append(p);
  }
  s.append(g);
  el.append(s);
  if (!isLine(e.shape)) el.append(textBlock(e, slide, t, e.free ? [0, 0, 0, 0] : textInset(e.shape)));
  return el;
}

function renderPic(e: PicEl): HTMLElement {
  const el = box(e);
  const img = h('img', { src: e.src, alt: e.alt ?? '', draggable: 'false' }) as HTMLImageElement;
  if (e.fx) {
    Object.assign(img.style, pictureStyle(e.fx, e.w, e.h));
    void displayPicture(e.src, e.fx).then((r) => { img.src = r.url; }).catch(() => {});
  }
  el.append(img);
  return el;
}

/** Vidéo ou son : son image d'aperçu ; le lecteur est posé par le diaporama (mountPlayer). */
function renderMedia(e: MediaEl): HTMLElement {
  const el = box(e);
  el.classList.add(`av-${e.kind}`);
  el.append(h('img', { src: e.poster, alt: e.alt ?? e.name ?? (e.kind === 'video' ? $L('Vidéo') : $L('Son')), draggable: 'false' }));
  if (e.kind === 'video') {
    const s = svg('svg', { class: 'av-badge', viewBox: '0 0 48 48', width: 72, height: 72 });
    s.append(svg('circle', { cx: 24, cy: 24, r: 23, fill: '#000', 'fill-opacity': 0.55 }), svg('path', { d: 'M19 14L35 24L19 34Z', fill: '#fff' }));
    el.append(s);
  }
  return el;
}

function renderChartEl(e: ChartEl, t: Theme): HTMLElement {
  const el = box(e);
  el.setAttribute('role', 'img');
  el.setAttribute('aria-label', e.alt ?? chartSummary(e));
  el.innerHTML = chartSvg(e, t);
  return el;
}

function renderTable(e: TableEl, t: Theme): HTMLElement {
  const el = box(e);
  const total = e.cols.reduce((a, b) => a + b, 0) || 1;
  const acc = t.accents[0];
  const table = h('table', { class: 'slide-table', style: `font-size:${(e.size ?? 18) * PT}px;font-family:${fontStack(t.body).replace(/"/g, "'")}` },
    h('colgroup', {}, ...e.cols.map((c) => h('col', { style: `width:${(c / total) * 100}%` }))),
    ...e.rows.map((r, i) => h('tr', {}, ...r.map((c) => {
      const head = e.header !== false && i === 0;
      const band = e.banded !== false && !head && (i % 2 === (e.header !== false ? 1 : 0));
      const td = h(head ? 'th' : 'td', { style: head ? `background:${acc};color:#fff` : band ? `background:${mix(acc, '#ffffff', 0.8)}` : `background:${mix(acc, '#ffffff', 0.9)}` });
      td.textContent = c;
      return td;
    }))));
  el.append(table);
  return el;
}

/** Ajuste les textes marqués « ajuster » qui débordent de leur cadre (police réduite, comme PowerPoint). */
export function fitTexts(root: HTMLElement): void {
  for (const box of root.querySelectorAll<HTMLElement>('.el-text.fit')) {
    const txt = box.firstElementChild as HTMLElement | null;
    if (!txt) continue;
    const st = txt.style as CSSStyleDeclaration & { zoom: string };
    st.zoom = '';
    st.width = '';
    const room = box.getBoundingClientRect().height;
    if (!room) continue;
    // Les mesures passent par getBoundingClientRect : elles tiennent compte du zoom et de l'échelle de l'affichage.
    let z = 1;
    while (txt.getBoundingClientRect().height > room + 1 && z > 0.4) {
      z = Math.round((z - 0.05) * 100) / 100;
      st.zoom = String(z);
      st.width = `${100 / z}%`;
    }
  }
}

// ---------- Couleurs ----------
function hex(c: string): [number, number, number] {
  const m = /^#?([0-9a-f]{6})$/i.exec(c.trim());
  if (!m) return [128, 128, 128];
  const n = parseInt(m[1], 16);
  return [n >> 16, (n >> 8) & 255, n & 255];
}
const toHex = (r: number, g: number, b: number) => `#${[r, g, b].map((v) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, '0')).join('')}`.toUpperCase();
/** Éclaircit (k > 0) ou assombrit (k < 0) une couleur. */
export function shade(c: string, k: number): string {
  const [r, g, b] = hex(c);
  return k >= 0 ? toHex(r + (255 - r) * k, g + (255 - g) * k, b + (255 - b) * k) : toHex(r * (1 + k), g * (1 + k), b * (1 + k));
}
export function mix(a: string, b: string, k: number): string {
  const x = hex(a), y = hex(b);
  return toHex(x[0] + (y[0] - x[0]) * k, x[1] + (y[1] - x[1]) * k, x[2] + (y[2] - x[2]) * k);
}
