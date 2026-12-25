// Présentations OpenDocument (.odp) : écriture et lecture.
// Un masque par thème (et un second pour la diapositive de titre), les dispositions, les notes, les transitions,
// les animations d'entrée et le pied de page.
// SPDX-License-Identifier: MPL-2.0
import { langAttrs, $L, locale } from '@suite/ui/i18n';
import { chartOdf, chartPalette, chartPng, chartSummary, readChartOdf } from './chart';
import JSZip from 'jszip';
import { bakePicture, hasFx, type PicFx } from '@suite/ui';
import { LAYOUTS, THEMES, layoutFrames, scaleEl, themeOf, type Theme } from './design';
import { attach, connectorEnds, isGroup, reroute, tree, type Node as ElNode } from './groups';
import { cleanUrl, hrefOf, resolveLink, textLink } from './links';
import { animGroups, durOf, starts, type CueKind } from './timeline';
import {
  SIZES, emptyHtml, uid, type Anim, type Background, type Cue, type CustomTheme, type DiagramData, type El, type Frame, type LayoutKey, type Line, type Link, type Motion, type MediaEl, type PicEl, type Placeholder,
  type Presentation, type ShapeEl, type ShapeKind, type Slide, type SlideSize, type TableEl, type TextEl, type Transition, type ChartEl } from './model';
import { htmlToParas, parasToHtml, type Para, type Run } from './richtext';
import { freePath, isLine, shapePath } from './shapes';
import { bytesToDataUrl, dataUrlBytes, mimeOf } from './media';
import { mix, shade, textDefaults } from './render';
import { DIAGRAM_MARK, PIC_MARK, cueTargets } from './pptx';
import { audioIcon, avExt, avMime, getAv, probeAv, putAv } from './av';

/** Préfixe du titre d'une vidéo ou d'un son : réglages que le format ne prévoit pas. */
const AV_MARK = 'diapo-av:';

/** Préfixe du titre d'un emplacement du masque : ses réglages. */
const FRAME_MARK = 'diapo-cadre:';
/** Groupe des objets communs à toutes les dispositions du masque. */
const COMMON = 'diapo-commun';

const cm = (px: number) => `${(Math.round((px * 2.54 / 96) * 1000) / 1000)}cm`;
const x = (s: string | number) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const HEAD = '<?xml version="1.0" encoding="UTF-8"?>\n';
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:smil="urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0" xmlns:anim="urn:oasis:names:tc:opendocument:xmlns:animation:1.0" xmlns:script="urn:oasis:names:tc:opendocument:xmlns:script:1.0" xmlns:xml="http://www.w3.org/XML/1998/namespace" office:version="1.3"';

/** Formes : nom ODF (draw:type) de chaque forme prédéfinie. */
const ODF_SHAPE: Partial<Record<ShapeKind, string>> = {
  rect: 'rectangle', roundRect: 'round-rectangle', ellipse: 'ellipse', triangle: 'isosceles-triangle', rtTriangle: 'right-triangle', diamond: 'diamond',
  pentagon: 'pentagon', hexagon: 'hexagon', octagon: 'octagon', parallelogram: 'parallelogram', trapezoid: 'trapezoid', star5: 'star5', heart: 'heart',
  rightArrow: 'right-arrow', leftArrow: 'left-arrow', upArrow: 'up-arrow', downArrow: 'down-arrow', leftRightArrow: 'left-right-arrow', chevron: 'chevron',
  homePlate: 'pentagon-right', wedgeRectCallout: 'rectangular-callout', wedgeEllipseCallout: 'round-callout', cloud: 'cloud', plus: 'cross',
};
const FROM_ODF: Record<string, ShapeKind> = Object.fromEntries(Object.entries(ODF_SHAPE).map(([k, v]) => [v, k as ShapeKind]));
Object.assign(FROM_ODF, { 'round-rectangle': 'roundRect', 'flowchart-process': 'rect', 'flowchart-alternate-process': 'roundRect', 'flowchart-connector': 'ellipse', 'flowchart-decision': 'diamond',
  star4: 'star5', star6: 'star5', star8: 'star5', 'round-rectangular-callout': 'wedgeRectCallout', 'cloud-callout': 'cloud', mso_spt100: 'rect', 'quad-bevel': 'rect', frame: 'rect',
  ring: 'ellipse', 'circle-pie': 'ellipse', block_arc: 'ellipse', smiley: 'ellipse', sun: 'star5', moon: 'ellipse', 'vertical-scroll': 'rect', 'horizontal-scroll': 'rect' });

// Transitions : effet de Diapo ↔ SMIL.
const TRANS: Record<Exclude<Transition['effect'], 'none'>, [string, string, string?]> = {
  fade: ['fade', 'crossfade'], push: ['pushWipe', 'fromRight'], wipe: ['barWipe', 'leftToRight'], cover: ['slideWipe', 'fromRight'],
  zoom: ['irisWipe', 'rectangle', 'reverse'], split: ['barnDoorWipe', 'vertical', 'reverse'],
};
// Animations d'entrée : effet de Diapo ↔ préréglage LibreOffice.
const ANIM: Record<Anim['effect'], [string, string?]> = {
  appear: ['ooo-entrance-appear'], fade: ['ooo-entrance-fade-in'], flyBottom: ['ooo-entrance-fly-in', 'from-bottom'], flyTop: ['ooo-entrance-fly-in', 'from-top'],
  flyLeft: ['ooo-entrance-fly-in', 'from-left'], flyRight: ['ooo-entrance-fly-in', 'from-right'], zoom: ['ooo-entrance-zoom', 'in'], wipe: ['ooo-entrance-wipe', 'from-bottom'],
};

// =====================================================================================
// Écriture
// =====================================================================================

class Styles {
  list: string[] = [];
  private seen = new Map<string, string>();
  private n: Record<string, number> = {};
  /** Style automatique partagé : un seul par combinaison de propriétés. */
  add(family: string, prefix: string, body: string, extra = ''): string {
    const key = `${family}|${extra}|${body}`;
    const had = this.seen.get(key);
    if (had) return had;
    this.n[prefix] = (this.n[prefix] ?? 0) + 1;
    const name = `${prefix}${this.n[prefix]}`;
    this.seen.set(key, name);
    this.list.push(`<style:style style:name="${name}" style:family="${family}"${extra}>${body}</style:style>`);
    return name;
  }
  raw(s: string) { this.list.push(s); }
}

const textProps = (r: Partial<Run>, base: { size?: number; color?: string; font?: string; bold?: boolean }) => {
  const a: string[] = [];
  const size = r.size ?? base.size, color = r.color ?? base.color, font = r.font ?? base.font;
  if (size) a.push(`fo:font-size="${size}pt"`);
  if (color) a.push(`fo:color="${color}"`);
  if (font) a.push(`fo:font-family="${x(font)}"`);
  if (r.b || base.bold) a.push('fo:font-weight="bold"');
  if (r.i) a.push('fo:font-style="italic"');
  if (r.u) a.push('style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"');
  if (r.s) a.push('style:text-line-through-style="solid"');
  if (r.hl) a.push(`fo:background-color="${r.hl}"`);
  return a.join(' ');
};

/** Adresse d'un lien : une page (« #page3 ») ou un site. Une page d'après ou d'avant est écrite par son numéro dans un texte. */
function linkTarget(l: Link, pres: Presentation, no: number): string {
  const r = resolveLink(l, pres), n = pres.slides.length;
  if (!r) return '';
  if (r.url) return r.url;
  return `#page${r.slide ? pres.slides.indexOf(r.slide) + 1 : l.go === 'first' ? 1 : l.go === 'last' ? n : Math.max(1, Math.min(n, no + (l.go === 'next' ? 1 : -1)))}`;
}
/** Lien d'un objet : une action au clic. */
function listenerXml(l: Link | undefined, pres: Presentation, no: number): string {
  const to = l && linkTarget(l, pres, no);
  if (!l || !to) return '';
  const act = l.go ? `presentation:action="${{ next: 'next-page', prev: 'previous-page', first: 'first-page', last: 'last-page' }[l.go]}"` : `presentation:action="show" xlink:href="${x(to)}" xlink:type="simple" xlink:show="embed" xlink:actuate="onRequest"`;
  return `<office:event-listeners><presentation:event-listener script:event-name="dom:click" ${act}/></office:event-listeners>`;
}

function parasXml(html: string, st: Styles, base: { size?: number; color?: string; font?: string; bold?: boolean; align?: string }, link: (href: string) => string = () => ''): string {
  const paras = htmlToParas(html);
  const ALIGN: Record<string, string> = { left: 'start', center: 'center', right: 'end', justify: 'justify' };
  const para = (p: Para) => {
    // Retrait des puces par le paragraphe (comme PowerPoint) ; le style de liste garde le symbole.
    const indent = p.list ? ` fo:margin-left="${(0.8 + p.level * 1.2).toFixed(1)}cm" fo:text-indent="-0.8cm" fo:margin-top="0.15cm"` : ' fo:margin-left="0cm" fo:text-indent="0cm"';
    const ps = st.add('paragraph', 'P', `<style:paragraph-properties fo:text-align="${ALIGN[p.align ?? base.align ?? 'left'] ?? 'start'}"${indent}/><style:text-properties ${textProps({}, base)}/>`);
    const runs = p.runs.map((r) => {
      if (r.br) return '<text:line-break/>';
      const t = x(r.text).replace(/ {2,}/g, (m) => ` <text:s text:c="${m.length - 1}"/>`).replace(/\t/g, '<text:tab/>');
      const props = textProps(r, {});
      const out = props ? `<text:span text:style-name="${st.add('text', 'T', `<style:text-properties ${props}/>`)}">${t}</text:span>` : t;
      const to = r.href ? link(r.href) : '';
      return to ? `<text:a xlink:type="simple" xlink:href="${x(to)}">${out}</text:a>` : out;
    }).join('');
    return `<text:p text:style-name="${ps}">${runs}</text:p>`;
  };
  // Listes imbriquées : une liste par niveau, comme dans LibreOffice.
  const listStyle = (kind: 'bullet' | 'number') => (kind === 'bullet' ? 'Lpuce' : 'Lnum');
  let out = '';
  let i = 0;
  const list = (level: number, kind: 'bullet' | 'number'): string => {
    let s = `<text:list${level === 0 ? ` text:style-name="${listStyle(kind)}"` : ''}>`;
    while (i < paras.length && paras[i].list && paras[i].level >= level) {
      const p = paras[i];
      if (p.level > level) { s += `<text:list-item>${list(level + 1, kind)}</text:list-item>`; continue; }
      s += `<text:list-item>${para(p)}`;
      i++;
      if (i < paras.length && paras[i].list && paras[i].level > level) s += list(level + 1, kind);
      s += '</text:list-item>';
    }
    return `${s}</text:list>`;
  };
  while (i < paras.length) {
    const p = paras[i];
    if (p.list) out += list(0, p.list);
    else { out += para(p); i++; }
  }
  return out || '<text:p/>';
}

const LIST_STYLES = (color: string) => {
  const lv = (n: number, inner: string) => `<style:list-level-properties text:space-before="${(n * 1.2).toFixed(1)}cm" text:min-label-width="0.8cm"/>${inner}`;
  const bullets = Array.from({ length: 9 }, (_, n) => `<text:list-level-style-bullet text:level="${n + 1}" text:bullet-char="${n % 2 ? '–' : '•'}">${lv(n, `<style:text-properties fo:color="${color}" fo:font-family="Arial" style:use-window-font-color="false"/>`)}</text:list-level-style-bullet>`).join('');
  const nums = Array.from({ length: 9 }, (_, n) => `<text:list-level-style-number text:level="${n + 1}" style:num-format="${n % 2 ? 'a' : '1'}" style:num-suffix=".">${lv(n, '')}</text:list-level-style-number>`).join('');
  return `<text:list-style style:name="Lpuce">${bullets}</text:list-style><text:list-style style:name="Lnum">${nums}</text:list-style>`;
};

function strokeProps(l: Line | null | undefined, def: Line | null): string {
  const v = l === undefined ? def : l;
  if (!v) return 'draw:stroke="none"';
  return `draw:stroke="${v.dash ? 'dash' : 'solid'}"${v.dash ? ` draw:stroke-dash="${v.dash === 'dot' ? 'Pointille' : 'Tiret'}"` : ''} svg:stroke-color="${v.color}" svg:stroke-width="${cm(v.width)}"`;
}
const fillProps = (f: string | null | undefined, def: string | null) => {
  const v = f === undefined ? def : f;
  return v ? `draw:fill="solid" draw:fill-color="${v}"` : 'draw:fill="none"';
};
/** Arc SVG → courbes de Bézier cubiques (pour les contours ODF, qui n'ont pas d'arc au sens SVG). */
function arcToCubics(x1: number, y1: number, rx: number, ry: number, phi: number, large: boolean, sweep: boolean, x2: number, y2: number): number[][] {
  if (!rx || !ry) return [[x1, y1, x2, y2, x2, y2]];
  const s = Math.sin((phi * Math.PI) / 180), c = Math.cos((phi * Math.PI) / 180);
  const dx = (x1 - x2) / 2, dy = (y1 - y2) / 2;
  const xp = c * dx + s * dy, yp = -s * dx + c * dy;
  rx = Math.abs(rx); ry = Math.abs(ry);
  const lam = (xp * xp) / (rx * rx) + (yp * yp) / (ry * ry);
  if (lam > 1) { rx *= Math.sqrt(lam); ry *= Math.sqrt(lam); }
  const num = rx * rx * ry * ry - rx * rx * yp * yp - ry * ry * xp * xp;
  const k = (large === sweep ? -1 : 1) * Math.sqrt(Math.max(0, num / (rx * rx * yp * yp + ry * ry * xp * xp)));
  const cxp = (k * rx * yp) / ry, cyp = (-k * ry * xp) / rx;
  const cx = c * cxp - s * cyp + (x1 + x2) / 2, cy = s * cxp + c * cyp + (y1 + y2) / 2;
  const ang = (ux: number, uy: number, vx: number, vy: number) => Math.atan2(ux * vy - uy * vx, ux * vx + uy * vy);
  const t1 = ang(1, 0, (xp - cxp) / rx, (yp - cyp) / ry);
  let dt = ang((xp - cxp) / rx, (yp - cyp) / ry, (-xp - cxp) / rx, (-yp - cyp) / ry);
  if (!sweep && dt > 0) dt -= 2 * Math.PI; else if (sweep && dt < 0) dt += 2 * Math.PI;
  const n = Math.ceil(Math.abs(dt) / (Math.PI / 2));
  const out: number[][] = [];
  const d = dt / n, a = (4 / 3) * Math.tan(d / 4);
  const pt = (t: number) => [cx + rx * Math.cos(t) * c - ry * Math.sin(t) * s, cy + rx * Math.cos(t) * s + ry * Math.sin(t) * c];
  const dv = (t: number) => [-rx * Math.sin(t) * c - ry * Math.cos(t) * s, -rx * Math.sin(t) * s + ry * Math.cos(t) * c];
  for (let i = 0; i < n; i++) {
    const ta = t1 + i * d, tb = ta + d;
    const [ax, ay] = pt(ta), [bx, by] = pt(tb), [dax, day] = dv(ta), [dbx, dby] = dv(tb);
    out.push([ax + a * dax, ay + a * day, bx - a * dbx, by - a * dby, bx, by]);
  }
  return out;
}
/** Contour d'une forme au format ODF (draw:enhanced-path), tiré de son tracé SVG. */
function enhancedPath(d: string): string {
  const tok = d.match(/[MLHVCAZ]|-?[\d.]+(?:e-?\d+)?/gi) ?? [];
  const out: string[] = [];
  let i = 0, cmd = '', cx = 0, cy = 0, sx = 0, sy = 0;
  const n = () => parseFloat(tok[i++]);
  const r = (v: number) => Math.round(v);
  while (i < tok.length) {
    if (/[A-Z]/i.test(tok[i])) cmd = tok[i++].toUpperCase();
    switch (cmd) {
      case 'M': cx = n(); cy = n(); sx = cx; sy = cy; out.push(`M ${r(cx)} ${r(cy)}`); cmd = 'L'; break;
      case 'L': cx = n(); cy = n(); out.push(`L ${r(cx)} ${r(cy)}`); break;
      case 'H': cx = n(); out.push(`L ${r(cx)} ${r(cy)}`); break;
      case 'V': cy = n(); out.push(`L ${r(cx)} ${r(cy)}`); break;
      case 'C': { const v = [n(), n(), n(), n(), n(), n()]; out.push(`C ${v.map(r).join(' ')}`); cx = v[4]; cy = v[5]; break; }
      case 'A': {
        const [rx, ry, phi, la, sw, x2, y2] = [n(), n(), n(), n(), n(), n(), n()];
        for (const c of arcToCubics(cx, cy, rx, ry, phi, !!la, !!sw, x2, y2)) out.push(`C ${c.map(r).join(' ')}`);
        cx = x2; cy = y2; break;
      }
      case 'Z': out.push('Z'); cx = sx; cy = sy; break;
      default: i++;
    }
  }
  return `${out.join(' ')} N`;
}
/** Géométrie complète d'une forme : type, boîte et contour (exigé par PowerPoint). */
function geometryXml(kind: ShapeKind, w: number, h: number, extra = '', free?: ShapeEl['free']): string {
  const W = Math.max(1, Math.round(w * 100)), H = Math.max(1, Math.round(h * 100));
  const type = free ? 'non-primitive' : ODF_SHAPE[kind] ?? `ooxml-${kind}`;
  return `<draw:enhanced-geometry svg:viewBox="0 0 ${W} ${H}" draw:type="${type}"${extra} draw:enhanced-path="${enhancedPath(free ? freePath(free, W, H) : shapePath(kind, W, H))}"/>`;
}

/** Position : simple, ou par transformation quand l'objet est pivoté. */
function placeAttrs(e: { x: number; y: number; w: number; h: number; rot?: number }): string {
  const size = `svg:width="${cm(e.w)}" svg:height="${cm(e.h)}"`;
  if (!e.rot) return `${size} svg:x="${cm(e.x)}" svg:y="${cm(e.y)}"`;
  const t = (e.rot * Math.PI) / 180;
  const cx = e.x + e.w / 2, cy = e.y + e.h / 2;
  const tx = cx - (e.w / 2) * Math.cos(t) + (e.h / 2) * Math.sin(t);
  const ty = cy - (e.w / 2) * Math.sin(t) - (e.h / 2) * Math.cos(t);
  return `${size} draw:transform="rotate (${(-t).toFixed(6)}) translate (${cm(tx)} ${cm(ty)})"`;
}

interface WCtx { st: Styles; zip: JSZip; files: string[]; n: { img: number; orig: number; id: number; obj: number }; ids: Map<string, string>; av: Map<string, string> }

function bgFill(b: Background, c: WCtx, gradients: string[]): string {
  if (b.type === 'color') return `draw:fill="solid" draw:fill-color="${b.color}"`;
  if (b.type === 'gradient') {
    const name = `Degrade${gradients.length + 1}`;
    gradients.push(`<draw:gradient draw:name="${name}" draw:style="linear" draw:start-color="${b.from}" draw:end-color="${b.to}" draw:start-intensity="100%" draw:end-intensity="100%" draw:angle="${Math.round(((((180 - b.angle) % 360) + 360) % 360) * 10)}" draw:border="0%"/>`);
    return `draw:fill="gradient" draw:fill-gradient-name="${name}"`;
  }
  const bin = dataUrlBytes(b.src);
  if (!bin) return 'draw:fill="none"';
  const path = `Pictures/fond${c.n.img++}.${bin.ext}`;
  c.zip.file(path, bin.bytes);
  c.files.push(path);
  const name = `Fond${gradients.length + 1}`;
  gradients.push(`<draw:fill-image draw:name="${name}" xlink:href="${path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>`);
  return `draw:fill="bitmap" draw:fill-image-name="${name}" style:repeat="stretch"`;
}

/** Identifiant d'un objet dans le fichier (donné d'avance : connecteurs et animations y renvoient). */
function idOf(e: string, c: WCtx): string {
  let id = c.ids.get(e);
  if (!id) { id = `id${c.n.id++}`; c.ids.set(e, id); }
  return id;
}
/** Objets d'une page, groupes compris. */
async function nodesXml(els: El[], t: Theme, c: WCtx, pageNo: number, pres: Presentation, slide: Slide): Promise<string> {
  const one = async (n: ElNode): Promise<string> => {
    if (!isGroup(n)) return elementXml(n, t, c, pageNo, pres, slide, els);
    const id = idOf(n.id, c), d = slide.diagrams?.[n.id];
    let inner = '';
    for (const k of n.nodes) inner += await one(k);
    return `<draw:g xml:id="${id}" draw:id="${id}">${d ? `<svg:title>${x(DIAGRAM_MARK + JSON.stringify(d))}</svg:title>` : ''}${inner}</draw:g>`;
  };
  let out = '';
  for (const n of tree(els)) out += await one(n);
  return out;
}

async function elementXml(e: El, t: Theme, c: WCtx, pageNo: number, pres: Presentation, slide: Slide, els: El[]): Promise<string> {
  const id = idOf(e.id, c), on = listenerXml(e.link, pres, pageNo), href = (h: string) => { const l = textLink(h); return l ? linkTarget(l, pres, pageNo) : ''; };
  const ids = `xml:id="${id}" draw:id="${id}"`;
  const name = e.name ? ` draw:name="${x(e.name)}"` : '';
  if (e.type === 'text') {
    const cls: Record<Placeholder, string> = { title: 'title', ctrTitle: 'title', subTitle: 'subtitle', body: 'outline', body2: 'outline', date: 'date-time', footer: 'footer', sldNum: 'page-number' };
    const valign = e.valign === 'middle' ? 'middle' : e.valign === 'bottom' ? 'bottom' : 'top';
    const gs = c.st.add('graphic', 'gr', `<style:graphic-properties ${fillProps(e.fill, null)} ${strokeProps(e.line, null)} draw:textarea-vertical-align="${valign}" draw:auto-grow-height="false" fo:min-height="0cm" fo:padding-top="0.13cm" fo:padding-bottom="0.13cm" fo:padding-left="0.25cm" fo:padding-right="0.25cm"${e.autofit ? ' draw:fit-to-size="shrink-to-fit"' : ''}/>`);
    // Couleur et police écrites en clair : PowerPoint n'applique pas les styles de présentation du masque.
    const def = textDefaults(e, slide, t);
    const base = { size: e.size ?? 18, color: e.color ?? def.color, font: e.font ?? def.font, bold: e.bold, align: e.align };
    let body: string;
    if (e.ph === 'sldNum') body = `<text:p text:style-name="${c.st.add('paragraph', 'P', `<style:paragraph-properties fo:text-align="end"/><style:text-properties ${textProps({}, base)}/>`)}"><text:page-number>${pageNo}</text:page-number></text:p>`;
    else if (e.ph === 'footer') body = `<text:p text:style-name="${c.st.add('paragraph', 'P', `<style:paragraph-properties fo:text-align="center"/><style:text-properties ${textProps({}, base)}/>`)}">${x(pres.footer?.text ?? '')}</text:p>`;
    else if (e.ph === 'date') body = `<text:p text:style-name="${c.st.add('paragraph', 'P', `<style:paragraph-properties fo:text-align="start"/><style:text-properties ${textProps({}, base)}/>`)}"><text:date>${new Intl.DateTimeFormat(locale).format(new Date())}</text:date></text:p>`;
    else body = emptyHtml(e.html) ? '<text:p/>' : parasXml(e.html, c.st, base, href);
    const phAttr = e.ph ? ` presentation:class="${cls[e.ph]}"${emptyHtml(e.html) && !['date', 'footer', 'sldNum'].includes(e.ph) ? ' presentation:placeholder="true"' : ''}` : '';
    return `<draw:frame ${ids}${name} draw:style-name="${gs}"${phAttr} ${placeAttrs(e)}><draw:text-box>${body}</draw:text-box>${on}</draw:frame>`;
  }
  if (e.type === 'shape') {
    const shadow = e.shadow ? ' draw:shadow="visible" draw:shadow-offset-x="0.1cm" draw:shadow-offset-y="0.1cm" draw:shadow-color="#000000" draw:shadow-opacity="40%"' : '';
    if (isLine(e.shape)) {
      const l = e.line ?? { color: t.accents[0], width: 2 };
      const ends = (e.shape !== 'line' ? ' draw:marker-end="Fleche" draw:marker-end-width="0.3cm"' : '') + (e.shape === 'doubleArrow' ? ' draw:marker-start="Fleche" draw:marker-start-width="0.3cm"' : '');
      const gs = c.st.add('graphic', 'gr', `<style:graphic-properties ${strokeProps(l, null)}${ends}${shadow}/>`);
      // Extrémités : la boîte, retournée et pivotée autour de son centre.
      const [p, q] = connectorEnds(e), pts = `svg:x1="${cm(p.x)}" svg:y1="${cm(p.y)}" svg:x2="${cm(q.x)}" svg:y2="${cm(q.y)}"`;
      if (!e.elbow && !e.from && !e.to) return `<draw:line ${ids}${name} draw:style-name="${gs}" ${pts}>${on}<text:p/></draw:line>`;
      // Points d'accroche de LibreOffice : haut, droite, bas, gauche.
      const tie = (k: 'start' | 'end', a = k === 'start' ? e.from : e.to) => (a && els.some((o) => o.id === a.id) ? ` draw:${k}-shape="${idOf(a.id, c)}" draw:${k}-glue-point="${[0, 3, 2, 1][a.side]}"` : '');
      const mm = (v: number) => Math.round((v * 2540) / 96), dx = mm(q.x - p.x), dy = mm(q.y - p.y);
      const d = e.elbow ? ` svg:d="M${mm(p.x)} ${mm(p.y)}${e.elbow === 'h' ? `h${Math.round(dx / 2)}v${dy}h${dx - Math.round(dx / 2)}` : `v${Math.round(dy / 2)}h${dx}v${dy - Math.round(dy / 2)}`}" svg:viewBox="0 0 ${Math.abs(dx) + 1} ${Math.abs(dy) + 1}"` : '';
      return `<draw:connector ${ids}${name} draw:style-name="${gs}" draw:type="${e.elbow ? 'standard' : 'line'}" ${pts}${tie('start')}${tie('end')}${d}>${on}<text:p/></draw:connector>`;
    }
    const valign = e.valign === 'top' ? 'top' : e.valign === 'bottom' ? 'bottom' : 'middle';
    const gs = c.st.add('graphic', 'gr', `<style:graphic-properties ${fillProps(e.fill, t.accents[0])} ${strokeProps(e.line, { color: shade(t.accents[0], -0.25), width: 1.5 })} draw:textarea-vertical-align="${valign}" draw:textarea-horizontal-align="justify"${shadow}${e.autofit ? ' draw:fit-to-size="shrink-to-fit"' : ''}/>`);
    const base = { size: e.size ?? 18, color: e.color ?? '#FFFFFF', font: e.font, bold: e.bold, align: e.align ?? 'center' };
    const text = emptyHtml(e.html) ? '' : parasXml(e.html, c.st, base, href);
    return `<draw:custom-shape ${ids}${name} draw:style-name="${gs}" ${placeAttrs(e)}>${on}${text}${geometryXml(e.shape, e.w, e.h, `${e.flipH ? ' draw:mirror-horizontal="true"' : ''}${e.flipV ? ' draw:mirror-vertical="true"' : ''}`, e.free)}</draw:custom-shape>`;
  }
  if (e.type === 'image') {
    let src = e.src, w = e.w, hh = e.h, title = '';
    if (hasFx(e.fx)) {
      const b = await bakePicture(e.src, e.fx, e.w, e.h);
      src = b.url; w = b.w; hh = b.h;
      const o = dataUrlBytes(e.src);
      if (o) {
        const orig = `Pictures/diapo-orig-${c.n.orig++}.${o.ext}`;
        c.zip.file(orig, o.bytes);
        c.files.push(orig);
        title = PIC_MARK + JSON.stringify({ fx: e.fx, w: e.w, h: e.h, orig: orig.slice(9) });
      }
    }
    const bin = dataUrlBytes(src);
    if (!bin) return '';
    const path = `Pictures/image${c.n.img++}.${bin.ext}`;
    c.zip.file(path, bin.bytes);
    c.files.push(path);
    const gs = c.st.add('graphic', 'gr', '<style:graphic-properties draw:fill="none" draw:stroke="none"/>');
    return `<draw:frame ${ids}${name} draw:style-name="${gs}"${e.ph ? ' presentation:class="graphic"' : ''} ${placeAttrs({ ...e, w, h: hh })}><draw:image xlink:href="${path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"><text:p/></draw:image>${on}`
      + `${title ? `<svg:title>${x(title)}</svg:title>` : ''}${e.alt ? `<svg:desc>${x(e.alt)}</svg:desc>` : ''}</draw:frame>`;
  }
  if (e.type === 'media') {
    const f = getAv(e.media), bin = dataUrlBytes(e.poster);
    if (!f || !bin) return '';
    let path = c.av.get(e.media);
    if (!path) {
      path = `Media/media${c.av.size + 1}.${avExt(f.mime)}`;
      c.av.set(e.media, path);
      c.zip.file(path, f.blob, { compression: 'STORE' });
      c.files.push(path);
    }
    const pic = `Pictures/image${c.n.img++}.${bin.ext}`;
    c.zip.file(pic, bin.bytes);
    c.files.push(pic);
    const { kind, auto, loop, across, hideIcon, volume, from, to, dur } = e;
    const gs = c.st.add('graphic', 'gr', '<style:graphic-properties draw:fill="none" draw:stroke="none"/>');
    const v = volume ?? 1;
    const param = (n: string, val: string) => `<draw:param draw:name="${n}" draw:value="${val}"/>`;
    return `<draw:frame ${ids}${name} draw:style-name="${gs}" ${placeAttrs(e)}><draw:plugin xlink:href="${path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad" draw:mime-type="application/vnd.sun.star.media">`
      + `${param('Loop', String(!!loop))}${param('Mute', String(v === 0))}${param('VolumeDB', String(v > 0 ? Math.round(20 * Math.log10(v)) : 0))}${param('Zoom', 'Fit')}</draw:plugin>`
      + `<draw:image xlink:href="${pic}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>`
      + `<svg:title>${x(AV_MARK + JSON.stringify({ kind, auto, loop, across, hideIcon, volume, from, to, dur }))}</svg:title>${e.alt ? `<svg:desc>${x(e.alt)}</svg:desc>` : ''}</draw:frame>`;
  }
  if (e.type === 'chart') {
    const k = ++c.n.obj, dir = `Object ${k}`, png = await chartPng(e, t);
    c.zip.file(`${dir}/content.xml`, await chartOdf(e, t));
    // PowerPoint n'accepte l'objet que s'il a aussi sa partie « styles ».
    c.zip.file(`${dir}/styles.xml`, `${HEAD}<office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.3"><office:styles/></office:document-styles>`);
    c.files.push(`${dir}/`, `${dir}/content.xml`, `${dir}/styles.xml`);
    if (png) { c.zip.file(`ObjectReplacements/${dir}`, png); c.files.push(`ObjectReplacements/${dir}`); }
    const gs = c.st.add('graphic', 'gr', '<style:graphic-properties draw:fill="none" draw:stroke="none"/>');
    return `<draw:frame ${ids}${name} draw:style-name="${gs}" ${placeAttrs({ ...e, rot: undefined })}><draw:object xlink:href="./${dir}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>`
      + `${png ? `<draw:image xlink:href="./ObjectReplacements/${dir}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>` : ''}${on}<svg:desc>${x(e.alt ?? chartSummary(e))}</svg:desc></draw:frame>`;
  }
  // Tableau.
  const tb = e as TableEl;
  const total = tb.cols.reduce((a, b) => a + b, 0) || 1;
  const acc = t.accents[0];
  const cols = tb.cols.map((cw) => `<table:table-column table:style-name="${c.st.add('table-column', 'co', `<style:table-column-properties style:column-width="${cm((tb.w * cw) / total)}"/>`)}"/>`).join('');
  const rowH = tb.h / Math.max(1, tb.rows.length);
  const rows = tb.rows.map((r, i) => {
    const head = tb.header !== false && i === 0;
    const band = tb.banded !== false && !head && (i % 2 === (tb.header !== false ? 1 : 0));
    const bg = head ? acc : band ? mix(acc, '#ffffff', 0.8) : mix(acc, '#ffffff', 0.9);
    const bd = 'fo:border-left="0.03cm solid #ffffff" fo:border-right="0.03cm solid #ffffff" fo:border-top="0.03cm solid #ffffff" fo:border-bottom="0.03cm solid #ffffff"';
    const cs = c.st.add('table-cell', 'ce', `<style:table-cell-properties style:vertical-align="middle" fo:background-color="${bg}" fo:padding-top="0.1cm" fo:padding-bottom="0.1cm" fo:padding-left="0.2cm" fo:padding-right="0.2cm" ${bd}/><style:paragraph-properties style:writing-mode="lr-tb"/><style:graphic-properties draw:fill="solid" draw:fill-color="${bg}"/>`);
    const ps = c.st.add('paragraph', 'P', `<style:text-properties ${textProps({ b: head }, { size: tb.size ?? 18, color: head ? '#FFFFFF' : '#222222' })}/>`);
    return `<table:table-row table:style-name="${c.st.add('table-row', 'ro', `<style:table-row-properties style:row-height="${cm(rowH)}"/>`)}">${r.map((v) =>
      `<table:table-cell table:style-name="${cs}" office:value-type="string">${v.split('\n').map((l) => `<text:p text:style-name="${ps}">${x(l)}</text:p>`).join('')}</table:table-cell>`).join('')}</table:table-row>`;
  }).join('');
  return `<draw:frame ${ids}${name} ${placeAttrs(tb)}><table:table${tb.header !== false ? ' table:use-first-row-styles="true"' : ''}${tb.banded !== false ? ' table:use-banding-rows-styles="true"' : ''}>${cols}${rows}</table:table>${on}</draw:frame>`;
}

function animXml(s: Slide, ids: Map<string, string>): string {
  const autos = s.elements.filter((e) => e.type === 'media' && e.auto && ids.has(e.id));
  const groups = animGroups(s).map((g) => {
    const l = cueTargets(g.items, ids, s.elements), when = starts(l.map((k) => ({ cue: k.it.cue })));
    return l.map((k, i) => ({ tg: k.sp, kind: k.it.kind, cue: k.it.cue, delay: when[i] }));
  }).filter((g) => g.length);
  if (!groups.length && !autos.length) return '';
  const first = autos.length ? `<anim:par smil:begin="next"><anim:par smil:begin="0s">${autos.map((e) =>
    `<anim:par smil:begin="0s" smil:fill="hold" presentation:node-type="with-previous" presentation:preset-class="media-call" presentation:preset-id="ooo-media-start"><anim:command smil:targetElement="${ids.get(e.id)}" anim:command="play"/></anim:par>`).join('')}</anim:par></anim:par>` : '';
  const sec = (ms: number) => `${Math.round(ms) / 1000}s`;
  const one = ({ tg, kind, cue }: { tg: string; kind: CueKind; cue: Cue }, node: string) => {
    const dur = sec(durOf(cue)), out = kind === 'exit';
    if (kind === 'motion') return `<anim:par smil:begin="0s" smil:fill="hold" presentation:node-type="${node}" presentation:preset-class="motion-path"><anim:animateMotion smil:dur="${dur}" smil:fill="hold" smil:accelerate="0.5" smil:decelerate="0.5" smil:targetElement="${tg}" svg:path="${x((cue as Motion).path)}"/></anim:par>`;
    const a = cue as Anim;
    let [preset, sub] = ANIM[a.effect];
    const set = `<anim:set smil:begin="${out && a.effect !== 'appear' ? dur : '0s'}" smil:dur="0.001s" smil:fill="hold" smil:targetElement="${tg}" smil:attributeName="visibility" smil:to="${out ? 'hidden' : 'visible'}"/>`;
    if (out) {
      // Sortie : le même mouvement, dans l'autre sens.
      let body = '';
      if (a.effect === 'fade') body = `<anim:transitionFilter smil:dur="${dur}" smil:targetElement="${tg}" smil:type="fade" smil:subtype="crossfade" smil:mode="out"/>`;
      else if (a.effect === 'wipe') body = `<anim:transitionFilter smil:dur="${dur}" smil:targetElement="${tg}" smil:type="barWipe" smil:subtype="topToBottom" smil:mode="out"/>`;
      else if (a.effect === 'zoom') body = ['width', 'height'].map((k) => `<anim:animate smil:dur="${dur}" smil:fill="hold" smil:targetElement="${tg}" smil:attributeName="${k}" smil:values="${k};0" smil:keyTimes="0;1" presentation:additive="base"/>`).join('');
      else if (a.effect.startsWith('fly')) {
        const [attr, to] = { flyBottom: ['y', '1+height/2'], flyTop: ['y', '0-height/2'], flyLeft: ['x', '0-width/2'], flyRight: ['x', '1+width/2'] }[a.effect as 'flyBottom'];
        body = `<anim:animate smil:dur="${dur}" smil:fill="hold" smil:targetElement="${tg}" smil:attributeName="${attr}" smil:values="${attr};${to}" smil:keyTimes="0;1" presentation:additive="base"/>`;
      }
      preset = { appear: 'ooo-exit-disappear', fade: 'ooo-exit-fade-out', zoom: 'ooo-exit-zoom', wipe: 'ooo-exit-wipe' }[a.effect as 'fade'] ?? 'ooo-exit-fly-out';
      if (a.effect.startsWith('fly')) sub = sub!.replace('from', 'to');
      return `<anim:par smil:begin="0s" smil:fill="hold" presentation:node-type="${node}" presentation:preset-class="exit" presentation:preset-id="${preset}"${sub ? ` presentation:preset-sub-type="${sub}"` : ''}>${body}${set}</anim:par>`;
    }
    let body = set;
    if (a.effect === 'fade') body += `<anim:transitionFilter smil:dur="${dur}" smil:targetElement="${tg}" smil:type="fade" smil:subtype="crossfade"/>`;
    else if (a.effect === 'wipe') body += `<anim:transitionFilter smil:dur="${dur}" smil:targetElement="${tg}" smil:type="barWipe" smil:subtype="topToBottom" smil:direction="reverse"/>`;
    else if (a.effect === 'zoom') body += `<anim:animate smil:dur="${dur}" smil:fill="hold" smil:targetElement="${tg}" smil:attributeName="width" smil:values="0;width" smil:keyTimes="0;1" presentation:additive="base"/><anim:animate smil:dur="${dur}" smil:fill="hold" smil:targetElement="${tg}" smil:attributeName="height" smil:values="0;height" smil:keyTimes="0;1" presentation:additive="base"/>`;
    else if (a.effect.startsWith('fly')) {
      const [attr, from] = { flyBottom: ['y', '1+height/2'], flyTop: ['y', '0-height/2'], flyLeft: ['x', '0-width/2'], flyRight: ['x', '1+width/2'] }[a.effect as 'flyBottom'];
      body += `<anim:animate smil:dur="${dur}" smil:fill="hold" smil:targetElement="${tg}" smil:attributeName="${attr}" smil:values="${from};${attr}" smil:keyTimes="0;1" presentation:additive="base"/>`;
    }
    return `<anim:par smil:begin="0s" smil:fill="hold" presentation:node-type="${node}" presentation:preset-class="entrance" presentation:preset-id="${preset}"${sub ? ` presentation:preset-sub-type="${sub}"` : ''}>${body}</anim:par>`;
  };
  const seq = groups.map((g, gi) => {
    const byDelay = new Map<number, typeof g>();
    for (const f of g) { const l = byDelay.get(f.delay) ?? []; l.push(f); byDelay.set(f.delay, l); }
    const inner = [...byDelay.entries()].map(([delay, fs]) => `<anim:par smil:begin="${sec(delay)}">${fs.map((f, k) =>
      one(f, k === 0 && (f.cue.trigger ?? 'click') === 'click' ? 'on-click' : f.cue.trigger === 'after' && k === 0 ? 'after-previous' : 'with-previous')).join('')}</anim:par>`).join('');
    const auto = gi === 0 && (g[0].cue.trigger ?? 'click') !== 'click';
    return `<anim:par smil:begin="${auto ? 'next' : 'indefinite'}">${inner}</anim:par>`;
  }).join('');
  return `<anim:par presentation:node-type="timing-root"><anim:seq presentation:node-type="main-sequence">${first}${seq}</anim:seq></anim:par>`;
}

function footerEls(p: Presentation, s: Slide, t: Theme): TextEl[] {
  const f = p.footer;
  if (!f || (s.layout === 'title' && f.notOnTitle)) return [];
  const { w, h } = SIZES[p.size];
  const mk = (ph: Placeholder, x0: number, ww: number, align: TextEl['align']): TextEl => ({ id: uid(), type: 'text', ph, x: Math.round(x0), y: h - 50, w: Math.round(ww), h: 34, html: '', size: 12, color: t.text, align, valign: 'middle' });
  const out: TextEl[] = [];
  if (f.date) out.push(mk('date', w * 0.069, w * 0.225, 'left'));
  if (f.text) out.push(mk('footer', w * 0.33, w * 0.34, 'center'));
  if (f.number) out.push(mk('sldNum', w * 0.706, w * 0.225, 'right'));
  return out;
}

export async function writeOdp(pres: Presentation): Promise<Blob> {
  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.presentation', { compression: 'STORE' });
  const t = themeOf(pres);
  const { w: W, h: H } = SIZES[pres.size];
  const st = new Styles();
  const ms = new Styles();
  const files: string[] = [];
  const named: string[] = [];
  const c: WCtx = { st, zip, files, n: { img: 1, orig: 1, id: 1, obj: 0 }, ids: new Map(), av: new Map() };
  const mc: WCtx = { st: ms, zip, files, n: c.n, ids: new Map(), av: c.av };
  const key = t.master ? 'perso' : t.key === 'custom' ? 'fichier' : t.key;
  const mk = t.master ? W / SIZES[t.master.size].w : 1, mEls = (l: El[]) => (mk === 1 ? l : l.map((e) => scaleEl(e, mk)));

  // ----- Masques : contenu et titre (fond et décor propres) -----
  const suffix = (l: LayoutKey) => (t.master ? `-${l}` : l === 'title' ? '-titre' : '');
  const masterXml = async (lay: LayoutKey, base = false) => {
    const title = lay === 'title', own = base ? undefined : t.master?.layouts[lay];
    const bg = own?.bg ?? (title && t.titleBg ? t.titleBg : t.bg);
    const dp = ms.add('drawing-page', 'Mdp', `<style:drawing-page-properties ${bgFill(bg, mc, named)} presentation:background-visible="true" presentation:background-objects-visible="true"/>`);
    const fake = { id: '', layout: lay, elements: [], notes: '' } as Slide;
    const common = t.master?.all.length && !own?.plain ? `<draw:g draw:name="${COMMON}">${await nodesXml(mEls(t.master.all), t, { ...mc, ids: new Map() }, 1, pres, fake)}</draw:g>` : '';
    const decor = common + (own ? await nodesXml(mEls(own.under), t, { ...mc, ids: new Map() }, 1, pres, fake) : '') + t.decor.filter((d) => !((d.on === 'title' && !title) || (d.on === 'content' && title) || d.opacity === 0)).map((d) => {
      const gs = ms.add('graphic', 'Mgr', `<style:graphic-properties draw:fill="solid" draw:fill-color="${d.color}"${d.opacity !== undefined && d.opacity < 1 ? ` draw:opacity="${Math.round(d.opacity * 100)}%"` : ''} draw:stroke="none"/>`);
      return `<draw:custom-shape draw:style-name="${gs}" svg:x="${cm(d.x * W)}" svg:y="${cm(d.y * H)}" svg:width="${cm(d.w * W)}" svg:height="${cm(d.h * H)}">${geometryXml(d.shape as ShapeKind, d.w * W, d.h * H)}</draw:custom-shape>`;
    }).join('');
    const frames = layoutFrames(lay, pres.size, base ? undefined : t), pre = `${key}${base ? '' : suffix(lay)}`;
    const ph = frames.map((f) => `<draw:frame presentation:style-name="${pre}-${f.ph === 'title' || f.ph === 'ctrTitle' ? 'title' : f.ph === 'subTitle' ? 'subtitle' : 'outline1'}" presentation:class="${f.ph === 'title' || f.ph === 'ctrTitle' ? 'title' : f.ph === 'subTitle' ? 'subtitle' : 'outline'}" presentation:placeholder="true" svg:x="${cm(f.x)}" svg:y="${cm(f.y)}" svg:width="${cm(f.w)}" svg:height="${cm(f.h)}"><draw:text-box/>${own ? `<svg:title>${x(FRAME_MARK + JSON.stringify(f))}</svg:title>` : ''}</draw:frame>`).join('');
    const name = `diapo-${pre}`, label = t.master && !base ? ` (${LAYOUTS.find((l) => l.key === lay)!.name})` : title ? $L(' (titre)') : '';
    return `<style:master-page style:name="${name}" style:display-name="${x(t.name + label)}" style:page-layout-name="PM1" draw:style-name="${dp}">${decor}${ph}`
      + `<presentation:notes style:page-layout-name="PM2"><draw:page-thumbnail presentation:class="page" svg:x="2cm" svg:y="2.5cm" svg:width="17cm" svg:height="9.6cm"/><draw:frame presentation:class="notes" presentation:placeholder="true" svg:x="2cm" svg:y="13cm" svg:width="17cm" svg:height="12cm"><draw:text-box/></draw:frame></presentation:notes></style:master-page>`;
  };
  const wanted: [LayoutKey, boolean][] = t.master ? [['titleContent', true], ...LAYOUTS.map((l) => [l.key, false] as [LayoutKey, boolean])] : [['titleContent', false], ['title', false]];
  let masters = '';
  for (const [l, base] of wanted) masters += await masterXml(l, base);
  // Styles de présentation (police, couleur, taille des espaces réservés), par masque.
  const presStyles = wanted.map(([lay, base]) => {
    const title = lay === 'title', p = `${key}${base ? '' : suffix(lay)}`;
    const fr = base ? [] : t.master?.layouts[lay]?.frames ?? [], ft = fr.find((f) => f.ph === 'title' || f.ph === 'ctrTitle'), fb = fr.find((f) => f.ph !== 'title' && f.ph !== 'ctrTitle');
    const tc = ft?.color ?? (title && t.titleOnTitle ? t.titleOnTitle : t.title), bc = fb?.color ?? (title && t.textOnTitle ? t.textOnTitle : t.text);
    return `<style:style style:name="${p}-title" style:family="presentation"><style:graphic-properties draw:stroke="none" draw:fill="none" draw:textarea-vertical-align="${title ? 'bottom' : 'middle'}"/><style:paragraph-properties fo:text-align="${title ? 'center' : 'start'}"/><style:text-properties fo:font-family="${x(ft?.font ?? t.heading)}" fo:font-size="${ft?.size ?? (title ? 54 : 40)}pt" fo:color="${tc}"/></style:style>`
      + `<style:style style:name="${p}-subtitle" style:family="presentation"><style:graphic-properties draw:stroke="none" draw:fill="none"/><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-family="${x(fb?.font ?? t.body)}" fo:font-size="${fb?.size ?? 24}pt" fo:color="${bc}"/></style:style>`
      + `<style:style style:name="${p}-outline1" style:family="presentation"><style:graphic-properties draw:stroke="none" draw:fill="none"><text:list-style style:name="${p}-liste">${'<text:list-level-style-bullet text:level="1" text:bullet-char="•"><style:list-level-properties text:space-before="0.3cm" text:min-label-width="0.6cm"/></text:list-level-style-bullet>'}</text:list-style></style:graphic-properties><style:text-properties fo:font-family="${x(fb?.font ?? t.body)}" fo:font-size="${fb?.size ?? 26}pt" fo:color="${bc}"/></style:style>`;
  }).join('');

  // ----- Diapositives -----
  const pages: string[] = [];
  for (let i = 0; i < pres.slides.length; i++) {
    const s = pres.slides[i];
    c.ids = new Map();
    const els = await nodesXml([...(s.under ?? []), ...s.elements, ...footerEls(pres, s, t)], t, c, i + 1, pres, s);
    const props: string[] = [];
    if (s.bg) props.push(bgFill(s.bg, c, named), 'presentation:background-visible="true"');
    if (s.hidden) props.push('presentation:visibility="hidden"');
    const tr = s.transition;
    if (tr && tr.effect !== 'none') {
      const [type, sub, dir] = TRANS[tr.effect];
      const d = tr.dur ?? 700;
      props.push(`smil:type="${type}" smil:subtype="${sub}"${dir ? ` smil:direction="${dir}"` : ''} presentation:transition-speed="${d <= 500 ? 'fast' : d <= 900 ? 'medium' : 'slow'}"`);
    }
    if (tr?.advance !== undefined) props.push(`presentation:transition-type="automatic" presentation:duration="PT${Math.round(tr.advance / 1000)}S"`);
    const dp = st.add('drawing-page', 'dp', `<style:drawing-page-properties ${props.join(' ')}/>`);
    const layout = LAYOUTS.find((l) => l.key === s.layout) ?? LAYOUTS[0];
    const notesSt = st.add('paragraph', 'P', '<style:text-properties fo:font-size="12pt"/>');
    const notes = `<presentation:notes><draw:page-thumbnail presentation:class="page" draw:page-number="${i + 1}" svg:x="2cm" svg:y="2.5cm" svg:width="17cm" svg:height="9.6cm"/><draw:frame presentation:class="notes" svg:x="2cm" svg:y="13cm" svg:width="17cm" svg:height="12cm"><draw:text-box>${s.notes ? s.notes.split('\n').map((l) => `<text:p text:style-name="${notesSt}">${x(l)}</text:p>`).join('') : '<text:p/>'}</draw:text-box></draw:frame></presentation:notes>`;
    pages.push(`<draw:page draw:name="page${i + 1}" draw:style-name="${dp}" draw:master-page-name="diapo-${key}${suffix(s.layout)}" presentation:presentation-page-layout-name="diapo-${layout.key}">${els}${animXml(s, c.ids)}${notes}</draw:page>`);
  }

  const markers = '<draw:marker draw:name="Fleche" svg:viewBox="0 0 20 30" svg:d="M10 0l-10 30h20z"/>'
    + '<draw:stroke-dash draw:name="Tiret" draw:style="rect" draw:dots1="1" draw:dots1-length="300%" draw:distance="150%"/><draw:stroke-dash draw:name="Pointille" draw:style="round" draw:dots1="1" draw:dots1-length="100%" draw:distance="100%"/>';
  const pageLayouts = LAYOUTS.map((l) => {
    const ph = layoutFrames(l.key, pres.size, t).map((f) => `<presentation:placeholder presentation:object="${f.ph === 'title' || f.ph === 'ctrTitle' ? 'title' : f.ph === 'subTitle' ? 'subtitle' : 'outline'}" svg:x="${cm(f.x)}" svg:y="${cm(f.y)}" svg:width="${cm(f.w)}" svg:height="${cm(f.h)}"/>`).join('');
    return `<style:presentation-page-layout style:name="diapo-${l.key}" style:display-name="${x(l.name)}">${ph}</style:presentation-page-layout>`;
  }).join('');

  const fontDecls = [...new Set([t.heading, t.body])].map((f) => `<style:font-face style:name="${x(f)}" svg:font-family="${x(f)}"/>`).join('');
  zip.file('styles.xml', `${HEAD}<office:document-styles ${NS}><office:font-face-decls>${fontDecls}</office:font-face-decls><office:styles>`
    + `<style:default-style style:family="graphic"><style:graphic-properties svg:stroke-color="#3465a4" draw:fill-color="#729fcf"/><style:paragraph-properties style:writing-mode="lr-tb"/><style:text-properties fo:font-family="${x(t.body)}" fo:font-size="18pt" ${langAttrs} fo:color="${t.text}"/></style:default-style>`
    + `${markers}${named.join('')}${presStyles}${LIST_STYLES(t.accents[0])}${pageLayouts}</office:styles>`
    + `<office:automatic-styles><style:page-layout style:name="PM1"><style:page-layout-properties fo:margin-top="0cm" fo:margin-bottom="0cm" fo:margin-left="0cm" fo:margin-right="0cm" fo:page-width="${cm(W)}" fo:page-height="${cm(H)}" style:print-orientation="landscape"/></style:page-layout>`
    + `<style:page-layout style:name="PM2"><style:page-layout-properties fo:page-width="21cm" fo:page-height="29.7cm" style:print-orientation="portrait"/></style:page-layout>${ms.list.join('')}</office:automatic-styles>`
    + `<office:master-styles><draw:layer-set><draw:layer draw:name="layout"/><draw:layer draw:name="background"/><draw:layer draw:name="backgroundobjects"/><draw:layer draw:name="controls"/><draw:layer draw:name="measurelines"/></draw:layer-set>${masters}</office:master-styles></office:document-styles>`);
  zip.file('content.xml', `${HEAD}<office:document-content ${NS}><office:font-face-decls>${fontDecls}</office:font-face-decls><office:automatic-styles>${st.list.join('')}</office:automatic-styles>`
    + `<office:body><office:presentation>${pages.join('')}</office:presentation></office:body></office:document-content>`);
  const now = new Date().toISOString().replace(/\.\d+Z$/, '');
  zip.file('meta.xml', `${HEAD}<office:document-meta ${NS}><office:meta><meta:generator>Diapo</meta:generator><meta:creation-date>${now}</meta:creation-date><dc:date>${now}</dc:date><meta:document-statistic meta:page-count="${pres.slides.length}"/>${t.key === 'custom' ? `<meta:user-defined meta:name="diapo-theme">${x(JSON.stringify({ name: t.name, accents: t.accents }))}</meta:user-defined>` : ''}</office:meta></office:document-meta>`);
  zip.file('META-INF/manifest.xml', `${HEAD}<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">`
    + '<manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="application/vnd.oasis.opendocument.presentation"/>'
    + ['content.xml', 'styles.xml', 'meta.xml'].map((f) => `<manifest:file-entry manifest:full-path="${f}" manifest:media-type="text/xml"/>`).join('')
    + files.map((f) => `<manifest:file-entry manifest:full-path="${f}" manifest:media-type="${/^Object \d+\/$/.test(f) ? 'application/vnd.oasis.opendocument.chart' : f.endsWith('.xml') ? 'text/xml' : f.startsWith('ObjectReplacements/') ? 'image/png' : f.startsWith('Media/') ? avMime(f) : mimeOf(f)}"/>`).join('') + '</manifest:manifest>');
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.oasis.opendocument.presentation', compression: 'DEFLATE' });
}

// =====================================================================================
// Lecture
// =====================================================================================

/** Forme sans type connu (« non-primitive » de PowerPoint) : reconnue par son nom ou son contour. */
function guessShape(name: string, path: string): ShapeKind {
  const n = name.toLowerCase();
  const by: [RegExp, ShapeKind][] = [[/ellipse|oval|cercle|circle/, 'ellipse'], [/arrondi|rounded/, 'roundRect'], [/triangle rectangle|right triangle/, 'rtTriangle'], [/triangle/, 'triangle'],
    [/losange|diamond/, 'diamond'], [/pentagone|pentagon/, 'pentagon'], [/hexagone|hexagon/, 'hexagon'], [/octogone|octagon/, 'octagon'], [/parall/, 'parallelogram'], [/trap[eè]ze|trapezoid/, 'trapezoid'],
    [/[ée]toile|star/, 'star5'], [/c[oœ]ur|heart/, 'heart'], [/nuage|cloud/, 'cloud'], [/chevron/, 'chevron'], [/fl[eè]che.*droite|right arrow/, 'rightArrow'], [/fl[eè]che.*gauche|left arrow/, 'leftArrow'],
    [/fl[eè]che.*haut|up arrow/, 'upArrow'], [/fl[eè]che.*bas|down arrow/, 'downArrow'], [/croix|plus|cross/, 'plus'], [/bulle|callout/, 'wedgeRectCallout']];
  for (const [re, k] of by) if (re.test(n)) return k;
  // Contour fait seulement d'arcs : une ellipse.
  if (/^[\s\d.-]*[UTWV]/.test(path.replace(/^M[\s\d.-]*/, '')) && !/[L]/.test(path)) return 'ellipse';
  return 'rect';
}

const O = {
  draw: 'urn:oasis:names:tc:opendocument:xmlns:drawing:1.0', svg: 'urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0', fo: 'urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0',
  style: 'urn:oasis:names:tc:opendocument:xmlns:style:1.0', text: 'urn:oasis:names:tc:opendocument:xmlns:text:1.0', pres: 'urn:oasis:names:tc:opendocument:xmlns:presentation:1.0',
  xlink: 'http://www.w3.org/1999/xlink', smil: 'urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0', office: 'urn:oasis:names:tc:opendocument:xmlns:office:1.0', table: 'urn:oasis:names:tc:opendocument:xmlns:table:1.0', xml: 'http://www.w3.org/XML/1998/namespace',
};
const at = (el: Element | null | undefined, ns: keyof typeof O, n: string) => el?.getAttributeNS(O[ns], n) ?? null;
const ch = (el: Element | null | undefined, n: string) => (el ? [...el.children].filter((c) => c.localName === n) : []);
const ch1 = (el: Element | null | undefined, n: string) => ch(el, n)[0];
const all = (el: Element | Document | null | undefined, n: string) => (el ? [...el.getElementsByTagName('*')].filter((c) => c.localName === n) : []);

/** Longueur ODF (cm, mm, in, pt, px) en pixels. */
function len(v: string | null | undefined): number {
  if (!v) return 0;
  const m = /^(-?[\d.]+)\s*(cm|mm|in|pt|pc|px)?$/.exec(v.trim());
  if (!m) return 0;
  const n = parseFloat(m[1]);
  return n * ({ cm: 96 / 2.54, mm: 96 / 25.4, in: 96, pt: 96 / 72, pc: 16, px: 1 }[m[2] ?? 'cm'] ?? 1);
}

interface Props { [k: string]: string }
/** Styles : propriétés à plat (graphique, paragraphe, texte), avec l'héritage par style parent. */
class StyleBook {
  private map = new Map<string, Element>();
  private cache = new Map<string, Props>();
  add(root: Element | undefined) {
    for (const s of ch(root, 'style')) { const n = at(s, 'style', 'name'); if (n) this.map.set(`${at(s, 'style', 'family')}|${n}`, s); }
  }
  list = new Map<string, Element>();
  addLists(root: Element | undefined) { for (const s of ch(root, 'list-style')) { const n = at(s, 'style', 'name'); if (n) this.list.set(n, s); } }
  el(family: string, name: string | null) { return name ? this.map.get(`${family}|${name}`) : undefined; }
  props(family: string, name: string | null): Props {
    if (!name) return {};
    const k = `${family}|${name}`;
    const hit = this.cache.get(k);
    if (hit) return hit;
    const s = this.map.get(k);
    let out: Props = {};
    if (s) {
      out = { ...this.props(family, at(s, 'style', 'parent-style-name')) };
      for (const p of s.children) for (const a of p.attributes) out[a.localName] = a.value;
      for (const p of s.children) for (const ls of ch(p, 'list-style')) this.list.set(`${name}#`, ls);
    }
    this.cache.set(k, out);
    return out;
  }
}

export async function readOdp(data: ArrayBuffer): Promise<{ pres: Presentation; warnings: string[] }> {
  const zip = await JSZip.loadAsync(data);
  const warnings = new Set<string>();
  const parse = async (p: string) => { const f = zip.file(p); return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; };
  const content = await parse('content.xml');
  if (!content) throw new Error($L('Ce fichier ne contient pas de présentation.'));
  const styles = await parse('styles.xml');
  // Les styles automatiques des deux fichiers portent souvent les mêmes noms (gr1, P1…) : un jeu pour les diapositives, un pour le masque.
  const bookOf = (docs: (Document | null)[]) => {
    const b = new StyleBook();
    for (const d of docs) for (const sec of ['styles', 'automatic-styles']) for (const r of all(d, sec)) { b.add(r); b.addLists(r); }
    return b;
  };
  const slideBook = bookOf([styles, content]), masterBook = bookOf([styles]);
  let book = slideBook;
  const media = new Map<string, string>();
  const avIds = new Map<string, string>();
  const mediaUrl = async (p: string): Promise<string | null> => {
    const path = p.replace(/^\.\//, '');
    if (media.has(path)) return media.get(path)!;
    const f = zip.file(path);
    if (!f) return null;
    const mime = mimeOf(path);
    if (mime === 'image/emf' || mime === 'image/wmf' || mime === 'image/svm') { warnings.add($L('certaines images (EMF, WMF) ne peuvent pas être affichées')); return null; }
    const url = bytesToDataUrl(await f.async('uint8array'), mime);
    media.set(path, url);
    return url;
  };
  const named = (kind: string, name: string | undefined) => all(styles, kind).concat(all(content, kind)).find((g) => at(g, 'draw', 'name') === name);
  const bgOfProps = async (p: Props): Promise<Background | undefined> => {
    if (p.fill === 'solid' && p['fill-color']) return { type: 'color', color: p['fill-color'].toUpperCase() };
    if (p.fill === 'gradient') {
      const g = named('gradient', p['fill-gradient-name']);
      if (g) return { type: 'gradient', from: (at(g, 'draw', 'start-color') ?? '#FFFFFF').toUpperCase(), to: (at(g, 'draw', 'end-color') ?? '#FFFFFF').toUpperCase(), angle: (((180 - parseFloat(at(g, 'draw', 'angle') ?? '0') / 10) % 360) + 360) % 360 };
    }
    if (p.fill === 'bitmap') {
      const g = named('fill-image', p['fill-image-name']);
      const href = g ? at(g, 'xlink', 'href') : null;
      const url = href ? await mediaUrl(href) : null;
      if (url) return { type: 'image', src: url };
    }
    return undefined;
  };

  // ----- Format -----
  const pres0 = all(content, 'presentation')[0];
  const pagesEl = ch(pres0, 'page');
  const masterEls = all(styles, 'master-page');
  const masterOf = (name: string | null) => masterEls.find((m) => at(m, 'style', 'name') === name) ?? masterEls[0];
  const plOf = (m: Element | undefined) => all(styles, 'page-layout').find((p) => at(p, 'style', 'name') === at(m, 'style', 'page-layout-name'));
  const pl = ch1(plOf(masterOf(at(pagesEl[0], 'draw', 'master-page-name'))), 'page-layout-properties');
  const pw = len(at(pl, 'fo', 'page-width')) || 1280, phh = len(at(pl, 'fo', 'page-height')) || 720;
  const size: SlideSize = pw / phh < 1.55 ? '4:3' : '16:9';
  const { w: W, h: H } = SIZES[size];
  const kx = W / pw, ky = H / phh;

  // ----- Thème -----
  const perso = (at(pagesEl[0], 'draw', 'master-page-name') ?? '').startsWith('diapo-perso');
  const firstMaster = perso ? 'diapo-perso' : at(pagesEl[0], 'draw', 'master-page-name') ?? '';
  const pageIds = new Map(pagesEl.map((p, i) => [at(p, 'draw', 'name') ?? `page${i + 1}`, uid('s')]));
  const slideIds = [...pagesEl].map((p, i) => pageIds.get(at(p, 'draw', 'name') ?? `page${i + 1}`)!);
  /** Lien d'une adresse ODF : « #page3 » ou un site. */
  const linkOf = (href: string | null): Link | undefined => {
    if (!href) return undefined;
    if (href.startsWith('#')) {
      const n = decodeURIComponent(href.slice(1)), id = pageIds.get(n) ?? slideIds[Number(/^(?:page|slide|diapo)\s*(\d+)$/i.exec(n)?.[1] ?? 0) - 1];
      return id ? { slide: id } : undefined;
    }
    const url = cleanUrl(href);
    return url ? { url } : undefined;
  };
  const knownKey = /^diapo-(.+?)(-titre)?$/.exec(firstMaster)?.[1];
  const known = THEMES.find((t) => t.key === knownKey);
  const masterName = at(masterOf(firstMaster), 'style', 'name') ?? '';
  const pstyle = (cls: string) => masterBook.props('presentation', `${masterName}-${cls}`);
  const masterBg = await bgOfProps(masterBook.props('drawing-page', at(masterOf(firstMaster), 'draw', 'style-name'))) ?? { type: 'color', color: '#FFFFFF' } as Background;
  // Styles des espaces réservés du masque (LibreOffice : <masque>-title ; PowerPoint : style du cadre).
  const frameProps = (cls: string, mName: string | null = firstMaster): Props => {
    const fr = all(masterOf(mName), 'frame').find((f) => at(f, 'pres', 'class') === cls);
    if (!fr) return {};
    const p = { ...masterBook.props('presentation', at(fr, 'pres', 'style-name')), ...masterBook.props('graphic', at(fr, 'draw', 'style-name')) };
    const para = all(fr, 'p')[0], span = all(fr, 'span')[0];
    return { ...p, ...masterBook.props('paragraph', at(para, 'text', 'style-name')), ...masterBook.props('text', at(span, 'text', 'style-name')) };
  };
  const tP = { ...frameProps('title'), ...pstyle('title') }, oP = { ...frameProps('outline'), ...pstyle('outline1') };
  const dflt = (() => { const d = all(styles, 'default-style').find((s) => at(s, 'style', 'family') === 'graphic'); const o: Props = {}; for (const p of d?.children ?? []) for (const a of p.attributes) o[a.localName] = a.value; return o; })();
  const ct: CustomTheme = known ? { ...known } : {
    name: masterOf(firstMaster)?.getAttributeNS(O.style, 'display-name') || masterName || $L('Thème du fichier'),
    heading: (tP['font-family'] ?? dflt['font-family'] ?? 'Liberation Sans').replace(/'/g, ''), body: (oP['font-family'] ?? dflt['font-family'] ?? 'Liberation Sans').replace(/'/g, ''),
    bg: masterBg, title: (tP.color ?? '#000000').toUpperCase(), text: (oP.color ?? dflt.color ?? '#000000').toUpperCase(),
    accents: ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'],
  };
  if (!known) {
    // Accents et nom du thème : le format ne les prévoit pas, Diapo les note dans les propriétés du document.
    const note = all(await parse('meta.xml'), 'user-defined').find((n) => n.getAttribute('meta:name') === 'diapo-theme')?.textContent;
    try {
      const m = JSON.parse(note ?? '{}') as { name?: string; accents?: string[] };
      if (m.accents?.length && m.accents.every((a) => /^#[0-9a-f]{6}$/i.test(a))) ct.accents = m.accents;
      if (typeof m.name === 'string') ct.name = m.name;
    } catch { /* propriété étrangère */ }
  }

  // ----- Texte -----
  const runOf = (p: Props): Partial<Run> => {
    const r: Partial<Run> = {};
    if (p['font-size'] && !/%$/.test(p['font-size'])) r.size = Math.round(((len(p['font-size']) * 72) / 96) * 2) / 2;
    if (p.color) r.color = p.color.toUpperCase();
    if (p['font-family']) r.font = p['font-family'].replace(/'/g, '');
    else if (p['font-name']) r.font = p['font-name'];
    if (p['font-weight'] === 'bold' || Number(p['font-weight']) >= 600) r.b = true;
    if (p['font-style'] === 'italic' || p['font-style'] === 'oblique') r.i = true;
    if (p['text-underline-style'] && p['text-underline-style'] !== 'none') r.u = true;
    if (p['text-line-through-style'] && p['text-line-through-style'] !== 'none') r.s = true;
    if (p['background-color'] && p['background-color'] !== 'transparent') r.hl = p['background-color'].toUpperCase();
    return r;
  };
  const ALIGN: Record<string, Para['align']> = { start: 'left', left: 'left', center: 'center', end: 'right', right: 'right', justify: 'justify' };
  const readParas = (box: Element, inherited: Partial<Run>) => {
    const paras: Para[] = [];
    const inline = (node: Node, base: Partial<Run>, out: Run[]) => {
      for (const n of node.childNodes) {
        if (n.nodeType === 3) { const tx = (n.textContent ?? '').replace(/\s+/g, ' '); if (tx) out.push({ ...base, text: tx } as Run); continue; }
        if (n.nodeType !== 1) continue;
        const e = n as Element;
        const ln = e.localName;
        if (ln === 'span' || ln === 'a') inline(e, { ...(ln === 'a' && linkOf(at(e, 'xlink', 'href')) ? { href: hrefOf(linkOf(at(e, 'xlink', 'href'))!) } : {}), ...base, ...runOf(book.props('text', at(e, 'text', 'style-name'))) }, out);
        else if (ln === 's') out.push({ ...base, text: ' '.repeat(Number(at(e, 'text', 'c') ?? 1)) } as Run);
        else if (ln === 'tab') out.push({ ...base, text: '\t' } as Run);
        else if (ln === 'line-break') out.push({ text: '', br: true });
        else if (['page-number', 'date', 'time', 'title', 'sender-name', 'page-count'].includes(ln)) out.push({ ...base, text: e.textContent ?? '' } as Run);
        else if (!['annotation', 'bookmark', 'bookmark-start', 'bookmark-end', 'soft-page-break'].includes(ln)) inline(e, base, out);
      }
    };
    const walk = (el: Element, level: number, list: Para['list'], listName: string | null) => {
      for (const n of el.children) {
        const ln = n.localName;
        if (ln === 'p' || ln === 'h') {
          const pp = book.props('paragraph', at(n, 'text', 'style-name'));
          const runs: Run[] = [];
          inline(n, runOf(pp), runs);
          // Premier et dernier espaces d'un paragraphe : ignorés, comme à l'affichage.
          if (runs[0] && !runs[0].br) runs[0].text = runs[0].text.replace(/^ /, '');
          paras.push({ level, list, align: pp['text-align'] ? ALIGN[pp['text-align']] : undefined, runs: runs.filter((r) => r.br || r.text) });
        } else if (ln === 'list') {
          const name = at(n, 'text', 'style-name') ?? listName;
          const depth = list === null ? 0 : level + 1;
          const ls = name ? book.list.get(name) : undefined;
          const lvlEl = ls ? [...ls.children].find((c) => at(c, 'text', 'level') === String(depth + 1)) : undefined;
          const kind: Para['list'] = lvlEl?.localName === 'list-level-style-number' ? 'number' : lvlEl?.localName === 'list-level-style-image' ? 'bullet' : lvlEl && at(lvlEl, 'text', 'bullet-char') === '' ? null : 'bullet';
          for (const item of ch(n, 'list-item').concat(ch(n, 'list-header'))) walk(item, depth, kind ?? (list === null ? null : list), name);
        } else if (ln === 'list-item' || ln === 'section') walk(n, level, list, listName);
      }
    };
    walk(box, 0, null, null);
    void inherited;
    return paras;
  };
  /** Texte d'un cadre : propriétés communes réglées sur l'objet. */
  const textOf = (box: Element, base: Partial<Run>, outline: boolean) => {
    const paras = readParas(box, base);
    const runs = paras.flatMap((p) => p.runs.filter((r) => !r.br && r.text.trim()));
    // Taille, couleur et police : la valeur la plus présente va sur l'objet, les autres restent sur leurs passages.
    const common = <K extends 'size' | 'color' | 'font'>(k: K, orig: Run[K] | undefined): Run[K] | undefined => {
      const w = new Map<Run[K] | undefined, number>();
      for (const r of runs) { const v = r[k] ?? orig; w.set(v, (w.get(v) ?? 0) + r.text.length); }
      let best = orig, max = -1;
      for (const [v, n] of w) if (n > max) { best = v; max = n; }
      if (best === undefined) return orig;
      for (const p of paras) for (const r of p.runs) { const v = r[k] ?? orig; if (v === best || v === undefined) delete r[k]; else r[k] = v as Run[K]; }
      return best;
    };
    const size = common('size', base.size) as number | undefined;
    const color = common('color', base.color) as string | undefined;
    const font = common('font', base.font) as string | undefined;
    const bold = runs.length && runs.every((r) => r.b) ? true : base.b;
    if (bold) for (const p of paras) for (const r of p.runs) delete r.b;
    void outline;
    // Taille d'un niveau imbriqué plus petite que le texte : c'est le défaut du contour, elle n'est pas gardée.
    for (const p of paras) for (const r of p.runs) if (r.size && size && p.level && r.size < size) delete r.size;
    const aligns = new Set(paras.map((p) => p.align ?? 'left'));
    const align = aligns.size === 1 ? [...aligns][0] : undefined;
    const html = parasToHtml(paras.map((p) => ({ ...p, align: align ? undefined : p.align })));
    return { html, empty: !runs.length, size, color, font, bold, align: align as TextEl['align'] };
  };

  // ----- Objets -----
  const boxOf = (e: Element) => {
    let xx = len(at(e, 'svg', 'x')), yy = len(at(e, 'svg', 'y'));
    const w = len(at(e, 'svg', 'width')), hh = len(at(e, 'svg', 'height'));
    let rot = 0;
    const tr = at(e, 'draw', 'transform');
    if (tr) {
      const r = /rotate\s*\(\s*(-?[\d.e-]+)\s*\)/.exec(tr), tl = /translate\s*\(\s*(-?[\d.]+\w*)\s+(-?[\d.]+\w*)\s*\)/.exec(tr);
      const a = r ? -parseFloat(r[1]) : 0;
      if (tl) {
        const tx = len(tl[1]), ty = len(tl[2]);
        // Coin haut-gauche pivoté → centre → position sans rotation.
        const cx = tx + (w / 2) * Math.cos(a) - (hh / 2) * Math.sin(a), cy = ty + (w / 2) * Math.sin(a) + (hh / 2) * Math.cos(a);
        xx = cx - w / 2; yy = cy - hh / 2;
      }
      rot = ((((a * 180) / Math.PI) % 360) + 360) % 360;
      if (Math.abs(rot - Math.round(rot)) < 0.01) rot = Math.round(rot);
    }
    return { x: Math.round(xx * kx), y: Math.round(yy * ky), w: Math.round(w * kx), h: Math.round(hh * ky), rot: rot || undefined };
  };
  const strokeOf = (p: Props): Line | null | undefined => {
    if (p.stroke === 'none') return null;
    if (!p.stroke && !p['stroke-color']) return undefined;
    return { color: (p['stroke-color'] ?? '#000000').toUpperCase(), width: Math.max(0.5, Math.round(len(p['stroke-width'] ?? '0.03cm') * 10) / 10), dash: p.stroke === 'dash' ? (/point|dot/i.test(p['stroke-dash'] ?? '') ? 'dot' : 'dash') : undefined };
  };
  const fillOf = (p: Props): string | null | undefined => {
    if (p.fill === 'none') return null;
    // Presque transparent (ou dégradé de transparence) : sans remplissage.
    if ((p.opacity && parseFloat(p.opacity) < 20) || p['opacity-name']) return null;
    if (p.fill === 'solid' || (!p.fill && p['fill-color'])) return (p['fill-color'] ?? '#729FCF').toUpperCase();
    if (p.fill === 'gradient') {
      const g = named('gradient', p['fill-gradient-name']);
      // Intensités très faibles : façon PowerPoint d'écrire un dégradé presque transparent.
      const inten = Math.max(parseFloat(at(g, 'draw', 'start-intensity') ?? '100'), parseFloat(at(g, 'draw', 'end-intensity') ?? '100'));
      if (inten < 20) return null;
      return (at(g, 'draw', 'start-color') ?? '#729FCF').toUpperCase();
    }
    return undefined;
  };
  /** Action au clic sur un objet. */
  const clickOf = (e: Element): Link | undefined => {
    const l = all(ch1(e, 'event-listeners'), 'event-listener').find((n) => /click/.test(n.getAttribute('script:event-name') ?? ''));
    const act = at(l, 'pres', 'action') ?? '';
    const go = ({ 'next-page': 'next', 'previous-page': 'prev', 'first-page': 'first', 'last-page': 'last' } as Record<string, Link['go']>)[act];
    return go ? { go } : act === 'show' || (l && !act) ? linkOf(at(l, 'xlink', 'href')) : undefined;
  };
  /** Contour d'une forme libre, s'il ne contient que des segments et des courbes. */
  const freeOf = (geo: Element | undefined): ShapeEl['free'] => {
    const d = (at(geo, 'draw', 'enhanced-path') ?? '').replace(/[NFS]/g, ' ').trim(), v = (at(geo, 'svg', 'viewBox') ?? '').split(/\s+/).map(Number);
    if (!/^M[MLCZ\s\d.-]+$/.test(d) || v.length !== 4 || !(v[2] > 0 || v[3] > 0) || v[0] || v[1]) return undefined;
    return { w: v[2], h: v[3], d: d.replace(/([MLC])\s+/g, '$1').replace(/\s+([MLCZ])/g, '$1') };
  };
  const valignOf = (p: Props): TextEl['valign'] => (p['textarea-vertical-align'] === 'middle' ? 'middle' : p['textarea-vertical-align'] === 'bottom' ? 'bottom' : p['textarea-vertical-align'] === 'top' ? 'top' : undefined);

  // Liens, accroches et diagrammes : réglés une fois tous les objets d'une page lus.
  let pending: { e: string; link?: Link; from?: string; to?: string }[] = [];
  let diagrams: Record<string, DiagramData> = {};
  const settle = (out: El[], ids: Map<string, string>) => {
    for (const p of pending) {
      if (p.link) for (const e of out) if (e.id === p.e || e.group?.includes(p.e)) e.link = p.link;
      const e = out.find((k) => k.id === p.e);
      if (e?.type === 'shape' && isLine(e.shape)) for (const k of ['from', 'to'] as const) if (p[k]) attach(e, k, out.find((o) => o.id === ids.get(p[k]!)));
    }
    pending = [];
  };
  const readShapes = async (parent: Element, out: El[], ids: Map<string, string>, inherited: boolean, pageNo: number, flags: { footer: boolean }) => {
    for (const e of parent.children) {
      const ln = e.localName;
      const xid = at(e, 'xml', 'id') ?? at(e, 'draw', 'id');
      const name = at(e, 'draw', 'name') || undefined;
      const cls = at(e, 'pres', 'class');
      // Espace réservé : ce que le cadre ne précise pas vient du cadre correspondant du masque.
      const inheritedPh = cls && !inherited && ['title', 'subtitle', 'outline'].includes(cls) ? frameProps(cls, pageMaster) : {};
      const gp = { ...inheritedPh, ...book.props('presentation', at(e, 'pres', 'style-name')), ...book.props('graphic', at(e, 'draw', 'style-name')) };
      if (ln === 'g' || ln === 'a') {
        if (inherited && name === COMMON) continue;
        const n0 = out.length;
        await readShapes(e, out, ids, inherited, pageNo, flags);
        const made = out.slice(n0), g = made.length > 1 ? uid('g') : made[0]?.id;
        if (!g) continue;
        if (ln === 'g' && made.length > 1) for (const k of made) k.group = [g, ...(k.group ?? [])];
        if (xid) ids.set(xid, g);
        if (ln === 'a') { const link = linkOf(at(e, 'xlink', 'href')); if (link) for (const k of made) k.link ??= link; continue; }
        const mark = ch1(e, 'title')?.textContent ?? '';
        if (mark.startsWith(DIAGRAM_MARK)) {
          try { const d = JSON.parse(mark.slice(DIAGRAM_MARK.length)) as DiagramData; if (typeof d.text === 'string' && /^(org|process|steps|cycle|pyramid|blocks)$/.test(d.kind)) diagrams[g] = { kind: d.kind, text: d.text }; } catch { /* titre ordinaire */ }
        }
        const link = clickOf(e);
        if (link) pending.push({ e: g, link });
        continue;
      }
      if (inherited && (cls || at(e, 'pres', 'placeholder') === 'true')) continue;
      const id = uid();
      if (xid) ids.set(xid, id);
      const link = clickOf(e), from = at(e, 'draw', 'start-shape') ?? undefined, to = at(e, 'draw', 'end-shape') ?? undefined;
      const back = !!gp['marker-start'] && !gp['marker-end'];
      if (link || from || to) pending.push(back ? { e: id, link, from: to, to: from } : { e: id, link, from, to });
      if (ln === 'frame') {
        const b = boxOf(e);
        const img = ch1(e, 'image'), tb = ch1(e, 'text-box'), tbl = ch1(e, 'table'), obj = ch1(e, 'object') ?? ch1(e, 'object-ole');
        if (cls && ['footer', 'page-number', 'date-time', 'header'].includes(cls)) {
          footer ??= {};
          if (!inherited) flags.footer = true;
          if (cls === 'page-number') footer.number = true;
          else if (cls === 'date-time') footer.date = true;
          else if (cls === 'footer') { const tx = (tb?.textContent ?? '').trim(); if (tx) footer.text = tx; }
          continue;
        }
        const plug = ch1(e, 'plugin');
        if (plug && !inherited) {
          const path = (at(plug, 'xlink', 'href') ?? '').replace(/^\.\//, '');
          const file = path ? zip.file(path) : null;
          if (file) {
            const mime = avMime(path);
            if (!avIds.has(path)) avIds.set(path, putAv(new Blob([await file.async('arraybuffer')], { type: mime }), mime));
            const pic = img ? at(img, 'xlink', 'href') : null;
            const param = (n: string) => [...plug.children].find((k) => at(k, 'draw', 'name') === n)?.getAttribute('draw:value');
            const db = Number(param('VolumeDB') ?? 0);
            const me: MediaEl = { id, type: 'media', kind: mime.startsWith('audio') ? 'audio' : 'video', media: avIds.get(path)!, poster: (pic ? await mediaUrl(pic) : null) ?? '', x: b.x, y: b.y, w: b.w, h: b.h, rot: b.rot, name,
              alt: ch1(e, 'desc')?.textContent || undefined, loop: param('Loop') === 'true' || undefined, volume: param('Mute') === 'true' ? 0 : db < 0 ? 10 ** (db / 20) : undefined };
            const title = ch1(e, 'title')?.textContent ?? '';
            if (title.startsWith(AV_MARK)) { try { Object.assign(me, JSON.parse(title.slice(AV_MARK.length))); } catch { /* titre ordinaire */ } }
            const url = getAv(me.media)!.url;
            const p = me.dur && me.poster ? null : await probeAv(url, me.kind).catch(() => null);
            me.dur ??= p?.dur;
            me.poster ||= p?.poster ?? audioIcon();
            if (!p && !me.dur) warnings.add($L('« {0} » est dans un format que cet appareil ne lit pas (il est conservé)', name ?? $L('un média')));
            out.push(me);
            continue;
          }
          warnings.add($L('certaines vidéos ou sons sont liés à un fichier extérieur'));
        }
        if (obj && ch1(e, 'object') && !inherited) {
          const dir = (at(obj, 'xlink', 'href') ?? '').replace(/^\.\//, '').replace(/\/$/, ''), xml = dir ? await zip.file(`${dir}/content.xml`)?.async('string') : undefined;
          const read = xml ? await readChartOdf(xml).catch(() => null) : null;
          if (read) {
            const { mixed: _m, ...cc } = read, ce: ChartEl = { id, type: 'chart', ...cc, x: b.x, y: b.y, w: b.w, h: b.h, name }, alt = ch1(e, 'desc')?.textContent || undefined;
            if (ce.color && ce.color === ct.text.toUpperCase()) delete ce.color;
            if (alt && alt !== chartSummary(ce)) ce.alt = alt;
              // Couleurs du thème : elles suivent un changement de thème.
              chartPalette(ct).forEach((c, k) => { if (ce.series[k]?.color?.toUpperCase() === c.toUpperCase()) delete ce.series[k].color; });
            out.push(ce);
            continue;
          }
        }
        if (img && !tbl) {
          const href = at(img, 'xlink', 'href');
          let src = href ? await mediaUrl(href) : null;
          if (!src) { const bin = ch1(img, 'binary-data')?.textContent; if (bin) src = `data:image/png;base64,${bin.replace(/\s+/g, '')}`; }
          if (!src) continue;
          const title = ch1(e, 'title')?.textContent ?? '';
          let fx: PicFx | null = null, w = b.w, hh = b.h;
          if (title.startsWith(PIC_MARK)) {
            try {
              const m = JSON.parse(title.slice(PIC_MARK.length)) as { fx?: PicFx; w?: number; h?: number; orig?: string };
              const orig = m.orig ? await mediaUrl(`Pictures/${m.orig}`) : null;
              if (orig) { src = orig; fx = m.fx ?? null; w = m.w ?? w; hh = m.h ?? hh; }
            } catch { /* titre ordinaire */ }
          }
          // Rognage (fo:clip) : gardé comme réglage de l'image.
          const clip = gp.clip && /rect\(([^)]+)\)/.exec(gp.clip);
          if (clip && !fx) {
            const [t0, r0, b0, l0] = clip[1].split(/[ ,]+/).map(len);
            if (t0 || r0 || b0 || l0) warnings.add($L('le rognage de certaines images n’est pas repris'));
          }
          const pe: PicEl = { id, type: 'image', src, x: b.x, y: b.y, w, h: hh, rot: b.rot, fx, alt: ch1(e, 'desc')?.textContent || undefined, name, ph: cls === 'graphic' ? undefined : undefined };
          out.push(pe);
          continue;
        }
        if (tbl) {
          const rows: string[][] = [];
          for (const r of all(tbl, 'table-row')) rows.push(ch(r, 'table-cell').concat(ch(r, 'covered-table-cell')).map((cc) => all(cc, 'p').map((p) => p.textContent ?? '').join('\n')));
          const ncol = Math.max(1, ...rows.map((r) => r.length));
          for (const r of rows) while (r.length < ncol) r.push('');
          const colW = all(tbl, 'table-column').flatMap((cc) => Array(Number(at(cc, 'table', 'number-columns-repeated') ?? 1)).fill(len(book.props('table-column', at(cc, 'table', 'style-name'))['column-width']) || 1));
          const fs = all(tbl, 'p').map((p) => book.props('paragraph', at(p, 'text', 'style-name'))['font-size']).find(Boolean);
          out.push({ id, type: 'table', x: b.x, y: b.y, w: b.w, h: b.h, rows, cols: colW.length === ncol ? colW : Array(ncol).fill(1),
            header: at(tbl, 'table', 'use-first-row-styles') === 'true' || !!tbl.querySelector('table-header-rows'), banded: at(tbl, 'table', 'use-banding-rows-styles') === 'true', size: fs ? parseFloat(fs) : 18, name });
          continue;
        }
        if (obj) { warnings.add($L('certains objets incorporés ne sont pas pris en charge')); continue; }
        if (!tb) continue;
        const ph: Placeholder | undefined = cls === 'title' ? (pageLayoutTitle ? 'ctrTitle' : 'title') : cls === 'subtitle' ? 'subTitle'
          : cls === 'outline' ? (out.some((o) => o.type === 'text' && o.ph === 'body') ? 'body2' : 'body') : undefined;
        const base = runOf(gp);
        const t = textOf(tb, base, cls === 'outline');
        if (ph && t.empty && at(e, 'pres', 'placeholder') !== 'true' && !cls) continue;
        const onT = pageLayoutTitle;
        const defColor = ph === 'title' || ph === 'ctrTitle' ? (onT && ct.titleOnTitle) || ct.title : (onT && ct.textOnTitle) || ct.text;
        const te: TextEl = { id, type: 'text', ph, x: b.x, y: b.y, w: b.w, h: b.h, rot: b.rot, html: t.empty ? (ph === 'body' || ph === 'body2' ? '<ul><li><p></p></li></ul>' : '<p></p>') : t.html,
          size: t.size, bold: t.bold || undefined, align: t.align, valign: valignOf(gp), autofit: gp['fit-to-size'] === 'shrink-to-fit' || gp['shrink-to-fit'] === 'true' || undefined, name };
        if (t.font && t.font !== (ph === 'title' || ph === 'ctrTitle' ? ct.heading : ct.body)) te.font = t.font;
        if (t.color && t.color.toUpperCase() !== defColor.toUpperCase()) te.color = t.color;
        if (!ph) { const f = fillOf(gp); if (f) te.fill = f; const l = strokeOf(gp); if (l) te.line = l; }
        out.push(te);
        continue;
      }
      if (ln === 'custom-shape' || ln === 'rect' || ln === 'ellipse' || ln === 'circle' || ln === 'polygon' || ln === 'path' || ln === 'polyline' || ln === 'regular-polygon') {
        const b = boxOf(e);
        const geo = ch1(e, 'enhanced-geometry');
        const type = at(geo, 'draw', 'type') ?? (ln === 'rect' ? 'rectangle' : ln === 'ellipse' || ln === 'circle' ? 'ellipse' : '');
        let shape: ShapeKind = FROM_ODF[type] ?? (type.startsWith('ooxml-') ? type.slice(6) as ShapeKind : guessShape(name ?? '', at(geo, 'draw', 'enhanced-path') ?? ''));
        const free = !FROM_ODF[type] && !type.startsWith('ooxml-') && shape === 'rect' && !/^rectangle\b/i.test(name ?? '') ? freeOf(geo) : undefined;
        if (!free && !FROM_ODF[type] && !type.startsWith('ooxml-') && shape === 'rect' && !/rect/i.test(name ?? '')) warnings.add($L('certaines formes sont simplifiées'));
        if (ln === 'rect' && at(e, 'draw', 'corner-radius')) shape = 'roundRect';
        const t = textOf(e, runOf(gp), false);
        out.push({ id, type: 'shape', shape, x: b.x, y: b.y, w: b.w, h: b.h, rot: b.rot, flipH: at(geo, 'draw', 'mirror-horizontal') === 'true' || undefined, flipV: at(geo, 'draw', 'mirror-vertical') === 'true' || undefined,
          fill: fillOf(gp) ?? null, line: strokeOf(gp) ?? null, shadow: gp.shadow === 'visible' || undefined, html: t.empty ? '' : t.html,
          size: t.size, color: t.color ?? '#000000', font: t.font && t.font !== ct.body ? t.font : undefined, bold: t.bold || undefined, align: t.align ?? 'center', valign: valignOf(gp) ?? 'middle', name, ...(free ? { free } : {}) } as ShapeEl);
        continue;
      }
      if (ln === 'line' || ln === 'connector') {
        const x1 = len(at(e, 'svg', 'x1')) * kx, y1 = len(at(e, 'svg', 'y1')) * ky, x2 = len(at(e, 'svg', 'x2')) * kx, y2 = len(at(e, 'svg', 'y2')) * ky;
        const start = !!gp['marker-start'], end = !!gp['marker-end'];
        const shape: ShapeKind = start && end ? 'doubleArrow' : start || end ? 'arrow' : 'line';
        // La flèche est au bout (x2, y2) : une flèche au début inverse la ligne.
        const [ax, ay, bx, by] = start && !end ? [x2, y2, x1, y1] : [x1, y1, x2, y2];
        // Connecteur en angle : le premier segment de son tracé dit s'il part à l'horizontale ou à la verticale.
        const d = at(e, 'svg', 'd') ?? '', m = /^m\s*-?[\d.]+[\s,]+-?[\d.]+\s*([hvl])/i.exec(d.trim());
        const bent = ln === 'connector' && ['standard', 'lines', 'curve', null].includes(at(e, 'draw', 'type'));
        const elbow = bent ? (/v/i.test(m?.[1] ?? '') || (!m && Math.abs(by - ay) > Math.abs(bx - ax)) ? 'v' as const : 'h' as const) : undefined;
        out.push({ id, type: 'shape', shape, ...(elbow ? { elbow } : {}), x: Math.round(Math.min(ax, bx)), y: Math.round(Math.min(ay, by)), w: Math.round(Math.abs(bx - ax)), h: Math.round(Math.abs(by - ay)),
          flipH: bx < ax || undefined, flipV: by < ay || undefined, html: '', line: strokeOf(gp) ?? { color: '#000000', width: 1 }, name });
        continue;
      }
      if (['plugin', 'media', 'object', 'applet'].includes(ln)) warnings.add($L('les vidéos, sons et objets incorporés ne sont pas pris en charge'));
    }
  };

  // ----- Diapositives -----
  let footer: Presentation['footer'];
  let pageLayoutTitle = false;
  let pageMaster: string | null = firstMaster;
  const footerSeen: [boolean, boolean][] = [];
  const slides: Slide[] = [];
  for (let i = 0; i < pagesEl.length; i++) {
    const pg = pagesEl[i];
    const mName = at(pg, 'draw', 'master-page-name');
    const master = masterOf(mName);
    const plName = at(pg, 'pres', 'presentation-page-layout-name') ?? '';
    const els = [...pg.children];
    const classes = els.map((e) => at(e, 'pres', 'class'));
    const fromName = /^diapo-(\w+)$/.exec(plName)?.[1] as LayoutKey | undefined;
    const layout: LayoutKey = fromName && LAYOUTS.some((l) => l.key === fromName) ? fromName
      : classes.includes('subtitle') ? 'title' : classes.filter((c) => c === 'outline').length >= 2 ? 'twoContent' : classes.includes('title') && classes.includes('outline') ? 'titleContent' : classes.includes('title') ? 'titleOnly' : 'blank';
    pageLayoutTitle = layout === 'title';
    pageMaster = mName;
    const elements: El[] = [];
    const ids = new Map<string, string>();
    const flags = { footer: false };
    diagrams = {};
    await readShapes(pg, elements, ids, false, i + 1, flags);
    settle(elements, ids);
    const under: El[] = [];
    if (!known && !perso && master) { book = masterBook; await readShapes(master, under, new Map(), true, i + 1, { footer: false }); book = slideBook; }
    footerSeen.push([layout === 'title', flags.footer]);
    // Section : le titre est l'espace réservé « titre » et le reste du texte, le corps.
    const dp = book.props('drawing-page', at(pg, 'draw', 'style-name'));
    let bg = await bgOfProps(dp);
    pending = [];
    if (!bg && !perso && mName !== firstMaster) bg = await bgOfProps(masterBook.props('drawing-page', at(master, 'draw', 'style-name')));
    // Transition.
    let transition: Transition | undefined;
    if (dp.type || dp['transition-type'] === 'automatic') {
      const type = dp.type ?? '';
      const map: Record<string, Transition['effect']> = { fade: 'fade', pushWipe: 'push', barWipe: 'wipe', slideWipe: 'cover', irisWipe: 'zoom', barnDoorWipe: 'split', fanWipe: 'wipe', clockWipe: 'wipe', ellipseWipe: 'zoom', randomBarWipe: 'wipe', checkerBoardWipe: 'fade', dissolve: 'fade', zoom: 'zoom' };
      const sp = dp['transition-speed'];
      const durM = /([\d.]+)s/.exec(dp.dur ?? '');
      const advM = /PT(?:(\d+)M)?([\d.]+)S/.exec(dp.duration ?? '');
      transition = { effect: type ? map[type] ?? 'fade' : 'none', dur: durM ? parseFloat(durM[1]) * 1000 : sp === 'fast' ? 400 : sp === 'slow' ? 1200 : 700,
        advance: dp['transition-type'] === 'automatic' && advM ? (Number(advM[1] ?? 0) * 60 + parseFloat(advM[2])) * 1000 : undefined };
    }
    // Animations : entrées, sorties, trajectoires.
    let order = 0;
    for (const par of all(pg, 'par')) {
      const kind = ({ entrance: 'anim', exit: 'exit', 'motion-path': 'motion' } as Record<string, CueKind>)[par.getAttributeNS(O.pres, 'preset-class') ?? ''];
      if (!kind) continue;
      const tg = [...par.getElementsByTagName('*')].map((n) => n.getAttributeNS(O.smil, 'targetElement')).find(Boolean);
      const on = ids.get(tg ?? ''), els = elements.filter((e) => (e.id === on || e.group?.includes(on ?? '-')) && !e[kind]);
      const path = kind === 'motion' ? at(all(par, 'animateMotion')[0], 'svg', 'path')?.replace(/[^MLCZEmlcz0-9.\-\s,e]/g, '').trim() : undefined;
      if (!els.length || (kind === 'motion' && !path)) continue;
      const preset = par.getAttributeNS(O.pres, 'preset-id') ?? '';
      const sub = par.getAttributeNS(O.pres, 'preset-sub-type') ?? '';
      const effect: Anim['effect'] = preset.includes('appear') ? 'appear' : preset.includes('fly-in') || preset.includes('fly') ? ({ 'from-top': 'flyTop', 'from-left': 'flyLeft', 'from-right': 'flyRight' } as Record<string, Anim['effect']>)[sub.replace(/^to-/, 'from-')] ?? 'flyBottom'
        : preset.includes('zoom') || preset.includes('grow') || preset.includes('expand') ? 'zoom' : preset.includes('wipe') || preset.includes('venetian') || preset.includes('box') ? 'wipe' : 'fade';
      const node = par.getAttributeNS(O.pres, 'node-type');
      const durs = [...par.getElementsByTagName('*')].map((n) => /([\d.]+)s/.exec(n.getAttributeNS(O.smil, 'dur') ?? '')).filter(Boolean).map((m) => parseFloat(m![1]) * 1000).filter((d) => d > 5);
      els.forEach((el, k) => {
        const cue: Cue = { order: ++order, trigger: k || node === 'with-previous' ? 'with' : node === 'after-previous' ? 'after' : 'click', dur: durs.length ? Math.max(...durs) : 500 };
        if (kind === 'motion') el.motion = { path: path!, ...cue }; else el[kind] = { effect, ...cue };
      });
    }
    // Notes.
    const notesFrame = all(ch1(pg, 'notes'), 'frame').find((f) => at(f, 'pres', 'class') === 'notes');
    const notes = notesFrame ? ch(ch1(notesFrame, 'text-box'), 'p').map((p) => p.textContent ?? '').join('\n').trim() : '';
    const slide: Slide = { id: slideIds[i], layout, elements, notes, bg, transition, hidden: dp.visibility === 'hidden' || undefined, under: under.length ? under : undefined, ...(Object.keys(diagrams).length ? { diagrams } : {}) };
    reroute(slide);
    slides.push(slide);
  }
  // Masque fait dans Diapo : une page maîtresse par disposition.
  if (perso) {
    book = masterBook;
    const master: NonNullable<CustomTheme['master']> = { size, all: [], layouts: {} };
    for (const m of masterEls) {
      const name = at(m, 'style', 'name') ?? '', key = LAYOUTS.find((l) => name === `diapo-perso-${l.key}`)?.key;
      const common = ch(m, 'g').find((g) => at(g, 'draw', 'name') === COMMON), ids = new Map<string, string>();
      if (common && !master.all.length) { await readShapes(common, master.all, ids, true, 1, { footer: false }); settle(master.all, ids); }
      if (!key) continue;
      const under: El[] = [], uids = new Map<string, string>();
      await readShapes(m, under, uids, true, 1, { footer: false });
      settle(under, uids);
      const frames = ch(m, 'frame').flatMap((f) => { const t = ch1(f, 'title')?.textContent ?? ''; try { return t.startsWith(FRAME_MARK) ? [JSON.parse(t.slice(FRAME_MARK.length)) as Frame] : []; } catch { return []; } });
      const bg = await bgOfProps(book.props('drawing-page', at(m, 'draw', 'style-name')));
      master.layouts[key] = { frames, under, ...(bg && JSON.stringify(bg).toUpperCase() !== JSON.stringify(ct.bg).toUpperCase() ? { bg } : {}), ...(common ? {} : { plain: true }) };
    }
    if (!master.all.length) for (const l of Object.values(master.layouts)) delete l.plain;
    ct.master = master;
    // Couleur et police déjà données par l'emplacement : elles ne sont pas répétées sur chaque texte.
    for (const s of slides) for (const e of s.elements) if (e.type === 'text' && e.ph) {
      const f = master.layouts[s.layout]?.frames.find((k) => k.ph === e.ph);
      if (f?.color && e.color?.toUpperCase() === f.color.toUpperCase()) delete e.color;
      if (f?.font && e.font === f.font) delete e.font;
    }
  }
  if (!slides.length) slides.push({ id: uid('s'), layout: 'title', elements: [], notes: '' });
  if (footer && footerSeen.some(([t, f]) => t && !f) && footerSeen.some(([t, f]) => !t && f)) footer.notOnTitle = true;
  const p: Presentation = { size, theme: known ? known.key : 'custom', slides, footer, customTheme: known ? undefined : ct };
  if (!perso) for (const s of slides) {
    const def = known ? (s.layout === 'title' && known.titleBg ? known.titleBg : known.bg) : ct.bg;
    if (s.bg && JSON.stringify(s.bg).toUpperCase() === JSON.stringify(def).toUpperCase()) delete s.bg;
  }
  if (known) {
    const o: Presentation['themeOverride'] = {};
    if (tP['font-family'] && tP['font-family'].replace(/'/g, '') !== known.heading) o.heading = tP['font-family'].replace(/'/g, '');
    if (oP['font-family'] && oP['font-family'].replace(/'/g, '') !== known.body) o.body = oP['font-family'].replace(/'/g, '');
    if (Object.keys(o).length) p.themeOverride = o;
  }
  return { pres: p, warnings: [...warnings] };
}
