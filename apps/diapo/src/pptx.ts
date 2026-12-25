// Présentations PowerPoint (.pptx, Office Open XML) : écriture et lecture.
// Écriture : un masque et six dispositions tirés du thème, les diapositives, les notes, les transitions et les animations d'entrée.
// Lecture : héritage masque › disposition › diapositive pour les positions, le texte et les fonds ; formes, images,
// tableaux, groupes (aplatis), notes, transitions, animations.
// SPDX-License-Identifier: MPL-2.0
import { $L, locale } from '@suite/ui/i18n';
import JSZip from 'jszip';
import { bakePicture, drawingMlFx, hasFx, type PicFx } from '@suite/ui';
import { LAYOUTS, THEMES, layoutFrames, linkColor, scaleEl, themeOf, type Theme } from './design';
import { attach, bounds, connectorEnds, isGroup, setEnds, tree, type Node } from './groups';
import { cleanUrl, hrefOf, resolveLink, textLink } from './links';
import { animGroups, durOf, isLoop, samplePath, starts, type CueKind, type Item } from './timeline';
import {
  SIZES, emptyHtml, uid, type Anchor, type Anim, type Background, type Cue, type DiagramData, type Frame, type Link, type Motion, type CustomTheme, type El, type LayoutKey, type Line, type MediaEl, type PicEl, type Placeholder,
  type Presentation, type ShapeEl, type ShapeKind, type Slide, type SlideSize, type TableEl, type TextEl, type Transition, type ChartEl } from './model';
import { htmlToParas, parasToHtml, type Para, type Run } from './richtext';
import { isLine } from './shapes';
import { chartPalette, chartPptx, chartSummary, readChartPart } from './chart';
import { bytesToDataUrl, dataUrlBytes, mimeOf } from './media';
import { mix } from './render';
import { audioIcon, avExt, avMime, getAv, probeAv, putAv } from './av';

const EMU = 9525;
const emu = (px: number) => Math.round(px * EMU);
const x = (s: string | number) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const hex = (c: string) => c.replace('#', '').toUpperCase();
const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** Préfixe du titre d'une image retouchée par Diapo (réglages et image d'origine). */
export const PIC_MARK = 'diapo-img:';
/** Préfixe du titre d'un groupe qui est un diagramme : son type et son plan. */
export const DIAGRAM_MARK = 'diapo-diagramme:';

const LAYOUT_TYPE: Record<LayoutKey, string> = { title: 'title', titleContent: 'obj', section: 'secHead', twoContent: 'twoObj', titleOnly: 'titleOnly', blank: 'blank' };
const LAYOUT_NAME: Record<LayoutKey, string> = { title: 'Title Slide', titleContent: 'Title and Content', section: 'Section Header', twoContent: 'Two Content', titleOnly: 'Title Only', blank: 'Blank' };

// =====================================================================================
// Écriture
// =====================================================================================

interface Rel { id: string; type: string; target: string; ext?: boolean }
function rels(list: Rel[]): string {
  return `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map((r) =>
    `<Relationship Id="${r.id}" Type="${r.type.startsWith('http') ? r.type : `${REL}/${r.type}`}" Target="${x(r.target)}"${r.ext ? ' TargetMode="External"' : ''}/>`).join('')}</Relationships>`;
}

function fillXml(c: string | null | undefined, def?: string): string {
  if (c === null) return '<a:noFill/>';
  if (c === undefined) return def ?? '';
  return `<a:solidFill><a:srgbClr val="${hex(c)}"/></a:solidFill>`;
}
function lineXml(l: Line | null | undefined, def: string, ends = ''): string {
  if (l === null) return '<a:ln><a:noFill/></a:ln>';
  if (!l) return def;
  const dash = l.dash === 'dash' ? '<a:prstDash val="dash"/>' : l.dash === 'dot' ? '<a:prstDash val="sysDot"/>' : '';
  return `<a:ln w="${emu(l.width)}"><a:solidFill><a:srgbClr val="${hex(l.color)}"/></a:solidFill>${dash}${ends}</a:ln>`;
}
function bgXml(b: Background, rid?: string): string {
  if (b.type === 'color') return `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${hex(b.color)}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`;
  if (b.type === 'gradient') {
    const ang = ((((b.angle - 90) % 360) + 360) % 360) * 60000;
    return `<p:bg><p:bgPr><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="${hex(b.from)}"/></a:gs><a:gs pos="100000"><a:srgbClr val="${hex(b.to)}"/></a:gs></a:gsLst><a:lin ang="${ang}" scaled="0"/></a:gradFill><a:effectLst/></p:bgPr></p:bg>`;
  }
  return rid ? `<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="${rid}"/><a:srcRect/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>` : '';
}
const xfrm = (e: { x: number; y: number; w: number; h: number; rot?: number }, flipH?: boolean, flipV?: boolean, tag = 'a:xfrm') =>
  `<${tag}${e.rot ? ` rot="${Math.round(e.rot * 60000)}"` : ''}${flipH ? ' flipH="1"' : ''}${flipV ? ' flipV="1"' : ''}><a:off x="${emu(e.x)}" y="${emu(e.y)}"/><a:ext cx="${emu(Math.max(0, e.w))}" cy="${emu(Math.max(0, e.h))}"/></${tag}>`;

/** Propriétés d'un passage de texte. */
function rPr(r: Partial<Run>, base: { size?: number; color?: string; font?: string; bold?: boolean }, tag = 'a:rPr', ctx?: Ctx): string {
  const size = r.size ?? base.size;
  const color = r.color ?? base.color;
  const font = r.font ?? base.font;
  const b = r.b || base.bold;
  const attrs = [`lang="${locale}"`, size ? `sz="${Math.round(size * 100)}"` : '', b ? 'b="1"' : '', r.i ? 'i="1"' : '', r.u ? 'u="sng"' : '', r.s ? 'strike="sngStrike"' : '', 'dirty="0"'].filter(Boolean).join(' ');
  const inner = (color ? `<a:solidFill><a:srgbClr val="${hex(color)}"/></a:solidFill>` : '') + (r.hl ? `<a:highlight><a:srgbClr val="${hex(r.hl)}"/></a:highlight>` : '')
    + (font ? `<a:latin typeface="${x(font)}"/><a:cs typeface="${x(font)}"/>` : '') + (r.href && ctx && tag === 'a:rPr' ? linkXml(textLink(r.href), ctx) : '');
  return inner ? `<${tag} ${attrs}>${inner}</${tag}>` : `<${tag} ${attrs}/>`;
}
function parasXml(html: string, base: { size?: number; color?: string; font?: string; bold?: boolean; align?: string }, bullets: boolean, ctx?: Ctx): string {
  const paras = htmlToParas(html);
  return paras.map((p) => {
    const algn = { left: 'l', center: 'ctr', right: 'r', justify: 'just' }[(p.align ?? base.align ?? 'left') as 'left'] ?? 'l';
    let ppr: string;
    if (p.list) {
      const mar = 285750 + p.level * 457200;
      ppr = `<a:pPr marL="${mar}" lvl="${Math.min(8, p.level)}" indent="-285750" algn="${algn}">${p.list === 'number' ? '<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/>' : `<a:buFont typeface="Arial" panose="020B0604020202020204"/><a:buChar char="${p.level % 2 ? '–' : '•'}"/>`}</a:pPr>`;
    } else ppr = bullets ? `<a:pPr marL="0" indent="0" algn="${algn}"><a:buNone/></a:pPr>` : `<a:pPr algn="${algn}"/>`;
    const runs = p.runs.map((r) => (r.br ? `<a:br>${rPr(r, base)}</a:br>` : `<a:r>${rPr(r, base, 'a:rPr', ctx)}<a:t>${x(r.text)}</a:t></a:r>`)).join('');
    const last = p.runs.at(-1);
    return `<a:p>${ppr}${runs}${rPr(last ?? {}, base, 'a:endParaRPr')}</a:p>`;
  }).join('');
}
function bodyPr(valign: string | undefined, autofit: boolean | undefined, inset?: boolean): string {
  const anchor = valign === 'middle' ? 'ctr' : valign === 'bottom' ? 'b' : 't';
  return `<a:bodyPr wrap="square" ${inset === false ? 'lIns="0" tIns="0" rIns="0" bIns="0" ' : ''}rtlCol="0" anchor="${anchor}">${autofit ? '<a:normAutofit/>' : '<a:noAutofit/>'}</a:bodyPr>`;
}
function phXml(ph: Placeholder): string {
  switch (ph) {
    case 'title': return '<p:ph type="title"/>';
    case 'ctrTitle': return '<p:ph type="ctrTitle"/>';
    case 'subTitle': return '<p:ph type="subTitle" idx="1"/>';
    case 'body': return '<p:ph idx="1"/>';
    case 'body2': return '<p:ph sz="half" idx="2"/>';
    case 'date': return '<p:ph type="dt" sz="half" idx="10"/>';
    case 'footer': return '<p:ph type="ftr" sz="quarter" idx="11"/>';
    case 'sldNum': return '<p:ph type="sldNum" sz="quarter" idx="12"/>';
  }
}

interface Ctx { media: { name: string; data: Uint8Array | Blob }[]; av?: Map<string, string>; rels: Rel[]; id: number; mediaNo: { n: number }; origNo: { n: number }; spids: Map<string, number>; pres: Presentation }

/** Numéro d'un objet dans la diapositive (donné d'avance : connecteurs et animations y renvoient). */
function spid(id: string, ctx: Ctx): number {
  let n = ctx.spids.get(id);
  if (n === undefined) { n = ctx.id++; ctx.spids.set(id, n); }
  return n;
}
/** Lien (a:hlinkClick) : adresse, diapositive ou déplacement. */
function linkXml(l: Link | null | undefined, ctx: Ctx): string {
  const r = l && resolveLink(l, ctx.pres);
  if (!l || !r) return '';
  const add = (rel: Omit<Rel, 'id'>) => {
    const had = ctx.rels.find((k) => k.type === rel.type && k.target === rel.target);
    if (had) return had.id;
    const id = `rId${ctx.rels.length + 1}`;
    ctx.rels.push({ id, ...rel });
    return id;
  };
  if (r.url) return `<a:hlinkClick r:id="${add({ type: 'hyperlink', target: r.url, ext: true })}"/>`;
  if (r.slide) return `<a:hlinkClick r:id="${add({ type: 'slide', target: `slide${ctx.pres.slides.indexOf(r.slide) + 1}.xml` })}" action="ppaction://hlinksldjump"/>`;
  return `<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=${{ next: 'nextslide', prev: 'previousslide', first: 'firstslide', last: 'lastslide' }[l.go!]}"/>`;
}
/** Nom, description et lien d'un objet. */
const cNvPr = (id: number, attrs: string, l: Link | undefined, ctx: Ctx) => { const k = linkXml(l, ctx); return k ? `<p:cNvPr id="${id}" ${attrs}>${k}</p:cNvPr>` : `<p:cNvPr id="${id}" ${attrs}/>`; };
/** Points de connexion de PowerPoint, dans l'ordre haut, gauche, bas, droite. */
const SITES: Partial<Record<ShapeKind, [number, number, number, number]>> = { ellipse: [0, 2, 4, 6], hexagon: [5, 3, 1, 0], pentagon: [0, 1, 2, 5], octagon: [6, 5, 3, 0], cloud: [3, 2, 1, 0], triangle: [0, 1, 3, 5], rtTriangle: [0, 1, 3, 5], parallelogram: [0, 2, 3, 5], star5: [0, 1, 2, 4] };

async function picXml(e: PicEl, ctx: Ctx): Promise<string> {
  let src = e.src;
  let w = e.w, hh = e.h;
  let title = '';
  if (hasFx(e.fx)) {
    // Image retouchée : effets appliqués aux pixels pour PowerPoint et LibreOffice ; réglages et image d'origine gardés à part.
    const b = await bakePicture(e.src, e.fx, e.w, e.h);
    src = b.url; w = b.w; hh = b.h;
    const o = dataUrlBytes(e.src);
    if (o) {
      const orig = `diapo-orig-${ctx.origNo.n++}.${o.ext}`;
      ctx.media.push({ name: orig, data: o.bytes });
      title = PIC_MARK + JSON.stringify({ fx: e.fx, w: e.w, h: e.h, orig });
    }
  }
  const bin = dataUrlBytes(src);
  if (!bin) return '';
  const name = `image${ctx.mediaNo.n++}.${bin.ext}`;
  ctx.media.push({ name, data: bin.bytes });
  const rid = `rId${ctx.rels.length + 1}`;
  ctx.rels.push({ id: rid, type: 'image', target: `../media/${name}` });
  const id = spid(e.id, ctx);
  return `<p:pic><p:nvPicPr>${cNvPr(id, `name="${x(e.name ?? `Image ${id}`)}"${e.alt ? ` descr="${x(e.alt)}"` : ''}${title ? ` title="${x(title)}"` : ''}`, e.link, ctx)}<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr>${e.ph ? phXml(e.ph) : ''}</p:nvPr></p:nvPicPr>`
    + `<p:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm({ ...e, w, h: hh })}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
}

/** Vidéo ou son : une image d'aperçu, liée au fichier (lien Office 2007 et média Office 2010). */
function mediaXml(e: MediaEl, ctx: Ctx): string {
  const f = getAv(e.media), bin = dataUrlBytes(e.poster);
  if (!f || !bin) return '';
  const pic = `image${ctx.mediaNo.n++}.${bin.ext}`;
  ctx.media.push({ name: pic, data: bin.bytes });
  // Un même fichier utilisé plusieurs fois n'est écrit qu'une fois.
  let file = ctx.av!.get(e.media);
  if (!file) {
    file = `media${ctx.av!.size + 1}.${avExt(f.mime)}`;
    ctx.av!.set(e.media, file);
    ctx.media.push({ name: file, data: f.blob });
  }
  const rel = (type: string, target: string) => { const id = `rId${ctx.rels.length + 1}`; ctx.rels.push({ id, type, target: `../media/${target}` }); return id; };
  const link = rel(e.kind, file), embed = rel('http://schemas.microsoft.com/office/2007/relationships/media', file), img = rel('image', pic);
  const id = spid(e.id, ctx);
  const ms = (s: number) => Math.max(0, Math.round(s * 1000));
  const trim = e.from !== undefined || e.to !== undefined ? `<p14:trim${e.from ? ` st="${ms(e.from)}"` : ''}${e.to !== undefined && e.dur ? ` end="${ms(e.dur - e.to)}"` : ''}/>` : '';
  return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${x(e.name ?? (e.kind === 'video' ? $L('Vidéo {0}', id) : $L('Son {0}', id)))}"${e.alt ? ` descr="${x(e.alt)}"` : ''}><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>`
    + `<p:nvPr><a:${e.kind}File r:link="${link}"/><p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="${embed}">${trim}</p14:media></p:ext></p:extLst></p:nvPr></p:nvPicPr>`
    + `<p:blipFill><a:blip r:embed="${img}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(e)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
}

/** Forme libre : son tracé, en coordonnées entières. */
function custGeom(f: { w: number; h: number; d: string }): string {
  const K = 1000, n = (v: string) => Math.round(Number(v) * K);
  const body = (f.d.match(/[MLCZ][^MLCZ]*/g) ?? []).map((c) => {
    const v = c.slice(1).match(/-?\d+(?:\.\d+)?/g) ?? [], pt = (i: number) => `<a:pt x="${n(v[i])}" y="${n(v[i + 1])}"/>`;
    return c[0] === 'M' ? `<a:moveTo>${pt(0)}</a:moveTo>` : c[0] === 'L' ? `<a:lnTo>${pt(0)}</a:lnTo>` : c[0] === 'C' ? `<a:cubicBezTo>${pt(0)}${pt(2)}${pt(4)}</a:cubicBezTo>` : '<a:close/>';
  }).join('');
  return `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/><a:pathLst><a:path w="${Math.max(1, Math.round(f.w * K))}" h="${Math.max(1, Math.round(f.h * K))}">${body}</a:path></a:pathLst></a:custGeom>`;
}

function shapeXml(e: ShapeEl, t: Theme, ctx: Ctx, all: El[]): string {
  const id = spid(e.id, ctx);
  const name = x(e.name ?? $L('Forme {0}', id));
  const shadow = e.shadow ? '<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="tl" rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw></a:effectLst>' : '';
  if (isLine(e.shape)) {
    const ends = (e.shape === 'doubleArrow' ? '<a:headEnd type="triangle"/>' : '') + (e.shape !== 'line' ? '<a:tailEnd type="triangle"/>' : '');
    const l = e.line ?? { color: t.accents[0], width: 2 };
    const site = (tag: string, a?: Anchor) => {
      const to = a && all.find((k) => k.id === a.id);
      return a && to ? `<a:${tag} id="${spid(a.id, ctx)}" idx="${(to.type === 'shape' && SITES[to.shape]?.[a.side]) ?? a.side}"/>` : '';
    };
    const ties = site('stCxn', e.from) + site('endCxn', e.to);
    // Angle à premier segment vertical : PowerPoint l'écrit comme le même trait tourné d'un quart de tour, largeur et hauteur échangées.
    const v = e.elbow === 'v';
    const frame = v ? xfrm({ x: e.x + e.w / 2 - e.h / 2, y: e.y + e.h / 2 - e.w / 2, w: e.h, h: e.w, rot: e.flipV ? 270 : 90 }, false, !!e.flipH === !!e.flipV) : xfrm(e, e.flipH, e.flipV);
    const geom = e.elbow ? 'bentConnector3' : e.from || e.to ? 'straightConnector1' : 'line';
    return `<p:cxnSp><p:nvCxnSpPr>${cNvPr(id, `name="${name}"`, e.link, ctx)}${ties ? `<p:cNvCxnSpPr>${ties}</p:cNvCxnSpPr>` : '<p:cNvCxnSpPr/>'}<p:nvPr/></p:nvCxnSpPr><p:spPr>${frame}<a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${lineXml(l, '', ends)}${shadow}</p:spPr></p:cxnSp>`;
  }
  const fill = fillXml(e.fill, '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>');
  const ln = lineXml(e.line, '<a:ln w="19050"><a:solidFill><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:solidFill></a:ln>');
  const base = { size: e.size ?? 18, color: e.color ?? '#FFFFFF', font: e.font, bold: e.bold, align: e.align ?? 'center' };
  return `<p:sp><p:nvSpPr>${cNvPr(id, `name="${name}"`, e.link, ctx)}<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(e, e.flipH, e.flipV)}${e.free ? custGeom(e.free) : `<a:prstGeom prst="${e.shape}"><a:avLst/></a:prstGeom>`}${fill}${ln}${shadow}</p:spPr>`
    + `<p:txBody>${bodyPr(e.valign ?? 'middle', e.autofit)}<a:lstStyle/>${parasXml(e.html, base, false, ctx)}</p:txBody></p:sp>`;
}

function textXml(e: TextEl, ctx: Ctx, number: number, footer: Presentation['footer']): string {
  const id = spid(e.id, ctx);
  const isPh = !!e.ph;
  const name = x(e.name ?? (e.ph ? { title: $L('Titre'), ctrTitle: $L('Titre'), subTitle: $L('Sous-titre'), body: $L('Espace réservé du contenu'), body2: $L('Espace réservé du contenu'), footer: $L('Pied de page'), sldNum: $L('Numéro de diapositive'), date: 'Date' }[e.ph] : $L('ZoneTexte')));
  const geom = isPh ? '' : '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
  const fill = e.fill !== undefined ? fillXml(e.fill) : isPh ? '' : '<a:noFill/>';
  const ln = e.line ? lineXml(e.line, '') : '';
  const base = { size: e.size, color: e.color, font: e.font, bold: e.bold, align: e.align };
  let body: string;
  if (e.ph === 'sldNum') body = `<a:p><a:pPr algn="r"/><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">${rPr({}, base)}<a:t>${number}</a:t></a:fld>${rPr({}, base, 'a:endParaRPr')}</a:p>`;
  else if (e.ph === 'footer') body = `<a:p><a:pPr algn="ctr"/><a:r>${rPr({}, base)}<a:t>${x(footer?.text ?? '')}</a:t></a:r></a:p>`;
  else if (e.ph === 'date') body = `<a:p><a:fld id="{8B7D4C6A-58E9-4B5B-8E1E-6C3C2C1E2D11}" type="datetime1">${rPr({}, base)}<a:t>${new Intl.DateTimeFormat(locale).format(new Date())}</a:t></a:fld></a:p>`;
  else if (emptyHtml(e.html) && isPh) body = `<a:p>${rPr({}, base, 'a:endParaRPr')}</a:p>`;
  else body = parasXml(e.html, base, true, ctx);
  return `<p:sp><p:nvSpPr>${cNvPr(id, `name="${name}"`, e.link, ctx)}<p:cNvSpPr${isPh ? '><a:spLocks noGrp="1"/></p:cNvSpPr>' : ' txBox="1"/>'}<p:nvPr>${e.ph ? phXml(e.ph) : ''}</p:nvPr></p:nvSpPr>`
    + `<p:spPr>${xfrm(e)}${geom}${fill}${ln}</p:spPr><p:txBody>${bodyPr(e.valign, e.autofit)}<a:lstStyle/>${body}</p:txBody></p:sp>`;
}

function tableXml(e: TableEl, t: Theme, ctx: Ctx): string {
  const id = spid(e.id, ctx);
  const total = e.cols.reduce((a, b) => a + b, 0) || 1;
  const widths = e.cols.map((c) => Math.round((emu(e.w) * c) / total));
  const rowH = Math.round(emu(e.h) / Math.max(1, e.rows.length));
  const acc = t.accents[0];
  const border = (side: string) => `<a:${side} w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:${side}>`;
  const rows = e.rows.map((r, i) => `<a:tr h="${rowH}">${r.map((c) => {
    const head = e.header !== false && i === 0;
    const band = e.banded !== false && !head && (i % 2 === (e.header !== false ? 1 : 0));
    const bg = head ? acc : band ? mix(acc, '#ffffff', 0.8) : mix(acc, '#ffffff', 0.9);
    const lines = c.split('\n');
    const paras = lines.map((l) => `<a:p><a:r>${rPr({ b: head }, { size: e.size ?? 18, color: head ? '#FFFFFF' : '#222222' })}<a:t>${x(l)}</a:t></a:r></a:p>`).join('');
    return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${paras}</a:txBody><a:tcPr anchor="ctr">${border('lnL')}${border('lnR')}${border('lnT')}${border('lnB')}<a:solidFill><a:srgbClr val="${hex(bg)}"/></a:solidFill></a:tcPr></a:tc>`;
  }).join('')}</a:tr>`).join('');
  return `<p:graphicFrame><p:nvGraphicFramePr>${cNvPr(id, `name="${x(e.name ?? $L('Tableau {0}', id))}"`, e.link, ctx)}<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>`
    + `${xfrm(e, false, false, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="${e.header !== false ? 1 : 0}" bandRow="${e.banded !== false ? 1 : 0}"/>`
    + `<a:tblGrid>${widths.map((w) => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
}

/** Animations à écrire : celles d'un groupe entier n'en font qu'une, portée par le groupe (PowerPoint n'anime pas ses objets un à un). */
export function cueTargets<K>(items: Item[], spids: Map<string, K>, els: El[]): { sp: K; it: Item; text: boolean; shape: boolean }[] {
  const seen = new Set<string>();
  const inGroup = new Set(els.filter((e) => e.group && els.filter((k) => k.group?.[0] === e.group![0]).length > 1).map((e) => e.id));
  return items.flatMap((it) => {
    const g = inGroup.has(it.e.id) ? it.e.group![0] : undefined, sp = spids.get(g ?? it.e.id), key = `${g}|${it.kind}`;
    if (sp === undefined || (g && seen.has(key))) return [];
    if (g) seen.add(key);
    return [{ sp, it, text: !g && (it.e.type === 'text' || (it.e.type === 'shape' && !isLine(it.e.shape))), shape: it.e.type === 'shape' }];
  });
}

/** Animations d'entrée, de sortie et trajectoires (p:timing), regroupées par clic comme dans PowerPoint. */
function timingXml(s: Slide, spids: Map<string, number>, size: SlideSize): string {
  const avs = s.elements.filter((e): e is MediaEl => e.type === 'media' && spids.has(e.id));
  const groups = animGroups(s).map((g) => {
    const list = cueTargets(g.items, spids, s.elements), at = starts(list.map((k) => ({ cue: k.it.cue })));
    return { effects: list.map((k, i) => ({ ...k, delay: at[i] })) };
  }).filter((g) => g.effects.length);
  if (!groups.length && !avs.length) return '';
  let id = 3;
  const tgt = (sp: number) => `<p:tgtEl><p:spTgt spid="${sp}"/></p:tgtEl>`;
  const bld: string[] = [], builds = new Map<number, number>();
  type E = (typeof groups)[number]['effects'][number];
  const effect = ({ sp, it, text, shape }: E, node: string) => {
    const dur = durOf(it.cue), outer = id++, out = it.kind === 'exit';
    // Un même objet peut entrer, bouger et sortir : chaque animation d'un texte a son numéro de construction.
    let grp = '';
    if (text) { const n = builds.get(sp) ?? 0; builds.set(sp, n + 1); grp = ` grpId="${n}"`; bld.push(`<p:bldP spid="${sp}" grpId="${n}"${shape ? ' animBg="1"' : ''}/>`); }
    const wrap = (cls: string, pid: number, sub: number, body: string) =>
      `<p:par><p:cTn id="${outer}" presetID="${pid}" presetClass="${cls}" presetSubtype="${sub}"${cls === 'path' ? ' accel="50000" decel="50000"' : ''} fill="hold"${grp} nodeType="${node}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${body}</p:childTnLst></p:cTn></p:par>`;
    if (it.kind === 'motion') {
      const path = (it.cue as Motion).path, [ex, ey] = samplePath(path, size).at(-1)!, loop = isLoop(path, size), curve = /c/i.test(path);
      const pid = loop && curve ? 1 : curve ? 0 : Math.abs(ey) < 1 ? (ex > 0 ? 63 : 35) : Math.abs(ex) < 1 ? (ey > 0 ? 42 : 64) : 0;
      return wrap('path', pid, 0, `<p:animMotion origin="layout" path="${x(path)}" pathEditMode="relative" rAng="0" ptsTypes=""><p:cBhvr><p:cTn id="${id++}" dur="${dur}" fill="hold"/>${tgt(sp)}<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion>`);
    }
    const a = it.cue as Anim;
    const preset: Record<Anim['effect'], [number, number]> = { appear: [1, 0], fade: [10, 0], flyBottom: [2, 4], flyLeft: [2, 8], flyRight: [2, 2], flyTop: [2, 1], zoom: [53, out ? 32 : 16], wipe: [22, 4] };
    const [pid, sub] = preset[a.effect];
    const vis = (delay: number, v: string) => `<p:set><p:cBhvr><p:cTn id="${id++}" dur="1" fill="hold"><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst></p:cTn>${tgt(sp)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${v}"/></p:to></p:set>`;
    const anim = (attr: string, away: string) => {
      const here = out ? attr : `#${attr}`, [from, to] = out ? [here, away.replace(/#/g, '')] : [away, here];
      return `<p:anim calcmode="lin" valueType="num"><p:cBhvr${out ? '' : ' additive="base"'}><p:cTn id="${id++}" dur="${dur}"${out ? '' : ' fill="hold"'}/>${tgt(sp)}<p:attrNameLst><p:attrName>${attr}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="${from}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="${to}"/></p:val></p:tav></p:tavLst></p:anim>`;
    };
    const fx = (filter: string) => `<p:animEffect transition="${out ? 'out' : 'in'}" filter="${filter}"><p:cBhvr><p:cTn id="${id++}" dur="${dur}"/>${tgt(sp)}</p:cBhvr></p:animEffect>`;
    let body = out ? '' : vis(0, 'visible');
    switch (a.effect) {
      case 'fade': body += fx('fade'); break;
      case 'flyBottom': body += anim('ppt_x', '#ppt_x') + anim('ppt_y', '1+#ppt_h/2'); break;
      case 'flyTop': body += anim('ppt_x', '#ppt_x') + anim('ppt_y', '0-#ppt_h/2'); break;
      case 'flyLeft': body += anim('ppt_x', '0-#ppt_w/2') + anim('ppt_y', '#ppt_y'); break;
      case 'flyRight': body += anim('ppt_x', '1+#ppt_w/2') + anim('ppt_y', '#ppt_y'); break;
      case 'zoom': body += anim('ppt_w', '0') + anim('ppt_h', '0') + fx('fade'); break;
      case 'wipe': body += fx(out ? 'wipe(down)' : 'wipe(up)'); break;
    }
    if (out) body += vis(a.effect === 'appear' ? 0 : dur - 1, 'hidden');
    return wrap(out ? 'exit' : 'entr', pid, sub, body);
  };
  // Vidéos et sons à démarrage automatique : lancés à l'arrivée sur la diapositive.
  const autos = avs.filter((e) => e.auto);
  const trig = (e: E) => e.it.cue.trigger ?? 'click';
  const lead = groups.length > 0 && trig(groups[0].effects[0]) !== 'click';
  const autoXml = () => (autos.length ? `<p:par><p:cTn id="${id++}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${autos.map((e, k) =>
    `<p:par><p:cTn id="${id++}" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="${k ? 'withEffect' : 'afterEffect'}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="${id++}" dur="${Math.max(1, Math.round(((e.to ?? e.dur ?? 1) - (e.from ?? 0)) * 1000))}" fill="hold"/>${tgt(spids.get(e.id)!)}</p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>`).join('')}</p:childTnLst></p:cTn></p:par>` : '');
  const first = autos.length && !lead ? `<p:par><p:cTn id="${id++}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>${autoXml()}</p:childTnLst></p:cTn></p:par>` : '';
  const seq = first + groups.map((g, gi) => {
    const gid = id++;
    // Effets regroupés par instant de départ (avec la précédente : même instant ; après : instant suivant).
    const byDelay = new Map<number, typeof g.effects>();
    for (const f of g.effects) { const l = byDelay.get(f.delay) ?? []; l.push(f); byDelay.set(f.delay, l); }
    const inner = [...byDelay.entries()].map(([delay, fs]) => {
      const pid = id++;
      const effects = fs.map((f, k) => effect(f, k === 0 && delay === 0 && trig(f) === 'click' ? 'clickEffect' : trig(f) === 'after' && k === 0 ? 'afterEffect' : 'withEffect')).join('');
      return `<p:par><p:cTn id="${pid}" fill="hold"><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst><p:childTnLst>${effects}</p:childTnLst></p:cTn></p:par>`;
    }).join('');
    const auto = gi === 0 && trig(g.effects[0]) !== 'click';
    const cond = auto ? '<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>' : '<p:cond delay="indefinite"/>';
    return `<p:par><p:cTn id="${gid}" fill="hold"><p:stCondLst>${cond}</p:stCondLst><p:childTnLst>${gi === 0 && lead ? autoXml() : ''}${inner}</p:childTnLst></p:cTn></p:par>`;
  }).join('');
  // Un clic sur l'objet le lit ou le met en pause ; le nœud média porte le volume et la boucle.
  const clicks = avs.map((e) => {
    const sp = tgt(spids.get(e.id)!);
    const on = (evt: string) => `<p:cond evt="${evt}" delay="0">${sp}</p:cond>`;
    return `<p:seq concurrent="1" nextAc="seek"><p:cTn id="${id++}" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst>${on('onClick')}</p:stCondLst><p:endSync evt="end" delay="0"><p:rtn val="all"/></p:endSync><p:childTnLst>`
      + `<p:par><p:cTn id="${id++}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${id++}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>`
      + `<p:par><p:cTn id="${id++}" presetID="2" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="togglePause"><p:cBhvr><p:cTn id="${id++}" dur="1" fill="hold"/>${sp}</p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par>`
      + `</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:nextCondLst>${on('onClick')}</p:nextCondLst></p:seq>`;
  }).join('');
  const nodes = avs.map((e) => {
    const v = e.volume ?? 1;
    return `<p:${e.kind}><p:cMediaNode vol="${Math.round(v * 80000)}"${v === 0 ? ' mute="1"' : ''}${e.across ? ' numSld="999"' : ''}${e.hideIcon ? ' showWhenStopped="0"' : ''}><p:cTn id="${id++}"${e.loop ? ' repeatCount="indefinite"' : ''} fill="hold" display="0"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>${e.kind === 'audio' ? '<p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst>' : ''}</p:cTn>${tgt(spids.get(e.id)!)}</p:cMediaNode></p:${e.kind}>`;
  }).join('');
  if (!seq) return `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${clicks}${nodes}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`;
  return `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${seq}</p:childTnLst></p:cTn>`
    + '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>' + `${clicks}${nodes}</p:childTnLst></p:cTn></p:par></p:tnLst>`
    + `${bld.length ? `<p:bldLst>${bld.join('')}</p:bldLst>` : ''}</p:timing>`;
}

function transitionXml(tr: Transition | undefined): string {
  if (!tr || (tr.effect === 'none' && tr.advance === undefined)) return '';
  const dur = tr.dur ?? 700;
  const spd = dur <= 500 ? 'fast' : dur <= 900 ? 'med' : 'slow';
  const fx: Record<Transition['effect'], string> = { none: '', fade: '<p:fade/>', push: '<p:push dir="l"/>', wipe: '<p:wipe dir="r"/>', cover: '<p:cover dir="l"/>', zoom: '<p:zoom/>', split: '<p:split orient="vert" dir="out"/>' };
  return `<p:transition spd="${spd}"${tr.advance !== undefined ? ` advTm="${tr.advance}"` : ''}>${fx[tr.effect]}</p:transition>`;
}

function footerEls(p: Presentation, s: Slide): TextEl[] {
  const f = p.footer;
  if (!f || (s.layout === 'title' && f.notOnTitle)) return [];
  const { w, h } = SIZES[p.size];
  const t = themeOf(p);
  const y = h - 50;
  const mk = (ph: Placeholder, x0: number, ww: number, align: TextEl['align']): TextEl => ({ id: uid(), type: 'text', ph, x: Math.round(x0), y, w: Math.round(ww), h: 34, html: '', size: 12, color: t.text, align });
  const out: TextEl[] = [];
  if (f.date) out.push(mk('date', w * 0.069, w * 0.225, 'left'));
  if (f.text) out.push(mk('footer', w * 0.33, w * 0.34, 'center'));
  if (f.number) out.push(mk('sldNum', w * 0.706, w * 0.225, 'right'));
  return out;
}

function themeXml(t: Theme, name = t.name): string {
  const c = (n: string, v: string) => `<a:${n}><a:srgbClr val="${hex(v)}"/></a:${n}>`;
  const acc = [...t.accents, ...['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47']].slice(0, 6);
  const bg = t.bg.type === 'color' ? t.bg.color : t.bg.type === 'gradient' ? t.bg.from : '#FFFFFF';
  return `${HEAD}<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${x(name)}"><a:themeElements><a:clrScheme name="${t.master ? 'diapo:perso' : t.key === 'custom' ? x(name) : `diapo:${t.key}`}">`
    + `${c('dk1', t.text)}${c('lt1', '#FFFFFF')}${c('dk2', t.title)}${c('lt2', bg)}${acc.map((a, i) => c(`accent${i + 1}`, a)).join('')}${c('hlink', linkColor(t))}${c('folHlink', linkColor(t) === '#0563C1' ? '#954F72' : '#C9A8E0')}</a:clrScheme>`
    + `<a:fontScheme name="${x(name)}"><a:majorFont><a:latin typeface="${x(t.heading)}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="${x(t.body)}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>`
    + '<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="50000"/></a:schemeClr></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:shade val="80000"/></a:schemeClr></a:solidFill></a:fillStyleLst>'
    + '<a:lnStyleLst><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
    + '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst>'
    + '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/></a:schemeClr></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:shade val="90000"/></a:schemeClr></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>';
}

function lvlStyles(color: string, font: string, sizes: number[], bullets: boolean, algn = 'l'): string {
  return sizes.map((sz, i) => {
    const mar = bullets ? 228600 + i * 457200 : i * 457200;
    const bu = bullets ? `<a:buFont typeface="Arial" panose="020B0604020202020204"/><a:buChar char="${i % 2 ? '–' : '•'}"/>` : '<a:buNone/>';
    return `<a:lvl${i + 1}pPr marL="${mar}" indent="${bullets ? -228600 : 0}" algn="${algn}" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="${bullets ? (i ? 500 : 1000) : 0}"/></a:spcBef>${bu}<a:defRPr sz="${sz * 100}" kern="1200"><a:solidFill><a:srgbClr val="${hex(color)}"/></a:solidFill><a:latin typeface="${font}"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl${i + 1}pPr>`;
  }).join('');
}

function decorXml(t: Theme, layout: LayoutKey, size: SlideSize, startId: number): string {
  const { w, h } = SIZES[size];
  const isTitle = layout === 'title';
  let id = startId;
  return t.decor.filter((d) => !((d.on === 'title' && !isTitle) || (d.on === 'content' && isTitle) || d.opacity === 0)).map((d) => {
    const alpha = d.opacity !== undefined && d.opacity < 1 ? `<a:alpha val="${Math.round(d.opacity * 100000)}"/>` : '';
    return `<p:sp><p:nvSpPr><p:cNvPr id="${id++}" name="Décor ${id}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr>${xfrm({ x: d.x * w, y: d.y * h, w: d.w * w, h: d.h * h })}<a:prstGeom prst="${d.shape}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${hex(d.color)}">${alpha}</a:srgbClr></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr></p:sp>`;
  }).join('');
}

const grpHead = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';

function layoutPh(f: ReturnType<typeof layoutFrames>[number], id: number, t: Theme, layout: LayoutKey): string {
  const title = f.ph === 'title' || f.ph === 'ctrTitle';
  const onTitle = layout === 'title';
  const color = f.color ?? (title ? (onTitle && t.titleOnTitle ? t.titleOnTitle : t.title) : (onTitle && t.textOnTitle ? t.textOnTitle : t.text));
  const face = f.font ? `<a:latin typeface="${x(f.font)}"/>` : '';
  const algn = f.align === 'center' ? 'ctr' : f.align === 'right' ? 'r' : 'l';
  const lst = f.list ? (f.color || f.font || t.master ? [0, 1, 2, 3, 4].map((i) => `<a:lvl${i + 1}pPr><a:defRPr sz="${Math.round(f.size * (i ? 0.86 : 1)) * 100}"><a:solidFill><a:srgbClr val="${hex(color)}"/></a:solidFill>${face}</a:defRPr></a:lvl${i + 1}pPr>`).join('') : '')
    : `<a:lvl1pPr marL="0" indent="0" algn="${algn}"><a:buNone/><a:defRPr sz="${f.size * 100}"${f.bold ? ' b="1"' : ''}><a:solidFill><a:srgbClr val="${hex(color)}"/></a:solidFill>${face}</a:defRPr></a:lvl1pPr>`;
  const prompt = title ? $L('Cliquez pour ajouter un titre') : f.ph === 'subTitle' ? $L('Cliquez pour ajouter un sous-titre') : $L('Cliquez pour ajouter du texte');
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${x(prompt)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${phXml(f.ph)}</p:nvPr></p:nvSpPr><p:spPr>${xfrm(f)}</p:spPr>`
    + `<p:txBody>${bodyPr(f.valign ?? 'top', true)}<a:lstStyle>${lst}</a:lstStyle><a:p><a:r><a:rPr lang="${locale}"/><a:t>${x(prompt)}</a:t></a:r></a:p></p:txBody></p:sp>`;
}

export async function writePptx(pres: Presentation): Promise<Blob> {
  const zip = new JSZip();
  const t = themeOf(pres);
  const { w: W, h: H } = SIZES[pres.size];
  const n = pres.slides.length;
  const media: Ctx['media'] = [];
  const mediaNo = { n: 1 }, origNo = { n: 1 };
  const av = new Map<string, string>();
  const over: string[] = [];
  const ct = 'application/vnd.openxmlformats-officedocument.presentationml';

  let chartNo = 0;
  /** Objets d'une diapositive, d'une disposition ou du masque, groupes compris. */
  const partsXml = async (els: El[], ctx: Ctx, number: number, diagrams?: Slide['diagrams']): Promise<string> => {
    /** Graphique : sa partie, son classeur joint, et le cadre qui le montre. */
    const chartFrame = async (e: ChartEl): Promise<string> => {
      const k = ++chartNo, { xml, xlsx } = await chartPptx(e, t);
      zip.file(`ppt/charts/chart${k}.xml`, xml);
      zip.file(`ppt/charts/_rels/chart${k}.xml.rels`, rels([{ id: 'rId1', type: 'package', target: `../embeddings/Classeur${k}.xlsx` }]));
      zip.file(`ppt/embeddings/Classeur${k}.xlsx`, xlsx, { compression: 'STORE' });
      over.push(`<Override PartName="/ppt/charts/chart${k}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`);
      const rid = `rId${ctx.rels.length + 1}`, id = spid(e.id, ctx);
      ctx.rels.push({ id: rid, type: 'chart', target: `../charts/chart${k}.xml` });
      return `<p:graphicFrame><p:nvGraphicFramePr>${cNvPr(id, `name="${x(e.name ?? `Graphique ${id}`)}" descr="${x(e.alt ?? chartSummary(e))}"`, e.link, ctx)}<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>`
        + `${xfrm({ ...e, rot: undefined }, undefined, undefined, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rid}"/></a:graphicData></a:graphic></p:graphicFrame>`;
    };
    const one = async (n: Node): Promise<string> => {
      if (isGroup(n)) {
        const b = bounds(n.els), id = spid(n.id, ctx), d = diagrams?.[n.id];
        const pos = `<a:off x="${emu(b.x)}" y="${emu(b.y)}"/><a:ext cx="${emu(b.w)}" cy="${emu(b.h)}"/>`;
        let inner = '';
        for (const k of n.nodes) inner += await one(k);
        return `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${x(d ? $L('Diagramme {0}', id) : $L('Groupe {0}', id))}"${d ? ` title="${x(DIAGRAM_MARK + JSON.stringify(d))}"` : ''}/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`
          + `<p:grpSpPr><a:xfrm>${pos}${pos.replace('a:off', 'a:chOff').replace('a:ext', 'a:chExt')}</a:xfrm></p:grpSpPr>${inner}</p:grpSp>`;
      }
      if (n.type === 'text') return textXml(n, ctx, number, pres.footer);
      if (n.type === 'shape') return shapeXml(n, t, ctx, els);
      if (n.type === 'image') return picXml(n, ctx);
      if (n.type === 'table') return tableXml(n, t, ctx);
      if (n.type === 'media') return mediaXml(n, ctx);
      return chartFrame(n);
    };
    let out = '';
    for (const n of tree(els)) out += await one(n);
    return out;
  };

  // ----- Thème, masque, dispositions -----
  zip.file('ppt/theme/theme1.xml', themeXml(t));
  zip.file('ppt/theme/theme2.xml', themeXml({ ...t, key: 'custom' }, 'Notes'));
  over.push(`<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`, `<Override PartName="/ppt/theme/theme2.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`);
  const masterBg = { ctx: { media, rels: [] as Ctx['rels'], id: 7, mediaNo, origNo, av, spids: new Map(), pres } as Ctx };
  const bgRef = async (b: Background, c: Ctx): Promise<string> => {
    if (b.type !== 'image') return bgXml(b);
    const bin = dataUrlBytes(b.src);
    if (!bin) return '';
    const name = `image${mediaNo.n++}.${bin.ext}`;
    media.push({ name, data: bin.bytes });
    const rid = `rId${c.rels.length + 1 + 100}`;
    c.rels.push({ id: rid, type: 'image', target: `../media/${name}` });
    return bgXml(b, rid);
  };
  const mFrames = layoutFrames('titleContent', pres.size, t);
  const masterSp = [
    layoutPh(mFrames[0], 2, t, 'titleContent').replace('<p:ph type="title"/>', '<p:ph type="title"/>'),
    layoutPh({ ...mFrames[1], ph: 'body' }, 3, t, 'titleContent').replace('<p:ph idx="1"/>', '<p:ph type="body" idx="1"/>'),
    `<p:sp><p:nvSpPr><p:cNvPr id="4" name="Date"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="dt" sz="half" idx="10"/></p:nvPr></p:nvSpPr><p:spPr>${xfrm({ x: W * 0.069, y: H - 50, w: W * 0.225, h: 34 })}</p:spPr><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200"><a:solidFill><a:srgbClr val="${hex(t.text)}"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr lang="${locale}"/></a:p></p:txBody></p:sp>`,
    `<p:sp><p:nvSpPr><p:cNvPr id="5" name="${$L('Pied de page')}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="ftr" sz="quarter" idx="11"/></p:nvPr></p:nvSpPr><p:spPr>${xfrm({ x: W * 0.33, y: H - 50, w: W * 0.34, h: 34 })}</p:spPr><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="1200"><a:solidFill><a:srgbClr val="${hex(t.text)}"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr lang="${locale}"/></a:p></p:txBody></p:sp>`,
    `<p:sp><p:nvSpPr><p:cNvPr id="6" name="${$L('Numéro de diapositive')}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="12"/></p:nvPr></p:nvSpPr><p:spPr>${xfrm({ x: W * 0.706, y: H - 50, w: W * 0.225, h: 34 })}</p:spPr><p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1200"><a:solidFill><a:srgbClr val="${hex(t.text)}"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="${locale}"/><a:t>‹N°›</a:t></a:fld><a:endParaRPr lang="${locale}"/></a:p></p:txBody></p:sp>`,
  ].join('');
  const masterBgXml = await bgRef(t.bg, masterBg.ctx);
  // Objets du masque de l'utilisateur, à l'échelle du format choisi.
  const mk = t.master ? W / SIZES[t.master.size].w : 1, mEls = (l: El[]) => (mk === 1 ? l : l.map((e) => scaleEl(e, mk)));
  masterBg.ctx.rels = Array.from({ length: LAYOUTS.length + 1 }, (_, i) => ({ id: `rId${i + 1}`, type: '', target: '' })).concat(masterBg.ctx.rels);
  const masterUnder = t.master ? await partsXml(mEls(t.master.all), masterBg.ctx, 0) : '';
  masterBg.ctx.rels = masterBg.ctx.rels.slice(LAYOUTS.length + 1);
  const masterRels = [...LAYOUTS.map((l, i) => ({ id: `rId${i + 1}`, type: 'slideLayout', target: `../slideLayouts/slideLayout${i + 1}.xml` })),
    { id: `rId${LAYOUTS.length + 1}`, type: 'theme', target: '../theme/theme1.xml' }, ...masterBg.ctx.rels];
  zip.file('ppt/slideMasters/slideMaster1.xml', `${HEAD}<p:sldMaster ${NS}><p:cSld>${masterBgXml}<p:spTree>${grpHead}${masterUnder}${masterSp}</p:spTree></p:cSld>`
    + '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
    + `<p:sldLayoutIdLst>${LAYOUTS.map((_, i) => `<p:sldLayoutId id="${2147483649 + i}" r:id="rId${i + 1}"/>`).join('')}</p:sldLayoutIdLst>`
    + `<p:txStyles><p:titleStyle>${lvlStyles(t.title, '+mj-lt', [40], false)}</p:titleStyle><p:bodyStyle>${lvlStyles(t.text, '+mn-lt', [26, 22, 20, 18, 18], true)}</p:bodyStyle><p:otherStyle>${lvlStyles(t.text, '+mn-lt', [18, 18, 18], false)}</p:otherStyle></p:txStyles></p:sldMaster>`);
  zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', rels(masterRels));
  over.push(`<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="${ct}.slideMaster+xml"/>`);
  for (let i = 0; i < LAYOUTS.length; i++) {
    const L = LAYOUTS[i];
    const c: Ctx = { media, rels: [{ id: 'rId1', type: 'slideMaster', target: '../slideMasters/slideMaster1.xml' }], id: 60, mediaNo, origNo, av, spids: new Map(), pres };
    const own = t.master?.layouts[L.key], lb = own?.bg ?? (L.key === 'title' ? t.titleBg : undefined);
    const bg = lb ? await bgRef(lb, c) : '';
    const frames = layoutFrames(L.key, pres.size, t);
    const sp = (own ? await partsXml(mEls(own.under), c, 0) : '') + decorXml(t, L.key, pres.size, 20) + frames.map((f, k) => layoutPh(f, k + 2, t, L.key)).join('');
    zip.file(`ppt/slideLayouts/slideLayout${i + 1}.xml`, `${HEAD}<p:sldLayout ${NS} type="${LAYOUT_TYPE[L.key]}" preserve="1"${own?.plain ? ' showMasterSp="0"' : ''}><p:cSld name="${LAYOUT_NAME[L.key]}">${bg}<p:spTree>${grpHead}${sp}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`);
    zip.file(`ppt/slideLayouts/_rels/slideLayout${i + 1}.xml.rels`, rels(c.rels));
    over.push(`<Override PartName="/ppt/slideLayouts/slideLayout${i + 1}.xml" ContentType="${ct}.slideLayout+xml"/>`);
  }

  // ----- Masque des notes -----
  zip.file('ppt/notesMasters/notesMaster1.xml', `${HEAD}<p:notesMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${grpHead}`
    + '<p:sp><p:nvSpPr><p:cNvPr id="2" name="' + $L('Image de la diapositive') + '"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp>'
    + '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4400550"/><a:ext cx="5486400" cy="3600450"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
    + '</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
    + '<p:notesStyle><a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></p:notesStyle></p:notesMaster>');
  zip.file('ppt/notesMasters/_rels/notesMaster1.xml.rels', rels([{ id: 'rId1', type: 'theme', target: '../theme/theme2.xml' }]));
  over.push(`<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="${ct}.notesMaster+xml"/>`);

  // ----- Diapositives -----
  for (let i = 0; i < n; i++) {
    const s = pres.slides[i];
    const li = Math.max(0, LAYOUTS.findIndex((l) => l.key === s.layout));
    const ctx: Ctx = { media, rels: [{ id: 'rId1', type: 'slideLayout', target: `../slideLayouts/slideLayout${li + 1}.xml` }], av, id: 2, mediaNo, origNo, spids: new Map(), pres };
    const parts = await partsXml([...(s.under ?? []), ...s.elements, ...footerEls(pres, s)], ctx, i + 1, s.diagrams);
    const bg = s.bg ? await bgRef(s.bg, ctx) : '';
    ctx.rels.push({ id: `rId${ctx.rels.length + 200}`, type: 'notesSlide', target: `../notesSlides/notesSlide${i + 1}.xml` });
    zip.file(`ppt/slides/slide${i + 1}.xml`, `${HEAD}<p:sld ${NS}${s.hidden ? ' show="0"' : ''}><p:cSld>${bg}<p:spTree>${grpHead}${parts}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${transitionXml(s.transition)}${timingXml(s, ctx.spids, pres.size)}</p:sld>`);
    zip.file(`ppt/slides/_rels/slide${i + 1}.xml.rels`, rels(ctx.rels));
    over.push(`<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="${ct}.slide+xml"/>`);
    // Notes du présentateur.
    const notes = s.notes.split('\n').map((l) => `<a:p><a:r><a:rPr lang="${locale}" dirty="0"/><a:t>${x(l)}</a:t></a:r></a:p>`).join('') || '<a:p><a:endParaRPr/></a:p>';
    zip.file(`ppt/notesSlides/notesSlide${i + 1}.xml`, `${HEAD}<p:notes ${NS}><p:cSld><p:spTree>${grpHead}`
      + '<p:sp><p:nvSpPr><p:cNvPr id="2" name="' + $L('Image de la diapositive') + '"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>'
      + `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${notes}</p:txBody></p:sp>`
      + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>');
    zip.file(`ppt/notesSlides/_rels/notesSlide${i + 1}.xml.rels`, rels([{ id: 'rId1', type: 'notesMaster', target: '../notesMasters/notesMaster1.xml' }, { id: 'rId2', type: 'slide', target: `../slides/slide${i + 1}.xml` }]));
    over.push(`<Override PartName="/ppt/notesSlides/notesSlide${i + 1}.xml" ContentType="${ct}.notesSlide+xml"/>`);
  }
  // Les vidéos et les sons sont déjà compressés : rangés tels quels.
  for (const m of media) zip.file(`ppt/media/${m.name}`, m.data, m.data instanceof Blob ? { compression: 'STORE' } : undefined);

  // ----- Présentation -----
  const presRels = [{ id: 'rId1', type: 'slideMaster', target: 'slideMasters/slideMaster1.xml' },
    ...pres.slides.map((_, i) => ({ id: `rId${i + 2}`, type: 'slide', target: `slides/slide${i + 1}.xml` })),
    { id: `rId${n + 2}`, type: 'notesMaster', target: 'notesMasters/notesMaster1.xml' },
    { id: `rId${n + 3}`, type: 'presProps', target: 'presProps.xml' }, { id: `rId${n + 4}`, type: 'viewProps', target: 'viewProps.xml' },
    { id: `rId${n + 5}`, type: 'theme', target: 'theme/theme1.xml' }, { id: `rId${n + 6}`, type: 'tableStyles', target: 'tableStyles.xml' }];
  zip.file('ppt/presentation.xml', `${HEAD}<p:presentation ${NS} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>`
    + `<p:notesMasterIdLst><p:notesMasterId r:id="rId${n + 2}"/></p:notesMasterIdLst><p:sldIdLst>${pres.slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`).join('')}</p:sldIdLst>`
    + `<p:sldSz cx="${emu(W)}" cy="${emu(H)}"${pres.size === '4:3' ? ' type="screen4x3"' : ''}/><p:notesSz cx="6858000" cy="9144000"/>`
    + `<p:defaultTextStyle>${lvlStyles(t.text, '+mn-lt', [18, 18, 18], false)}</p:defaultTextStyle></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', rels(presRels));
  zip.file('ppt/presProps.xml', `${HEAD}<p:presentationPr ${NS}/>`);
  zip.file('ppt/viewProps.xml', `${HEAD}<p:viewPr ${NS}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="72008" cy="72008"/></p:viewPr>`);
  zip.file('ppt/tableStyles.xml', `${HEAD}<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`);
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  const firstTitle = pres.slides[0]?.elements.find((e) => e.type === 'text' && (e.ph === 'title' || e.ph === 'ctrTitle')) as TextEl | undefined;
  const titleText = firstTitle ? htmlToParas(firstTitle.html).map((p) => p.runs.map((r) => r.text).join('')).join(' ').trim() : '';
  zip.file('docProps/core.xml', `${HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">`
    + `${titleText ? `<dc:title>${x(titleText)}</dc:title>` : ''}<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`);
  zip.file('docProps/app.xml', `${HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Diapo</Application><Slides>${n}</Slides><PresentationFormat>${pres.size === '4:3' ? $L('Affichage à l’écran (4:3)') : $L('Grand écran')}</PresentationFormat></Properties>`);
  zip.file('_rels/.rels', rels([{ id: 'rId1', type: 'officeDocument', target: 'ppt/presentation.xml' },
    { id: 'rId2', type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', target: 'docProps/core.xml' },
    { id: 'rId3', type: 'extended-properties', target: 'docProps/app.xml' }]));
  zip.file('[Content_Types].xml', `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
    + '<Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/><Default Extension="svg" ContentType="image/svg+xml"/><Default Extension="bmp" ContentType="image/bmp"/><Default Extension="webp" ContentType="image/webp"/>'
    + [...new Set([...av.entries()].map(([id, f]) => `<Default Extension="${f.split('.').pop()}" ContentType="${getAv(id)!.mime}"/>`))].join('')
    + `<Override PartName="/ppt/presentation.xml" ContentType="${ct}.presentation.main+xml"/>${over.join('')}`
    + `<Override PartName="/ppt/presProps.xml" ContentType="${ct}.presProps+xml"/><Override PartName="/ppt/viewProps.xml" ContentType="${ct}.viewProps+xml"/><Override PartName="/ppt/tableStyles.xml" ContentType="${ct}.tableStyles+xml"/>`
    + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>');
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', compression: 'DEFLATE' });
}

// =====================================================================================
// Lecture
// =====================================================================================

/** Recolore une image en duotone (texture de fond des thèmes Office) : sombre → c1, clair → c2. */
async function duotone(url: string, c1: string, c2: string): Promise<string> {
  const img = new Image();
  img.src = url;
  try { await img.decode(); } catch { return url; }
  const k = Math.min(1, 1600 / Math.max(img.naturalWidth, img.naturalHeight));
  const cv = document.createElement('canvas');
  cv.width = Math.max(1, Math.round(img.naturalWidth * k)); cv.height = Math.max(1, Math.round(img.naturalHeight * k));
  const g = cv.getContext('2d')!;
  g.drawImage(img, 0, 0, cv.width, cv.height);
  const d = g.getImageData(0, 0, cv.width, cv.height);
  const a = [1, 3, 5].map((i) => parseInt(c1.slice(i, i + 2), 16)), b = [1, 3, 5].map((i) => parseInt(c2.slice(i, i + 2), 16));
  for (let i = 0; i < d.data.length; i += 4) {
    const l = (0.299 * d.data[i] + 0.587 * d.data[i + 1] + 0.114 * d.data[i + 2]) / 255;
    for (let j = 0; j < 3; j++) d.data[i + j] = a[j] + (b[j] - a[j]) * l;
  }
  g.putImageData(d, 0, 0);
  return cv.toDataURL('image/jpeg', 0.88);
}

const kids = (el: Element | null | undefined, name: string) => (el ? [...el.children].filter((c) => c.localName === name) : []);
const kid = (el: Element | null | undefined, name: string) => (el ? [...el.children].find((c) => c.localName === name) : undefined);
const desc = (el: Element | null | undefined, name: string) => (el ? [...el.getElementsByTagName('*')].find((c) => c.localName === name) : undefined);
const path = (el: Element | null | undefined, ...names: string[]) => { let c = el ?? undefined; for (const n of names) c = kid(c, n); return c; };
const num = (v: string | null | undefined, d = 0) => (v == null || v === '' ? d : Number(v));

interface Part { doc: Document; rels: Map<string, { type: string; target: string; url?: string }>; path: string }

/** Tracé d'une forme libre (a:custGeom) ; rien si ses points dépendent de formules. */
function readFree(geo: Element | undefined, ext?: Element): { w: number; h: number; d: string; open: boolean } | null {
  const paths = kids(kid(geo, 'pathLst'), 'path');
  if (!paths.length) return null;
  // Sans taille de tracé, les points sont donnés dans la taille de la forme (cas des SmartArt).
  const W = num(paths[0].getAttribute('w')) || num(ext?.getAttribute('cx') ?? null), H = num(paths[0].getAttribute('h')) || num(ext?.getAttribute('cy') ?? null);
  if (!W && !H) return null;
  const K = 1000 / Math.max(W, H), out: string[] = [];
  let ok = true;
  for (const p of paths) {
    const sx = (W && num(p.getAttribute('w')) ? W / num(p.getAttribute('w')) : 1) * K, sy = (H && num(p.getAttribute('h')) ? H / num(p.getAttribute('h')) : 1) * K;
    let cx = 0, cy = 0;
    const val = (s: string | null) => { const v = Number(s); if (s === null || Number.isNaN(v)) ok = false; return v; };
    const f = (x: number, y: number) => `${Math.round(x * sx * 100) / 100} ${Math.round(y * sy * 100) / 100}`;
    for (const c of p.children) {
      const pts = kids(c, 'pt').map((q) => [val(q.getAttribute('x')), val(q.getAttribute('y'))] as const);
      if (c.localName === 'close') { out.push('Z'); continue; }
      if (c.localName === 'arcTo') {
        const rx = val(c.getAttribute('wR')), ry = val(c.getAttribute('hR')), a0 = (val(c.getAttribute('stAng')) / 60000) * (Math.PI / 180), sw = (val(c.getAttribute('swAng')) / 60000) * (Math.PI / 180);
        const ox = cx - rx * Math.cos(a0), oy = cy - ry * Math.sin(a0), n = Math.max(1, Math.ceil(Math.abs(sw) / (Math.PI / 2))), k = (4 / 3) * Math.tan(sw / n / 4);
        for (let i = 0; i < n; i++) {
          const a = a0 + (sw * i) / n, b = a + sw / n;
          const x2 = ox + rx * Math.cos(b), y2 = oy + ry * Math.sin(b);
          out.push(`C${f(cx - k * rx * Math.sin(a), cy + k * ry * Math.cos(a))} ${f(x2 + k * rx * Math.sin(b), y2 - k * ry * Math.cos(b))} ${f(x2, y2)}`);
          cx = x2; cy = y2;
        }
        continue;
      }
      if (!pts.length) continue;
      const [x, y] = pts.at(-1)!;
      if (c.localName === 'moveTo') out.push(`M${f(x, y)}`);
      else if (c.localName === 'lnTo') out.push(`L${f(x, y)}`);
      else if (c.localName === 'cubicBezTo' && pts.length === 3) out.push(`C${pts.map((q) => f(q[0], q[1])).join(' ')}`);
      else if (c.localName === 'quadBezTo' && pts.length === 2) out.push(`C${f(cx + (2 / 3) * (pts[0][0] - cx), cy + (2 / 3) * (pts[0][1] - cy))} ${f(x + (2 / 3) * (pts[0][0] - x), y + (2 / 3) * (pts[0][1] - y))} ${f(x, y)}`);
      cx = x; cy = y;
    }
  }
  return ok && out.length ? { w: Math.max(1, W * K), h: Math.max(1, H * K), d: out.join(''), open: paths.every((p) => p.getAttribute('fill') === 'none') } : null;
}
interface ThemeInfo { colors: Record<string, string>; major: string; minor: string; bgFills: Element[]; lnWidths: number[] }

function resolvePath(base: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = base.split('/').slice(0, -1);
  for (const seg of target.split('/')) { if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg); }
  return parts.join('/');
}

const rgb2hsl = (r: number, g: number, b: number): [number, number, number] => {
  const mx = Math.max(r, g, b), mn = Math.min(r, g, b);
  let h = 0, s = 0;
  const l = (mx + mn) / 2;
  if (mx !== mn) {
    const d = mx - mn;
    s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn);
    h = (mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4) / 6;
  }
  return [h, s, l];
};
const hsl2rgb = (h: number, s: number, l: number): [number, number, number] => {
  if (s === 0) return [l, l, l];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  const f = (t: number) => { t = ((t % 1) + 1) % 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
  return [f(h + 1 / 3), f(h), f(h - 1 / 3)];
};
const clamp01 = (v: number) => Math.max(0, Math.min(1, v));

/** Couleur DrawingML (srgbClr, schemeClr, sysClr, prstClr) avec ses modificateurs ; `alpha` reçoit l'opacité. */
function colorOf(holder: Element | undefined, th: ThemeInfo, clrMap: Record<string, string>, phClr?: string, alpha?: { a: number }): string | undefined {
  if (!holder) return undefined;
  const c = [...holder.children].find((n) => /^(srgbClr|schemeClr|sysClr|prstClr|scrgbClr|hslClr)$/.test(n.localName));
  if (!c) return undefined;
  let rgb: string | undefined;
  if (c.localName === 'srgbClr') rgb = `#${c.getAttribute('val')}`;
  else if (c.localName === 'sysClr') rgb = `#${c.getAttribute('lastClr') ?? (c.getAttribute('val') === 'window' ? 'FFFFFF' : '000000')}`;
  else if (c.localName === 'prstClr') rgb = ({ black: '#000000', white: '#FFFFFF', red: '#FF0000', green: '#00FF00', blue: '#0000FF', yellow: '#FFFF00', gray: '#808080' } as Record<string, string>)[c.getAttribute('val') ?? ''] ?? '#000000';
  else if (c.localName === 'schemeClr') {
    const v = c.getAttribute('val') ?? '';
    rgb = v === 'phClr' ? phClr : th.colors[clrMap[v] ?? v];
  } else if (c.localName === 'scrgbClr') {
    const p = (k: string) => Math.round(clamp01(num(c.getAttribute(k)) / 100000) * 255);
    rgb = `#${[p('r'), p('g'), p('b')].map((v) => v.toString(16).padStart(2, '0')).join('')}`;
  } else if (c.localName === 'hslClr') {
    const [r, g, b] = hsl2rgb(num(c.getAttribute('hue')) / 21600000, num(c.getAttribute('sat')) / 100000, num(c.getAttribute('lum')) / 100000);
    rgb = `#${[r, g, b].map((v) => Math.round(v * 255).toString(16).padStart(2, '0')).join('')}`;
  }
  if (!rgb) return undefined;
  let [r, g, b] = [1, 3, 5].map((i) => parseInt(rgb!.slice(i, i + 2), 16) / 255);
  for (const m of c.children) {
    const v = num(m.getAttribute('val')) / 100000;
    const n = m.localName;
    if (n === 'alpha') { if (alpha) alpha.a = v; continue; }
    if (n === 'shade') { [r, g, b] = [r * v, g * v, b * v]; continue; }
    if (n === 'tint') { [r, g, b] = [r + (1 - r) * (1 - v), g + (1 - g) * (1 - v), b + (1 - b) * (1 - v)]; continue; }
    if (!/^(lumMod|lumOff|satMod|satOff|hueMod|hueOff)$/.test(n)) continue;
    let [h, s, l] = rgb2hsl(r, g, b);
    if (n === 'lumMod') l *= v; else if (n === 'lumOff') l += v;
    else if (n === 'satMod') s *= v; else if (n === 'satOff') s += v;
    else if (n === 'hueMod') h *= v; else if (n === 'hueOff') h += num(m.getAttribute('val')) / 21600000;
    [r, g, b] = hsl2rgb(((h % 1) + 1) % 1, clamp01(s), clamp01(l));
  }
  return `#${[r, g, b].map((v) => Math.round(clamp01(v) * 255).toString(16).padStart(2, '0')).join('')}`.toUpperCase();
}

const LAYOUT_OF: Record<string, LayoutKey> = { title: 'title', obj: 'titleContent', tx: 'titleContent', secHead: 'section', twoObj: 'twoContent', twoTxTwoObj: 'twoContent', titleOnly: 'titleOnly', blank: 'blank' };
const layoutKey = (l: Element | undefined): LayoutKey | undefined => LAYOUT_OF[l?.getAttribute('type') ?? ''];

/** Couleur de remplissage ; une couleur presque transparente compte comme « sans remplissage ». */
function fillColor(holder: Element | undefined, th: ThemeInfo, cm: Record<string, string>, ph?: string): string | null | undefined {
  const al = { a: 1 };
  const c = colorOf(holder, th, cm, ph, al);
  if (c === undefined) return undefined;
  return al.a < 0.2 ? null : c;
}

function fillOf(spPr: Element | undefined, th: ThemeInfo, cm: Record<string, string>): string | null | undefined {
  if (!spPr) return undefined;
  if (kid(spPr, 'noFill')) return null;
  const s = kid(spPr, 'solidFill');
  if (s) return fillColor(s, th, cm);
  const g = kid(spPr, 'gradFill');
  if (g) {
    // Dégradé : sa couleur la plus couvrante.
    const stops = kids(kid(g, 'gsLst'), 'gs').map((gs) => fillColor(gs, th, cm));
    return stops.find((c) => c) ?? null;
  }
  if (kid(spPr, 'pattFill')) return colorOf(kid(kid(spPr, 'pattFill'), 'fgClr'), th, cm);
  return undefined;
}

export async function readPptx(data: ArrayBuffer): Promise<{ pres: Presentation; warnings: string[] }> {
  const zip = await JSZip.loadAsync(data);
  const warnings = new Set<string>();
  const parser = new DOMParser();
  const cache = new Map<string, Part | null>();
  const part = async (p: string): Promise<Part | null> => {
    if (cache.has(p)) return cache.get(p)!;
    const f = zip.file(p);
    if (!f) { cache.set(p, null); return null; }
    const doc = parser.parseFromString(await f.async('string'), 'application/xml');
    const rp = p.replace(/([^/]+)$/, '_rels/$1.rels');
    const rm: Part['rels'] = new Map();
    const rf = zip.file(rp);
    if (rf) {
      const rd = parser.parseFromString(await rf.async('string'), 'application/xml');
      for (const r of rd.getElementsByTagName('Relationship')) {
        const mode = r.getAttribute('TargetMode');
        rm.set(r.getAttribute('Id')!, { type: r.getAttribute('Type') ?? '', target: mode === 'External' ? '' : resolvePath(p, r.getAttribute('Target') ?? ''), ...(mode === 'External' ? { url: r.getAttribute('Target') ?? '' } : {}) });
      }
    }
    const res = { doc, rels: rm, path: p };
    cache.set(p, res);
    return res;
  };
  const relOf = (p: Part, type: string) => [...p.rels.values()].find((r) => r.type.endsWith(`/${type}`));
  const media = new Map<string, string>();
  const avIds = new Map<string, string>();
  const mediaUrl = async (p: string): Promise<string | null> => {
    if (media.has(p)) return media.get(p)!;
    const f = zip.file(p);
    if (!f) return null;
    const mime = mimeOf(p);
    if (mime === 'image/emf' || mime === 'image/wmf') { warnings.add($L('certaines images (EMF, WMF) ne peuvent pas être affichées')); return null; }
    const url = bytesToDataUrl(await f.async('uint8array'), mime);
    media.set(p, url);
    return url;
  };

  const relsDoc = parser.parseFromString(await zip.file('_rels/.rels')!.async('string'), 'application/xml');
  const mainPath = [...relsDoc.getElementsByTagName('Relationship')].find((r) => r.getAttribute('Type')?.endsWith('/officeDocument'))?.getAttribute('Target')?.replace(/^\//, '') ?? 'ppt/presentation.xml';
  const pres = (await part(mainPath))!;
  const pr = pres.doc.documentElement;
  const sz = kid(pr, 'sldSz');
  const cx = num(sz?.getAttribute('cx'), 12192000), cy = num(sz?.getAttribute('cy'), 6858000);
  const size: SlideSize = cx / cy < 1.55 ? '4:3' : '16:9';
  const { w: W, h: H } = SIZES[size];
  const kx = W / (cx / EMU), ky = H / (cy / EMU);
  if (Math.abs(cx / cy - W / H) > 0.03) warnings.add($L('format des diapositives adapté'));

  // ----- Thème -----
  const themeRel = relOf(pres, 'theme');
  const themePart = themeRel ? await part(themeRel.target) : null;
  const th: ThemeInfo = { colors: {}, major: 'Calibri Light', minor: 'Calibri', bgFills: [], lnWidths: [] };
  if (themePart) {
    const cs = desc(themePart.doc.documentElement, 'clrScheme');
    for (const c of cs?.children ?? []) th.colors[c.localName] = colorOf(c, th, {}) ?? '#000000';
    th.major = desc(themePart.doc.documentElement, 'majorFont')?.querySelector('*')?.getAttribute('typeface') || th.major;
    th.minor = desc(themePart.doc.documentElement, 'minorFont')?.querySelector('*')?.getAttribute('typeface') || th.minor;
    const bgl = desc(themePart.doc.documentElement, 'bgFillStyleLst');
    th.bgFills = bgl ? [...bgl.children] : [];
    const lnl = desc(themePart.doc.documentElement, 'lnStyleLst');
    th.lnWidths = lnl ? [...lnl.children].map((l) => num(l.getAttribute('w'), 9525) / EMU) : [];
  }
  // Thème de Diapo reconnu par le nom de son jeu de couleurs : il est rétabli tel quel (décor compris).
  const csName = desc(themePart?.doc.documentElement, 'clrScheme')?.getAttribute('name') ?? '';
  const known = csName.startsWith('diapo:') ? THEMES.find((k) => k.key === csName.slice(6)) : undefined;
  const fontName = (tf: string | null | undefined) => (!tf ? undefined : tf.startsWith('+mj') ? th.major : tf.startsWith('+mn') ? th.minor : tf);

  // ----- Fonds -----
  /** Fond tiré d'un remplissage (uni, dégradé, image, éventuellement recolorée en duotone). */
  const fillToBg = async (fill: Element, owner: Part | null, cm: Record<string, string>, ph?: string): Promise<Background | undefined> => {
    if (fill.localName === 'solidFill') { const c = colorOf(fill, th, cm, ph); return c ? { type: 'color', color: c } : undefined; }
    if (fill.localName === 'gradFill') {
      const gs = kids(kid(fill, 'gsLst'), 'gs').sort((a, b) => num(a.getAttribute('pos')) - num(b.getAttribute('pos')));
      const from = colorOf(gs[0], th, cm, ph) ?? '#FFFFFF', to = colorOf(gs.at(-1), th, cm, ph) ?? from;
      // Dégradé radial (path) : ramené à un dégradé linéaire en diagonale.
      const lin = kid(fill, 'lin');
      return { type: 'gradient', from, to, angle: lin ? ((num(lin.getAttribute('ang')) / 60000) + 90) % 360 : 135 };
    }
    if (fill.localName === 'blipFill') {
      const blip = kid(fill, 'blip');
      const rid = blip?.getAttribute('r:embed') ?? blip?.getAttributeNS(REL, 'embed');
      const r = rid ? owner?.rels.get(rid) : undefined;
      let url = r ? await mediaUrl(r.target) : null;
      if (!url) return undefined;
      const duo = kid(blip, 'duotone');
      if (duo) {
        const cols = [...duo.children].map((c) => colorOf({ children: [c] } as unknown as Element, th, cm, ph) ?? '#808080');
        url = await duotone(url, cols[0], cols[1] ?? cols[0]);
      }
      return { type: 'image', src: url };
    }
    return undefined;
  };
  const bgOf = async (cSld: Element | undefined, p: Part, cm: Record<string, string>): Promise<Background | undefined> => {
    const bg = kid(cSld, 'bg');
    if (!bg) return undefined;
    const ref = kid(bg, 'bgRef');
    if (ref) {
      const ph = colorOf(ref, th, cm);
      const idx = num(ref.getAttribute('idx'));
      const st = idx >= 1001 ? th.bgFills[idx - 1001] : undefined;
      if (st) { const r = await fillToBg(st, themePart, cm, ph); if (r) return r; }
      return ph ? { type: 'color', color: ph } : undefined;
    }
    const fill = [...(kid(bg, 'bgPr')?.children ?? [])].find((c) => /Fill$/.test(c.localName) && c.localName !== 'noFill');
    return fill ? fillToBg(fill, p, cm) : undefined;
  };

  // ----- Masque -----
  type PhInfo = { type: string; idx: string };
  const phOf = (sp: Element): PhInfo | null => {
    const ph = desc(kid(sp, 'nvSpPr') ?? kid(sp, 'nvPicPr') ?? kid(sp, 'nvGraphicFramePr'), 'ph');
    if (!ph) return null;
    return { type: ph.getAttribute('type') ?? 'body', idx: ph.getAttribute('idx') ?? '' };
  };
  const findPh = (tree: Element | undefined, ph: PhInfo): Element | undefined => {
    if (!tree) return undefined;
    const all = [...tree.children].filter((c) => c.localName === 'sp' || c.localName === 'pic');
    const same = (a: string) => (a === 'ctrTitle' ? 'title' : a === 'subTitle' || a === 'obj' ? 'body' : a);
    return all.find((c) => { const p = phOf(c); return p && ph.idx && p.idx === ph.idx && same(p.type) === same(ph.type); })
      ?? all.find((c) => { const p = phOf(c); return p && ph.idx && p.idx === ph.idx; })
      ?? all.find((c) => { const p = phOf(c); return p && p.type === ph.type; })
      ?? all.find((c) => { const p = phOf(c); return p && same(p.type) === same(ph.type); });
  };
  const slideRels = kids(kid(pr, 'sldIdLst'), 'sldId').map((s) => pres.rels.get(s.getAttribute('r:id') ?? s.getAttributeNS(REL, 'id') ?? '')).filter(Boolean) as { type: string; target: string }[];
  // Masque fait dans Diapo : ses dispositions sont relues d'abord, comme autant de diapositives.
  const perso = csName === 'diapo:perso';
  const masterPart = perso ? await part(relOf(pres, 'slideMaster')?.target ?? '') : null;
  const layoutPaths = new Set([...(masterPart?.rels.values() ?? [])].filter((r) => r.type.endsWith('/slideLayout')).map((r) => r.target));
  const slideIds = new Map(slideRels.map((r) => [r.target, uid('s')]));
  let customTheme: CustomTheme | null = null;
  const slides: Slide[] = [];
  let footer: Presentation['footer'];
  let shapeNo = 0;
  const footerSeen: [boolean, boolean][] = [];

  for (const target of [...layoutPaths, ...slideRels.map((r) => r.target)]) {
    const sp = await part(target);
    if (!sp) continue;
    const isLayout = layoutPaths.has(target);
    const layoutRel = relOf(sp, 'slideLayout');
    const lp = isLayout ? sp : layoutRel ? await part(layoutRel.target) : null;
    const masterRel = lp ? relOf(lp, 'slideMaster') : undefined;
    const mp = masterRel ? await part(masterRel.target) : null;
    const md = mp?.doc.documentElement;
    const cmEl = kid(md, 'clrMap');
    const cm: Record<string, string> = {};
    for (const a of cmEl?.attributes ?? []) cm[a.name] = a.value;
    if (!Object.keys(cm).length) Object.assign(cm, { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' });
    const sroot = sp.doc.documentElement;
    const lroot = lp?.doc.documentElement;
    const sTree = path(sroot, 'cSld', 'spTree'), lTree = path(lroot, 'cSld', 'spTree'), mTree = path(md, 'cSld', 'spTree');
    const txStyles = kid(md, 'txStyles');

    // Thème de la présentation, d'après le premier masque rencontré.
    if (!customTheme && known) customTheme = { ...known };
    if (!customTheme) {
      const titleLvl = path(txStyles, 'titleStyle', 'lvl1pPr');
      const bodyLvl = path(txStyles, 'bodyStyle', 'lvl1pPr');
      const masterBg = (mp && await bgOf(kid(md, 'cSld'), mp, cm)) ?? { type: 'color', color: th.colors[cm.bg1 ?? 'lt1'] ?? '#FFFFFF' } as Background;
      customTheme = {
        name: themePart?.doc.documentElement.getAttribute('name') || $L('Thème du fichier'), heading: th.major, body: th.minor, bg: masterBg,
        title: colorOf(kid(kid(titleLvl, 'defRPr'), 'solidFill'), th, cm) ?? th.colors[cm.tx1 ?? 'dk1'] ?? '#000000',
        text: colorOf(kid(kid(bodyLvl, 'defRPr'), 'solidFill'), th, cm) ?? th.colors[cm.tx1 ?? 'dk1'] ?? '#000000',
        accents: [1, 2, 3, 4, 5, 6].map((i) => th.colors[`accent${i}`] ?? '#4472C4'),
      };
    }
    const ct = customTheme;

    // Style d'un niveau de texte : diapositive › disposition › masque › styles du masque.
    const styleChain = (el: Element, ph: PhInfo | null, lvl: number): Element[] => {
      const name = `lvl${lvl + 1}pPr`;
      const out: Element[] = [];
      const push = (e: Element | undefined) => { if (e) out.push(e); };
      push(kid(kid(kid(el, 'txBody'), 'lstStyle'), name));
      if (ph) {
        const lph = findPh(lTree, ph), mph = findPh(mTree, ph);
        push(kid(kid(kid(lph, 'txBody'), 'lstStyle'), name));
        push(kid(kid(kid(mph, 'txBody'), 'lstStyle'), name));
        const st = ph.type === 'title' || ph.type === 'ctrTitle' ? 'titleStyle' : ['body', 'subTitle', 'obj'].includes(ph.type) ? 'bodyStyle' : 'otherStyle';
        push(kid(kid(txStyles, st), name));
      } else push(kid(kid(txStyles, 'otherStyle'), name));
      return out;
    };
    const chainAttr = (chain: Element[], fn: (e: Element) => string | null | undefined) => { for (const c of chain) { const v = fn(c); if (v != null) return v; } return undefined; };
    const bodyPrOf = (el: Element, ph: PhInfo | null): Element[] => {
      const out = [kid(kid(el, 'txBody'), 'bodyPr')];
      if (ph) { out.push(kid(kid(findPh(lTree, ph), 'txBody'), 'bodyPr')); out.push(kid(kid(findPh(mTree, ph), 'txBody'), 'bodyPr')); }
      return out.filter(Boolean) as Element[];
    };

    /** Texte d'une forme : paragraphes, taille et couleur de base. */
    const readText = (el: Element, ph: PhInfo | null, owner: Part, shapeColor?: string) => {
      const body = kid(el, 'txBody');
      const ps = kids(body, 'p');
      const chain0 = styleChain(el, ph, 0);
      const baseSize = num(chainAttr(chain0, (c) => kid(c, 'defRPr')?.getAttribute('sz')), 1800) / 100;
      const baseColor = shapeColor ?? chainAttr(chain0, (c) => colorOf(kid(kid(c, 'defRPr'), 'solidFill'), th, cm));
      const baseFont = fontName(chainAttr(chain0, (c) => kid(kid(c, 'defRPr'), 'latin')?.getAttribute('typeface')));
      const baseBold = chainAttr(chain0, (c) => kid(c, 'defRPr')?.getAttribute('b')) === '1';
      const algnAttr = chainAttr(chain0, (c) => c.getAttribute('algn'));
      const align: TextEl['align'] = algnAttr === 'ctr' ? 'center' : algnAttr === 'r' ? 'right' : algnAttr === 'just' ? 'justify' : undefined;
      const fit = bodyPrOf(el, ph).find((b) => kid(b, 'normAutofit') || kid(b, 'noAutofit') || kid(b, 'spAutoFit'));
      const autofit = !!(fit && kid(fit, 'normAutofit'));
      const anchorAttr = bodyPrOf(el, ph).map((b) => b.getAttribute('anchor')).find(Boolean);
      const valign: TextEl['valign'] = anchorAttr === 'ctr' ? 'middle' : anchorAttr === 'b' ? 'bottom' : anchorAttr === 't' ? 'top' : undefined;
      const paras: Para[] = ps.map((p) => {
        const pPr = kid(p, 'pPr');
        const lvl = num(pPr?.getAttribute('lvl'));
        const chain = [pPr, ...styleChain(el, ph, lvl)].filter(Boolean) as Element[];
        const bu = chainAttr(chain, (c) => (kid(c, 'buNone') ? 'none' : kid(c, 'buAutoNum') ? 'number' : kid(c, 'buChar') || kid(c, 'buBlip') ? 'bullet' : null));
        const a = pPr?.getAttribute('algn');
        const lvlSize = num(chainAttr(chain.slice(1), (c) => kid(c, 'defRPr')?.getAttribute('sz')), baseSize * 100) / 100;
        const runs: Run[] = [];
        for (const r of p.children) {
          const hl2 = linkOf(kid(kid(r, 'rPr'), 'hlinkClick'), owner);
          if (r.localName === 'br') { runs.push({ text: '', br: true }); continue; }
          if (r.localName !== 'r' && r.localName !== 'fld') continue;
          const rp = kid(r, 'rPr');
          const text = kid(r, 't')?.textContent ?? '';
          const run: Run = { text };
          if (hl2) run.href = hrefOf(hl2);
          const szv = rp?.getAttribute('sz');
          if (szv) { const v = num(szv) / 100; if (Math.abs(v - (lvl ? lvlSize : baseSize)) > 0.01) run.size = v; }
          const b = rp?.getAttribute('b'); if (b === '1' && !baseBold) run.b = true;
          if (rp?.getAttribute('i') === '1') run.i = true;
          const u = rp?.getAttribute('u'); if (u && u !== 'none') run.u = true;
          const st = rp?.getAttribute('strike'); if (st && st !== 'noStrike') run.s = true;
          const col = colorOf(kid(rp, 'solidFill'), th, cm); if (col && col !== baseColor) run.color = col;
          const hl = colorOf(kid(rp, 'highlight'), th, cm); if (hl) run.hl = hl;
          const tf = fontName(kid(rp, 'latin')?.getAttribute('typeface')); if (tf && tf !== baseFont) run.font = tf;
          runs.push(run);
        }
        return { level: lvl, list: bu === 'number' ? 'number' : bu === 'bullet' && runs.some((r) => r.text.trim()) ? 'bullet' : null,
          align: a === 'ctr' ? 'center' : a === 'r' ? 'right' : a === 'just' ? 'justify' : a === 'l' ? 'left' : undefined, runs } as Para;
      });
      // Taille, couleur ou police communes à tout le texte : réglées sur l'objet plutôt que sur chaque passage.
      let size = baseSize, color = baseColor, font = baseFont;
      const all = paras.flatMap((p) => p.runs.filter((r) => !r.br && r.text.trim()));
      const lift = <K extends 'size' | 'color' | 'font'>(k: K) => {
        const v = all[0]?.[k];
        if (v === undefined || !all.every((r) => r[k] === v)) return undefined;
        for (const p of paras) for (const r of p.runs) delete r[k];
        return v;
      };
      size = (lift('size') as number | undefined) ?? size;
      color = (lift('color') as string | undefined) ?? color;
      font = (lift('font') as string | undefined) ?? font;
      // Alignement commun à tous les paragraphes : réglé sur l'objet.
      const html = parasToHtml(paras.map((p) => ({ ...p, align: p.align && p.align !== (align ?? 'left') ? p.align : undefined })));
      const empty = paras.every((p) => !p.runs.some((r) => r.text.trim()));
      return { html, empty, size, color, font, bold: baseBold || undefined, align, valign, autofit: autofit || undefined };
    };

    const xfOf = (el: Element, ph: PhInfo | null, tag = 'spPr') => {
      let xf = kid(kid(el, tag), 'xfrm') ?? (tag === 'xfrm' ? kid(el, 'xfrm') : undefined);
      if (!xf && ph) xf = kid(kid(findPh(lTree, ph), 'spPr'), 'xfrm') ?? kid(kid(findPh(mTree, ph), 'spPr'), 'xfrm');
      return xf;
    };
    type Tf = (b: { x: number; y: number; w: number; h: number }) => { x: number; y: number; w: number; h: number };
    const ident: Tf = (b) => ({ x: b.x * kx, y: b.y * ky, w: b.w * kx, h: b.h * ky });
    const boxOf = (xf: Element | undefined, tf: Tf) => {
      const off = kid(xf, 'off'), ext = kid(xf, 'ext');
      const b = tf({ x: num(off?.getAttribute('x')) / EMU, y: num(off?.getAttribute('y')) / EMU, w: num(ext?.getAttribute('cx')) / EMU, h: num(ext?.getAttribute('cy')) / EMU });
      return { x: Math.round(b.x), y: Math.round(b.y), w: Math.round(b.w), h: Math.round(b.h),
        rot: ((num(xf?.getAttribute('rot')) / 60000) % 360 + 360) % 360 || undefined, flipH: xf?.getAttribute('flipH') === '1', flipV: xf?.getAttribute('flipV') === '1' };
    };
    const styleColor = (el: Element, ref: string) => colorOf(path(el, 'style', ref), th, cm);
    const lineOf = (el: Element): Line | null | undefined => {
      const ln = kid(kid(el, 'spPr'), 'ln');
      const refIdx = num(path(el, 'style', 'lnRef')?.getAttribute('idx'));
      if (ln && kid(ln, 'noFill')) return null;
      const color = colorOf(kid(ln, 'solidFill'), th, cm) ?? (refIdx ? styleColor(el, 'lnRef') : undefined);
      if (!color) return ln ? null : refIdx ? undefined : null;
      const w = ln?.getAttribute('w') ? num(ln.getAttribute('w')) / EMU : th.lnWidths[refIdx - 1] ?? 1;
      const dash = kid(ln, 'prstDash')?.getAttribute('val');
      return { color, width: Math.round(w * 10) / 10, dash: !dash || dash === 'solid' ? undefined : /dot/i.test(dash) && !/dash/i.test(dash) ? 'dot' : 'dash' };
    };

    /** Lien d'un texte ou d'un objet (a:hlinkClick). */
    const linkOf = (hl: Element | undefined, owner: Part): Link | undefined => {
      if (!hl) return undefined;
      const action = hl.getAttribute('action') ?? '', r = owner.rels.get(hl.getAttribute('r:id') ?? hl.getAttributeNS(REL, 'id') ?? '');
      const jump = /jump=(\w+)/.exec(action)?.[1];
      if (jump) { const go = ({ nextslide: 'next', previousslide: 'prev', firstslide: 'first', lastslide: 'last' } as const)[jump as 'nextslide']; return go ? { go } : undefined; }
      if (/hlinksldjump/.test(action)) { const id = slideIds.get(r?.target ?? ''); return id ? { slide: id } : undefined; }
      const url = r?.url && cleanUrl(r.url);
      return url ? { url } : undefined;
    };
    // Liens, accroches et diagrammes : réglés une fois tous les objets lus.
    const pending: { ids: Map<string, string>; id: string; link?: Link; from?: string; to?: string }[] = [];
    const diagrams: Record<string, DiagramData> = {};
    /** Tourne ou retourne les objets d'un groupe autour de son centre. */
    const turn = (els: El[], c: { x: number; y: number }, rot: number, fh: boolean, fv: boolean) => {
      const a = (rot * Math.PI) / 180;
      for (const e of els) {
        let dx = e.x + e.w / 2 - c.x, dy = e.y + e.h / 2 - c.y;
        if (fh) dx = -dx;
        if (fv) dy = -dy;
        if (fh !== fv && e.rot) e.rot = (360 - e.rot) % 360;
        if (e.type === 'shape') { if (fh) e.flipH = !e.flipH || undefined; if (fv) e.flipV = !e.flipV || undefined; }
        e.x = Math.round(c.x + dx * Math.cos(a) - dy * Math.sin(a) - e.w / 2);
        e.y = Math.round(c.y + dx * Math.sin(a) + dy * Math.cos(a) - e.h / 2);
        if (rot) e.rot = ((e.rot ?? 0) + rot) % 360 || undefined;
      }
    };
    /** Marque comme groupe les objets lus depuis `from`. */
    const asGroup = (out: El[], from: number): string => {
      const g = uid('g'), made = out.slice(from);
      if (made.length > 1) for (const e of made) e.group = [g, ...(e.group ?? [])];
      return made.length === 1 ? made[0].id : g;
    };
    const settle = (out: El[]) => {
      const byId = new Map(out.map((e) => [e.id, e]));
      // Connecteurs : la rotation de PowerPoint devient un sens et un premier segment.
      for (const e of out) if (e.type === 'shape' && isLine(e.shape) && (e.rot || e.elbow)) {
        const side = Math.abs(((e.rot ?? 0) % 180) - 90) < 45, [a, b] = connectorEnds(e);
        if (e.elbow) e.elbow = side ? 'v' : 'h';
        setEnds(e, a, b);
      }
      for (const p of pending.splice(0)) {
        const id = p.ids.get(p.id);
        if (p.link) for (const e of out) if (e.id === id || e.group?.includes(id ?? '-')) e.link = p.link;
        const e = byId.get(id ?? '');
        if (e?.type !== 'shape' || !isLine(e.shape)) continue;
        for (const k of ['from', 'to'] as const) attach(e, k, byId.get(p.ids.get(p[k] ?? '') ?? ''));
      }
    };

    const readTree = async (tree: Element | undefined, tf: Tf, out: El[], inherited: boolean, ids: Map<string, string>, owner: Part) => {
      for (const el of tree?.children ?? []) {
        const name = el.localName;
        if (name === 'grpSp') {
          // Groupe : ses objets sont replacés dans le repère de la diapositive, et gardent le nom du groupe.
          const gx = kid(kid(el, 'grpSpPr'), 'xfrm');
          const o = kid(gx, 'off'), e = kid(gx, 'ext'), co = kid(gx, 'chOff'), ce = kid(gx, 'chExt');
          const ox = num(o?.getAttribute('x')) / EMU, oy = num(o?.getAttribute('y')) / EMU, ew = num(e?.getAttribute('cx')) / EMU, eh = num(e?.getAttribute('cy')) / EMU;
          const cxo = num(co?.getAttribute('x')) / EMU, cyo = num(co?.getAttribute('y')) / EMU, cw = num(ce?.getAttribute('cx'), 1) / EMU || 1, ch = num(ce?.getAttribute('cy'), 1) / EMU || 1;
          const sx = ew / cw || 1, sy = eh / ch || 1;
          const inner: Tf = (b) => tf({ x: ox + (b.x - cxo) * sx, y: oy + (b.y - cyo) * sy, w: b.w * sx, h: b.h * sy });
          const n0 = out.length, box = boxOf(gx, tf), gp = kid(kid(el, 'nvGrpSpPr'), 'cNvPr');
          await readTree(el, inner, out, inherited, ids, owner);
          if (box.rot || box.flipH || box.flipV) turn(out.slice(n0), { x: box.x + box.w / 2, y: box.y + box.h / 2 }, box.rot ?? 0, box.flipH, box.flipV);
          if (out.length === n0) continue;
          const g = asGroup(out, n0), no = gp?.getAttribute('id') ?? '', mark = gp?.getAttribute('title') ?? '', link = linkOf(kid(gp, 'hlinkClick'), owner);
          ids.set(no, g);
          if (link) pending.push({ ids, id: no, link });
          if (mark.startsWith(DIAGRAM_MARK)) {
            try { const d = JSON.parse(mark.slice(DIAGRAM_MARK.length)) as DiagramData; if (typeof d.text === 'string' && /^(org|process|steps|cycle|pyramid|blocks)$/.test(d.kind)) diagrams[g] = { kind: d.kind, text: d.text }; } catch { /* titre ordinaire */ }
          }
          continue;
        }
        if (name === 'AlternateContent') {
          const choice = kid(el, 'Choice'), fb = kid(el, 'Fallback');
          const pick = choice && [...choice.children].some((c) => c.localName === 'sp' || c.localName === 'pic' || c.localName === 'grpSp') ? choice : fb;
          if (pick) await readTree(pick, tf, out, inherited, ids, owner);
          continue;
        }
        const ph = phOf(el);
        if (inherited && ph) continue;
        const cNvPr = desc(el, 'cNvPr');
        const elName = cNvPr?.getAttribute('name') || undefined;
        const spid = cNvPr?.getAttribute('id') ?? '';
        const link = linkOf(kid(cNvPr, 'hlinkClick'), owner), tie = desc(el, 'cNvCxnSpPr');
        const st = kid(tie, 'stCxn')?.getAttribute('id') ?? undefined, en = kid(tie, 'endCxn')?.getAttribute('id') ?? undefined;
        const tail = desc(kid(kid(el, 'spPr'), 'ln'), 'tailEnd')?.getAttribute('type'), headOnly = !tail || tail === 'none' ? desc(kid(kid(el, 'spPr'), 'ln'), 'headEnd')?.getAttribute('type') : undefined;
        if (link || st || en) pending.push(headOnly && headOnly !== 'none' ? { ids, id: spid, link, from: en, to: st } : { ids, id: spid, link, from: st, to: en });
        if (name === 'sp' || name === 'cxnSp') {
          const xf = xfOf(el, ph);
          if (!xf) continue;
          const b = boxOf(xf, tf);
          const free = readFree(kid(kid(el, 'spPr'), 'custGeom'), kid(kid(kid(el, 'spPr'), 'xfrm'), 'ext'));
          const geom = kid(kid(el, 'spPr'), 'prstGeom')?.getAttribute('prst') ?? (free ? 'free' : 'rect');
          if (!free && kid(kid(el, 'spPr'), 'custGeom')) warnings.add($L('les formes libres sont remplacées par des rectangles'));
          const id = uid();
          ids.set(spid, id);
          if (ph && ['dt', 'ftr', 'sldNum', 'hdr'].includes(ph.type)) {
            // Pied de page : repris dans les réglages de la présentation.
            const txt = kids(kid(el, 'txBody'), 'p').map((p) => [...p.children].filter((c) => c.localName === 'r').map((r) => kid(r, 't')?.textContent ?? '').join('')).join(' ').trim();
            footer ??= {};
            if (!inherited) slideFooter = true;
            if (ph.type === 'sldNum') footer.number = true;
            else if (ph.type === 'dt') footer.date = true;
            else if (ph.type === 'ftr' && txt) footer.text = txt;
            continue;
          }
          const lineish = name === 'cxnSp' || /^(line|straightConnector1|bentConnector\d|curvedConnector\d)$/.test(geom);
          const fillRefColor = styleColor(el, 'fillRef');
          const spFill = free?.open ? null : fillOf(kid(el, 'spPr'), th, cm);
          const fontRefColor = styleColor(el, 'fontRef');
          const isTextBox = !!desc(el, 'cNvSpPr')?.getAttribute('txBox') || (!ph && spFill === undefined && !fillRefColor && !lineish && geom === 'rect' && !kid(kid(el, 'spPr'), 'ln'));
          if (lineish) {
            const ln = kid(kid(el, 'spPr'), 'ln');
            const head = kid(ln, 'headEnd')?.getAttribute('type'), tail = kid(ln, 'tailEnd')?.getAttribute('type');
            const has = (v?: string | null) => !!v && v !== 'none';
            // Une flèche en tête seulement : on inverse le sens de la ligne.
            const shape: ShapeKind = has(head) && has(tail) ? 'doubleArrow' : has(head) || has(tail) ? 'arrow' : 'line';
            const flip = has(head) && !has(tail);
            const l = lineOf(el) ?? { color: ct.text, width: 1 };
            out.push({ id, type: 'shape', shape, x: b.x, y: b.y, w: b.w, h: b.h, rot: b.rot, flipH: (b.flipH !== flip) || undefined, flipV: (b.flipV !== flip) || undefined, html: '', line: l, name: elName, ...(/^(bent|curved)/.test(geom) ? { elbow: 'h' as const } : {}) });
            continue;
          }
          const t = readText(el, ph, owner, isTextBox || ph ? undefined : fontRefColor);
          const valign = t.valign;
          if (ph || isTextBox) {
            const p: Placeholder | undefined = !ph ? undefined : ph.type === 'title' ? 'title' : ph.type === 'ctrTitle' ? 'ctrTitle' : ph.type === 'subTitle' ? 'subTitle'
              : ['body', 'obj'].includes(ph.type) ? (out.some((e) => e.type === 'text' && e.ph === 'body') ? 'body2' : 'body') : undefined;
            if (ph && !p && t.empty) continue;
            if (ph && p && t.empty && !['title', 'ctrTitle', 'subTitle', 'body', 'body2'].includes(p)) continue;
            const te: TextEl = { id, type: 'text', ph: p, x: b.x, y: b.y, w: b.w, h: b.h, rot: b.rot, html: t.empty ? (p === 'body' || p === 'body2' ? '<ul><li><p></p></li></ul>' : '<p></p>') : t.html,
              size: t.size, font: t.font && t.font !== (p === 'title' || p === 'ctrTitle' ? th.major : th.minor) ? t.font : undefined, bold: t.bold, align: t.align, valign, autofit: t.autofit, name: elName };
            const onT = lroot?.getAttribute('type') === 'title';
            const own = ct.master?.layouts[layoutKey(lroot) ?? 'blank']?.frames.find((f) => f.ph === p)?.color;
            const defColor = own ?? (p === 'title' || p === 'ctrTitle' ? (onT && ct.titleOnTitle) || ct.title : (onT && ct.textOnTitle) || ct.text);
            if (t.color && t.color !== defColor) te.color = t.color;
            if (spFill) te.fill = spFill;
            const l = lineOf(el);
            if (l) te.line = l;
            out.push(te);
            continue;
          }
          const KNOWN: ShapeKind[] = ['rect', 'roundRect', 'ellipse', 'triangle', 'rtTriangle', 'diamond', 'pentagon', 'hexagon', 'octagon', 'parallelogram', 'trapezoid', 'star5', 'heart', 'rightArrow', 'leftArrow', 'upArrow', 'downArrow', 'leftRightArrow', 'chevron', 'homePlate', 'wedgeRectCallout', 'wedgeEllipseCallout', 'cloud', 'plus'];
          const alias: Record<string, ShapeKind> = { flowChartProcess: 'rect', snip1Rect: 'rect', round1Rect: 'roundRect', round2SameRect: 'roundRect', flowChartAlternateProcess: 'roundRect', flowChartConnector: 'ellipse', star4: 'star5', star6: 'star5', star7: 'star5', star8: 'star5', wedgeRoundRectCallout: 'wedgeRectCallout', cloudCallout: 'cloud', flowChartDecision: 'diamond', notchedRightArrow: 'rightArrow', stripedRightArrow: 'rightArrow', mathPlus: 'plus', cube: 'rect', can: 'rect', flowChartTerminator: 'roundRect', ellipseRibbon: 'rect', frame: 'rect', donut: 'ellipse', pie: 'ellipse', arc: 'ellipse', blockArc: 'ellipse' };
          let kind: ShapeKind = KNOWN.includes(geom as ShapeKind) ? geom as ShapeKind : alias[geom] ?? 'rect';
          if (!KNOWN.includes(geom as ShapeKind) && !alias[geom] && !free) warnings.add($L('certaines formes sont simplifiées'));
          if (kind === 'rect' && geom === 'roundRect') kind = 'roundRect';
          const shadow = !!desc(kid(el, 'spPr'), 'outerShdw') || (!!num(path(el, 'style', 'effectRef')?.getAttribute('idx')) && false);
          out.push({ id, type: 'shape', shape: kind, x: b.x, y: b.y, w: b.w, h: b.h, rot: b.rot, flipH: b.flipH || undefined, flipV: b.flipV || undefined,
            fill: spFill !== undefined ? spFill : fillRefColor ?? null, line: lineOf(el), shadow: shadow || undefined, html: t.empty ? '' : t.html,
            size: t.size, color: t.color ?? fontRefColor ?? '#FFFFFF', font: t.font && t.font !== th.minor ? t.font : undefined, bold: t.bold, align: t.align ?? 'center', valign: valign ?? 'middle', autofit: t.autofit, name: elName, ...(free ? { free: { w: free.w, h: free.h, d: free.d } } : {}) });
          continue;
        }
        if (name === 'pic') {
          const blip = desc(kid(el, 'blipFill'), 'blip');
          const rid = blip?.getAttribute('r:embed') ?? blip?.getAttributeNS(REL, 'embed') ?? '';
          const r = owner.rels.get(rid);
          const xf = xfOf(el, ph);
          if (!r || !xf) continue;
          const avLink = desc(el, 'videoFile') ?? desc(el, 'audioFile'), avEmbed = desc(el, 'media');
          if ((avLink || avEmbed) && !inherited) {
            const at = [avEmbed?.getAttribute('r:embed'), avLink?.getAttribute('r:link')].map((k) => (k ? owner.rels.get(k)?.target : '')).find((k) => k && zip.file(k));
            if (!at) warnings.add($L('certaines vidéos ou sons sont liés à un fichier extérieur (leur image est gardée)'));
            else {
              const bx = boxOf(xf, tf);
              const id = uid();
              ids.set(spid, id);
              const mime = avMime(at);
              const kind = mime.startsWith('audio') || desc(el, 'audioFile') ? 'audio' as const : 'video' as const;
              if (!avIds.has(at)) avIds.set(at, putAv(new Blob([await zip.file(at)!.async('arraybuffer')], { type: mime }), mime));
              const tr = desc(avEmbed, 'trim');
              out.push({ id, type: 'media', kind, media: avIds.get(at)!, poster: (await mediaUrl(r.target)) ?? audioIcon(), x: bx.x, y: bx.y, w: bx.w, h: bx.h, rot: bx.rot,
                alt: cNvPr?.getAttribute('descr') || undefined, name: elName, from: num(tr?.getAttribute('st')) / 1000 || undefined, to: tr?.getAttribute('end') ? -num(tr.getAttribute('end')) / 1000 : undefined });
              continue;
            }
          }
          let src = await mediaUrl(r.target);
          if (!src) continue;
          const b = boxOf(xf, tf);
          const title = cNvPr?.getAttribute('title') ?? '';
          let meta: { fx?: PicFx; w?: number; h?: number; orig?: string } | null = null;
          if (title.startsWith(PIC_MARK)) { try { meta = JSON.parse(title.slice(PIC_MARK.length)); } catch { /* titre ordinaire */ } }
          const id = uid();
          ids.set(spid, id);
          let fx: PicFx | null = null, w = b.w, hh = b.h;
          if (meta?.orig) {
            const orig = await mediaUrl(resolvePath(owner.path, `../media/${meta.orig}`));
            if (orig) { src = orig; fx = meta.fx ?? null; w = meta.w ?? w; hh = meta.h ?? hh; }
          } else {
            // Réglages PowerPoint (rognage, couleurs, contour, ombre) ; la rotation libre reste celle de l'objet.
            const clone = el.cloneNode(true) as Element;
            const cx2 = clone.getElementsByTagName('a:xfrm')[0];
            cx2?.removeAttribute('rot');
            fx = drawingMlFx(clone);
          }
          const pe: PicEl = { id, type: 'image', src, x: b.x, y: b.y, w, h: hh, rot: b.rot, fx, alt: cNvPr?.getAttribute('descr') || undefined, name: elName };
          out.push(pe);
          continue;
        }
        if (name === 'graphicFrame') {
          const tbl = desc(el, 'tbl');
          const xf = kid(el, 'xfrm');
          const cref = desc(el, 'graphicData') && [...desc(el, 'graphicData')!.children].find((c) => c.localName === 'chart');
          if (cref && xf) {
            const target = owner.rels.get(cref.getAttribute('r:id') ?? cref.getAttributeNS(REL, 'id') ?? '')?.target;
            const cp = target ? await part(target) : null;
            const read = cp && readChartPart(cp.doc, (h) => colorOf(h, th, cm));
            if (read) {
              const { mixed, ...c } = read, b = boxOf(xf, tf), id = uid();
              if (mixed) warnings.add($L('les graphiques combinés sont affichés avec un seul type'));
              ids.set(spid, id);
              const alt = desc(el, 'cNvPr')?.getAttribute('descr') || undefined;
              const ce: ChartEl = { id, type: 'chart', ...c, x: b.x, y: b.y, w: b.w, h: b.h, name: elName };
              if (ce.color && ce.color.toUpperCase() === ct.text.toUpperCase()) delete ce.color;
              if (alt && alt !== chartSummary(ce)) ce.alt = alt;
              // Couleurs du thème : elles suivent un changement de thème.
              chartPalette(ct).forEach((c, k) => { if (ce.series[k]?.color?.toUpperCase() === c.toUpperCase()) delete ce.series[k].color; });
              out.push(ce);
              continue;
            }
          }
          if (!tbl || !xf) {
            const uri = desc(el, 'graphicData')?.getAttribute('uri') ?? '';
            // SmartArt : PowerPoint en garde le dessin tout fait, lu comme un groupe de formes.
            if (uri.includes('diagram') && xf) {
              const dm = desc(el, 'relIds'), data = await part(owner.rels.get(dm?.getAttribute('r:dm') ?? dm?.getAttributeNS(REL, 'dm') ?? '')?.target ?? '');
              const at = owner.rels.get(desc(data?.doc.documentElement, 'dataModelExt')?.getAttribute('relId') ?? '')?.target ?? relOf(owner, 'diagramDrawing')?.target;
              const dp = at ? await part(at) : null, off = kid(xf, 'off');
              const ox = num(off?.getAttribute('x')) / EMU, oy = num(off?.getAttribute('y')) / EMU, n0 = out.length;
              if (dp) await readTree(kid(dp.doc.documentElement, 'spTree'), (b) => tf({ ...b, x: b.x + ox, y: b.y + oy }), out, inherited, new Map(), dp);
              if (out.length > n0) { ids.set(spid, asGroup(out, n0)); continue; }
            }
            warnings.add(uri.includes('chart') ? $L('certains types de graphiques ne sont pas pris en charge') : uri.includes('diagram') ? $L('les graphiques SmartArt ne sont pas pris en charge') : $L('certains objets ne sont pas pris en charge'));
            continue;
          }
          const b = boxOf(xf, tf);
          const rows = kids(tbl, 'tr').map((tr) => kids(tr, 'tc').filter((tc) => tc.getAttribute('hMerge') !== '1').map((tc) =>
            kids(kid(tc, 'txBody'), 'p').map((p) => [...p.children].filter((c) => c.localName === 'r' || c.localName === 'fld').map((r) => kid(r, 't')?.textContent ?? '').join('')).join('\n')));
          const ncol = Math.max(1, ...rows.map((r) => r.length));
          for (const r of rows) while (r.length < ncol) r.push('');
          const grid = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => num(g.getAttribute('w'), 1));
          const tp = kid(tbl, 'tblPr');
          const firstSz = desc(tbl, 'rPr')?.getAttribute('sz');
          const id = uid();
          ids.set(spid, id);
          out.push({ id, type: 'table', x: b.x, y: b.y, w: b.w, h: b.h, rows, cols: grid.length === ncol ? grid : Array(ncol).fill(1),
            header: tp?.getAttribute('firstRow') === '1', banded: tp?.getAttribute('bandRow') === '1', size: firstSz ? num(firstSz) / 100 : 18, name: elName });
        }
      }
    };

    let slideFooter = false;
    // Décor de la disposition et du masque (logos, bandeaux), sauf si la diapositive le masque.
    const under: El[] = [];
    const showMaster = sroot.getAttribute('showMasterSp') !== '0';
    if (isLayout) {
      const key = layoutKey(lroot);
      ct.master ??= { size, all: [], layouts: {} };
      if (!ct.master.all.length && mp) { await readTree(mTree, ident, ct.master.all, true, new Map(), mp); settle(ct.master.all); }
      if (!key || ct.master.layouts[key]) continue;
      const frames: Frame[] = [];
      for (const el of lTree?.children ?? []) {
        const ph = phOf(el), xf = xfOf(el, ph);
        const p = !ph ? undefined : ph.type === 'title' || ph.type === 'ctrTitle' || ph.type === 'subTitle' ? ph.type : ph.type === 'body' || ph.type === 'obj' ? (ph.idx === '2' ? 'body2' : 'body') : undefined;
        if (!p || !xf) continue;
        const b = boxOf(xf, ident), lvl = kid(kid(kid(el, 'txBody'), 'lstStyle'), 'lvl1pPr'), d = kid(lvl, 'defRPr'), body = kid(kid(el, 'txBody'), 'bodyPr');
        const color = colorOf(kid(d, 'solidFill'), th, cm), font = fontName(kid(d, 'latin')?.getAttribute('typeface')), an = body?.getAttribute('anchor'), al = lvl?.getAttribute('algn');
        const title = p === 'title' || p === 'ctrTitle';
        frames.push({ ph: p, x: b.x, y: b.y, w: b.w, h: b.h, size: num(d?.getAttribute('sz'), title ? 4400 : 2800) / 100, valign: an === 'ctr' ? 'middle' : an === 'b' ? 'bottom' : 'top',
          ...(al === 'ctr' ? { align: 'center' as const } : al === 'r' ? { align: 'right' as const } : {}), ...(title || p === 'subTitle' || kid(lvl, 'buNone') ? {} : { list: true }),
          ...(color && color !== (title ? ct.title : ct.text) ? { color } : {}), ...(font ? { font } : {}), ...(d?.getAttribute('b') === '1' ? { bold: true } : {}) });
      }
      const under: El[] = [];
      await readTree(lTree, ident, under, true, new Map(), sp);
      settle(under);
      const bg = await bgOf(kid(lroot, 'cSld'), sp, cm);
      ct.master.layouts[key] = { frames, under, ...(bg ? { bg } : {}), ...(lroot?.getAttribute('showMasterSp') === '0' ? { plain: true } : {}) };
      continue;
    }
    if (showMaster && lroot && !known && !perso) {
      if (lroot.getAttribute('showMasterSp') !== '0' && mp) await readTree(mTree, ident, under, true, new Map(), mp);
      if (lp) await readTree(lTree, ident, under, true, new Map(), lp);
      settle(under);
    }
    const elements: El[] = [];
    const ids = new Map<string, string>();
    await readTree(sTree, ident, elements, false, ids, sp);
    settle(elements);

    // Fond : celui de la diapositive, sinon de la disposition, s'il diffère du masque.
    let bg = await bgOf(kid(sroot, 'cSld'), sp, cm);
    if (!bg && lp && !perso) bg = await bgOf(kid(lroot, 'cSld'), lp, cm);

    // Disposition.
    const has = (p: Placeholder) => elements.some((e) => e.type === 'text' && e.ph === p);
    const layout: LayoutKey = layoutKey(lroot) ?? (has('ctrTitle') ? 'title' : has('body2') ? 'twoContent' : has('title') && has('body') ? 'titleContent' : has('title') ? 'titleOnly' : 'blank');

    // Notes.
    const notesRel = relOf(sp, 'notesSlide');
    let notes = '';
    if (notesRel) {
      const np = await part(notesRel.target);
      const bodySp = [...(path(np?.doc.documentElement, 'cSld', 'spTree')?.children ?? [])].find((c) => { const p = phOf(c); return p && p.type === 'body'; });
      notes = kids(kid(bodySp, 'txBody'), 'p').map((p) => [...p.children].filter((c) => c.localName === 'r' || c.localName === 'fld' || c.localName === 'br')
        .map((r) => (r.localName === 'br' ? '\n' : kid(r, 't')?.textContent ?? '')).join('')).join('\n').trim();
    }

    // Transition.
    const trEl = [...sroot.getElementsByTagName('*')].find((n) => n.localName === 'transition' && n.namespaceURI?.includes('presentationml'));
    let transition: Transition | undefined;
    if (trEl) {
      const fxEl = [...trEl.children].find((c) => c.localName !== 'sndAc' && c.localName !== 'extLst');
      const map: Record<string, Transition['effect']> = { fade: 'fade', push: 'push', wipe: 'wipe', cover: 'cover', pull: 'cover', zoom: 'zoom', split: 'split', dissolve: 'fade', cut: 'none', randomBar: 'wipe', strips: 'wipe', blinds: 'wipe', checker: 'fade', circle: 'zoom', diamond: 'zoom', plus: 'zoom', wedge: 'zoom', wheel: 'zoom', newsflash: 'zoom', random: 'fade' };
      const effect = fxEl ? map[fxEl.localName] ?? 'fade' : 'none';
      const durAttr = trEl.getAttribute('p14:dur') ?? [...trEl.attributes].find((a) => a.localName === 'dur')?.value;
      const spd = trEl.getAttribute('spd');
      const dur = durAttr ? num(durAttr) : spd === 'fast' ? 400 : spd === 'slow' ? 1200 : 700;
      const adv = trEl.getAttribute('advTm');
      if (effect !== 'none' || adv) transition = { effect, dur, advance: adv ? num(adv) : undefined };
    }

    // Animations : entrées, sorties, trajectoires.
    const timing = [...sroot.children].find((c) => c.localName === 'timing');
    if (timing) {
      let order = 0;
      const PRESET: Record<string, Anim['effect']> = { '1': 'appear', '10': 'fade', '53': 'zoom', '22': 'wipe', '23': 'zoom', '21': 'wipe', '9': 'fade', '16': 'wipe', '3': 'wipe', '17': 'flyBottom', '42': 'flyBottom', '47': 'fade', '49': 'zoom' };
      const FLY: Record<string, Anim['effect']> = { '4': 'flyBottom', '8': 'flyLeft', '2': 'flyRight', '1': 'flyTop' };
      for (const ctn of timing.getElementsByTagName('*')) {
        const kind = ctn.localName === 'cTn' ? ({ entr: 'anim', exit: 'exit', path: 'motion' } as Record<string, CueKind>)[ctn.getAttribute('presetClass') ?? ''] : undefined;
        if (!kind) continue;
        const pid = ctn.getAttribute('presetID') ?? '';
        const effect: Anim['effect'] = pid === '2' ? FLY[ctn.getAttribute('presetSubtype') ?? '4'] ?? 'flyBottom' : PRESET[pid] ?? 'fade';
        const node = ctn.getAttribute('nodeType');
        const target = [...ctn.getElementsByTagName('*')].find((n) => n.localName === 'spTgt')?.getAttribute('spid') ?? '';
        const on = ids.get(target), els = elements.filter((e) => (e.id === on || e.group?.includes(on ?? '-')) && !e[kind]);
        if (!els.length) continue;
        const durs = [...ctn.getElementsByTagName('*')].filter((n) => n.localName === 'cTn').map((n) => num(n.getAttribute('dur'))).filter((d) => d > 1);
        const path = kind === 'motion' ? desc(ctn, 'animMotion')?.getAttribute('path')?.replace(/[^MLCZEmlcz0-9.\-\s,e]/g, '').trim() : undefined;
        if (kind === 'motion' && !path) continue;
        // Un groupe animé d'un bloc : ses objets bougent ensemble.
        els.forEach((el, k) => {
          const cue: Cue = { order: ++order, trigger: k || node === 'withEffect' ? 'with' : node === 'afterEffect' ? 'after' : 'click', dur: durs.length ? Math.max(...durs) : 500 };
          if (kind === 'motion') el.motion = { path: path!, ...cue }; else el[kind] = { effect, ...cue };
        });
      }
      // Vidéos et sons : volume, boucle, démarrage automatique.
      const avOf = (n: Element) => { const e = elements.find((k) => k.id === ids.get(desc(n, 'spTgt')?.getAttribute('spid') ?? '')); return e?.type === 'media' ? e : undefined; };
      for (const n of timing.getElementsByTagName('*')) {
        if (n.localName === 'cMediaNode') {
          const e = avOf(n);
          if (!e) continue;
          const v = n.getAttribute('mute') === '1' ? 0 : Math.min(1, num(n.getAttribute('vol'), 50000) / 80000);
          if (v < 1) e.volume = v;
          if (num(n.getAttribute('numSld'), 1) > 1) e.across = true;
          if (n.getAttribute('showWhenStopped') === '0') e.hideIcon = true;
          if (kid(n, 'cTn')?.getAttribute('repeatCount') === 'indefinite') e.loop = true;
        } else if (n.localName === 'cTn' && n.getAttribute('presetClass') === 'mediacall' && /^play/.test(desc(n, 'cmd')?.getAttribute('cmd') ?? '') && n.getAttribute('nodeType') !== 'clickEffect') {
          const e = avOf(n);
          if (e) e.auto = true;
        }
      }
    }
    // Durée du fichier ; la fin du découpage est notée par rapport à elle.
    for (const e of elements) if (e.type === 'media') {
      try { e.dur = (await probeAv(getAv(e.media)!.url, 'audio')).dur; } catch { warnings.add($L('« {0} » est dans un format que cet appareil ne lit pas (il est conservé)', e.name ?? $L('un média'))); }
      if (e.to !== undefined) e.to = e.dur ? e.dur + e.to : undefined;
    }
    if (desc(sroot, 'oleObj')) warnings.add($L('les objets incorporés ne sont pas pris en charge'));
    shapeNo += elements.length;
    footerSeen.push([layout === 'title', slideFooter]);
    slides.push({ id: slideIds.get(target)!, layout, elements, notes, bg, transition, hidden: sroot.getAttribute('show') === '0' || undefined, under: under.length ? under : undefined, ...(Object.keys(diagrams).length ? { diagrams } : {}) });
  }
  void shapeNo;
  if (footer && footerSeen.some(([t, f]) => t && !f) && footerSeen.some(([t, f]) => !t && f)) footer.notOnTitle = true;
  if (!slides.length) slides.push({ id: uid('s'), layout: 'title', elements: [], notes: '' });
  const p: Presentation = { size, theme: 'custom', slides, footer, customTheme: customTheme ?? undefined };
  if (known) {
    p.theme = known.key;
    delete p.customTheme;
    const o: Presentation['themeOverride'] = {};
    if (th.major !== known.heading) o.heading = th.major;
    if (th.minor !== known.body) o.body = th.minor;
    if (th.colors.accent1 && th.colors.accent1.toUpperCase() !== known.accents[0].toUpperCase()) o.accent = th.colors.accent1;
    if (Object.keys(o).length) p.themeOverride = o;
    for (const s of slides) {
      const def = s.layout === 'title' && known.titleBg ? known.titleBg : known.bg;
      if (s.bg && JSON.stringify(s.bg).toUpperCase() === JSON.stringify(def).toUpperCase()) delete s.bg;
    }
  }
  // Les fonds identiques à celui du thème ne sont pas répétés sur chaque diapositive.
  if (customTheme && !perso) for (const s of slides) if (s.bg && JSON.stringify(s.bg) === JSON.stringify(customTheme.bg)) delete s.bg;
  return { pres: p, warnings: [...warnings] };
}
