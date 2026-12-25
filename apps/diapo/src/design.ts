// Thèmes (couleurs, polices, fond, décor) et dispositions (emplacements du titre et du contenu).
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { SIZES, uid, type Background, type El, type Frame, type LayoutKey, type Master, type Placeholder, type Presentation, type ShapeKind, type Slide, type SlideSize, type TextEl } from './model';

/** Élément de décor du thème, en fractions de la diapositive. */
export interface Decor { shape: ShapeKind; x: number; y: number; w: number; h: number; color: string; opacity?: number; on?: 'title' | 'content' }

export interface Theme {
  key: string;
  name: string;
  heading: string;
  body: string;
  bg: Background;
  /** Fond de la diapositive de titre, s'il diffère. */
  titleBg?: Background;
  title: string;
  text: string;
  /** Couleur du titre sur la diapositive de titre, si elle diffère. */
  titleOnTitle?: string;
  textOnTitle?: string;
  accents: string[];
  decor: Decor[];
  /** Masque fait par l'utilisateur. */
  master?: Master;
}

export const THEMES: Theme[] = [
  { key: 'office', name: $L('Blanc'), heading: 'Calibri Light', body: 'Calibri', bg: { type: 'color', color: '#FFFFFF' },
    title: '#1F1F1F', text: '#262626', accents: ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'], decor: [] },
  { key: 'diapo', name: 'Orange', heading: 'Calibri', body: 'Calibri', bg: { type: 'color', color: '#FFFFFF' },
    title: '#B45F00', text: '#2B2B2B', accents: ['#F08C00', '#4361EE', '#0F9D7A', '#D1495B', '#6C757D', '#FFC857'],
    decor: [{ shape: 'rect', x: 0, y: 0, w: 0.018, h: 1, color: '#F08C00' }, { shape: 'rect', x: 0, y: 0.93, w: 1, h: 0.07, color: '#F08C00', opacity: 0.12, on: 'content' },
      { shape: 'rect', x: 0, y: 0.62, w: 1, h: 0.012, color: '#F08C00', on: 'title' }] },
  { key: 'syndical', name: $L('Rouge'), heading: 'Arial', body: 'Arial', bg: { type: 'color', color: '#FFFFFF' },
    titleBg: { type: 'color', color: '#C8102E' }, title: '#C8102E', text: '#222222', titleOnTitle: '#FFFFFF', textOnTitle: '#FFE3E6',
    accents: ['#C8102E', '#1D3557', '#F4A261', '#2A9D8F', '#6D6875', '#E9C46A'],
    decor: [{ shape: 'rect', x: 0, y: 0, w: 1, h: 0.025, color: '#C8102E', on: 'content' }, { shape: 'rect', x: 0.07, y: 0.235, w: 0.12, h: 0.008, color: '#C8102E', on: 'content' }] },
  { key: 'ocean', name: $L('Océan'), heading: 'Calibri', body: 'Calibri', bg: { type: 'gradient', from: '#0B3C5D', to: '#1D6996', angle: 135 },
    title: '#FFFFFF', text: '#E8F1F8', accents: ['#5BC0EB', '#FDE74C', '#9BC53D', '#E55934', '#FA7921', '#C3E3F7'], decor: [] },
  { key: 'ardoise', name: $L('Ardoise'), heading: 'Calibri', body: 'Calibri', bg: { type: 'color', color: '#1F2933' },
    title: '#F5F7FA', text: '#CBD2D9', accents: ['#F08C00', '#3EBD93', '#47A3F3', '#EF4E4E', '#F7D070', '#9AA5B1'],
    decor: [{ shape: 'rect', x: 0.07, y: 0.235, w: 0.08, h: 0.01, color: '#F08C00', on: 'content' }] },
  { key: 'nature', name: 'Nature', heading: 'Cambria', body: 'Calibri', bg: { type: 'color', color: '#F6F8F1' },
    title: '#2D6A4F', text: '#1B2D23', accents: ['#40916C', '#95D5B2', '#D4A373', '#E76F51', '#264653', '#B7B7A4'],
    decor: [{ shape: 'ellipse', x: 0.78, y: -0.25, w: 0.4, h: 0.62, color: '#95D5B2', opacity: 0.35 }, { shape: 'ellipse', x: -0.08, y: 0.82, w: 0.25, h: 0.38, color: '#40916C', opacity: 0.18 }] },
  { key: 'papier', name: $L('Papier'), heading: 'Cambria', body: 'Cambria', bg: { type: 'color', color: '#FBF7EF' },
    title: '#5C3D2E', text: '#3A2E26', accents: ['#B85C38', '#E0C097', '#5C3D2E', '#2D4263', '#C84B31', '#ECDBBA'],
    decor: [{ shape: 'rect', x: 0.04, y: 0.05, w: 0.92, h: 0.9, color: '#E0C097', opacity: 0.0 }] },
  { key: 'violet', name: 'Violet', heading: 'Calibri Light', body: 'Calibri', bg: { type: 'gradient', from: '#3A0CA3', to: '#7209B7', angle: 160 },
    title: '#FFFFFF', text: '#EDE7F6', accents: ['#F72585', '#4CC9F0', '#FFD166', '#06D6A0', '#B5179E', '#4361EE'], decor: [] },
];
export const themeOf = (p: Presentation): Theme => {
  const t = p.theme === 'custom' && p.customTheme ? { ...p.customTheme, ...(p.masterMode && p.slides[0].bg ? { bg: p.slides[0].bg } : {}), key: 'custom', decor: [] } : THEMES.find((x) => x.key === p.theme) ?? THEMES[0];
  const o = p.themeOverride;
  if (!o) return t;
  return { ...t, heading: o.heading ?? t.heading, body: o.body ?? t.body, accents: o.accent ? [o.accent, ...t.accents.slice(1)] : t.accents };
};

export const LAYOUTS: { key: LayoutKey; name: string }[] = [
  { key: 'title', name: $L('Diapositive de titre') },
  { key: 'titleContent', name: $L('Titre et contenu') },
  { key: 'section', name: $L('En-tête de section') },
  { key: 'twoContent', name: $L('Deux contenus') },
  { key: 'titleOnly', name: $L('Titre seul') },
  { key: 'blank', name: $L('Vide') },
];

export const PROMPTS: Partial<Record<Placeholder, string>> = {
  title: $L('Cliquez pour ajouter un titre'), ctrTitle: $L('Cliquez pour ajouter un titre'), subTitle: $L('Cliquez pour ajouter un sous-titre'),
  body: $L('Cliquez pour ajouter du texte'), body2: $L('Cliquez pour ajouter du texte'),
};

/** Emplacements d'une disposition, pour le format 16:9 (réduits en largeur pour le 4:3). */
function frames(layout: LayoutKey): Frame[] {
  const title: Frame = { ph: 'title', x: 88, y: 38, w: 1104, h: 139, size: 40, valign: 'middle' };
  switch (layout) {
    case 'title': return [
      { ph: 'ctrTitle', x: 160, y: 118, w: 960, h: 250, size: 54, align: 'center', valign: 'bottom' },
      { ph: 'subTitle', x: 160, y: 378, w: 960, h: 174, size: 24, align: 'center', valign: 'top' }];
    case 'titleContent': return [title, { ph: 'body', x: 88, y: 191, w: 1104, h: 457, size: 26, list: true }];
    case 'section': return [
      { ph: 'title', x: 88, y: 180, w: 1104, h: 300, size: 54, valign: 'bottom' },
      { ph: 'body', x: 88, y: 482, w: 1104, h: 158, size: 24 }];
    case 'twoContent': return [title,
      { ph: 'body', x: 88, y: 191, w: 544, h: 457, size: 24, list: true },
      { ph: 'body2', x: 648, y: 191, w: 544, h: 457, size: 24, list: true }];
    case 'titleOnly': return [title];
    case 'blank': return [];
  }
}

/** Emplacements d'une disposition : ceux du masque du thème, s'il en a un. */
export function layoutFrames(layout: LayoutKey, size: SlideSize, t?: { master?: Master }): Frame[] {
  const own = t?.master?.layouts[layout];
  if (own) {
    const r = SIZES[size].w / SIZES[t!.master!.size].w;
    return own.frames.map((f) => ({ ...f, x: Math.round(f.x * r), w: Math.round(f.w * r) }));
  }
  const k = SIZES[size].w / 1280;
  return frames(layout).map((f) => ({ ...f, x: Math.round(f.x * k), w: Math.round(f.w * k) }));
}

/** Espace réservé vide pour une disposition. */
export function placeholder(f: Frame): TextEl {
  const isTitle = f.ph === 'title' || f.ph === 'ctrTitle';
  return { id: uid(), type: 'text', ph: f.ph, x: f.x, y: f.y, w: f.w, h: f.h, size: f.size, html: f.list ? '<ul><li><p></p></li></ul>' : '<p></p>',
    align: f.align, valign: f.valign ?? 'top', autofit: true, ...(isTitle || f.bold ? { bold: !!f.bold } : {}) };
}

export function newSlide(layout: LayoutKey, size: SlideSize, t?: Theme): Slide {
  return { id: uid('s'), layout, elements: layoutFrames(layout, size, t).map(placeholder), notes: '' };
}

/**
 * Change la disposition d'une diapositive : le titre et le contenu déjà saisis sont gardés et replacés,
 * les espaces réservés vides en trop disparaissent, les autres objets ne bougent pas.
 */
export function applyLayout(slide: Slide, layout: LayoutKey, size: SlideSize, t?: Theme): Slide {
  const fr = layoutFrames(layout, size, t);
  const used = new Set<El>();
  const pick = (ph: Placeholder) => {
    const same = (e: El) => e.type === 'text' && !used.has(e) && (e.ph === ph
      || ((ph === 'title' || ph === 'ctrTitle') && (e.ph === 'title' || e.ph === 'ctrTitle'))
      || ((ph === 'body' || ph === 'subTitle') && (e.ph === 'body' || e.ph === 'subTitle')));
    return slide.elements.find(same) as TextEl | undefined;
  };
  const placed: El[] = fr.map((f) => {
    const old = pick(f.ph);
    if (!old) return placeholder(f);
    used.add(old);
    const fresh = placeholder(f);
    // Un contenu en liste devient un paragraphe simple dans un sous-titre, et inversement.
    let html = old.html;
    if (f.ph === 'subTitle' || (f.ph === 'body' && layout === 'section')) html = html.replace(/<\/?(ul|ol)>/g, '').replace(/<li>/g, '').replace(/<\/li>/g, '');
    else if (f.list && !/<(ul|ol)>/.test(html)) html = `<ul>${html.replace(/<p>/g, '<li><p>').replace(/<\/p>/g, '</p></li>')}</ul>`;
    return { ...old, ...fresh, id: old.id, html, size: old.size === undefined ? fresh.size : fresh.size, color: old.color, font: old.font, anim: old.anim };
  });
  const rest = slide.elements.filter((e) => !used.has(e) && !(e.type === 'text' && e.ph && !e.ph.startsWith('footer') && /^(<ul><li>)?<p><\/p>/.test(e.html) && e.html.replace(/<[^>]+>/g, '') === ''));
  // Les espaces réservés non vides qui n'ont plus de place restent, comme zones de texte ordinaires.
  const kept = rest.map((e) => (e.type === 'text' && e.ph ? { ...e, ph: undefined } : e));
  return { ...slide, layout, elements: [...placed, ...kept] };
}

/** Polices d'affichage : les polices Office sont remplacées par leurs équivalentes libres de mêmes dimensions. */
export function fontStack(name: string | undefined): string {
  const n = name ?? 'Calibri';
  const alt: Record<string, string> = {
    'calibri': 'Carlito', 'calibri light': 'Carlito', 'cambria': 'Caladea', 'arial': 'Arimo', 'helvetica': 'Arimo',
    'times new roman': 'Tinos', 'courier new': 'Cousine', 'aptos': 'Carlito', 'aptos display': 'Carlito', 'segoe ui': 'Arimo',
  };
  const a = alt[n.toLowerCase()];
  const generic = /cambria|times|georgia|garamond|serif/i.test(n) && !/sans/i.test(n) ? 'serif' : /courier|mono/i.test(n) ? 'monospace' : 'sans-serif';
  return `"${n}"${a ? `, ${a}` : ''}, ${generic}`;
}

export const FONTS = ['Calibri', 'Calibri Light', 'Cambria', 'Arial', 'Times New Roman', 'Courier New', 'Georgia', 'Verdana', 'Segoe UI', 'Comic Sans MS'];
export const FONT_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96];

/** Couleur des liens, lisible sur le fond du thème (la même est écrite dans les fichiers). */
export function linkColor(t: Theme): string {
  const c = t.bg.type === 'color' ? t.bg.color : t.bg.type === 'gradient' ? t.bg.from : '#FFFFFF';
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(c.slice(i, i + 2), 16));
  return 0.299 * r + 0.587 * g + 0.114 * b < 120 ? '#9CC8FF' : '#0563C1';
}

/** CSS d'un fond. */
export function bgCss(b: Background): string {
  if (b.type === 'color') return b.color;
  if (b.type === 'gradient') return `linear-gradient(${b.angle}deg, ${b.from}, ${b.to})`;
  return `center / cover no-repeat url("${b.src}")`;
}
export const slideBg = (s: Slide, t: Theme): Background => s.bg ?? t.master?.layouts[s.layout]?.bg ?? (s.layout === 'title' && t.titleBg ? t.titleBg : t.bg);
/** Objets du masque affichés sous ceux d'une diapositive. */
export function masterEls(s: Slide, p: Presentation): El[] {
  if (p.masterMode) return s === p.slides[0] || s.id === p.slides[0].id || s.plain ? [] : p.slides[0].elements;
  const m = p.customTheme && p.theme === 'custom' ? p.customTheme.master : undefined;
  if (!m) return [];
  const l = m.layouts[s.layout], k = SIZES[p.size].w / SIZES[m.size].w;
  const els = [...(l?.plain ? [] : m.all), ...(l?.under ?? [])];
  return k === 1 ? els : els.map((e) => scaleEl(e, k));
}
/** Objet mis à l'échelle en largeur, pour un autre format de diapositive ; les images gardent leurs proportions. */
export function scaleEl(e: El, k: number): El {
  const pic = e.type === 'image' || e.type === 'media';
  const w = pic ? e.w * Math.min(1, k) : e.w * k, h = pic ? e.h * Math.min(1, k) : e.h;
  return { ...e, x: Math.round(e.x * k + (e.w * k - w) / 2), w: Math.round(w), h: Math.round(h) } as El;
}
