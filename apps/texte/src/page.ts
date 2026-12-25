// Mise en page : format, orientation, marges, colonnes, thème, en-têtes et pieds de page.
// SPDX-License-Identifier: MPL-2.0

import { $L, locale } from '@suite/ui/i18n';
import type { CiteStyle, Source } from './sources';
export const PAPER = {
  A4: { label: $L('A4 (21 × 29,7 cm)'), w: 210, h: 297 },
  A5: { label: $L('A5 (14,8 × 21 cm)'), w: 148, h: 210 },
  A3: { label: $L('A3 (29,7 × 42 cm)'), w: 297, h: 420 },
  Letter: { label: $L('Lettre US (21,59 × 27,94 cm)'), w: 215.9, h: 279.4 },
  Legal: { label: $L('Légal US (21,59 × 35,56 cm)'), w: 215.9, h: 355.6 },
} as const;
export type PaperKey = keyof typeof PAPER;

/** Marges prédéfinies, en millimètres (les marges d'un fichier ouvert sont conservées telles quelles). */
export const MARGIN_PRESETS = [
  { label: $L('Normales (2,5 cm)'), mm: 25 },
  { label: $L('Étroites (1,27 cm)'), mm: 12.7 },
  { label: $L('Modérées (1,9 cm)'), mm: 19 },
  { label: $L('Larges (3,8 cm)'), mm: 38 },
] as const;

export const DOC_THEMES = {
  standard: { label: 'Standard', body: 'Calibri', heading: 'Calibri Light', color: '#2F4AA8' },
  classique: { label: $L('Classique'), body: 'Cambria', heading: 'Cambria', color: '#7A2E2E' },
  moderne: { label: $L('Moderne'), body: 'Arial', heading: 'Arial', color: '#0F7C6B' },
  sobre: { label: $L('Sobre'), body: 'Times New Roman', heading: 'Arial', color: '#222222' },
} as const;
export type ThemeKey = keyof typeof DOC_THEMES;

/** Zone d'en-tête ou de pied de page en trois parties. Champs : {PAGE}, {PAGES}, {DATE}, {TITRE}. */
export interface HeaderFooter { left: string; center: string; right: string }
export const emptyHF = (): HeaderFooter => ({ left: '', center: '', right: '' });
export const hfIsEmpty = (h: HeaderFooter) => !h.left && !h.center && !h.right;

export interface Margins { top: number; right: number; bottom: number; left: number }
/** Filigrane : un mot en travers de chaque page. */
export interface Watermark { text: string; color: string; diagonal: boolean }
/** Bordure de page ; `inset` : distance au bord de la feuille, en mm. */
export interface PageBorder { style: 'single' | 'double' | 'dashed' | 'dotted'; width: number; color: string; inset: number }
export interface PageSettings {
  /** Format prédéfini, ou « custom » pour une taille saisie à la main. */
  paper: PaperKey | 'custom';
  /** Dimensions exactes en mm (un fichier ouvert peut avoir un format hors liste). */
  width: number;
  height: number;
  landscape: boolean;
  margins: Margins;
  columns: 1 | 2 | 3;
  theme: ThemeKey;
  header: HeaderFooter;
  footer: HeaderFooter;
  differentFirst: boolean;
  watermark?: Watermark;
  border?: PageBorder;
  /** Sources bibliographiques du document et style des citations. */
  sources?: Source[];
  citeStyle?: CiteStyle;
}
export const uniformMargins = (mm: number): Margins => ({ top: mm, right: mm, bottom: mm, left: mm });
export const defaultPage = (): PageSettings => ({
  paper: 'A4', width: 210, height: 297, landscape: false, margins: uniformMargins(25), columns: 1, theme: 'standard',
  header: emptyHF(), footer: emptyHF(), differentFirst: false,
});
/** Complète des réglages anciens ou partiels (brouillons, fichiers). */
export function normalizePage(p: Partial<PageSettings> & { margins?: unknown } = {}): PageSettings {
  const d = defaultPage();
  const out = { ...d, ...p } as PageSettings;
  if (typeof p.margins === 'number') out.margins = uniformMargins(p.margins);
  else if (!p.margins || typeof p.margins !== 'object') out.margins = d.margins;
  if (out.paper !== 'custom' && !PAPER[out.paper]) out.paper = 'A4';
  if (!p.width || !p.height) { const k = out.paper === 'custom' ? 'A4' : out.paper; out.width = PAPER[k].w; out.height = PAPER[k].h; }
  if (!DOC_THEMES[out.theme]) out.theme = 'standard';
  out.header = { ...emptyHF(), ...(p.header ?? {}) };
  out.footer = { ...emptyHF(), ...(p.footer ?? {}) };
  return out;
}
/** Format le plus proche (pour l'affichage dans le menu Taille). */
export function nearestPaper(wMm: number, hMm: number): PaperKey {
  const [a, b] = wMm < hMm ? [wMm, hMm] : [hMm, wMm];
  let best: PaperKey = 'A4', dist = Infinity;
  for (const [k, v] of Object.entries(PAPER) as [PaperKey, (typeof PAPER)[PaperKey]][]) {
    const d = Math.abs(v.w - a) + Math.abs(v.h - b);
    if (d < dist) { dist = d; best = k; }
  }
  return best;
}

/** Polices courantes, avec leurs équivalents libres embarqués (mêmes dimensions de caractères). */
export const FONT_STACKS: Record<string, string> = {
  'Calibri': 'Calibri, Carlito, sans-serif',
  'Calibri Light': '"Calibri Light", Carlito, sans-serif',
  'Cambria': 'Cambria, Caladea, serif',
  'Arial': 'Arial, Arimo, sans-serif',
  'Helvetica': 'Helvetica, Arial, Arimo, sans-serif',
  'Times New Roman': '"Times New Roman", Tinos, serif',
  'Courier New': '"Courier New", Cousine, monospace',
  'Georgia': 'Georgia, Tinos, serif',
  'Verdana': 'Verdana, Arimo, sans-serif',
  'Segoe UI': '"Segoe UI", Arimo, sans-serif',
  'Comic Sans MS': '"Comic Sans MS", cursive',
};
export const fontStack = (name: string) => FONT_STACKS[name] ?? `"${name}", Carlito, sans-serif`;
export const firstFont = (cssStack: string) => cssStack.split(',')[0].trim().replace(/^["']|["']$/g, '');

export const MM_PX = 96 / 25.4;

export interface PageGeometry {
  pageW: number; pageH: number; mTop: number; mRight: number; mBottom: number; mLeft: number;
  textW: number; contentH: number; gap: number; columns: number;
}
export function geometry(s: PageSettings, gap: number): PageGeometry {
  const [w, h] = s.landscape ? [s.height, s.width] : [s.width, s.height];
  const g = {
    pageW: w * MM_PX, pageH: h * MM_PX,
    mTop: s.margins.top * MM_PX, mRight: s.margins.right * MM_PX, mBottom: s.margins.bottom * MM_PX, mLeft: s.margins.left * MM_PX,
    textW: 0, contentH: 0, gap, columns: s.columns,
  };
  g.textW = g.pageW - g.mLeft - g.mRight;
  g.contentH = g.pageH - g.mTop - g.mBottom;
  return g;
}

/** Taille des lettres du filigrane (px) : le texte occupe les trois quarts de la largeur (ou de la diagonale). */
export function watermarkSize(w: Watermark, pageW: number, pageH: number): number {
  const c = document.createElement('canvas').getContext('2d');
  let len = w.text.length * 60;
  if (c) { c.font = '700 100px Calibri, Carlito, Arial, sans-serif'; len = c.measureText(w.text).width || len; }
  const room = w.diagonal ? Math.min(pageW, pageH) * Math.SQRT2 * 0.72 : pageW * 0.78;
  return Math.min(pageH / 4, (room / len) * 100);
}
/** Filigrane et bordure, dessinés sur la feuille derrière le texte. */
export function decorateSheet(sheet: HTMLElement, s: PageSettings, g: PageGeometry): void {
  if (s.watermark?.text) {
    const d = document.createElement('div');
    d.className = 'pg-watermark';
    const t = document.createElement('span');
    t.textContent = s.watermark.text;
    t.style.cssText = `color:${s.watermark.color};font-size:${watermarkSize(s.watermark, g.pageW, g.pageH)}px;transform:rotate(${s.watermark.diagonal ? -45 : 0}deg)`;
    d.append(t);
    sheet.append(d);
  }
  if (s.border) {
    const b = s.border, d = document.createElement('div');
    d.className = 'pg-border';
    // Le trait double de Word compte l'épaisseur de chaque trait.
    d.style.cssText = `inset:${b.inset}mm;border:${b.style === 'double' ? b.width * 3 : b.width}pt ${b.style === 'single' ? 'solid' : b.style} ${b.color}`;
    sheet.append(d);
  }
}

/** Variables CSS du document (polices et couleurs du thème) et règle d'impression. */
export function applyTheme(page: HTMLElement, s: PageSettings): void {
  const t = DOC_THEMES[s.theme];
  page.style.setProperty('--doc-font', fontStack(t.body));
  page.style.setProperty('--doc-heading-font', fontStack(t.heading));
  page.style.setProperty('--doc-heading-color', t.color);
  const [w, h] = s.landscape ? [s.height, s.width] : [s.width, s.height];
  let style = document.getElementById('page-rule') as HTMLStyleElement | null;
  if (!style) { style = document.createElement('style'); style.id = 'page-rule'; document.head.append(style); }
  // À l'impression, chaque feuille affichée devient une page : marges d'impression nulles.
  style.textContent = `@page { size: ${w}mm ${h}mm; margin: 0; }`;
}

/** Remplace les champs d'un en-tête ou pied de page. */
export function fillFields(text: string, page: number, pages: number, title: string): string {
  return text.replace(/\{PAGE\}/g, String(page)).replace(/\{PAGES\}/g, String(pages))
    .replace(/\{DATE\}/g, new Date().toLocaleDateString(locale)).replace(/\{TITRE\}/g, title);
}
