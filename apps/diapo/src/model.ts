// Modèle de la présentation : diapositives, objets (texte, formes, images), thème, transitions et animations.
// Indépendant de l'affichage et des formats de fichier. Les positions sont en pixels (96 par pouce),
// comme dans PowerPoint : 1280 × 720 pour le format 16:9, 960 × 720 pour le 4:3.
// SPDX-License-Identifier: MPL-2.0
import type { PicFx } from '@suite/ui';
import type { ChartKind } from '../../tableur/src/model';

export type SlideSize = '16:9' | '4:3';
export const SIZES: Record<SlideSize, { w: number; h: number }> = { '16:9': { w: 1280, h: 720 }, '4:3': { w: 960, h: 720 } };

export type ShapeKind =
  | 'rect' | 'roundRect' | 'ellipse' | 'triangle' | 'rtTriangle' | 'diamond' | 'pentagon' | 'hexagon' | 'octagon'
  | 'parallelogram' | 'trapezoid' | 'star5' | 'heart' | 'rightArrow' | 'leftArrow' | 'upArrow' | 'downArrow'
  | 'leftRightArrow' | 'chevron' | 'homePlate' | 'wedgeRectCallout' | 'wedgeEllipseCallout' | 'cloud' | 'plus'
  | 'line' | 'arrow' | 'doubleArrow';

export interface Line { color: string; width: number; dash?: 'solid' | 'dash' | 'dot' }

/** Animation d'entrée d'un objet, déclenchée au clic (ou avec/après la précédente). */
export interface Anim {
  effect: 'appear' | 'fade' | 'flyBottom' | 'flyLeft' | 'flyRight' | 'flyTop' | 'zoom' | 'wipe';
  trigger?: 'click' | 'with' | 'after';
  /** Ordre dans la diapositive (1, 2, 3…). */
  order: number;
  /** Durée en millisecondes. */
  dur?: number;
}

interface Base {
  id: string;
  x: number; y: number; w: number; h: number;
  /** Rotation en degrés, sens horaire. */
  rot?: number;
  anim?: Anim;
  /** Nom affiché dans le volet Sélection et lu par les lecteurs d'écran. */
  name?: string;
}

export type Placeholder = 'title' | 'ctrTitle' | 'subTitle' | 'body' | 'body2' | 'footer' | 'sldNum' | 'date';

/** Texte mis en forme (HTML simple : p, ul/ol/li, strong, em, u, s, span avec style). */
export interface TextProps {
  html: string;
  /** Taille de base en points (les passages peuvent avoir leur propre taille). */
  size?: number;
  color?: string;
  font?: string;
  bold?: boolean;
  align?: 'left' | 'center' | 'right' | 'justify';
  valign?: 'top' | 'middle' | 'bottom';
  /** Réduit le texte s'il déborde (comme « Ajuster le texte » de PowerPoint). */
  autofit?: boolean;
}

export interface TextEl extends Base, TextProps {
  type: 'text';
  /** Espace réservé de la disposition (titre, contenu…) ; absent pour une zone de texte libre. */
  ph?: Placeholder;
  fill?: string | null;
  line?: Line | null;
}

export interface ShapeEl extends Base, TextProps {
  type: 'shape';
  shape: ShapeKind;
  fill?: string | null;
  line?: Line | null;
  flipH?: boolean;
  flipV?: boolean;
  shadow?: boolean;
}

export interface PicEl extends Base {
  type: 'image';
  src: string;
  fx?: PicFx | null;
  alt?: string;
  ph?: Placeholder;
}

export interface TableEl extends Base {
  type: 'table';
  /** Contenu des cellules (texte simple, une ligne par paragraphe). */
  rows: string[][];
  /** Largeurs relatives des colonnes. */
  cols: number[];
  header?: boolean;
  banded?: boolean;
  size?: number;
}

/** Vidéo ou son. Le fichier est gardé à part (voir av.ts) ; `media` est sa clé. */
export interface MediaEl extends Base {
  type: 'media';
  kind: 'video' | 'audio';
  media: string;
  /** Image d'aperçu (vidéo) ou icône (son). */
  poster: string;
  /** Durée du fichier, en secondes. */
  dur?: number;
  /** Démarre seul à l'arrivée sur la diapositive ; sinon, au clic sur l'objet. */
  auto?: boolean;
  loop?: boolean;
  /** Son : continue sur les diapositives suivantes. */
  across?: boolean;
  /** Son : icône cachée pendant le diaporama. */
  hideIcon?: boolean;
  /** Volume, de 0 à 1 (1 par défaut). */
  volume?: number;
  /** Passage lu, en secondes. */
  from?: number; to?: number;
  alt?: string;
}

/** Graphique : les données sont dans la diapositive (et dans un classeur joint à l'enregistrement). */
export interface ChartEl extends Base {
  type: 'chart';
  kind: ChartKind;
  /** Catégories (abscisses pour un nuage de points). */
  cats: string[];
  series: { name: string; values: (number | null)[]; color?: string }[];
  title?: string;
  legend?: 'right' | 'bottom' | 'top' | 'none';
  labels?: boolean;
  stacked?: boolean;
  /** Format des nombres, à la façon d'Excel. */
  fmt?: string;
  /** Taille du texte, en points. */
  size?: number;
  /** Couleur du texte (celle du thème par défaut). */
  color?: string;
  alt?: string;
}

export type El = TextEl | ShapeEl | PicEl | TableEl | MediaEl | ChartEl;

export type Background =
  | { type: 'color'; color: string }
  | { type: 'gradient'; from: string; to: string; angle: number }
  | { type: 'image'; src: string };

export interface Transition {
  effect: 'none' | 'fade' | 'push' | 'wipe' | 'cover' | 'zoom' | 'split';
  /** Durée en millisecondes. */
  dur?: number;
  /** Passage automatique après ce délai (millisecondes). */
  advance?: number;
}

export type LayoutKey = 'title' | 'titleContent' | 'section' | 'twoContent' | 'titleOnly' | 'blank';

export interface Slide {
  id: string;
  layout: LayoutKey;
  elements: El[];
  notes: string;
  bg?: Background;
  transition?: Transition;
  hidden?: boolean;
  /** Décor venu du masque ou de la disposition d'un fichier ouvert (logos, bandeaux) : affiché sous les objets, non sélectionnable. */
  under?: El[];
}

export interface Presentation {
  size: SlideSize;
  theme: string;
  slides: Slide[];
  /** Pied de page, numéro et date sur les diapositives (sauf celle de titre). */
  footer?: { text?: string; number?: boolean; date?: boolean; notOnTitle?: boolean };
  /** Polices et couleurs du thème remplacées par l'utilisateur. */
  themeOverride?: { heading?: string; body?: string; accent?: string };
  /** Thème lu dans un fichier ouvert (quand `theme` vaut « custom »). */
  customTheme?: CustomTheme;
}

/** Thème d'un fichier ouvert : couleurs, polices et fond de son masque. */
export interface CustomTheme {
  name: string;
  heading: string; body: string;
  bg: Background; titleBg?: Background;
  title: string; text: string; titleOnTitle?: string; textOnTitle?: string;
  accents: string[];
}

let seq = 0;
export const uid = (p = 'e') => `${p}${Date.now().toString(36)}${(seq++).toString(36)}${Math.random().toString(36).slice(2, 5)}`;

export const isTextual = (e: El): e is TextEl | ShapeEl => e.type === 'text' || e.type === 'shape';

/** Le texte est-il vide (aucun caractère visible) ? */
export function emptyHtml(html: string | undefined): boolean {
  if (!html) return true;
  return !html.replace(/<[^>]+>/g, '').replace(/&nbsp;|\s/g, '');
}

/** Texte brut (pour les miniatures, la recherche, le plan). */
export function plainText(html: string): string {
  return html.replace(/<\/(p|li|h\d)>/g, '\n').replace(/<br\s*\/?>/g, '\n').replace(/<[^>]+>/g, '')
    .replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&')
    .replace(/\n{2,}/g, '\n').trim();
}

export const escapeHtml = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
/** Paragraphes HTML à partir de lignes de texte. */
export const paras = (...lines: string[]) => lines.map((l) => `<p>${escapeHtml(l)}</p>`).join('');
/** Liste à puces HTML. */
export const bullets = (...lines: string[]) => `<ul>${lines.map((l) => `<li><p>${escapeHtml(l)}</p></li>`).join('')}</ul>`;
