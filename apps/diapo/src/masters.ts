// Mode masque : la première « diapositive » porte les objets communs, les suivantes sont les dispositions.
// Elles se modifient avec l'éditeur ordinaire ; « Appliquer » en fait le thème de la présentation.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { store } from '@suite/platform';
import { LAYOUTS, layoutFrames, placeholder, themeOf } from './design';
import { mix } from './render';
import { SIZES, emptyHtml, uid, type CustomTheme, type El, type Frame, type LayoutKey, type Master, type MasterLayout, type Presentation, type ShapeEl, type ShapeKind, type Slide, type TextEl } from './model';

const SAMPLE = (f: Frame) => (f.ph === 'title' || f.ph === 'ctrTitle' ? `<p>${$L('Style du titre')}</p>` : f.ph === 'subTitle' ? `<p>${$L('Style du sous-titre')}</p>`
  : `<ul><li><p>${$L('Texte de premier niveau')}</p><ul><li><p>${$L('Deuxième niveau')}</p></li></ul></li></ul>`);
export const layoutName = (s: Slide) => (s.id === MASTER_ALL ? $L('Toutes les dispositions') : LAYOUTS.find((l) => l.key === s.layout)?.name ?? '');
export const MASTER_ALL = 'masque';

/** Présentation de travail du mode masque. */
export function masterDeck(p: Presentation): Presentation {
  const t = themeOf(p), { w, h } = SIZES[p.size], back = t.bg.type === 'color' ? t.bg.color : t.bg.type === 'gradient' ? t.bg.from : '#FFFFFF';
  // Décor d'un thème de Diapo : converti en vraies formes, modifiables.
  const decor = (on: 'title' | 'content' | undefined): El[] => t.decor.filter((d) => d.on === on && d.opacity !== 0).map((d): ShapeEl => ({ id: uid(), type: 'shape', shape: d.shape as ShapeKind, x: Math.round(d.x * w), y: Math.round(d.y * h), w: Math.round(d.w * w), h: Math.round(d.h * h),
    fill: d.opacity !== undefined && d.opacity < 1 ? mix(d.color, back, 1 - d.opacity) : d.color, line: null, html: '', name: $L('Décor') }));
  const m = t.master, k = m ? w / SIZES[m.size].w : 1;
  const scaled = (els: El[]) => structuredClone(els).map((e) => (k === 1 ? e : { ...e, x: Math.round(e.x * k), w: Math.round(e.w * k) } as El));
  // Décor d'un fichier ouvert : celui de la première diapositive de chaque disposition.
  const found = (key: LayoutKey) => structuredClone((p.slides.find((s) => s.layout === key && s.under?.length) ?? p.slides.find((s) => s.under?.length && s.layout !== 'title' && key !== 'title'))?.under ?? []);
  const slides: Slide[] = [{ id: MASTER_ALL, layout: 'blank', elements: m ? scaled(m.all) : decor(undefined), notes: '', bg: structuredClone(t.bg) }];
  for (const l of LAYOUTS) {
    const own = m?.layouts[l.key], title = l.key === 'title';
    const under = own ? scaled(own.under) : [...decor(title ? 'title' : 'content'), ...found(l.key)];
    const phs = layoutFrames(l.key, p.size, t).map((f): TextEl => {
      const isT = f.ph === 'title' || f.ph === 'ctrTitle';
      return { ...placeholder(f), html: SAMPLE(f), color: f.color ?? (title ? (isT ? t.titleOnTitle : t.textOnTitle) : undefined), font: f.font };
    });
    slides.push({ id: `masque-${l.key}`, layout: l.key, elements: [...under, ...phs], notes: '', ...(own?.bg ?? (title ? t.titleBg : undefined) ? { bg: structuredClone(own?.bg ?? t.titleBg!) } : {}), ...(own?.plain ? { plain: true } : {}) });
  }
  const theme: CustomTheme = { name: t.name, heading: t.heading, body: t.body, bg: t.bg, title: t.title, text: t.text, accents: [...t.accents] };
  return { size: p.size, theme: 'custom', customTheme: structuredClone(theme), slides, masterMode: true };
}

/** Thème décrit par une présentation de travail. */
export function masterTheme(mp: Presentation): CustomTheme {
  const t = themeOf(mp), layouts: Master['layouts'] = {};
  for (const s of mp.slides.slice(1)) {
    const frames = s.elements.filter((e): e is TextEl => e.type === 'text' && !!e.ph).map((e): Frame => ({ ph: e.ph!, x: e.x, y: e.y, w: e.w, h: e.h, size: e.size ?? 18, align: e.align, valign: e.valign,
      ...(/<[uo]l/.test(e.html) ? { list: true } : {}), ...(e.color ? { color: e.color } : {}), ...(e.font ? { font: e.font } : {}), ...(e.bold ? { bold: true } : {}) }));
    const l: MasterLayout = { frames, under: s.elements.filter((e) => !(e.type === 'text' && e.ph)), ...(s.bg ? { bg: s.bg } : {}), ...(s.plain ? { plain: true } : {}) };
    layouts[s.layout] = l;
  }
  return structuredClone({ name: t.name, heading: t.heading, body: t.body, bg: mp.slides[0].bg ?? t.bg, title: t.title, text: t.text, accents: t.accents, master: { size: mp.size, all: mp.slides[0].elements, layouts } });
}

/** Donne un thème à une présentation. Les textes restés à leur place d'origine suivent les nouveaux emplacements ; ceux qu'on a déplacés ne bougent pas. */
export function applyTheme(p: Presentation, theme: CustomTheme): void {
  followFrames(p, () => {
    p.theme = 'custom';
    p.customTheme = structuredClone(theme);
    delete p.themeOverride;
    if (theme.master) for (const s of p.slides) delete s.under;
  });
}
/** Change de thème ; les textes restés à leur place d'origine suivent les emplacements du nouveau. */
export function followFrames(p: Presentation, change: () => void): void {
  const before = themeOf(p), old = new Map(LAYOUTS.map((l) => [l.key, layoutFrames(l.key, p.size, before)]));
  change();
  const after = themeOf(p), near = (a: number, b: number) => Math.abs(a - b) <= 2;
  for (const s of p.slides) {
    const next = layoutFrames(s.layout, p.size, after);
    for (const e of s.elements) {
      if (e.type !== 'text' || !e.ph) continue;
      const a = old.get(s.layout)!.find((f) => f.ph === e.ph), b = next.find((f) => f.ph === e.ph);
      if (!a || !b) continue;
      if (near(e.x, a.x) && near(e.y, a.y) && near(e.w, a.w) && near(e.h, a.h)) Object.assign(e, { x: b.x, y: b.y, w: b.w, h: b.h });
      if (e.size === a.size) e.size = b.size;
      if ((e.align ?? 'left') === (a.align ?? 'left')) e.align = b.align;
      if ((e.valign ?? 'top') === (a.valign ?? 'top')) e.valign = b.valign ?? 'top';
      if (!!e.bold === !!a.bold) { if (b.bold) e.bold = true; else delete e.bold; }
      if (emptyHtml(e.html)) e.html = placeholder(b).html;
    }
  }
}

// ---------- Thèmes de l'utilisateur (gardés sur l'appareil) ----------
const KEY = 'diapo.themes';
export let myThemes: CustomTheme[] = [];
export async function loadThemes(): Promise<void> { myThemes = (await store.get<CustomTheme[]>(KEY)) ?? []; }
export async function saveTheme(t: CustomTheme): Promise<void> { myThemes = [...myThemes.filter((x) => x.name !== t.name), structuredClone(t)].sort((a, b) => a.name.localeCompare(b.name)); await store.set(KEY, myThemes); }
export async function removeTheme(name: string): Promise<void> { myThemes = myThemes.filter((x) => x.name !== name); await store.set(KEY, myThemes); }
