// Langue de l'interface : français ou anglais. Le texte français du code sert de clé ;
// sans traduction, il s'affiche tel quel.
// SPDX-License-Identifier: MPL-2.0
import { EN } from './en';

export type UiLang = 'fr' | 'en';
/** Choix de l'utilisateur : « auto » suit la langue de l'appareil. */
export type LangChoice = 'auto' | UiLang;
const KEY = 'suite.lang';

export function langChoice(): LangChoice {
  try { const v = localStorage.getItem(KEY); if (v === 'fr' || v === 'en') return v; } catch { /* stockage indisponible */ }
  return 'auto';
}
/** Garde le choix ; il s'applique au prochain démarrage de la page. */
export function setLangChoice(v: LangChoice): void {
  try { if (v === 'auto') localStorage.removeItem(KEY); else localStorage.setItem(KEY, v); } catch { /* stockage indisponible */ }
}

const device = typeof navigator === 'undefined' ? 'fr' : navigator.language || 'fr';
const chosen = langChoice();
/** Langue de l'interface, fixée au démarrage. */
export const lang: UiLang = chosen === 'auto' ? (/^fr/i.test(device) ? 'fr' : 'en') : chosen;
/** Pour les dates et les nombres. En anglais, on suit le pays de l'appareil (jour/mois ou mois/jour). */
export const locale: string = lang === 'fr' ? 'fr-FR' : /^en-/i.test(device) ? device : 'en-GB';
/** Langue écrite dans les fichiers OpenDocument (pour le correcteur des autres logiciels). */
export const langAttrs = `fo:language="${lang}" fo:country="${locale.split('-')[1]?.toUpperCase() ?? 'GB'}"`;
/** Mois avant le jour (États-Unis). */
export const monthFirst = locale.toLowerCase() === 'en-us';
export const decimalMark = lang === 'fr' ? ',' : '.';
/** Monnaie proposée : celle du pays de l'appareil en anglais, l'euro sinon. */
export const currency: string = lang === 'fr' ? '€' : /^en-gb/i.test(device) ? '£' : /^en-(us|ca|au|nz|sg)/i.test(device) ? '$' : '€';

const fill = (s: string, args: unknown[]) => (args.length ? s.replace(/\{(\d+)\}/g, (m, i) => (Number(i) < args.length ? String(args[Number(i)]) : m)) : s);
/** Texte dans la langue de l'interface. */
export function $L(fr: string, ...args: unknown[]): string { return fill(lang === 'fr' ? fr : EN[fr] ?? fr, args); }
/** Même chose, avec l'anglais donné sur place : pour un mot qui se traduit autrement ailleurs. */
export function $LX(fr: string, en: string, ...args: unknown[]): string { return fill(lang === 'fr' ? fr : en, args); }
/** Pourcentage : « 50 % » en français, « 50% » en anglais. */
export const pct = (v: number | string): string => (lang === 'fr' ? `${v}\u00a0%` : `${v}%`);
/** Vrai s'il faut le pluriel : « 0 mot » en français, « 0 words » en anglais. */
export const many = (n: number): boolean => n > 1 || (lang === 'en' && n === 0);
/** Nombre décimal écrit simplement, avec la virgule ou le point. */
export const dec = (v: number | string): string => String(v).replace('.', decimalMark);

if (typeof document !== 'undefined') document.documentElement.lang = lang;
