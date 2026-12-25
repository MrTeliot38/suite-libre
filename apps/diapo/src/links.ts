// Liens d'un texte ou d'un objet : une adresse, une autre diapositive ou un déplacement (suivante, première…).
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import type { Link, Presentation, Slide } from './model';
import { slideTitle } from './a11y-check';

const SCHEME = 'diapo';
const GO = ['next', 'prev', 'first', 'last'] as const;

/** Adresses acceptées : site, courriel, téléphone. Le reste (scripts, fichiers) est refusé. */
export function cleanUrl(raw: string): string | null {
  const t = raw.trim();
  if (!t) return null;
  if (/^(https?|mailto|tel):/i.test(t)) return /^https?:\/\/\S+$/i.test(t) || /^(mailto|tel):\S+$/i.test(t) ? t : null;
  if (/^[a-z][a-z0-9+.-]*:/i.test(t) && !/^[\w.-]+:\d+/.test(t)) return null;
  if (/^[^\s@/]+@[^\s@/]+\.[^\s@/]+$/.test(t)) return `mailto:${t}`;
  return /^[\w-]+(\.[\w-]+)+(:\d+)?([/?#]\S*)?$/.test(t) ? `https://${t}` : null;
}
/** Lien d'un texte (attribut href) vers un lien d'objet, et inversement. */
export function textLink(href: string): Link | null {
  if (!href.startsWith(`#${SCHEME}:`)) return { url: href };
  const v = href.slice(SCHEME.length + 2);
  return (GO as readonly string[]).includes(v) ? { go: v as Link['go'] } : { slide: v };
}
export const hrefOf = (l: Link): string => l.url ?? `#${SCHEME}:${l.slide ?? l.go}`;

/** Cible d'un lien ; rien si la diapositive visée n'existe plus. */
export function resolveLink(l: Link, p: Presentation): { url?: string; slide?: Slide } | null {
  if (l.url) { const url = cleanUrl(l.url); return url ? { url } : null; }
  if (l.slide) { const slide = p.slides.find((s) => s.id === l.slide); return slide ? { slide } : null; }
  return l.go ? {} : null;
}
export function linkLabel(l: Link, p: Presentation): string {
  if (l.url) return l.url;
  if (l.go) return { next: $L('Diapositive suivante'), prev: $L('Diapositive précédente'), first: $L('Première diapositive'), last: $L('Dernière diapositive') }[l.go];
  const i = p.slides.findIndex((s) => s.id === l.slide);
  return i < 0 ? $L('Diapositive supprimée') : slideLabel(p, i);
}
export const slideLabel = (p: Presentation, i: number) => `${i + 1}. ${slideTitle(p.slides[i]) || $L('sans titre')}`;
