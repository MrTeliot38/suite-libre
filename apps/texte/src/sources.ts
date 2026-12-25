// Sources bibliographiques : appels dans le texte et bibliographie (auteur-date ou numérotée).
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';

export type SourceType = 'Book' | 'JournalArticle' | 'InternetSite' | 'Report' | 'Misc';
export interface Source {
  tag: string; type: SourceType;
  /** Auteurs séparés par « ; », chacun sous la forme « Nom, Prénom ». */
  author: string; title: string; year: string;
  publisher?: string; city?: string; journal?: string; volume?: string; issue?: string; pages?: string; url?: string; accessed?: string;
}
export type CiteStyle = 'apa' | 'num';
export const SOURCE_TYPES: { type: SourceType; label: string }[] = [
  { type: 'Book', label: $L('Livre') }, { type: 'JournalArticle', label: $L('Article de revue') }, { type: 'InternetSite', label: $L('Site web') },
  { type: 'Report', label: $L('Rapport') }, { type: 'Misc', label: $L('Autre') },
];
export interface Person { last: string; first: string }
export const people = (author: string): Person[] => author.split(';').map((a) => a.trim()).filter(Boolean).map((a) => {
  const [last, ...rest] = a.split(',');
  return { last: last.trim(), first: rest.join(',').trim() };
});
export const authorText = (list: Person[]) => list.map((p) => (p.first ? `${p.last}, ${p.first}` : p.last)).join(' ; ');

/** Étiquette courte et unique : « Dup24 ». */
export function newTag(s: Pick<Source, 'author' | 'title' | 'year'>, used: string[]): string {
  const base = ((people(s.author)[0]?.last || s.title || 'Src').normalize('NFD').replace(/[^A-Za-z]/g, '').slice(0, 3) || 'Src') + (s.year.slice(-2) || '');
  for (let i = 0; ; i++) { const t = i ? `${base}${i}` : base; if (!used.includes(t)) return t; }
}
const short = (s: Source): string => {
  const p = people(s.author).map((x) => x.last);
  return !p.length ? s.title : p.length === 1 ? p[0] : p.length === 2 ? `${p[0]} & ${p[1]}` : `${p[0]} et al.`;
};
export function citationText(s: Source | undefined, style: CiteStyle, n: number, pages = ''): string {
  if (!s) return $L('(source inconnue)');
  if (style === 'num') return `[${n}${pages ? `, p. ${pages}` : ''}]`;
  return `(${short(s)}, ${s.year || $L('s. d.')}${pages ? `, p. ${pages}` : ''})`;
}
export interface Piece { t: string; i?: boolean }
/** Notice complète d'une source, en morceaux (l'italique marque le titre de l'ouvrage). */
export function entryPieces(s: Source, style: CiteStyle, n: number): Piece[] {
  const init = (f: string) => f.split(/[\s-]+/).filter(Boolean).map((x) => `${x[0].toUpperCase()}.`).join(' ');
  const who = people(s.author).map((p) => (p.first ? `${p.last}, ${init(p.first)}` : p.last));
  const names = who.length > 1 ? `${who.slice(0, -1).join(', ')} & ${who.at(-1)}` : who[0] ?? '';
  const out: Piece[] = [];
  if (style === 'num') out.push({ t: `[${n}] ` });
  if (names) out.push({ t: `${names} ` });
  if (!names) out.push({ t: s.title, i: true }, { t: ' ' });
  out.push({ t: `(${s.year || $L('s. d.')}). ` });
  const place = [s.city, s.publisher].filter(Boolean).join($L(' : '));
  if (s.type === 'JournalArticle' && s.journal) {
    if (names) out.push({ t: `${s.title}. ` });
    out.push({ t: s.journal, i: true });
    const vol = `${s.volume ? `, ${s.volume}` : ''}${s.issue ? `(${s.issue})` : ''}${s.pages ? `, ${s.pages}` : ''}`;
    out.push({ t: `${vol}.` });
  } else {
    if (names) out.push({ t: s.title, i: true }, { t: '. ' });
    if (s.journal) out.push({ t: `${s.journal}. ` });
    if (place) out.push({ t: `${place}.` });
  }
  if (s.url) out.push({ t: s.accessed ? $L(' Consulté le {0}, sur {1}', s.accessed, s.url) : ` ${s.url}` });
  return out.filter((p) => p.t);
}
/** Ordre de la bibliographie : alphabétique, ou ordre d'apparition pour le style numéroté. */
export function orderSources(all: Source[], cited: string[], style: CiteStyle): Source[] {
  if (style === 'num') return [...cited.map((t) => all.find((s) => s.tag === t)).filter((s): s is Source => !!s), ...all.filter((s) => !cited.includes(s.tag))];
  return [...all].sort((a, b) => short(a).localeCompare(short(b), 'fr') || a.year.localeCompare(b.year));
}
