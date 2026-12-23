// Vérificateur d'accessibilité de Diapo et description des objets pour les lecteurs d'écran.
// SPDX-License-Identifier: MPL-2.0
import { askText, contrast, type A11yIssue } from '@suite/ui';
import type { Deck } from './doc';
import { emptyHtml, isTextual, plainText, type El, type Slide } from './model';

const KIND: Record<El['type'], string> = { text: 'Zone de texte', shape: 'Forme', image: 'Image', table: 'Tableau', media: 'Média', chart: 'Graphique' };
export const slideTitle = (s: Slide): string => {
  const t = s.elements.find((e) => e.type === 'text' && (e.ph === 'title' || e.ph === 'ctrTitle'));
  return t && isTextual(t) ? plainText(t.html).replace(/\n/g, ' ') : '';
};
/** Ce que le lecteur d'écran annonce quand un objet est sélectionné. */
export function describeObject(e: El): string {
  const kind = e.type === 'media' ? (e.kind === 'video' ? 'Vidéo' : 'Son') : e.type === 'text' && (e.ph === 'title' || e.ph === 'ctrTitle') ? 'Titre' : KIND[e.type];
  const text = isTextual(e) ? plainText(e.html).slice(0, 200) || 'vide' : e.type === 'table' ? `${e.rows.length} lignes, ${e.rows[0]?.length ?? 0} colonnes`
    : (e as { alt?: string }).alt || 'sans description';
  return `${kind}, ${text}`;
}
export function checkDeck(deck: Deck, background: (s: Slide) => string): A11yIssue[] {
  const out: A11yIssue[] = [];
  const titles = new Map<string, number>();
  deck.pres.slides.forEach((s, i) => {
    const where = `Diapositive ${i + 1}`;
    const go = (id?: string) => () => { deck.go(i); if (id) deck.select([id]); };
    const alter = (id: string, label: string, fn: (e: El) => void) => { deck.go(i); deck.change(label, (p) => { const e = p.slides[i].elements.find((x) => x.id === id); if (e) fn(e); }); };
    const title = slideTitle(s);
    if (!title) out.push({ level: 'error', title: 'Diapositive sans titre', where, go: go(), why: 'Le titre sert à passer d’une diapositive à l’autre avec un lecteur d’écran.' });
    else if (titles.has(title)) out.push({ level: 'tip', title: 'Titre en double', where, go: go(), why: `« ${title.slice(0, 60)} » est déjà le titre de la diapositive ${titles.get(title)}.` });
    else titles.set(title, i + 1);
    for (const e of s.elements) {
      if ((e.type === 'image' || (e.type === 'media' && !e.hideIcon)) && !e.alt?.trim()) out.push({ level: 'error',
        title: e.type === 'image' ? 'Image sans description' : e.kind === 'video' ? 'Vidéo sans description' : 'Son sans description', where, go: go(e.id),
        why: 'Un lecteur d’écran ne peut pas dire de quoi il s’agit.',
        fix: { label: 'Décrire…', run: () => { void askText('Texte de remplacement', 'Décrivez l’objet pour les personnes qui utilisent un lecteur d’écran', '').then((t) => {
          if (t?.trim()) alter(e.id, 'Texte de remplacement', (x) => { (x as { alt?: string }).alt = t.trim(); });
        }); } } });
      if (e.type === 'table' && !e.header) out.push({ level: 'error', title: 'Tableau sans ligne d’en-tête', where, go: go(e.id), why: 'Le lecteur d’écran ne peut pas annoncer à quelle colonne appartient chaque cellule.',
        fix: { label: 'Ajouter l’en-tête', run: () => alter(e.id, 'Ligne d’en-tête', (x) => { if (x.type === 'table') x.header = true; }) } });
      if (isTextual(e) && !emptyHtml(e.html)) {
        if (e.size && e.size < 12) out.push({ level: 'tip', title: 'Texte très petit', where, go: go(e.id), why: 'En dessous de 18 points, le texte est difficile à lire de loin.' });
        const back = e.fill || background(s);
        if (e.color && contrast(e.color, back) < (e.size && e.size >= 18 ? 3 : 4.5)) out.push({ level: 'error', title: 'Texte trop peu contrasté', where, go: go(e.id), why: 'Choisissez une couleur qui se détache mieux du fond.' });
      }
    }
  });
  return out;
}
