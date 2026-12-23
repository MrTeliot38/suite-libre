// Modèles de présentations (Fichier › Nouveau) : vierge, réunion syndicale, exposé, bilan de trésorerie, formation.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { newSlide } from './design';
import { bullets, paras, uid, type LayoutKey, type Presentation, type Slide, type TextEl } from './model';

function slide(layout: LayoutKey, title: string, body?: string, body2?: string, notes = ''): Slide {
  const s = newSlide(layout, '16:9');
  for (const e of s.elements as TextEl[]) {
    if (e.ph === 'title' || e.ph === 'ctrTitle') e.html = paras(title);
    else if ((e.ph === 'subTitle' || e.ph === 'body') && body !== undefined) e.html = body;
    else if (e.ph === 'body2' && body2 !== undefined) e.html = body2;
  }
  s.notes = notes;
  return s;
}

function table(rows: string[][]): Slide['elements'][number] {
  return { id: uid(), type: 'table', x: 88, y: 200, w: 1104, h: 52 * rows.length, rows, cols: rows[0].map(() => 1), header: true, banded: true, size: 18 };
}

export interface Template { name: string; desc: string; make: () => Presentation }
export const TEMPLATES: Template[] = [
  { name: $L('Présentation vide'), desc: $L('Une diapositive de titre, thème Blanc'), make: () => ({ size: '16:9', theme: 'office', slides: [newSlide('title', '16:9')] }) },
  { name: $L('Réunion d’information syndicale'), desc: $L('Ordre du jour, revendications, actions, questions'), make: () => ({
    size: '16:9', theme: 'syndical', footer: { text: $L('Réunion d’information syndicale'), number: true, notOnTitle: true }, slides: [
      slide('title', $L('Réunion d’information syndicale'), paras($L('Section syndicale — date et lieu'))),
      slide('titleContent', $L('Ordre du jour'), bullets($L('Point sur la situation'), $L('Nos revendications'), $L('Le calendrier des actions'), $L('Vos questions'))),
      slide('section', $L('La situation'), paras($L('Ce qui a changé depuis la dernière réunion'))),
      slide('twoContent', $L('Nos revendications'), bullets($L('Salaires'), $L('Conditions de travail'), $L('Temps de travail')), bullets($L('Égalité professionnelle'), $L('Formation'), $L('Santé et sécurité'))),
      slide('titleContent', $L('Calendrier des actions'), bullets($L('Semaine 1 : diffusion du tract'), $L('Semaine 2 : heure d’information'), $L('Semaine 3 : rencontre avec la direction'))),
      slide('title', $L('Vos questions'), paras($L('Contact : la section syndicale'))),
    ] }) },
  { name: $L('Exposé'), desc: $L('Pour un exposé d’élève ou d’étudiant : plan, parties, conclusion, sources'), make: () => ({
    size: '16:9', theme: 'nature', footer: { number: true, notOnTitle: true }, slides: [
      slide('title', $L('Titre de l’exposé'), paras($L('Prénom Nom — classe ou cursus'))),
      slide('titleContent', $L('Plan'), bullets('Introduction', $L('Première partie'), $L('Deuxième partie'), 'Conclusion')),
      slide('titleContent', 'Introduction', bullets($L('Le sujet en une phrase'), $L('Pourquoi il est intéressant'), $L('La question à laquelle on répond'))),
      slide('section', $L('Première partie'), paras($L('Idée principale'))),
      slide('twoContent', $L('Deux points de vue'), bullets($L('Arguments pour')), bullets($L('Arguments contre'))),
      slide('titleContent', 'Conclusion', bullets($L('Ce qu’il faut retenir'), $L('Ouverture'))),
      slide('titleContent', 'Sources', bullets($L('Livre, auteur, année'), $L('Site, date de consultation'))),
    ] }) },
  { name: $L('Bilan de trésorerie'), desc: $L('Pour l’assemblée générale : recettes, dépenses, budget prévisionnel'), make: () => {
    const p: Presentation = { size: '16:9', theme: 'ardoise', footer: { text: $L('Assemblée générale — rapport financier'), number: true, notOnTitle: true }, slides: [
      slide('title', $L('Rapport financier'), paras($L('Exercice de l’année — présenté par la trésorerie'))),
      slide('titleOnly', $L('Recettes de l’exercice')),
      slide('titleOnly', $L('Dépenses de l’exercice')),
      slide('titleContent', $L('Faits marquants'), bullets($L('Évolution des cotisations'), $L('Dépenses exceptionnelles'), $L('Réserves disponibles'))),
      slide('titleOnly', $L('Budget prévisionnel')),
      slide('title', $L('Vote du rapport financier'), paras($L('Pour · Contre · Abstention'))),
    ] };
    p.slides[1].elements.push(table([[$L('Recettes'), $L('Montant')], [$L('Cotisations'), '0,00 €'], [$L('Subventions'), '0,00 €'], [$L('Autres recettes'), '0,00 €'], ['Total', '0,00 €']]));
    p.slides[2].elements.push(table([[$L('Dépenses'), $L('Montant')], [$L('Fonctionnement'), '0,00 €'], [$L('Déplacements'), '0,00 €'], [$L('Formation'), '0,00 €'], ['Total', '0,00 €']]));
    p.slides[4].elements.push(table([[$L('Poste'), $L('Réalisé'), $L('Prévu')], [$L('Recettes'), '0,00 €', '0,00 €'], [$L('Dépenses'), '0,00 €', '0,00 €'], [$L('Solde'), '0,00 €', '0,00 €']]));
    return p;
  } },
  { name: $L('Formation'), desc: $L('Objectifs, déroulé, exercices, évaluation'), make: () => ({
    size: '16:9', theme: 'diapo', footer: { number: true, notOnTitle: true }, slides: [
      slide('title', $L('Titre de la formation'), paras($L('Formateur ou formatrice — date'))),
      slide('titleContent', $L('Objectifs'), bullets($L('À la fin de cette formation, vous saurez…'), '…', '…')),
      slide('titleContent', $L('Déroulé'), bullets($L('Matin : notions de base'), $L('Après-midi : mise en pratique'), $L('Bilan'))),
      slide('section', $L('Partie 1'), paras($L('Notions de base'))),
      slide('titleContent', $L('Exercice'), bullets($L('Consigne'), $L('Durée : 15 minutes'), $L('Mise en commun'))),
      slide('titleContent', $L('Évaluation'), bullets($L('Ce qui a été utile'), $L('Ce qui peut être amélioré'))),
    ] }) },
];
