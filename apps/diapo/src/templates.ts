// Modèles de présentations (Fichier › Nouveau) : vierge, réunion syndicale, exposé, bilan de trésorerie, formation.
// SPDX-License-Identifier: MPL-2.0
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
  { name: 'Présentation vide', desc: 'Une diapositive de titre, thème Blanc', make: () => ({ size: '16:9', theme: 'office', slides: [newSlide('title', '16:9')] }) },
  { name: 'Réunion d’information syndicale', desc: 'Ordre du jour, revendications, actions, questions', make: () => ({
    size: '16:9', theme: 'syndical', footer: { text: 'Réunion d’information syndicale', number: true, notOnTitle: true }, slides: [
      slide('title', 'Réunion d’information syndicale', paras('Section syndicale — date et lieu')),
      slide('titleContent', 'Ordre du jour', bullets('Point sur la situation', 'Nos revendications', 'Le calendrier des actions', 'Vos questions')),
      slide('section', 'La situation', paras('Ce qui a changé depuis la dernière réunion')),
      slide('twoContent', 'Nos revendications', bullets('Salaires', 'Conditions de travail', 'Temps de travail'), bullets('Égalité professionnelle', 'Formation', 'Santé et sécurité')),
      slide('titleContent', 'Calendrier des actions', bullets('Semaine 1 : diffusion du tract', 'Semaine 2 : heure d’information', 'Semaine 3 : rencontre avec la direction')),
      slide('title', 'Vos questions', paras('Contact : la section syndicale')),
    ] }) },
  { name: 'Exposé', desc: 'Pour un exposé d’élève ou d’étudiant : plan, parties, conclusion, sources', make: () => ({
    size: '16:9', theme: 'nature', footer: { number: true, notOnTitle: true }, slides: [
      slide('title', 'Titre de l’exposé', paras('Prénom Nom — classe ou cursus')),
      slide('titleContent', 'Plan', bullets('Introduction', 'Première partie', 'Deuxième partie', 'Conclusion')),
      slide('titleContent', 'Introduction', bullets('Le sujet en une phrase', 'Pourquoi il est intéressant', 'La question à laquelle on répond')),
      slide('section', 'Première partie', paras('Idée principale')),
      slide('twoContent', 'Deux points de vue', bullets('Arguments pour'), bullets('Arguments contre')),
      slide('titleContent', 'Conclusion', bullets('Ce qu’il faut retenir', 'Ouverture')),
      slide('titleContent', 'Sources', bullets('Livre, auteur, année', 'Site, date de consultation')),
    ] }) },
  { name: 'Bilan de trésorerie', desc: 'Pour l’assemblée générale : recettes, dépenses, budget prévisionnel', make: () => {
    const p: Presentation = { size: '16:9', theme: 'ardoise', footer: { text: 'Assemblée générale — rapport financier', number: true, notOnTitle: true }, slides: [
      slide('title', 'Rapport financier', paras('Exercice de l’année — présenté par la trésorerie')),
      slide('titleOnly', 'Recettes de l’exercice'),
      slide('titleOnly', 'Dépenses de l’exercice'),
      slide('titleContent', 'Faits marquants', bullets('Évolution des cotisations', 'Dépenses exceptionnelles', 'Réserves disponibles')),
      slide('titleOnly', 'Budget prévisionnel'),
      slide('title', 'Vote du rapport financier', paras('Pour · Contre · Abstention')),
    ] };
    p.slides[1].elements.push(table([['Recettes', 'Montant'], ['Cotisations', '0,00 €'], ['Subventions', '0,00 €'], ['Autres recettes', '0,00 €'], ['Total', '0,00 €']]));
    p.slides[2].elements.push(table([['Dépenses', 'Montant'], ['Fonctionnement', '0,00 €'], ['Déplacements', '0,00 €'], ['Formation', '0,00 €'], ['Total', '0,00 €']]));
    p.slides[4].elements.push(table([['Poste', 'Réalisé', 'Prévu'], ['Recettes', '0,00 €', '0,00 €'], ['Dépenses', '0,00 €', '0,00 €'], ['Solde', '0,00 €', '0,00 €']]));
    return p;
  } },
  { name: 'Formation', desc: 'Objectifs, déroulé, exercices, évaluation', make: () => ({
    size: '16:9', theme: 'diapo', footer: { number: true, notOnTitle: true }, slides: [
      slide('title', 'Titre de la formation', paras('Formateur ou formatrice — date')),
      slide('titleContent', 'Objectifs', bullets('À la fin de cette formation, vous saurez…', '…', '…')),
      slide('titleContent', 'Déroulé', bullets('Matin : notions de base', 'Après-midi : mise en pratique', 'Bilan')),
      slide('section', 'Partie 1', paras('Notions de base')),
      slide('titleContent', 'Exercice', bullets('Consigne', 'Durée : 15 minutes', 'Mise en commun')),
      slide('titleContent', 'Évaluation', bullets('Ce qui a été utile', 'Ce qui peut être amélioré')),
    ] }) },
];
