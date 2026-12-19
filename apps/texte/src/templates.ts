// Modèles proposés dans Fichier > Nouveau.
export const TEMPLATES: { name: string; html: string }[] = [
  { name: 'Document vide', html: '<p></p>' },
  { name: 'Lettre', html:
    '<p>Prénom Nom<br>Adresse<br>Code postal Ville</p><p style="text-align:right">Destinataire<br>Adresse<br>Code postal Ville</p>' +
    '<p style="text-align:right">À Ville, le …</p><p><strong>Objet :</strong> …</p><p>Madame, Monsieur,</p><p>…</p>' +
    '<p>Je vous prie d’agréer, Madame, Monsieur, l’expression de mes salutations distinguées.</p><p style="text-align:right">Signature</p>' },
  { name: 'Compte rendu de réunion', html:
    '<h1>Compte rendu de réunion</h1><p><strong>Date :</strong> …<br><strong>Lieu :</strong> …<br><strong>Présents :</strong> …<br><strong>Excusés :</strong> …</p>' +
    '<h2>Ordre du jour</h2><ol><li><p>…</p></li><li><p>…</p></li></ol><h2>Échanges et décisions</h2><p>…</p>' +
    '<h2>Actions à mener</h2><table><tr><th><p>Action</p></th><th><p>Responsable</p></th><th><p>Échéance</p></th></tr>' +
    '<tr><td><p></p></td><td><p></p></td><td><p></p></td></tr></table><h2>Prochaine réunion</h2><p>…</p>' },
  { name: 'Tract', html:
    '<h1 style="text-align:center">TITRE DU TRACT</h1><p style="text-align:center"><em>Sous-titre ou accroche</em></p>' +
    '<h2>Ce que nous constatons</h2><p>…</p><h2>Ce que nous demandons</h2><ul><li><p>…</p></li><li><p>…</p></li></ul>' +
    '<h2>Rendez-vous</h2><p style="text-align:center"><strong>Date · Heure · Lieu</strong></p>' },
  { name: 'Curriculum vitæ', html:
    '<h1>Prénom NOM</h1><p>Téléphone · Adresse e-mail · Ville</p><h2>Expérience</h2><h3>Poste — Employeur (année – année)</h3><p>…</p>' +
    '<h2>Formation</h2><h3>Diplôme — Établissement (année)</h3><h2>Compétences</h2><ul><li><p>…</p></li></ul>' },
];
