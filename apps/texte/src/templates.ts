// Modèles proposés dans Fichier > Nouveau.
import { $L, lang } from '@suite/ui/i18n';
export const TEMPLATES: { name: string; html: string }[] = [
  { name: $L('Document vide'), html: '<p></p>' },
  { name: $L('Lettre'), html: lang === 'fr' ?
    '<p>Prénom Nom<br>Adresse<br>Code postal Ville</p><p style="text-align:right">Destinataire<br>Adresse<br>Code postal Ville</p>' +
    '<p style="text-align:right">À Ville, le …</p><p><strong>Objet :</strong> …</p><p>Madame, Monsieur,</p><p>…</p>' +
    '<p>Je vous prie d’agréer, Madame, Monsieur, l’expression de mes salutations distinguées.</p><p style="text-align:right">Signature</p>' :
    '<p>First name Last name<br>Address<br>City Postcode</p><p style="text-align:right">Recipient<br>Address<br>City Postcode</p>' +
    '<p style="text-align:right">City, date …</p><p><strong>Subject:</strong> …</p><p>Dear Sir or Madam,</p><p>…</p>' +
    '<p>Yours faithfully,</p><p style="text-align:right">Signature</p>' },
  { name: $L('Compte rendu de réunion'), html: lang === 'fr' ?
    '<h1>Compte rendu de réunion</h1><p><strong>Date :</strong> …<br><strong>Lieu :</strong> …<br><strong>Présents :</strong> …<br><strong>Excusés :</strong> …</p>' +
    '<h2>Ordre du jour</h2><ol><li><p>…</p></li><li><p>…</p></li></ol><h2>Échanges et décisions</h2><p>…</p>' +
    '<h2>Actions à mener</h2><table><tr><th><p>Action</p></th><th><p>Responsable</p></th><th><p>Échéance</p></th></tr>' +
    '<tr><td><p></p></td><td><p></p></td><td><p></p></td></tr></table><h2>Prochaine réunion</h2><p>…</p>' :
    '<h1>Meeting minutes</h1><p><strong>Date:</strong> …<br><strong>Place:</strong> …<br><strong>Present:</strong> …<br><strong>Apologies:</strong> …</p>' +
    '<h2>Agenda</h2><ol><li><p>…</p></li><li><p>…</p></li></ol><h2>Discussion and decisions</h2><p>…</p>' +
    '<h2>Action items</h2><table><tr><th><p>Action</p></th><th><p>Owner</p></th><th><p>Due date</p></th></tr>' +
    '<tr><td><p></p></td><td><p></p></td><td><p></p></td></tr></table><h2>Next meeting</h2><p>…</p>' },
  { name: $L('Tract'), html: lang === 'fr' ?
    '<h1 style="text-align:center">TITRE DU TRACT</h1><p style="text-align:center"><em>Sous-titre ou accroche</em></p>' +
    '<h2>Ce que nous constatons</h2><p>…</p><h2>Ce que nous demandons</h2><ul><li><p>…</p></li><li><p>…</p></li></ul>' +
    '<h2>Rendez-vous</h2><p style="text-align:center"><strong>Date · Heure · Lieu</strong></p>' :
    '<h1 style="text-align:center">LEAFLET TITLE</h1><p style="text-align:center"><em>Subtitle or tagline</em></p>' +
    '<h2>What we are seeing</h2><p>…</p><h2>What we are asking for</h2><ul><li><p>…</p></li><li><p>…</p></li></ul>' +
    '<h2>Join us</h2><p style="text-align:center"><strong>Date · Time · Place</strong></p>' },
  { name: $L('Convocation (publipostage)'), html: lang === 'fr' ?
    '<p>Nom du syndicat ou de l’association<br>Adresse<br>Code postal Ville</p><p style="text-align:right"><span data-field="Civilité"></span> <span data-field="Prénom"></span> <span data-field="Nom"></span><br><span data-field="Adresse"></span><br><span data-field="Code postal"></span> <span data-field="Ville"></span></p>' +
    '<p style="text-align:right">À Ville, le …</p><p><strong>Objet :</strong> convocation à l’assemblée générale</p><p><span data-field="Civilité"></span> <span data-field="Nom"></span>,</p>' +
    '<p>Vous êtes convié(e) à l’assemblée générale qui se tiendra le <strong>…</strong> à <strong>…</strong>, à l’adresse suivante : …</p>' +
    '<h2>Ordre du jour</h2><ol><li><p>Rapport d’activité</p></li><li><p>Rapport financier</p></li><li><p>Élections</p></li><li><p>Questions diverses</p></li></ol>' +
    '<p>En cas d’empêchement, vous pouvez donner pouvoir à un autre adhérent.</p><p style="text-align:right">Le ou la secrétaire</p>' :
    '<p>Name of the union or association<br>Address<br>City Postcode</p><p style="text-align:right"><span data-field="Title"></span> <span data-field="First name"></span> <span data-field="Last name"></span><br><span data-field="Address"></span><br><span data-field="City"></span> <span data-field="Postcode"></span></p>' +
    '<p style="text-align:right">City, date …</p><p><strong>Subject:</strong> invitation to the general meeting</p><p>Dear <span data-field="Title"></span> <span data-field="Last name"></span>,</p>' +
    '<p>You are invited to the general meeting, to be held on <strong>…</strong> at <strong>…</strong>, at the following address: …</p>' +
    '<h2>Agenda</h2><ol><li><p>Activity report</p></li><li><p>Financial report</p></li><li><p>Elections</p></li><li><p>Any other business</p></li></ol>' +
    '<p>If you cannot attend, you may appoint another member as your proxy.</p><p style="text-align:right">The secretary</p>' },
  { name: $L('Reçu de cotisation (publipostage)'), html: lang === 'fr' ?
    '<h1 style="text-align:center">Reçu de cotisation</h1><p>Nom du syndicat ou de l’association<br>Adresse<br>Code postal Ville</p><p><strong>Adhérent</strong><br><span data-field="Civilité"></span> <span data-field="Prénom"></span> <span data-field="Nom"></span><br><span data-field="Adresse"></span><br><span data-field="Code postal"></span> <span data-field="Ville"></span></p>' +
    '<p>Nous certifions avoir reçu de <span data-field="Prénom"></span> <span data-field="Nom"></span> la somme de <strong><span data-field="Montant"></span></strong>, versée le <span data-field="Date de versement"></span>, au titre de sa cotisation pour l’année ….</p>' +
    '<p style="text-align:right">Fait à …, le …</p><p style="text-align:right">Le trésorier ou la trésorière</p>' :
    '<h1 style="text-align:center">Membership fee receipt</h1><p>Name of the union or association<br>Address<br>City Postcode</p><p><strong>Member</strong><br><span data-field="Title"></span> <span data-field="First name"></span> <span data-field="Last name"></span><br><span data-field="Address"></span><br><span data-field="City"></span> <span data-field="Postcode"></span></p>' +
    '<p>We confirm that we have received from <span data-field="First name"></span> <span data-field="Last name"></span> the sum of <strong><span data-field="Amount"></span></strong>, paid on <span data-field="Payment date"></span>, as the membership fee for the year ….</p>' +
    '<p style="text-align:right">City, date …</p><p style="text-align:right">The treasurer</p>' },
  { name: $L('Curriculum vitæ'), html: lang === 'fr' ?
    '<h1>Prénom NOM</h1><p>Téléphone · Adresse e-mail · Ville</p><h2>Expérience</h2><h3>Poste — Employeur (année – année)</h3><p>…</p>' +
    '<h2>Formation</h2><h3>Diplôme — Établissement (année)</h3><h2>Compétences</h2><ul><li><p>…</p></li></ul>' :
    '<h1>First name LAST NAME</h1><p>Phone · Email address · City</p><h2>Experience</h2><h3>Position — Employer (year – year)</h3><p>…</p>' +
    '<h2>Education</h2><h3>Degree — School (year)</h3><h2>Skills</h2><ul><li><p>…</p></li></ul>' },
];
