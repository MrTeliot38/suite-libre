# Suite bureautique libre — Cahier des charges

Version 0.1 — 19 décembre 2026

## 1. Vision

Offrir gratuitement une suite bureautique **hors ligne**, **familière pour les habitués d'Office 2024** et **identique sur Windows, iPad, iPhone et Android**.
Publics : militantes et militants, étudiantes et étudiants, enseignants, personnel de bureau, trésoriers de syndicat, et toute personne qui ne peut pas payer Office ou n'est pas à l'aise avec LibreOffice.

| Application | Équivalent | Couleur identitaire |
|---|---|---|
| **Texte** | Traitement de texte | Bleu indigo `#4361EE` |
| **Tableur** | Tableur | Vert émeraude `#0F9D7A` |
| **Diapo** | Présentation | Orange ambré `#F08C00` |

Ces teintes sont volontairement éloignées de celles de Microsoft (bleu `#185ABD`, vert `#107C41`, orange-rouge `#C43E1C`). Aucun nom, logo ni icône Microsoft n'est utilisé.

## 2. Principes non négociables

1. **100 % hors ligne.** Aucune requête réseau à l'exécution : pas de télémétrie, pas de licence, pas de polices ni de bibliothèques chargées depuis Internet. Les mises à jour se font manuellement ou via les stores.
2. **Fichiers locaux uniquement.** L'utilisateur ouvre et enregistre ses fichiers dans les dossiers de son appareil. Les dossiers synchronisés (OneDrive, Google Drive, iCloud) fonctionnent comme n'importe quel dossier, sans connexion directe.
3. **Formats Microsoft natifs.** Les formats .docx, .xlsx et .pptx sont les formats d'enregistrement par défaut.
4. **Même expérience partout.** Un seul code et un seul design, adaptés à la taille d'écran.
5. **Logiciel libre.** Licence MPL-2.0 et dépendances compatibles uniquement.

## 3. Formats

| | Ouvrir | Enregistrer / exporter |
|---|---|---|
| Texte | .docx, .odt, .rtf, .txt, .html | .docx, .odt, .rtf, .txt, .html, PDF, images |
| Tableur | .xlsx, .ods, .csv | .xlsx, .ods, .csv, PDF, images |
| Diapo | .pptx, .odp | .pptx, .odp, PDF, images |

## 4. Périmètre fonctionnel de la version 1

### Texte
- Ruban : Fichier, Accueil, Insertion, Mise en page, Références, Révision, Affichage
- Police : famille, taille, gras, italique, souligné, barré, indice/exposant, couleur, surlignage
- Paragraphe : alignements, listes à puces et numérotées, retraits, interligne
- Styles (Normal, Titre 1 à 3, Citation…) et thèmes de document
- En-têtes et pieds de page, numéros de page
- Sections, colonnes, sauts de page, marges, orientation, format (A4, A5, Lettre)
- Tableaux simples
- Images et formes
- **Signature** dessinée au doigt ou au stylet, enregistrée localement et réutilisable
- Table des matières, notes de bas de page
- Correcteur orthographique hors ligne (français, puis anglais)
- Dessin à main levée au doigt ou au stylet
- Reporté : suivi des modifications, commentaires, publipostage

### Tableur (niveau « Avancé »)
- Formules courantes, références relatives et absolues, plusieurs feuilles
- Mise en forme des cellules et formats de nombres (monétaire, date, pourcentage)
- Mise en forme conditionnelle, tableaux structurés, tri et filtres, validation de données
- Graphiques (histogrammes, courbes, secteurs, barres)
- Figer les volets, impression et mise en page
- Exclu : macros

### Diapo
- Masques et dispositions, thèmes
- Zones de texte, images, formes, tableaux
- Transitions et animations
- Mode présentateur avec notes et minuteur
- Vidéo et audio intégrés
- Dessin à main levée, y compris pendant la présentation
- Exclu : SmartArt, export vidéo

## 5. Expérience utilisateur

| Écran | Interface |
|---|---|
| Windows / grand écran | Ruban complet à onglets, proche d'Office 2024 ; vue Backstage pour le menu Fichier |
| iPad / tablette | Ruban compact sur une ligne, défilable, avec cibles tactiles de 40 px minimum |
| Téléphone | Barre d'outils en bas de l'écran (zone du pouce) avec sélecteur d'onglet, comme Office mobile |

- Thèmes clair, sombre ou automatique
- Raccourcis clavier Office (Ctrl+B, Ctrl+I, Ctrl+S…)
- Prise en charge du stylet (Apple Pencil, S Pen, Windows Ink) et de la pression
- Langue : français d'abord, anglais ensuite. Les libellés sont regroupés pour être traduits facilement.
- Accessibilité (RGAA) : à traiter dans un lot ultérieur

## 6. Distribution gratuite

| Plateforme | Mode | Coût | Remarque |
|---|---|---|---|
| Windows | Installateur `.msi` / `.exe` (Tauri) | 0 € | Sans signature, Windows SmartScreen affiche un avertissement. Le programme gratuit **SignPath Foundation** signe les projets libres. |
| Android | Fichier `.apk` installé directement (Tauri) | 0 € | Il faut autoriser les « sources inconnues ». F-Droid est possible plus tard. |
| iPhone / iPad | **Application web installable (PWA)** via Safari → « Sur l'écran d'accueil » | 0 € | Apple n'autorise pas l'installation directe d'apps natives sans compte développeur (99 €/an) et sans Mac. Une fois installée, la PWA fonctionne entièrement hors ligne. |
| Tous | Même PWA, hébergée sur une page gratuite (GitHub Pages ou Codeberg Pages) | 0 € | Une seule visite en ligne pour l'installer, ensuite tout fonctionne hors ligne. |
