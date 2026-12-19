# Feuille de route

## Lot 1 — Texte, socle (en cours)
- [x] Cahier des charges, architecture
- [x] Bibliothèque UI partagée : ruban, Backstage, thèmes, adaptation mobile
- [x] Éditeur : police, paragraphe, styles, listes, tableaux, images, liens
- [x] Mise en page : marges, orientation, format, colonnes, saut de page
- [x] Table des matières générée à partir des titres
- [x] Signature dessinée, enregistrée localement et réutilisable
- [x] Ouvrir .docx / .txt / .html ; enregistrer .docx / .txt / .html ; exporter en PDF (via l'impression)
- [x] Fonctionnement hors ligne (PWA), aucune connexion externe autorisée (CSP)
- [x] Interface adaptée : ruban complet (PC), ruban compact (tablette), barre d'outils en bas et vue mobile (téléphone)
- [x] Modèles : lettre, compte rendu de réunion, tract, CV
- [x] Récupération automatique du dernier document non enregistré
- [x] Rechercher/remplacer, reproduire la mise en forme, statistiques
- [x] Correcteur : celui du système (remplacé par Hunspell embarqué au lot 1b)

## Lot 1b — Texte, fidélité
- [x] Moteur de pagination réelle : pages distinctes séparées par un espace, découpage des paragraphes entre deux pages
- [x] Affichage côte à côte (deux pages ou plus de front), en plus des affichages Page et Mobile
- [x] En-têtes et pieds de page (gauche / centre / droite), numéros « Page 1 sur 3 », date, titre, première page différente
- [x] Notes de bas de page (numérotation automatique, placées en bas de la bonne page)
- [x] Lecteur .docx maison (polices, couleurs, alignements, listes, tableaux fusionnés, images, sections, en-têtes et pieds)
- [x] .odt et .rtf (ouverture et enregistrement), export en images PNG / JPEG (archive .zip si plusieurs pages)
- [x] Polices embarquées métriquement compatibles : Carlito, Caladea, Arimo, Tinos, Cousine
- [x] Formes (remplissage, contour, texte) et zones de dessin au doigt, au stylet ou à la souris (onglet Dessin)
- [x] Correcteur Hunspell français et anglais intégré, suggestions, « Ajouter au dictionnaire »
- [x] Icônes PNG (iPhone / iPad, Android, icône adaptative)
- [x] Projet Tauri prêt (installateur .msi / .exe en français, associations .docx / .odt / .rtf)
- [x] Installateur Windows construit (.msi 5,3 Mo et .exe 4,8 Mo, dossier `installateurs/`)
- [ ] Signature des installateurs (SignPath Foundation) pour éviter l'avertissement SmartScreen
- [x] APK Android (voir lot 1e)

## Lot 2 — Tableur
- [ ] Grille virtualisée (canvas) et moteur de formules
- [ ] Mise en forme, formats de nombres, mise en forme conditionnelle
- [ ] Tableaux structurés, tri et filtres, validation de données
- [ ] Graphiques
- [ ] .xlsx, .ods, .csv, PDF

## Lot 3 — Diapo
- [ ] Éditeur de diapositives, masques et dispositions
- [ ] Transitions, animations, mode présentateur
- [ ] Vidéo et audio, dessin pendant la présentation
- [ ] .pptx, .odp, PDF

## Lot 4 — Plus tard
- [ ] Interface en anglais
- [ ] Suivi des modifications, commentaires, publipostage
- [ ] Accessibilité (RGAA)
- [ ] Signature de code Windows (SignPath Foundation), F-Droid

## Lot 1c — Confort d'édition (fait)
- [x] Modifier la casse (minuscules, MAJUSCULES, 1re lettre, phrase, inverser ; Maj+F3)
- [x] Ruban adaptatif : les groupes se replient en bouton quand la place manque (iPad, petite fenêtre)
- [x] Mini-barre sur la sélection (gras, couleur, casse, alignements, puces)
- [x] Volet Navigation (Ctrl+F) : recherche sans tenir compte des accents, résultats en contexte, plan des titres
- [x] Champ « Rechercher » de la barre de titre (Alt+Q) : commandes et texte
- [x] Raccourcis clavier de Word (FR) + aide F1 ; ⌘ sur iPad

## Lot 1d — iPad (fait, en ligne sur GitHub Pages)
- [x] Enregistrer dans Fichiers (feuille de partage), documents gardés « Sur cet appareil », ⌘S sans question
- [x] Apple Pencil (dessin sans défilement, rejet de la paume), pincer pour zoomer
- [x] Clavier virtuel : l'application se cale sur la partie visible, le curseur reste en vue
- [x] Barre d'état iOS, encoche et bords arrondis, pas de zoom intempestif au double appui
- [x] Mini-barre après un appui long, invitation à installer sur l'écran d'accueil
- [ ] Mise en ligne https (choix de l'hébergement) — voir docs/installer-sur-ipad.md
- [ ] Essai sur un vrai iPad

## Lot 1c bis — Règles et mise en page (fait)

- Règles horizontale et verticale (Affichage › Règle), marges réglables à la souris.
- Retraits gauche, droite, de 1re ligne et suspendu ; taquets gauche, centré, droit, décimal, avec points de suite.
- Boîtes « Paragraphe » et « Tabulations », taille de papier personnalisée (5 à 300 cm).
- Retraits et taquets conservés en docx, odt et rtf.
- Côte à côte : deux pages par rangée, défilement vertical, partout (Safari compris).
- Onglets de documents tout en haut, Fichier › Fermer (Ctrl+W), Ctrl+Tab pour passer d'un document à l'autre ; les documents non enregistrés reviennent tous après une fermeture inattendue.
- Fichier › Quitter Texte ; côte à côte recadré automatiquement quand le document grandit ; « Mise à jour disponible » proposé dans l'application installée (iPad, Android, ordinateur).

## Lot 1e — Android (en cours)
- [x] PWA installable depuis Chrome (même adresse que pour l'iPad)
- [x] Application Android (APK Tauri) : ouverture par le sélecteur de fichiers, « Enregistrer sous » du système, copie gardée dans l'application
- [x] Sans accès Internet (permission retirée), APK 0.2.1 publiée sur GitHub
- [x] Google Play : fiche, déclarations, test fermé « Alpha » envoyé pour examen (0.2.1 le 19/12/2026, remplacée par 0.2.2)
- [ ] Test fermé : 12 testeurs inscrits pendant 14 jours, puis demande de passage en production
- [x] « Ouvrir avec Texte » depuis l'app Fichiers, une pièce jointe ou « Partager » (0.2.2)
- [x] Imprimer / Enregistrer en PDF par le service d'impression d'Android (0.2.2)
- [ ] Essai sur un vrai téléphone et une tablette Android
