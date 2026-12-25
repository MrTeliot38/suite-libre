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
- [x] Images comme dans Word : rogner, habillage (aligné, encadré, haut et bas, derrière, devant), rotation et miroir, bordure, ombre, coins arrondis, couleurs, compression, texte de remplacement, légende ; onglet « Format de l’image » et menu à l’appui long ; conservé en .docx et .odt
- [x] Polices embarquées métriquement compatibles : Carlito, Caladea, Arimo, Tinos, Cousine
- [x] Formes (remplissage, contour, texte) et zones de dessin au doigt, au stylet ou à la souris (onglet Dessin)
- [x] Correcteur Hunspell français et anglais intégré, suggestions, « Ajouter au dictionnaire »
- [x] Icônes PNG (iPhone / iPad, Android, icône adaptative)
- [x] Projet Tauri prêt (installateur .msi / .exe en français, associations .docx / .odt / .rtf)
- [x] Installateur Windows construit (.msi 5,3 Mo et .exe 4,8 Mo, dossier `installateurs/`)
- [ ] Signature des installateurs (SignPath Foundation) pour éviter l'avertissement SmartScreen — voir `signature-windows.md`
- [x] APK Android (voir lot 1e)

## Lot 2 — Tableur (version web 0.1 publiée le 20/12/2026)
- [x] Grille sur canevas (rapide même avec des milliers de lignes), volets figés, fusion, largeurs et hauteurs, masquer
- [x] Moteur de formules : environ 150 fonctions avec leurs noms français (SOMME, SI, RECHERCHEV, NB.SI, SOMME.SI.ENS, VPM…), point-virgule, références entre feuilles, références circulaires signalées
- [x] Saisie comme Excel : barre de formule, zone Nom, saisie semi-automatique des fonctions, syntaxe affichée, références en cliquant, F4 pour les $, Alt+Entrée, Ctrl+Entrée
- [x] Mise en forme : police, couleurs, bordures, alignements, retour à la ligne, formats de nombre (€, %, dates, heures, personnalisés), Format de cellule (Ctrl+1)
- [x] Poignée de recopie avec suites (nombres, dates, mois, jours, « Article 1 »…), Ctrl+D / Ctrl+R, copier-coller avec Excel et les autres applications
- [x] Tri, suppression des doublons, rechercher/remplacer, somme automatique, mettre sous forme de tableau
- [x] Plusieurs feuilles (ajouter, renommer, déplacer, dupliquer) et plusieurs classeurs en onglets
- [x] Modèles : budget mensuel, trésorerie de section, suivi des cotisations, feuille de présence, relevé de notes
- [x] .xlsx et .ods (ouvrir et enregistrer), .csv (point-virgule, UTF-8), impression et PDF
- [x] iPad et téléphone : toucher pour sélectionner, toucher deux fois pour modifier, poignée de sélection, pincer pour zoomer
- [x] Filtres automatiques (cases à cocher, recherche, filtres numériques et textuels, tri depuis l'en-tête)
- [x] Mise en forme conditionnelle : supérieur/inférieur/entre, texte, dates, doublons, 10 premiers, moyenne, formule, barres de données, échelles de couleurs, gestionnaire de règles
- [x] Validation des données : listes déroulantes, nombres, dates, longueur du texte, message d'arrêt ou d'avertissement
- [x] Graphiques : histogramme, barres, courbes, aires, secteurs, anneau, nuage de points ; déplacer, redimensionner, modifier ; imprimés avec la feuille
- [x] Tout cela enregistré en .xlsx ; filtres et listes aussi en .ods
- [x] Graphiques et mise en forme conditionnelle au format .ods
- [x] Images dans les feuilles (déplacer, redimensionner, coller depuis une autre application), commentaires sur les cellules
- [x] Images retouchables comme dans Excel : rogner, rotation et miroir, couleurs, bordure, ombre, coins arrondis, compression, texte de remplacement, « déplacer avec les cellules » ou fixe ; onglet « Format de l’image » et menu à l’appui long ; conservé en .xlsx et .ods
- [x] Tableaux croisés dynamiques (lignes, colonnes, sommes/nombres/moyennes, regroupement des dates par mois, trimestre ou année, sous-totaux, actualisation)
- [x] Applications Windows et Android du Tableur

## Lot 3 — Diapo
- [x] Éditeur de diapositives : texte, formes, images retouchables, tableaux ; dispositions et 8 thèmes ; modèles (réunion syndicale, exposé, trésorerie, formation)
- [x] Transitions, animations d'entrée, diaporama, mode présentateur (notes, minuteur, diapositive suivante)
- [x] Dessin pendant la présentation (stylo, surligneur, gomme, pointeur laser)
- [x] .pptx et .odp (lecture et écriture, thèmes et masques des fichiers ouverts), PDF, images PNG/JPEG, plan en texte
- [x] Vidéo et audio : insérer, découper, boucle, lecture automatique, son sur plusieurs diapositives, image d'aperçu ; conservés en .pptx et .odp
- [x] Applications Windows et Android de Diapo

## Microsoft Store
- [x] Paquets MSIX des trois applications (outils/msix.mjs) ; un double-clic sur un fichier l'ouvre dans l'application
- [x] Identité Partner Center, puis envoi (en cours de certification)

## Lot 4
- [x] Interface en anglais dans les trois applications (langue de l'appareil, ou choix dans Fichier › Options) ; dans Tableur, fonctions, dates, nombres et monnaie suivent la langue
- [x] Texte : commentaires et suivi des modifications (.docx et .odt), publipostage depuis un classeur
- [x] Diapo : graphiques modifiables repris d'un classeur, enregistrement de la voix
- [x] Accessibilité : clavier, noms pour les lecteurs d'écran, contrastes, vérificateur dans les trois applications
- [ ] Audit RGAA complet par des utilisateurs de lecteurs d'écran
- [ ] Signature de code Windows : construction prête (`.github/workflows/installateurs.yml`), dossier SignPath à déposer — voir `signature-windows.md`
- [ ] F-Droid : recettes prêtes, demande à déposer — voir `f-droid.md`

## Lot 5 — Version 0.4
- [x] Trois applications : fichiers récents épinglés, versions précédentes, mots de passe (compatibles Word, Excel et PowerPoint), correcteur d'orthographe partout
- [x] Texte : équations, notes de fin, légendes et renvois, citations et bibliographie, sections, filigrane, bordure de page, lettrine, correction automatique, comparaison de versions
- [x] Tableur : fonctions qui s'étalent, LET, noms, plan, sparklines, graphiques combinés et tendances, texte en colonnes, zone d'impression, protection des feuilles
- [x] Diapo : liens, groupes, connecteurs, diagrammes, SmartArt lus, sorties et trajectoires, masque et thèmes personnels, export vidéo
- [x] Essais automatiques (`npm test`), lancés aussi avant chaque publication du site
- [ ] Essais sur de vrais iPad, téléphones et tablettes ; micro et impression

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
- [x] Mise en ligne https (GitHub Pages) — voir docs/installer-sur-ipad.md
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
