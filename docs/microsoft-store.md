# Microsoft Store — Texte, Tableur et Diapo

Le Store signe lui-même les paquets MSIX : aucun certificat n'est à acheter, et Windows n'affiche pas d'avertissement à l'installation.

## État
Compte ouvert, noms réservés et identités relevées dans `outils/microsoft-store.json` :

| Application | Nom réservé | Produit |
|---|---|---|
| Texte | Texte – suite libre | 9N12KT3PTVQQ |
| Tableur | Tableur – suite libre | 9N5DSCZ69DKW |
| Diapo | Diapo – suite libre | 9MZFKVGRV2GC |

## Mettre à jour une application
1. Construire l'exécutable, puis `node outils/msix.mjs texte=… tableur=… diapo=…`.
2. Dans Partner Center, ouvrir le produit, « Start update », puis remplacer le paquet dans « Packages ».
3. Mettre à jour « What's new in this version » et, si l'interface a changé, les captures : `node outils/captures-windows.mjs APP DOSSIER_TEMPORAIRE`.
4. « Submit for certification ».

Numéro de version : le Store refuse un premier chiffre à 0 et réserve le quatrième ; 0.3.0 devient donc 1.3.0.0.

## Réponses communes
- Catégorie : Productivité · Prix : gratuit · Marchés : tous
- Données personnelles : « Yes » ; Microsoft impose cette réponse, et une politique de confidentialité, aux applications `runFullTrust`. Adresse : https://mrteliot38.github.io/suite-libre/confidentialite.html
- Site : https://mrteliot38.github.io/suite-libre/
- Capacité `runFullTrust` : justification en anglais, 500 caractères au plus (application de bureau Win32 empaquetée en MSIX ; ouvre, enregistre et imprime les documents choisis ; hors ligne ; pour Diapo, micro seulement pour enregistrer un commentaire).
- Sauvegarde automatique vers OneDrive : décochée. Prise en charge du stylet : Texte et Diapo.
- Configuration : Windows 10 version 1809 ou plus récente, 64 bits. L'affichage utilise WebView2, présent dans Windows 11 et dans les Windows 10 à jour.
- Images : `docs/microsoft-store-images/APP-LANGUE-N.png`
- Classification par âge : questionnaire à remplir par le titulaire du compte.

## Descriptions
Reprendre la description complète de chaque fiche Google Play : `play-store.md`, `play-store-tableur.md`, `play-store-diapo.md`. Remplacer « au toucher » par « au clic » pour Diapo, et « n'a même pas accès à Internet » par « n'utilise jamais Internet » : Windows, contrairement à Android, ne bloque pas l'accès.

Les paquets annoncent le français et l'anglais : Partner Center demande donc une fiche dans chaque langue. Le texte anglais se trouve à la fin des mêmes fichiers.

Mots-clés (7 au plus, sans marque d'un autre éditeur) :
- Texte : traitement de texte, docx, odt, document, logiciel libre, hors ligne, lettre
- Tableur : tableur, xlsx, ods, budget, trésorerie, logiciel libre, hors ligne
- Diapo : présentation, pptx, odp, diaporama, exposé, logiciel libre, hors ligne

Mots-clés en anglais :
- Texte : word processor, docx, odt, document, open source, offline, letter
- Tableur : spreadsheet, xlsx, ods, budget, accounts, open source, offline
- Diapo : presentation, pptx, odp, slides, slide show, open source, offline
