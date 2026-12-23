# Microsoft Store — Texte, Tableur et Diapo

Le Store signe lui-même les paquets MSIX : aucun certificat n'est à acheter, et Windows n'affiche pas d'avertissement à l'installation.

## Étapes
1. **Compte développeur** : s'inscrire comme particulier depuis https://storedeveloper.microsoft.com. L'inscription est gratuite en passant par cette page ; Microsoft vérifie une pièce d'identité et un selfie.
2. **Réserver les trois noms** dans Partner Center (Applications et jeux › Nouveau produit › Application MSIX). « Texte », « Tableur » et « Diapo » risquent d'être pris : prévoir « Texte – suite libre », « Tableur – suite libre », « Diapo – suite libre ».
3. **Relever l'identité** de chaque produit (Gestion des produits › Identité du produit) et la recopier dans `outils/microsoft-store.json` :
   - `Package/Identity/Name` → `identites`
   - `Package/Identity/Publisher` (commence par `CN=`) → `publisher`
   - `Package/Properties/PublisherDisplayName` → `publisherDisplayName`
   - Si le nom réservé n'est pas exactement « Texte », « Tableur » ou « Diapo », l'ajouter dans `noms` (par exemple `"diapo": "Diapo – suite libre"`).
4. **Refaire les paquets** avec `node outils/msix.mjs texte=… tableur=… diapo=…`. Ceux qui portent l'identité provisoire sont refusés par le Store.
5. **Envoyer** chaque `.msix`, remplir la fiche ci-dessous, puis soumettre.

Numéro de version : le Store refuse un premier chiffre à 0 et réserve le quatrième ; 0.3.0 devient donc 1.3.0.0.

## Réponses communes
- Catégorie : Productivité · Prix : gratuit · Marchés : tous
- Politique de confidentialité : https://mrteliot38.github.io/suite-libre/confidentialite.html
- Site : https://mrteliot38.github.io/suite-libre/
- Capacité `runFullTrust`, justification à recopier : « Application de bureau Win32 (Tauri) empaquetée en MSIX. Elle lit et écrit les documents choisis par l'utilisateur. Elle n'utilise pas le réseau. »
- Configuration : Windows 10 version 1809 ou plus récente, 64 bits. L'affichage utilise WebView2, présent dans Windows 11 et dans les Windows 10 à jour.
- Images : captures d’écran de tablette de `docs/play-store-images/` — Texte : `tablette-1.png` et `3-tablette.png` ; Tableur : `tableur/tablette-1.png` et `tablette-2.png` ; Diapo : `diapo/tablette-1.png` et `tablette-2.png`
- Classification par âge : questionnaire à remplir par le titulaire du compte.

## Descriptions
Reprendre la description complète de chaque fiche Google Play : `play-store.md`, `play-store-tableur.md`, `play-store-diapo.md`. Remplacer « au toucher » par « au clic » pour Diapo.

Les paquets annoncent le français et l'anglais : Partner Center demande donc une fiche dans chaque langue. Le texte anglais se trouve à la fin des mêmes fichiers.

Mots-clés (7 au plus) :
- Texte : traitement de texte, docx, odt, Word, libre, hors ligne, lettre
- Tableur : tableur, xlsx, ods, Excel, budget, trésorerie, hors ligne
- Diapo : présentation, pptx, odp, PowerPoint, diaporama, exposé, hors ligne

Mots-clés en anglais :
- Texte : word processor, docx, odt, Word, free, offline, letter
- Tableur : spreadsheet, xlsx, ods, Excel, budget, accounts, offline
- Diapo : presentation, pptx, odp, PowerPoint, slides, talk, offline
