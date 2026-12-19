# Architecture technique

## Choix

- **TypeScript + Vite** pour tout le code applicatif : un seul code pour toutes les plateformes.
- **Tauri 2** pour produire les applications natives Windows et Android : léger (environ 10 Mo contre 150 Mo pour Electron) et accès direct au système de fichiers.
- **PWA** pour iOS et pour tout navigateur : même code, avec un service worker pour le fonctionnement hors ligne.
- Licence **MPL-2.0** : libre, compatible avec les stores (contrairement à la GPL sur l'App Store).

## Organisation du dépôt

```
packages/
  ui/         Ruban, Backstage, boîtes de dialogue, thèmes, icônes : partagé par les 3 apps
  platform/   Accès aux fichiers (navigateur/PWA aujourd'hui, Tauri ensuite), stockage local
  ink/        Dessin à main levée et signatures (stylet, doigt, pression)
apps/
  texte/      Traitement de texte
  tableur/    (lot 2)
  diapo/      (lot 3)
docs/
```

## Bibliothèques libres retenues

| Besoin | Bibliothèque | Licence |
|---|---|---|
| Moteur d'édition de texte | Tiptap / ProseMirror | MIT |
| Lecture .docx | mammoth (puis lecteur OOXML maison pour plus de fidélité) | BSD-2 |
| Écriture .docx | docx | MIT |
| Lecture et écriture .xlsx | ExcelJS | MIT |
| Écriture .pptx | PptxGenJS (+ lecteur OOXML maison avec JSZip) | MIT |
| Moteur de formules | Maison (HyperFormula est sous GPL, donc incompatible) | — |
| Correcteur | nspell + dictionnaires Hunspell (Grammalecte pour le français) | MIT / MPL |
| Icônes | Lucide | ISC |
| Hors ligne | vite-plugin-pwa (Workbox) | MIT |
| Polices métriquement compatibles Office | Carlito (≈Calibri), Caladea (≈Cambria), Liberation (≈Arial, Times, Courier) | OFL |

## Règles

- Aucune URL externe dans le code livré. Un contrôle automatique sera ajouté au build.
- Toutes les données (signatures, préférences, fichiers récents) restent dans le stockage local de l'appareil.
- Une interface `FileService` isole l'accès aux fichiers. Le reste du code ignore s'il tourne dans Tauri ou dans un navigateur.
