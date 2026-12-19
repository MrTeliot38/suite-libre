# Suite libre : Texte, Tableur, Diapo

Une suite bureautique gratuite, libre (MPL-2.0) et **100 % hors ligne**, inspirée d'Office 2024, pour Windows, iPad, iPhone et Android.

- [Cahier des charges](docs/cahier-des-charges.md)
- [Architecture](docs/architecture.md)
- [Feuille de route](docs/feuille-de-route.md)

## Démarrer (développement)

Prérequis : Node.js 20 ou plus récent.

```powershell
npm install
npm run dev:texte
```

Puis ouvrir http://localhost:5173.

## Construire

```powershell
npm run build:texte
```

Le dossier `apps/texte/dist` contient l'application web installable (PWA), qui fonctionne hors ligne.
Il suffit de l'héberger sur une page gratuite (GitHub Pages, Codeberg Pages). Sur iPhone ou iPad, ouvrez-la dans Safari, puis choisissez Partager > « Sur l'écran d'accueil ».

Le projet Tauri 2 est prêt dans `apps/texte/src-tauri`. Pour produire l'installateur Windows (.msi et .exe), installez une fois Rust (https://rustup.rs) et les « Outils de génération Visual Studio » (charge de travail C++), puis :

```
npm run desktop -w apps/texte
```

Les installateurs sont créés dans `apps/texte/src-tauri/target/release/bundle/`. Si le dossier du projet a un chemin très long, Windows peut refuser la compilation (erreur LNK1104) : indiquez alors un dossier de compilation court, par exemple `$env:CARGO_TARGET_DIR = "C:\build\texte"` dans PowerShell avant la commande. L'APK Android demandera en plus le SDK Android.

Formats pris en charge par Texte : .docx, .odt, .rtf (ouverture et enregistrement), .html, .txt, PDF (via l'impression) et images PNG / JPEG.

## Confidentialité

Aucune requête réseau à l'exécution. La politique de sécurité (CSP) de la page interdit toute connexion externe. Les adresses `schemas.openxmlformats.org` présentes dans le code sont des identifiants du format .docx, pas des connexions.
