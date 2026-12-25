# Signer les installateurs Windows téléchargés depuis GitHub

Sans signature, Windows affiche « Windows a protégé votre ordinateur » au premier lancement. Les versions du Microsoft Store n'ont pas ce problème : le Store les signe lui-même.

SignPath Foundation signe gratuitement les logiciels libres. Le certificat est au nom de la fondation, et la clé reste chez elle.

## Ce qui est prêt
- Licence libre (MPL-2.0), code public, page de téléchargement, politique de confidentialité.
- `.github/workflows/installateurs.yml` : construit les installateurs sur les serveurs de GitHub, condition posée par SignPath. L'étape de signature s'active quand les réglages existent.

## Ce que seule la personne responsable du projet peut faire
1. Activer la double authentification sur son compte GitHub.
2. Déposer la demande sur https://signpath.org/ avec l'adresse du dépôt : https://github.com/MrTeliot38/suite-libre. La fondation accepte ou refuse ; un projet récent et peu connu peut se voir demander d'attendre.
3. Une fois la demande acceptée, créer dans SignPath le projet `suite-libre` et la règle `release-signing`.
4. Dans GitHub › Settings › Secrets and variables › Actions, ajouter la variable `SIGNPATH_ORGANIZATION_ID` et le secret `SIGNPATH_API_TOKEN`. Ne jamais écrire ce jeton ailleurs.
5. Ajouter au site la mention demandée par la fondation (« Free code signing provided by SignPath.io, certificate by SignPath Foundation ») et le nom des personnes qui approuvent les signatures.

Ensuite, à chaque version : onglet Actions › Installateurs Windows › Run workflow, approuver la demande dans SignPath, puis joindre les fichiers signés à la publication GitHub.
