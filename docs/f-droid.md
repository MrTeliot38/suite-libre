# Publier sur F-Droid

F-Droid est un magasin d'applications libres pour Android. Il construit lui-même chaque application à partir du code public et la signe avec sa propre clé.

## Ce qui est prêt
- Trois recettes de construction : `docs/f-droid/org.suitelibre.*.yml`. Elles n'ont pas encore été essayées sur les serveurs de F-Droid.
- Le projet Android se construit sans la clé de signature : le fichier obtenu est alors « non signé », comme F-Droid le demande.
- Aucun service Google, aucun traceur, aucune permission d'accès à Internet.

## Ce que seule la personne responsable du projet peut faire
1. Créer un compte sur https://gitlab.com.
2. Ouvrir une demande sur https://gitlab.com/fdroid/rfp/-/issues avec l'adresse du dépôt, ou proposer les recettes par une « merge request » sur https://gitlab.com/fdroid/fdroiddata.
3. Répondre aux questions des bénévoles. L'examen peut durer plusieurs semaines.

## À savoir
- Une application installée depuis F-Droid et la même installée depuis Google Play n'ont pas la même signature : on ne peut pas passer de l'une à l'autre sans désinstaller, ce qui efface les documents gardés seulement dans l'application. Les enregistrer d'abord dans Fichiers.
- F-Droid examinera les fichiers déjà compilés du code : le correcteur (Hunspell en WebAssembly, paquet `hunspell-asm`) et le lanceur Gradle peuvent demander une explication ou une construction à partir des sources.
