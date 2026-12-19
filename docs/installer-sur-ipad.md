# Texte sur iPad et iPhone

Texte s'installe sur iPad comme une application web (PWA) : pas d'App Store, pas de compte Apple payant,
aucune connexion nécessaire une fois installée.

## Pour l'utilisateur
1. Ouvrir l'adresse de Texte dans **Safari** (pas Chrome : sur iPad, seul Safari sait installer).
2. Toucher **Partager**, puis **Sur l'écran d'accueil**, puis **Ajouter**.
3. Ouvrir Texte depuis son icône : il fonctionne en plein écran, **sans connexion**.

## Fonctionnement sur iPad
- **Enregistrer** (⌘S ou l'icône disquette) : la première fois, la feuille de partage s'ouvre ; choisir
  **Enregistrer dans Fichiers** (iPad, iCloud Drive, clé USB…). Ensuite, ⌘S met à jour la copie gardée
  dans l'application sans rien demander.
- **Fichier › Ouvrir** : « Parcourir… » ouvre l'app Fichiers ; la liste **Sur cet appareil** reprend les
  30 derniers documents enregistrés, d'un geste.
- **Fichier › Enregistrer sous** : envoie une nouvelle copie (Word, OpenDocument, RTF…) vers Fichiers.
- **Apple Pencil** : dessine toujours dans une zone de dessin (onglet Dessin) ; le doigt fait défiler,
  sauf si « Dessiner au doigt » est activé. La paume posée sur l'écran est ignorée. Ailleurs dans le texte,
  le Pencil sert à écrire à la main (Griffonner, la fonction d'iPadOS).
- **Pincer à deux doigts** : zoom du document.
- **Clavier** : les raccourcis de Word, avec ⌘ à la place de Ctrl (liste : F1 ou Fichier › Aide).

## Pour la mise en ligne (une seule fois)
L'iPad n'installe une application web que depuis une adresse **https**. Il suffit de publier le dossier
`apps/texte/dist` (produit par `npm run build -w @suite/texte`) sur un hébergement statique :
- **GitHub Pages** (gratuit, avec un compte GitHub) ;
- **Cloudflare Pages** ou **Netlify** (gratuits) ;
- le serveur web du syndicat ou de l'association, s'il a un certificat https.

Aucun serveur applicatif n'est nécessaire et rien n'est envoyé à l'hébergeur pendant l'utilisation :
il ne sert qu'à télécharger l'application la première fois, puis les mises à jour, que l'utilisateur
accepte lui-même (bandeau « Nouvelle version disponible »).

## Limites connues (iPadOS)
- Pas d'écriture directe dans un fichier de l'app Fichiers (limite d'Apple pour les applications web) :
  d'où la copie gardée dans l'application et la feuille de partage.
- Sans installation sur l'écran d'accueil, Safari peut effacer les données d'un site non visité depuis
  7 jours : installez l'application pour garder vos documents.
