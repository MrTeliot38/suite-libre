# Installer Texte sur Android

Deux façons de faire, au choix. Dans les deux cas, Texte fonctionne ensuite sans connexion,
sans compte et sans télémétrie.

## 1. L'application (fichier APK)

1. Copiez `Texte-android.apk` sur le téléphone ou la tablette (câble USB, clé, carte SD, Bluetooth…).
2. Touchez le fichier dans l'app **Fichiers** (ou **Mes fichiers**).
3. Android demande d'autoriser l'installation depuis cette app : touchez **Paramètres**, activez
   **Autoriser depuis cette source**, puis revenez et touchez **Installer**.
4. Texte apparaît avec les autres applications.

Pour mettre à jour, installez le nouvel APK par-dessus : vos documents restent.

- **Ouvrir** : Fichier › Ouvrir › Parcourir… ouvre le sélecteur d'Android (téléphone, carte SD, Drive…).
- **Enregistrer** (Ctrl+S) : la première fois, Android demande où ranger le fichier. Ensuite, Ctrl+S met
  à jour la copie gardée dans Texte (Fichier › Ouvrir › Sur cet appareil). « Enregistrer sous » envoie
  une nouvelle copie où vous voulez.
- Pas encore possible : « Ouvrir avec Texte » depuis une autre app, et Imprimer / PDF.

## 2. Depuis Chrome (application web)

1. Ouvrez https://mrteliot38.github.io/suite-libre/texte/ dans Chrome.
2. Menu ⋮ › **Installer l'application** (ou **Ajouter à l'écran d'accueil**).
3. Ouvrez Texte une fois connecté : il est ensuite gardé sur l'appareil et marche hors ligne.

Ici, Enregistrer range le fichier dans **Téléchargements**, et Imprimer / PDF fonctionne.

## Pour les développeurs

Construction de l'APK (Windows) : Android SDK et NDK, JDK 17 ou plus, cibles Rust Android, puis

```
npx tauri android build --apk --target aarch64 armv7
```

La clé de signature est lue dans `%USERPROFILE%\.suite-libre\texte-android.properties` (ou le fichier
indiqué par la variable `TEXTE_SIGNING`). Elle ne doit jamais être publiée ; perdue, elle empêche de mettre
à jour l'application déjà installée.
