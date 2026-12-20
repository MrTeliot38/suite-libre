// Tableur : application de bureau et mobile. Aucun accès réseau, aucune télémétrie.
// SPDX-License-Identifier: MPL-2.0
#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let builder = tauri::Builder::default();
    // Android et iOS : fenêtre système « Enregistrer sous » et écriture du fichier choisi.
    #[cfg(mobile)]
    let builder = builder.plugin(tauri_plugin_dialog::init()).plugin(tauri_plugin_fs::init());
    builder
        .run(tauri::generate_context!())
        .expect("erreur au démarrage de Tableur");
}
