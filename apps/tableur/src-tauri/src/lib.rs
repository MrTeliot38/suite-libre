// Tableur : application de bureau et mobile. Aucun accès réseau, aucune télémétrie.
// SPDX-License-Identifier: MPL-2.0
#[cfg(desktop)]
mod opened;

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let builder = tauri::Builder::default();
    // Android et iOS : fenêtre système « Enregistrer sous » et écriture du fichier choisi.
    #[cfg(mobile)]
    let builder = builder.plugin(tauri_plugin_dialog::init()).plugin(tauri_plugin_fs::init());
    // Ordinateur : une seule fenêtre par application ; un double-clic sur un fichier l'ouvre dans un nouvel onglet.
    #[cfg(desktop)]
    let builder = {
        use tauri::Manager;
        let files = opened::Opened::default();
        files.add(&std::env::args().collect::<Vec<_>>(), &std::env::current_dir().unwrap_or_default());
        builder
            .plugin(tauri_plugin_single_instance::init(|app, args, cwd| {
                app.state::<opened::Opened>().add(&args, std::path::Path::new(&cwd));
                opened::notify(app);
            }))
            .manage(files)
            .invoke_handler(tauri::generate_handler![opened::opened_take, opened::opened_read, opened::opened_write])
    };
    builder
        .run(tauri::generate_context!())
        .expect("erreur au démarrage de Tableur");
}
