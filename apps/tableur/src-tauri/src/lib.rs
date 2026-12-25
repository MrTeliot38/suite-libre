// Tableur : application de bureau et mobile. Aucun accès réseau, aucune télémétrie.
// SPDX-License-Identifier: MPL-2.0
#[cfg(desktop)]
mod opened;

/// Ouvre un lien cliqué par l'utilisateur dans son navigateur (ou sa messagerie). L'application, elle, n'accède à aucun réseau.
#[cfg(desktop)]
#[tauri::command]
fn open_link(url: String) -> Result<(), String> {
    let low = url.to_ascii_lowercase();
    if !["https://", "http://", "mailto:", "tel:"].iter().any(|p| low.starts_with(p)) || url.chars().any(|c| c.is_control() || c.is_whitespace() || c == '"') {
        return Err("adresse refusée".into());
    }
    #[cfg(windows)]
    let (program, args) = ("rundll32", vec!["url.dll,FileProtocolHandler".to_string(), url]);
    #[cfg(target_os = "macos")]
    let (program, args) = ("open", vec![url]);
    #[cfg(all(unix, not(target_os = "macos")))]
    let (program, args) = ("xdg-open", vec![url]);
    std::process::Command::new(program).args(args).spawn().map(|_| ()).map_err(|e| e.to_string())
}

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
            .invoke_handler(tauri::generate_handler![opened::opened_take, opened::opened_read, opened::opened_write, open_link])
    };
    builder
        .run(tauri::generate_context!())
        .expect("erreur au démarrage de Tableur");
}
