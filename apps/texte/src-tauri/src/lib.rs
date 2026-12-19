// Texte : application de bureau. Aucun accès réseau, aucune télémétrie.
// SPDX-License-Identifier: MPL-2.0
#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .run(tauri::generate_context!())
        .expect("erreur au démarrage de Texte");
}
