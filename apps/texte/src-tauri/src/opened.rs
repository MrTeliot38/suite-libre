// Fichiers reçus de Windows (double-clic, « Ouvrir avec ») : la page ne peut lire et réécrire que ceux-là.
// SPDX-License-Identifier: MPL-2.0
use std::{fs, path::{Path, PathBuf}, sync::Mutex};
use tauri::{ipc::{InvokeBody, Request, Response}, AppHandle, Manager, State};

#[derive(Default)]
struct Files {
    all: Vec<PathBuf>,
    /// Numéros pas encore demandés par la page.
    waiting: Vec<usize>,
}

#[derive(Default)]
pub struct Opened(Mutex<Files>);

impl Opened {
    /// Retient les fichiers donnés en argument au lancement ; vrai s'il y en a.
    pub fn add(&self, args: &[String], cwd: &Path) -> bool {
        let mut f = self.0.lock().unwrap();
        for a in args.iter().skip(1) {
            let p = cwd.join(a);
            if a.starts_with('-') || !p.is_file() { continue; }
            let i = f.all.iter().position(|x| *x == p).unwrap_or_else(|| { f.all.push(p); f.all.len() - 1 });
            f.waiting.push(i);
        }
        !f.waiting.is_empty()
    }
    fn path(&self, id: usize) -> Result<PathBuf, String> {
        self.0.lock().unwrap().all.get(id).cloned().ok_or_else(|| "fichier inconnu".into())
    }
}

/// Fichiers en attente : numéro et nom.
#[tauri::command]
pub fn opened_take(state: State<Opened>) -> Vec<(usize, String)> {
    let mut f = state.0.lock().unwrap();
    let ids = std::mem::take(&mut f.waiting);
    ids.into_iter().map(|i| (i, f.all[i].file_name().unwrap_or_default().to_string_lossy().into_owned())).collect()
}

#[tauri::command]
pub async fn opened_read(app: AppHandle, id: usize) -> Result<Response, String> {
    let p = app.state::<Opened>().path(id)?;
    fs::read(p).map(Response::new).map_err(|e| e.to_string())
}

/// Réécrit le fichier ouvert : d'abord à côté, puis à sa place, pour ne jamais laisser un fichier à moitié écrit.
#[tauri::command]
pub async fn opened_write(app: AppHandle, request: Request<'_>) -> Result<(), String> {
    let id = request.headers().get("id").and_then(|v| v.to_str().ok()).and_then(|v| v.parse().ok()).ok_or("numéro manquant")?;
    let InvokeBody::Raw(data) = request.body() else { return Err("données attendues".into()) };
    let p = app.state::<Opened>().path(id)?;
    let mut name = p.file_name().unwrap_or_default().to_os_string();
    name.push(".~enregistrement");
    let tmp = p.with_file_name(name);
    if fs::write(&tmp, data).and_then(|_| fs::rename(&tmp, &p)).is_ok() { return Ok(()); }
    let _ = fs::remove_file(&tmp);
    fs::write(&p, data).map_err(|e| e.to_string())
}

/// Prévient la page qu'un fichier attend, et ramène la fenêtre au premier plan.
pub fn notify(app: &AppHandle) {
    if let Some(w) = app.get_webview_window("main") {
        let _ = w.unminimize();
        let _ = w.set_focus();
        let _ = w.eval("window.__suiteIncoming && window.__suiteIncoming()");
    }
}
