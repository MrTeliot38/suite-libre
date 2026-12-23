/// <reference types="vite-plugin-pwa/client" />
// Cycle de vie de l'application : mises à jour proposées (jamais imposées) et « Quitter ».
// SPDX-License-Identifier: MPL-2.0
import { $L } from './i18n';
import { registerSW } from 'virtual:pwa-register';
import { h } from './dom';
import { openDialog } from './dialog';

const isTauri = () => '__TAURI_INTERNALS__' in window;
const isApple = () => /iPad|iPhone|iPod/.test(navigator.userAgent) || (/Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints > 1);

/**
 * Version web et application installée depuis le navigateur : quand une nouvelle version a été publiée,
 * on le propose. Rien n'est installé sans l'accord de l'utilisateur.
 * `beforeReload` enregistre les brouillons et lève l'avertissement de fermeture.
 */
export function offerUpdates(appName: string, beforeReload: () => Promise<void> | void): void {
  if (isTauri() || !('serviceWorker' in navigator)) return;
  let asked = false;
  const update = registerSW({
    onNeedRefresh() {
      if (asked) return;
      asked = true;
      openDialog($L('Mise à jour disponible'), h('p', {},
        $L('Une nouvelle version de {0} est prête. Les documents non enregistrés sont gardés et rouverts juste après.', appName)), [
        { label: $L('Plus tard') },
        { label: $L('Mettre à jour'), primary: true, action: () => { void Promise.resolve(beforeReload()).then(() => update(true)); } },
      ]);
    },
    onRegisteredSW(_url, reg) {
      if (!reg) return;
      // Une application installée sur iPad reste souvent ouverte en arrière-plan : on regarde s'il existe
      // une nouvelle version quand on y revient (au plus une fois par heure).
      let last = Date.now();
      document.addEventListener('visibilitychange', () => {
        if (document.visibilityState !== 'visible' || Date.now() - last < 3_600_000 || !navigator.onLine) return;
        last = Date.now();
        void reg.update().catch(() => undefined);
      });
    },
  });
}

export interface QuitOptions {
  appName: string;
  /** Nombre de documents modifiés et non enregistrés. */
  unsaved: () => number;
  /** Oublie les modifications (brouillons) avant de quitter. */
  discard: () => Promise<void> | void;
  /** Fermeture propre à la plateforme (ex. application Android). Renvoie vrai si elle a eu lieu. */
  nativeQuit?: () => boolean;
}

/** Fichier › Quitter : ferme l'application, après avoir demandé pour les documents non enregistrés. */
export async function quitApp(o: QuitOptions): Promise<void> {
  const n = o.unsaved();
  if (n) {
    const ok = await new Promise<boolean>((resolve) => {
      let done = false;
      openDialog($L('Quitter {0}', o.appName), h('p', {},
        n > 1 ? $L('{0} documents ont des modifications non enregistrées. Elles seront perdues.', n)
          : $L('Le document a des modifications non enregistrées. Elles seront perdues.')), [
        { label: $L('Annuler') },
        { label: $L('Quitter sans enregistrer'), primary: true, action: () => { done = true; resolve(true); } },
      ], () => { if (!done) resolve(false); });
    });
    if (!ok) return;
  }
  await o.discard();
  if (o.nativeQuit?.()) return;
  if (isTauri()) {
    try {
      const { getCurrentWindow } = await import('@tauri-apps/api/window');
      await getCurrentWindow().close();
      return;
    } catch { /* on passe à la fermeture web */ }
  }
  // Fenêtre d'application (ordinateur) : le navigateur la ferme. Sinon (onglet, iPad), on affiche un écran de fin.
  window.close();
  setTimeout(() => {
    document.body.replaceChildren(h('div', { class: 'app-closed' },
      h('h1', {}, $L('{0} est fermé', o.appName)),
      h('p', {}, $L('Vos documents enregistrés restent dans vos dossiers et dans « Sur cet appareil ».')),
      h('p', {}, isApple()
        ? $L('Pour quitter complètement, balayez vers le haut depuis le bas de l’écran, puis faites glisser l’application vers le haut.')
        : $L('Vous pouvez fermer cet onglet ou cette fenêtre.')),
      h('button', { class: 'app-closed-btn', onclick: () => location.reload() }, $L('Rouvrir {0}', o.appName))));
  }, 300);
}
