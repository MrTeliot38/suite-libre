// Invitation à installer l'application sur l'écran d'accueil (iPad, iPhone, Android, ordinateur).
// iOS n'a pas de bouton « Installer » : on explique le geste. Android et Chrome en proposent un, qu'on relaie.
// Rien n'est envoyé nulle part : le choix « Ne plus afficher » est gardé sur l'appareil.
// SPDX-License-Identifier: MPL-2.0
import { h } from './dom';
import { icon } from './icons';
import { Share, SquarePlus, X, Download } from 'lucide';

interface InstallPromptEvent extends Event { prompt(): Promise<void>; userChoice: Promise<{ outcome: string }> }

const KEY = 'suite.install.hide';
const isIOS = () => /iPad|iPhone|iPod/.test(navigator.userAgent) || (/Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints > 1);
const standalone = () => matchMedia('(display-mode: standalone)').matches || (navigator as { standalone?: boolean }).standalone === true;
const device = () => (/iPhone|iPod/.test(navigator.userAgent) ? 'cet iPhone' : isIOS() ? 'cet iPad' : /Android/.test(navigator.userAgent) ? 'cet appareil' : 'cet ordinateur');

let deferred: InstallPromptEvent | undefined;
window.addEventListener('beforeinstallprompt', (e) => { e.preventDefault(); deferred = e as InstallPromptEvent; });

/** Affiche une fois la carte d'installation, si l'application n'est pas déjà installée. */
export function offerInstall(appName: string, delay = 4000): void {
  if (standalone() || localStorage.getItem(KEY) === '1' || '__TAURI_INTERNALS__' in window) return;
  setTimeout(() => {
    if (isIOS()) show(appName, h('p', {}, 'Touchez ', icon(Share, 15), ' ', h('b', {}, 'Partager'), ' dans Safari, puis ', icon(SquarePlus, 15), ' ',
      h('b', {}, 'Sur l’écran d’accueil'), `. ${appName} s’ouvrira alors en plein écran, sans connexion, et vos documents resteront sur l’appareil.`));
    else if (deferred) {
      const ev = deferred;
      show(appName, h('p', {}, 'Ajoutez l’application pour l’ouvrir comme les autres, sans navigateur et sans connexion.'),
        h('button', { class: 'ui-button primary', onclick: async () => { card?.remove(); await ev.prompt(); deferred = undefined; } }, icon(Download, 16), ' Installer'));
    }
  }, delay);
}

let card: HTMLElement | undefined;
function show(appName: string, body: HTMLElement, action?: HTMLElement): void {
  card?.remove();
  card = h('aside', { class: 'install-card', role: 'dialog', 'aria-label': `Installer ${appName}` },
    h('button', { class: 'install-x', 'aria-label': 'Fermer', onclick: () => card?.remove() }, icon(X, 16)),
    h('strong', {}, `Installer ${appName} sur ${device()}`),
    body,
    h('div', { class: 'install-actions' },
      h('button', { class: 'ui-button', onclick: () => { localStorage.setItem(KEY, '1'); card?.remove(); } }, 'Ne plus afficher'),
      ...(action ? [action] : [])));
  document.body.append(card);
}
