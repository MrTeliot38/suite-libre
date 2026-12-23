import { $L } from './i18n';
import { h } from './dom';
import { icon, type IconNode } from './icons';
import { ArrowLeft } from 'lucide';
import { rove, trapFocus } from './a11y';

export interface BackstageItem {
  label: string;
  icon: IconNode;
  /** Soit une action immédiate, soit un panneau affiché à droite. */
  action?: () => void;
  /** Reçoit la fonction qui ferme la vue Fichier. */
  panel?: (close: () => void) => HTMLElement;
}

/** Vue « Fichier » plein écran, à la manière d'Office. */
export function openBackstage(appName: string, items: BackstageItem[]): () => void {
  const close = () => { if (el.isConnected) giveBack(); el.remove(); document.removeEventListener('keydown', onKey); };
  const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape' && !document.querySelector('.ui-overlay')) close(); };
  const content = h('section', { class: 'bs-content' });
  const navButtons: HTMLButtonElement[] = [];
  const show = (i: number) => {
    const it = items[i];
    if (it.action) { close(); it.action(); return; }
    navButtons.forEach((b, j) => { b.classList.toggle('active', i === j); if (i === j) b.setAttribute('aria-current', 'page'); else b.removeAttribute('aria-current'); });
    content.replaceChildren(h('h1', {}, it.label), it.panel!(close));
  };
  const nav = h('nav', { class: 'bs-nav', 'aria-label': $L('Fichier') },
    h('button', { class: 'bs-back', 'aria-label': $L('Retour au document'), onclick: close }, icon(ArrowLeft, 22)),
    h('div', { class: 'bs-app' }, appName),
    ...items.map((it, i) => {
      const b = h('button', { class: 'bs-item', onclick: () => show(i) }, icon(it.icon, 18), h('span', {}, it.label));
      navButtons.push(b);
      return b;
    }));
  const el = h('div', { class: 'backstage', role: 'dialog', 'aria-modal': 'true', 'aria-label': $L('Fichier') }, nav, content);
  const giveBack = trapFocus(el);
  const roving = rove(nav, { selector: 'button', vertical: true });
  document.addEventListener('keydown', onKey);
  document.body.append(el);
  const first = Math.max(0, items.findIndex((i) => i.panel));
  show(first);
  navButtons[first]?.focus({ preventScroll: true });
  roving.refresh();
  return close;
}
