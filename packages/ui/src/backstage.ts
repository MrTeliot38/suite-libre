import { h } from './dom';
import { icon, type IconNode } from './icons';
import { ArrowLeft } from 'lucide';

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
  const close = () => { el.remove(); document.removeEventListener('keydown', onKey); };
  const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') close(); };
  const content = h('section', { class: 'bs-content' });
  const navButtons: HTMLButtonElement[] = [];
  const show = (i: number) => {
    const it = items[i];
    if (it.action) { close(); it.action(); return; }
    navButtons.forEach((b, j) => b.classList.toggle('active', i === j));
    content.replaceChildren(h('h1', {}, it.label), it.panel!(close));
  };
  const nav = h('nav', { class: 'bs-nav' },
    h('button', { class: 'bs-back', 'aria-label': 'Retour au document', onclick: close }, icon(ArrowLeft, 22)),
    h('div', { class: 'bs-app' }, appName),
    ...items.map((it, i) => {
      const b = h('button', { class: 'bs-item', onclick: () => show(i) }, icon(it.icon, 18), h('span', {}, it.label));
      navButtons.push(b);
      return b;
    }));
  const el = h('div', { class: 'backstage' }, nav, content);
  document.addEventListener('keydown', onKey);
  document.body.append(el);
  show(Math.max(0, items.findIndex((i) => i.panel)));
  return close;
}
