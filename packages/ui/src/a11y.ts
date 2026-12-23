// Accessibilité : clavier, lecteurs d'écran, vérificateur de document. Partagé par Texte, Tableur et Diapo.
// SPDX-License-Identifier: MPL-2.0
import { $L } from './i18n';
import { h } from './dom';
import { icon } from './icons';
import { openDialog } from './dialog';
import { CircleCheck, TriangleAlert, Lightbulb } from 'lucide';

const FOCUSABLE = 'button:not(:disabled), select:not(:disabled), input:not(:disabled), textarea:not(:disabled), a[href], [tabindex]:not([tabindex="-1"])';
const visible = (e: HTMLElement) => e.offsetParent !== null || getComputedStyle(e).position === 'fixed';
export const focusables = (root: HTMLElement): HTMLElement[] => [...root.querySelectorAll<HTMLElement>(FOCUSABLE)].filter((e) => visible(e) && e.tabIndex >= 0);

// ---------- Annonces ----------
let live: HTMLElement | null = null;
let liveTimer: number | undefined;
/** Fait lire une phrase par le lecteur d'écran, sans rien afficher. */
export function announce(text: string): void {
  if (!live) { live = h('div', { class: 'sr-only', 'aria-live': 'polite', 'aria-atomic': 'true' }); document.body.append(live); }
  clearTimeout(liveTimer);
  liveTimer = window.setTimeout(() => { if (live!.textContent !== text) live!.textContent = text; }, 120);
}

// ---------- Barres d'outils et listes : une seule étape de tabulation, puis les flèches ----------
export interface RoveOptions { selector: string; vertical?: boolean; /** Touches traitées par l'appelant ; renvoie vrai si c'est fait. */ extra?: (e: KeyboardEvent, items: HTMLElement[], i: number) => boolean }
export function rove(root: HTMLElement, o: RoveOptions): { refresh(): void } {
  const items = () => [...root.querySelectorAll<HTMLElement>(o.selector)].filter((e) => visible(e) && !(e as HTMLButtonElement).disabled);
  const refresh = () => {
    const list = items();
    const keep = list.find((e) => e === document.activeElement) ?? list.find((e) => e.getAttribute('aria-selected') === 'true') ?? list.find((e) => e.tabIndex === 0) ?? list[0];
    for (const e of root.querySelectorAll<HTMLElement>(o.selector)) { const t = e === keep ? 0 : -1; if (e.tabIndex !== t) e.tabIndex = t; }
  };
  root.addEventListener('focusin', refresh);
  root.addEventListener('keydown', (e) => {
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    const list = items();
    const i = list.indexOf(e.target as HTMLElement);
    if (i < 0) return;
    const next = o.vertical ? 'ArrowDown' : 'ArrowRight', prev = o.vertical ? 'ArrowUp' : 'ArrowLeft';
    const go = (j: number) => { e.preventDefault(); e.stopPropagation(); const t = list[(j + list.length) % list.length]; t.tabIndex = 0; t.focus(); t.scrollIntoView({ block: 'nearest', inline: 'nearest' }); };
    if (o.extra?.(e, list, i)) { e.preventDefault(); e.stopPropagation(); return; }
    if (e.key === next) go(i + 1);
    else if (e.key === prev) go(i - 1);
    else if (e.key === 'Home') go(0);
    else if (e.key === 'End') go(list.length - 1);
  });
  return { refresh };
}

/** Garde la touche Tab dans une boîte de dialogue ; renvoie la fonction qui rend le focus à son point de départ. */
export function trapFocus(root: HTMLElement): () => void {
  const from = document.activeElement as HTMLElement | null;
  root.addEventListener('keydown', (e) => {
    if (e.key !== 'Tab') return;
    const list = focusables(root);
    if (!list.length) { e.preventDefault(); return; }
    const first = list[0], last = list[list.length - 1], a = document.activeElement;
    if (e.shiftKey ? a === first || !root.contains(a) : a === last || !root.contains(a)) { e.preventDefault(); (e.shiftKey ? last : first).focus(); }
  });
  return () => {
    const a = document.activeElement;
    // Une action a déjà placé le focus ailleurs : on n'y touche pas. Sur écran tactile, on ne rouvre pas le clavier.
    if (a && a !== document.body && !root.contains(a)) return;
    if (from?.isConnected && !(matchMedia('(pointer: coarse)').matches && from.matches('input, textarea, [contenteditable="true"]'))) from.focus({ preventScroll: true });
  };
}

// ---------- F6 : passer d'une zone à l'autre, comme dans Office ----------
export interface Regions {
  root: HTMLElement;
  /** Place le focus dans le document. */
  focusDocument: () => void;
  document: () => HTMLElement;
  /** Volets latéraux (navigation, commentaires, diapositives…). */
  panes?: () => (HTMLElement | null | undefined)[];
}
export function installRegions(o: Regions): void {
  const chrome = '.doc-tabs, .titlebar, .ribbon, .statusbar';
  window.addEventListener('keydown', (e) => {
    if (document.querySelector('.ui-overlay, .backstage, .show')) return;
    const a = document.activeElement as HTMLElement | null;
    if (e.key === 'F10' && !e.shiftKey && !e.ctrlKey && !e.altKey) {
      e.preventDefault();
      o.root.classList.remove('ribbon-min');
      o.root.querySelector<HTMLElement>('.ribbon-tab[aria-selected="true"]')?.focus();
      return;
    }
    if (e.key === 'Escape' && a?.closest(chrome) && !document.querySelector('.ui-menu, .ribbon-popover') && !a.matches('.cmd-input, .doc-title')) {
      e.preventDefault(); e.stopPropagation(); o.focusDocument(); return;
    }
    if (e.key !== 'F6' || e.ctrlKey || e.altKey) return;
    e.preventDefault();
    const zones: { el: HTMLElement; focus: () => void }[] = [];
    const add = (el: HTMLElement | null | undefined, sel?: string) => {
      if (!el || !visible(el)) return;
      const target = (sel && el.querySelector<HTMLElement>(sel)) || focusables(el)[0];
      if (target) zones.push({ el, focus: () => target.focus() });
    };
    add(o.root.querySelector<HTMLElement>('.doc-tabs'), '.doc-tab.active');
    add(o.root.querySelector<HTMLElement>('.titlebar'));
    add(o.root.querySelector<HTMLElement>('.ribbon'), '.ribbon-tab[aria-selected="true"]');
    for (const p of o.panes?.() ?? []) add(p);
    zones.push({ el: o.document(), focus: o.focusDocument });
    add(o.root.querySelector<HTMLElement>('.statusbar'));
    let i = zones.findIndex((z) => z.el.contains(a));
    if (i < 0) i = zones.findIndex((z) => z.el === o.document());
    zones[(i + (e.shiftKey ? -1 : 1) + zones.length) % zones.length].focus();
  }, true);
}

// ---------- Vérificateur d'accessibilité du document ----------
export interface A11yIssue {
  level: 'error' | 'tip';
  title: string;
  /** Pourquoi c'est gênant et comment corriger. */
  why: string;
  /** Où : « Diapositive 3 », « Feuil1 »… */
  where?: string;
  go?: () => void;
  fix?: { label: string; run: () => void };
}
export function accessibilityDialog(check: () => A11yIssue[]): void {
  const body = h('div', { class: 'a11y-check' });
  let close = () => {};
  const fill = () => {
    const issues = check();
    const row = (x: A11yIssue) => h('li', { class: `a11y-${x.level}` },
      icon(x.level === 'error' ? TriangleAlert : Lightbulb, 18),
      h('div', { class: 'a11y-text' }, h('b', {}, x.title), x.where ? h('span', { class: 'muted' }, ` — ${x.where}`) : null, h('p', {}, x.why)),
      h('div', { class: 'a11y-actions' },
        x.go ? h('button', { class: 'ui-button', 'aria-label': $L('Afficher : {0}{1}', x.title, x.where ? `, ${x.where}` : ''), onclick: () => { close(); x.go!(); } }, $L('Afficher')) : null,
        x.fix ? h('button', { class: 'ui-button', onclick: () => { x.fix!.run(); setTimeout(fill, 50); } }, x.fix.label) : null));
    body.replaceChildren(issues.length
      ? h('p', { role: 'status' }, `${issues.length} ${issues.length > 1 ? $L('points à revoir') : $L('point à revoir')}.`)
      : h('p', { class: 'a11y-ok', role: 'status' }, icon(CircleCheck, 20), $L(' Aucun problème trouvé. Le document devrait être lisible avec un lecteur d’écran.')),
    issues.length ? h('ul', { class: 'a11y-list' }, ...issues.map(row)) : null as never);
  };
  close = openDialog($L('Vérifier l’accessibilité'), body, [{ label: $L('Fermer'), primary: true }]);
  fill();
}
const lum = (hex: string): number | null => {
  const m = /^#([0-9a-f]{6})/i.exec(hex);
  if (!m) return null;
  const [r, g, b] = [0, 2, 4].map((i) => parseInt(m[1].slice(i, i + 2), 16) / 255).map((c) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4));
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
};
/** Rapport de contraste entre deux couleurs « #rrggbb » (1 à 21) ; 21 si l'une est inconnue. */
export function contrast(a: string, b: string): number {
  const x = lum(a), y = lum(b);
  if (x === null || y === null) return 21;
  return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05);
}
