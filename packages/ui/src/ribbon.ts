import { $L } from './i18n';
import { h } from './dom';
import { icon, type IconNode } from './icons';
import { LayoutGrid } from 'lucide';
import { rove } from './a11y';

/**
 * Ruban décrit par des données : les libellés sont regroupés ici,
 * ce qui permettra la traduction de l'interface.
 */
export interface ButtonControl {
  type: 'button';
  label: string;
  icon: IconNode;
  action: () => void;
  /** `large` : grand bouton avec libellé dessous (comme « Coller »). */
  size?: 'large' | 'small';
  /** Affiche le libellé à côté de l'icône pour un petit bouton. */
  showLabel?: boolean;
  shortcut?: string;
  isActive?: () => boolean;
  isEnabled?: () => boolean;
  /** Couleur de l'icône (ex. stylos de couleur). */
  color?: string;
}
export interface SelectControl {
  type: 'select';
  label: string;
  options: { value: string; label: string }[];
  width?: number;
  getValue: () => string;
  onChange: (value: string) => void;
}
export interface ColorControl {
  type: 'color';
  label: string;
  icon: IconNode;
  isEnabled?: () => boolean;
  getValue: () => string;
  onChange: (value: string) => void;
}
export interface GalleryControl {
  type: 'gallery';
  label: string;
  items: { value: string; label: string; className?: string }[];
  getValue: () => string;
  onChange: (value: string) => void;
}
export interface MenuControl {
  type: 'menu';
  label: string;
  icon: IconNode;
  size?: 'large' | 'small';
  items: { label: string; action: () => void; isActive?: () => boolean }[];
}
/** Passage à la ligne suivante à l'intérieur d'un groupe. */
export interface BreakControl { type: 'break' }
export type Control = ButtonControl | SelectControl | ColorControl | GalleryControl | MenuControl | BreakControl;

export interface RibbonGroup {
  label: string;
  controls: Control[];
  /** Icône du groupe quand il est replié faute de place (par défaut : celle de son premier bouton). */
  icon?: IconNode;
  /** Ordre de repli quand la place manque : les plus petits se replient d'abord (par défaut, de droite à gauche). */
  collapse?: number;
}
/** Une commande du ruban, pour la recherche « Dites-nous ce que vous voulez faire ». */
export interface RibbonCommand { label: string; path: string; icon?: IconNode; shortcut?: string; action: () => void; isEnabled?: () => boolean }

interface GroupView { group: RibbonGroup; el: HTMLElement; controls: HTMLElement; toggle: HTMLButtonElement }
export interface RibbonTab { id: string; label: string; groups: RibbonGroup[]; /** Onglet contextuel (ex. « Format de l'image ») : visible seulement quand la fonction renvoie vrai. */ contextual?: () => boolean }

export interface RibbonOptions {
  tabs: RibbonTab[];
  /** Action de l'onglet « Fichier » (ouvre le Backstage). */
  onFile: () => void;
}

export class Ribbon {
  readonly el: HTMLElement;
  private body: HTMLElement;
  private active: string;
  private updaters: (() => void)[] = [];
  private tabButtons = new Map<string, HTMLButtonElement>();
  private views: GroupView[] = [];
  private popover: { view: GroupView; el: HTMLElement; outside: (e: Event) => void } | null = null;
  private lastWidth = -1;
  private tabRove?: { refresh(): void };
  private bodyRove?: { refresh(): void };

  private static ITEMS = '.rb-btn:not(label), .rb-select, .rb-color-input, .rb-gallery-item';
  private items(root: HTMLElement): HTMLElement[] {
    return [...root.querySelectorAll<HTMLButtonElement>(Ribbon.ITEMS)].filter((b) => !b.disabled && b.offsetParent);
  }
  private roveBar(root: HTMLElement): { refresh(): void } {
    return rove(root, { selector: Ribbon.ITEMS, extra: (e) => {
      const t = e.target as HTMLElement;
      if (e.key === 'ArrowUp' && !t.matches('select') && root === this.body) { this.tabButtons.get(this.active)?.focus(); return true; }
      if (e.key === 'ArrowDown' && t.matches('button[aria-haspopup]')) { t.click(); return true; }
      return false;
    } });
  }

  constructor(private opts: RibbonOptions) {
    this.active = opts.tabs[0].id;
    const tabsBar = h('div', { class: 'ribbon-tabs', role: 'tablist', 'aria-label': $L('Ruban') },
      h('button', { class: 'ribbon-tab file', role: 'tab', 'aria-selected': 'false', 'aria-haspopup': 'dialog', onclick: () => opts.onFile() }, $L('Fichier')),
      ...opts.tabs.map((t) => {
        const b = h('button', { class: `ribbon-tab${t.contextual ? ' contextual' : ''}`, role: 'tab', 'aria-controls': 'ribbon-body', onclick: () => this.select(t.id) }, t.label);
        if (t.contextual) b.hidden = true;
        this.tabButtons.set(t.id, b);
        return b;
      }),
    );
    this.body = h('div', { class: 'ribbon-body', id: 'ribbon-body', role: 'toolbar' });
    this.el = h('div', { class: 'ribbon' }, tabsBar, this.body);
    // Clavier : flèches d'un onglet ou d'une commande à l'autre, bas pour entrer dans l'onglet, haut pour en sortir.
    this.tabRove = rove(tabsBar, { selector: '.ribbon-tab:not([hidden])', extra: (e, items, i) => {
      if (e.key === 'ArrowDown') { this.items(this.body)[0]?.focus(); return true; }
      const step = e.key === 'ArrowRight' ? 1 : e.key === 'ArrowLeft' ? -1 : 0;
      const to = step ? items[(i + step + items.length) % items.length] : null;
      const id = to && [...this.tabButtons].find(([, b]) => b === to)?.[0];
      if (!id) return false;
      this.select(id);
      to.focus();
      return true;
    } });
    this.bodyRove = this.roveBar(this.body);
    this.select(this.active);
    // Comme dans Office : les groupes qui ne tiennent pas se replient en un bouton.
    new ResizeObserver(() => {
      if (this.body.clientWidth === this.lastWidth) return;
      this.lastWidth = this.body.clientWidth;
      this.fit();
    }).observe(this.body);
    document.fonts?.ready.then(() => this.fit());
  }

  /** Toutes les commandes du ruban (boutons et éléments de menus), pour la recherche. */
  commands(): RibbonCommand[] {
    const out: RibbonCommand[] = [];
    for (const t of this.opts.tabs) for (const g of t.groups) for (const c of g.controls) {
      const path = `${t.label} › ${g.label}`;
      if (c.type === 'button') out.push({ label: c.label, path, icon: c.icon, shortcut: c.shortcut, action: c.action, isEnabled: c.isEnabled });
      else if (c.type === 'menu') for (const it of c.items) out.push({ label: `${c.label} : ${it.label}`, path, icon: c.icon, action: it.action });
      else if (c.type === 'gallery') for (const it of c.items) out.push({ label: `${c.label} : ${it.label}`, path, action: () => c.onChange(it.value) });
    }
    return out;
  }

  /** Affiche un onglet et met en évidence un de ses groupes (utilisé par la recherche). */
  reveal(tabLabel: string): void {
    const t = this.opts.tabs.find((x) => x.label === tabLabel);
    if (t) this.select(t.id);
  }

  private fit(): void {
    this.closePopover();
    for (const v of this.views) v.el.classList.remove('collapsed');
    // Sur téléphone le ruban défile horizontalement : pas de repli.
    if (matchMedia('(max-width: 720px)').matches) return;
    const order = this.views.map((v, i) => ({ v, p: v.group.collapse ?? 100 - i })).sort((a, b) => a.p - b.p).map((x) => x.v);
    for (const v of order) {
      if (this.body.scrollWidth <= this.body.clientWidth + 1) break;
      v.el.classList.add('collapsed');
    }
  }

  private openPopover(v: GroupView): void {
    const same = this.popover?.view === v;
    this.closePopover();
    if (same) return;
    const pop = h('div', { class: 'ribbon-popover', role: 'group', 'aria-label': v.group.label,
      onmousedown: (e: Event) => { if (!(e.target as HTMLElement).closest('select, input')) e.preventDefault(); } },
    v.controls, h('div', { class: 'ribbon-group-label' }, v.group.label));
    document.body.append(pop);
    const r = v.toggle.getBoundingClientRect();
    pop.style.left = `${Math.max(4, Math.min(r.left, innerWidth - pop.offsetWidth - 4))}px`;
    pop.style.top = `${r.bottom + 4}px`;
    v.toggle.classList.add('active');
    v.toggle.setAttribute('aria-expanded', 'true');
    this.roveBar(pop).refresh();
    if (document.activeElement === v.toggle) this.items(pop)[0]?.focus();
    const outside = (e: Event) => {
      const t = e.target as HTMLElement;
      if (e instanceof KeyboardEvent) { if (e.key === 'Escape' && !document.querySelector('.ui-menu')) { e.stopPropagation(); const back = pop.contains(document.activeElement); this.closePopover(); if (back) v.toggle.focus(); } return; }
      if (pop.contains(t) || v.toggle.contains(t) || t.closest('.ui-menu')) return;
      this.closePopover();
    };
    this.popover = { view: v, el: pop, outside };
    document.addEventListener('pointerdown', outside, true);
    window.addEventListener('keydown', outside, true);
  }

  private closePopover(): void {
    if (!this.popover) return;
    const { view, el, outside } = this.popover;
    document.removeEventListener('pointerdown', outside, true);
    window.removeEventListener('keydown', outside, true);
    view.el.insertBefore(view.controls, view.el.querySelector('.ribbon-group-label'));
    view.toggle.classList.remove('active');
    view.toggle.setAttribute('aria-expanded', 'false');
    el.remove();
    this.popover = null;
  }

  select(id: string): void {
    this.active = id;
    for (const [tid, b] of this.tabButtons) b.setAttribute('aria-selected', String(tid === id));
    const tab = this.opts.tabs.find((t) => t.id === id)!;
    this.closePopover();
    this.updaters = [];
    this.views = tab.groups.map((g) => this.renderGroup(g));
    this.body.replaceChildren(...this.views.map((v) => v.el));
    this.body.scrollLeft = 0;
    this.body.setAttribute('aria-label', tab.label);
    this.update();
    this.fit();
    this.tabRove?.refresh();
  }

  /** Rafraîchit l'état (actif, désactivé, valeurs) des contrôles visibles. */
  update(): void {
    for (const t of this.opts.tabs) {
      if (!t.contextual) continue;
      const on = t.contextual(), b = this.tabButtons.get(t.id)!;
      if (b.hidden === !on) continue;
      b.hidden = !on;
      // L'onglet contextuel disparaît : on revient au premier onglet.
      if (!on && this.active === t.id) { this.select(this.opts.tabs[0].id); return; }
    }
    for (const u of this.updaters) u();
    this.bodyRove?.refresh();
  }

  private renderGroup(g: RibbonGroup): GroupView {
    const controls = h('div', { class: 'ribbon-group-controls' }, ...g.controls.map((c) => this.renderControl(c)));
    const first = g.controls.find((c) => 'icon' in c) as { icon: IconNode } | undefined;
    const toggle = h('button', { class: 'rb-btn large rb-collapsed', title: g.label, 'aria-haspopup': 'true',
      onmousedown: (e: Event) => e.preventDefault(), onclick: () => this.openPopover(view) },
    icon(g.icon ?? first?.icon ?? LayoutGrid, 28), h('span', {}, `${g.label} ▾`));
    const el = h('div', { class: 'ribbon-group', role: 'group', 'aria-label': g.label }, toggle, controls, h('div', { class: 'ribbon-group-label', 'aria-hidden': 'true' }, g.label));
    const view: GroupView = { group: g, controls, toggle, el };
    return view;
  }

  private renderControl(c: Control): HTMLElement {
    // On empêche la perte de la sélection du document lors des clics dans le ruban.
    const keepFocus = (e: Event) => e.preventDefault();
    switch (c.type) {
      case 'break':
        return h('div', { class: 'rb-break' });
      case 'button': {
        const title = c.shortcut ? `${c.label} (${c.shortcut})` : c.label;
        const b = h('button', {
          class: `rb-btn ${c.size === 'large' ? 'large' : ''} ${c.showLabel ? 'with-label' : ''}`,
          title, 'aria-label': c.label, onmousedown: keepFocus, onclick: () => c.action(),
        }, icon(c.icon, c.size === 'large' ? 28 : 18),
        c.size === 'large' || c.showLabel ? h('span', {}, c.label) : null);
        if (c.color) b.style.color = c.color;
        this.updaters.push(() => {
          b.classList.toggle('active', !!c.isActive?.());
          if (c.isActive) b.setAttribute('aria-pressed', String(!!c.isActive()));
          b.disabled = c.isEnabled ? !c.isEnabled() : false;
        });
        return b;
      }
      case 'select': {
        const s = h('select', { class: 'rb-select', title: c.label, 'aria-label': c.label,
          style: `width:${c.width ?? 120}px`, onchange: () => c.onChange(s.value) },
        ...c.options.map((o) => h('option', { value: o.value }, o.label)));
        this.updaters.push(() => {
          const v = c.getValue();
          if (![...s.options].some((o) => o.value === v)) s.append(h('option', { value: v }, v || ' '));
          s.value = v;
        });
        return s;
      }
      case 'color': {
        const bar = h('span', { class: 'rb-color-bar' });
        const input = h('input', { type: 'color', class: 'rb-color-input', 'aria-label': c.label,
          oninput: () => { bar.style.background = input.value; c.onChange(input.value); } });
        const wrap = h('label', { class: 'rb-btn rb-color', title: c.label, onmousedown: keepFocus }, icon(c.icon, 18), bar, input);
        this.updaters.push(() => {
          const v = c.getValue(); bar.style.background = v; if (/^#[0-9a-f]{6}$/i.test(v)) input.value = v;
          const off = c.isEnabled ? !c.isEnabled() : false;
          input.disabled = off; wrap.classList.toggle('disabled', off);
        });
        return wrap;
      }
      case 'gallery': {
        const items = c.items.map((it) => {
          const b = h('button', { class: `rb-gallery-item ${it.className ?? ''}`, role: 'option', onmousedown: keepFocus,
            onclick: () => c.onChange(it.value) }, it.label);
          return { it, b };
        });
        this.updaters.push(() => { const v = c.getValue(); for (const { it, b } of items) { b.classList.toggle('active', it.value === v); b.setAttribute('aria-selected', String(it.value === v)); } });
        return h('div', { class: 'rb-gallery', role: 'listbox', 'aria-label': c.label }, ...items.map((x) => x.b));
      }
      case 'menu': {
        // `small` : icône seule suivie de ▾ (ex. « Modifier la casse » Aa▾ dans Word).
        const btn = h('button', { class: `rb-btn ${c.size === 'large' ? 'large' : c.size === 'small' ? 'rb-menu-small' : 'with-label'}`, title: c.label,
          'aria-label': c.label, 'aria-haspopup': 'menu', onmousedown: keepFocus,
          onclick: (e: Event) => { e.stopPropagation(); openMenu(btn, c.items); } },
        icon(c.icon, c.size === 'large' ? 28 : 18), h('span', {}, c.size === 'small' ? '▾' : c.label + ' ▾'));
        return btn;
      }
    }
  }
}

export function openMenu(anchor: HTMLElement, items: MenuControl["items"]): void {
  document.querySelector('.ui-menu')?.remove();
  const r = anchor.getBoundingClientRect();
  const menu = h('div', { class: 'ui-menu', role: 'menu' },
    ...items.map((it) => h('button', { role: it.isActive ? 'menuitemradio' : 'menuitem', 'aria-checked': it.isActive ? String(it.isActive()) : undefined, tabindex: '-1', class: it.isActive?.() ? 'active' : '',
      onmousedown: (e: Event) => e.preventDefault(),
      onclick: () => { shut(); it.action(); } }, it.label)));
  const fromKeyboard = document.activeElement === anchor;
  const shut = (back = fromKeyboard) => {
    if (back && menu.contains(document.activeElement) && anchor.isConnected) anchor.focus();
    menu.remove();
    window.removeEventListener('keydown', onKey, true);
    anchor.setAttribute('aria-expanded', 'false');
  };
  // Flèches, première lettre, Échap : comme un menu du système.
  const onKey = (e: KeyboardEvent) => {
    if (!menu.isConnected) { window.removeEventListener('keydown', onKey, true); return; }
    const list = [...menu.querySelectorAll('button')], i = list.indexOf(document.activeElement as HTMLButtonElement);
    const go = (j: number) => { e.preventDefault(); e.stopPropagation(); list[(j + list.length) % list.length]?.focus(); };
    if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); shut(true); }
    else if (e.key === 'ArrowDown') go(i + 1);
    else if (e.key === 'ArrowUp') go(i < 0 ? -1 : i - 1);
    else if (e.key === 'Home' && i >= 0) go(0);
    else if (e.key === 'End' && i >= 0) go(list.length - 1);
    else if (e.key === 'Tab') shut(true);
    else if (i >= 0 && e.key.length === 1 && e.key !== ' ' && !e.ctrlKey && !e.metaKey) {
      const j = [...list.slice(i + 1), ...list.slice(0, i + 1)].find((b) => b.textContent!.toLowerCase().startsWith(e.key.toLowerCase()));
      e.preventDefault(); e.stopPropagation(); j?.focus();
    }
  };
  window.addEventListener('keydown', onKey, true);
  anchor.setAttribute('aria-expanded', 'true');
  document.body.append(menu);
  const mw = menu.offsetWidth, mh = menu.offsetHeight;
  menu.style.left = `${Math.max(4, Math.min(r.left, innerWidth - mw - 4))}px`;
  // Sous le bouton si la place suffit, sinon au-dessus, sinon le plus haut possible (le menu défile).
  const below = innerHeight - r.bottom - 8, above = r.top - 8;
  const top = mh <= below ? r.bottom + 4 : mh <= above ? r.top - mh - 4 : Math.max(4, innerHeight - mh - 4);
  menu.style.top = `${top}px`;
  if (fromKeyboard) (menu.querySelector<HTMLElement>('.active') ?? menu.querySelector('button'))?.focus();
  setTimeout(() => document.addEventListener('click', () => { if (menu.isConnected) shut(false); }, { once: true }));
}
