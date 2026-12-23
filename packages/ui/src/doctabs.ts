// Onglets de documents, tout en haut de la fenêtre : un onglet par document ouvert.
// SPDX-License-Identifier: MPL-2.0
import { $L } from './i18n';
import { h } from './dom';
import { icon } from './icons';
import { Plus, X } from 'lucide';
import { rove } from './a11y';

export interface TabInfo { id: number; name: string; dirty: boolean; active: boolean }

export class DocTabs {
  readonly el: HTMLElement;
  private list: HTMLElement;
  private sig = '';

  constructor(private o: { tabs(): TabInfo[]; select(id: number): void; close(id: number): void; add(): void }) {
    this.list = h('div', { class: 'doc-tabs-list', role: 'tablist', 'aria-label': $L('Documents ouverts') });
    this.el = h('nav', { class: 'doc-tabs' }, this.list,
      h('button', { class: 'doc-tab-add', title: $L('Nouveau document (Ctrl+N)'), 'aria-label': $L('Nouveau document'),
        onmousedown: (e: Event) => e.preventDefault(), onclick: () => o.add() }, icon(Plus, 16)));
    // Flèches : d'un onglet à l'autre ; Suppr ferme l'onglet.
    rove(this.list, { selector: '.doc-tab', extra: (e, _items, i) => {
      const t = this.o.tabs()[i];
      if (e.key === 'Delete' && t) { this.focusAfter = true; this.o.close(t.id); return true; }
      return false;
    } });
  }

  private focusAfter = false;

  render(): void {
    const tabs = this.o.tabs();
    const sig = JSON.stringify(tabs);
    if (sig === this.sig) return;
    this.sig = sig;
    const hadFocus = this.focusAfter || this.list.contains(document.activeElement);
    this.focusAfter = false;
    this.list.replaceChildren(...tabs.map((t) => {
      const tab = h('div', {
        class: `doc-tab${t.active ? ' active' : ''}${t.dirty ? ' dirty' : ''}`, role: 'tab', 'aria-selected': String(t.active),
        tabindex: t.active ? '0' : '-1', title: t.dirty ? $L('{0} (modifié, non enregistré)', t.name) : t.name,
        onmousedown: (e: Event) => { if ((e as MouseEvent).button === 1) e.preventDefault(); },
        onauxclick: (e: Event) => { if ((e as MouseEvent).button === 1) this.o.close(t.id); },
        onclick: () => this.o.select(t.id),
        onkeydown: (e: Event) => { const k = (e as KeyboardEvent).key; if (k === 'Enter' || k === ' ') { e.preventDefault(); this.o.select(t.id); } },
      },
      h('span', { class: 'doc-tab-name' }, t.name),
      h('span', { class: 'doc-tab-dot', 'aria-hidden': 'true' }),
      h('button', { class: 'doc-tab-close', title: $L('Fermer (Ctrl+W)'), 'aria-label': $L('Fermer {0}', t.name), tabindex: '-1',
        onmousedown: (e: Event) => e.preventDefault(),
        onclick: (e: Event) => { e.stopPropagation(); this.o.close(t.id); } }, icon(X, 14)));
      return tab;
    }));
    if (hadFocus) this.list.querySelector<HTMLElement>('.doc-tab.active')?.focus();
    this.list.querySelector('.doc-tab.active')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
}
