// Onglets de documents, tout en haut de la fenêtre : un onglet par document ouvert.
// SPDX-License-Identifier: MPL-2.0
import { h } from './dom';
import { icon } from './icons';
import { Plus, X } from 'lucide';

export interface TabInfo { id: number; name: string; dirty: boolean; active: boolean }

export class DocTabs {
  readonly el: HTMLElement;
  private list: HTMLElement;
  private sig = '';

  constructor(private o: { tabs(): TabInfo[]; select(id: number): void; close(id: number): void; add(): void }) {
    this.list = h('div', { class: 'doc-tabs-list', role: 'tablist', 'aria-label': 'Documents ouverts' });
    this.el = h('nav', { class: 'doc-tabs' }, this.list,
      h('button', { class: 'doc-tab-add', title: 'Nouveau document (Ctrl+N)', 'aria-label': 'Nouveau document',
        onmousedown: (e: Event) => e.preventDefault(), onclick: () => o.add() }, icon(Plus, 16)));
  }

  render(): void {
    const tabs = this.o.tabs();
    const sig = JSON.stringify(tabs);
    if (sig === this.sig) return;
    this.sig = sig;
    this.list.replaceChildren(...tabs.map((t) => {
      const tab = h('div', {
        class: `doc-tab${t.active ? ' active' : ''}${t.dirty ? ' dirty' : ''}`, role: 'tab', 'aria-selected': String(t.active),
        tabindex: t.active ? '0' : '-1', title: t.dirty ? `${t.name} (modifié, non enregistré)` : t.name,
        onmousedown: (e: Event) => { if ((e as MouseEvent).button === 1) e.preventDefault(); },
        onauxclick: (e: Event) => { if ((e as MouseEvent).button === 1) this.o.close(t.id); },
        onclick: () => this.o.select(t.id),
        onkeydown: (e: Event) => { const k = (e as KeyboardEvent).key; if (k === 'Enter' || k === ' ') { e.preventDefault(); this.o.select(t.id); } },
      },
      h('span', { class: 'doc-tab-name' }, t.name),
      h('span', { class: 'doc-tab-dot', 'aria-hidden': 'true' }),
      h('button', { class: 'doc-tab-close', title: 'Fermer (Ctrl+W)', 'aria-label': `Fermer ${t.name}`,
        onmousedown: (e: Event) => e.preventDefault(),
        onclick: (e: Event) => { e.stopPropagation(); this.o.close(t.id); } }, icon(X, 14)));
      return tab;
    }));
    this.list.querySelector('.doc-tab.active')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }
}
