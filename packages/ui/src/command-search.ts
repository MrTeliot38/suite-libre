// Champ « Rechercher » de la barre de titre (Alt+Q), comme dans Office :
// trouve une commande par son nom, ou lance la recherche du texte dans le document.
// SPDX-License-Identifier: MPL-2.0
import { $L } from './i18n';
import { h } from './dom';
import { icon } from './icons';
import { Search } from 'lucide';
import type { RibbonCommand } from './ribbon';

export interface CommandSearchOptions {
  commands: () => RibbonCommand[];
  /** Recherche du texte dans le document (ouvre le volet Navigation). */
  onFindText: (query: string) => void;
  /** Mots-clés supplémentaires : « gras » trouve aussi « bold »… */
  synonyms?: Record<string, string[]>;
}

const norm = (s: string) => s.normalize('NFD').replace(/\p{M}/gu, '').toLowerCase();

export function createCommandSearch(opts: CommandSearchOptions): { el: HTMLElement; focus: () => void } {
  const input = h('input', { class: 'cmd-input', type: 'search', placeholder: $L('Rechercher (Alt+Q)'), 'aria-label': $L('Rechercher une commande ou du texte'),
    autocomplete: 'off', spellcheck: 'false', role: 'combobox', 'aria-expanded': 'false', 'aria-controls': 'cmd-results' });
  const list = h('div', { class: 'cmd-results', id: 'cmd-results', role: 'listbox', hidden: true });
  const wrap = h('div', { class: 'cmd-search' }, icon(Search, 15), input, list);
  let items: { label: string; sub?: string; shortcut?: string; run: () => void }[] = [];
  let active = 0;

  const render = () => {
    list.replaceChildren(...items.map((it, i) => h('button', {
      class: `cmd-item ${i === active ? 'active' : ''}`, role: 'option', 'aria-selected': String(i === active),
      onmousedown: (e: Event) => e.preventDefault(), onclick: () => choose(i) },
    h('span', { class: 'cmd-label' }, it.label), it.sub ? h('span', { class: 'cmd-sub' }, it.sub) : null,
    it.shortcut ? h('kbd', {}, it.shortcut) : null)));
    list.hidden = !items.length;
    input.setAttribute('aria-expanded', String(!list.hidden));
  };
  const refresh = () => {
    const q = input.value.trim();
    active = 0;
    if (!q) { items = []; render(); return; }
    const terms = norm(q).split(/\s+/);
    const extra = (label: string) => Object.entries(opts.synonyms ?? {}).filter(([k]) => norm(label).includes(k)).flatMap(([, v]) => v).join(' ');
    const found = opts.commands()
      .filter((c) => !c.isEnabled || c.isEnabled())
      .map((c) => ({ c, hay: norm(`${c.label} ${c.path} ${extra(c.label)}`), lab: norm(c.label) }))
      .filter((x) => terms.every((t) => x.hay.includes(t)))
      // D'abord les commandes dont le nom contient le mot cherché, puis celles trouvées par synonyme.
      .map((x) => ({ ...x, score: (terms.every((t) => x.lab.includes(t)) ? 2 : 0) + (x.lab.startsWith(terms[0]) ? 1 : 0) }))
      .sort((a, b) => b.score - a.score || a.lab.length - b.lab.length)
      .slice(0, 8);
    items = [
      { label: $L('Rechercher « {0} » dans le document', q), sub: $L('Volet Navigation'), shortcut: 'Ctrl+F', run: () => opts.onFindText(q) },
      ...found.map(({ c }) => ({ label: c.label, sub: c.path, shortcut: c.shortcut, run: c.action })),
    ];
    // Si une commande correspond bien, on la propose en premier.
    if (found.length && found[0].score >= 2) active = 1;
    render();
  };
  const choose = (i: number) => {
    const it = items[i];
    input.value = '';
    items = [];
    render();
    input.blur();
    it?.run();
  };
  input.addEventListener('input', refresh);
  input.addEventListener('focus', () => wrap.classList.add('open'));
  input.addEventListener('blur', () => { wrap.classList.remove('open'); setTimeout(() => { list.hidden = true; }, 100); });
  input.addEventListener('keydown', (e) => {
    if (e.key === 'ArrowDown') { e.preventDefault(); active = Math.min(items.length - 1, active + 1); render(); }
    else if (e.key === 'ArrowUp') { e.preventDefault(); active = Math.max(0, active - 1); render(); }
    else if (e.key === 'Enter') { e.preventDefault(); choose(active); }
    else if (e.key === 'Escape') { input.value = ''; items = []; render(); input.blur(); }
  });
  return { el: wrap, focus: () => input.focus() };
}
