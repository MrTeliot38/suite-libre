// Fichier › Options : langue de l'interface. Le changement recharge l'application, une fois le travail en cours gardé.
// SPDX-License-Identifier: MPL-2.0
import { Languages } from 'lucide';
import { h } from './dom';
import { icon } from './icons';
import { $L, langChoice, setLangChoice, type LangChoice } from './i18n';

/** Boutons à placer dans la page Options. `keep` enregistre le brouillon avant le rechargement. */
export function langButtons(keep: () => Promise<void> | void): HTMLElement[] {
  const names: [LangChoice, string][] = [['auto', $L('Automatique (comme le système)')], ['fr', 'Français'], ['en', 'English']];
  return names.map(([v, name]) => h('button', {
    class: langChoice() === v ? 'active' : '', 'aria-pressed': String(langChoice() === v), lang: v === 'auto' ? undefined : v,
    onclick: async () => {
      if (langChoice() === v) return;
      await keep();
      setLangChoice(v);
      location.reload();
    },
  }, icon(Languages, 22), h('div', {}, $L('Langue : {0}', name))));
}
