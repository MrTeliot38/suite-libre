// Bibliothèque d'interface partagée : Texte, Tableur, Diapo.
// SPDX-License-Identifier: MPL-2.0
import './theme.css';
import './shell.css';

export * from './i18n';
export * from './dom';
export { langButtons } from './lang-choice';
export * from './icons';
export * from './ribbon';
export * from './command-search';
export * from './shell';
export * from './dialog';
export * from './a11y';
export * from './backstage';
export * from './picture';
export * from './theme';
export { offerInstall } from './install';
export { offerUpdates, quitApp, type QuitOptions } from './lifecycle';
export { DocTabs, type TabInfo } from './doctabs';
export { createFileKit, type FileKit } from './files';
