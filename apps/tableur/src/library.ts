// Documents conservés dans l'application (« Sur cet appareil »).
// Sur iPad, iPhone et Android, une application web ne peut pas réécrire un fichier de l'app Fichiers :
// chaque document enregistré est donc aussi gardé ici, pour le rouvrir et l'enregistrer d'un geste.
// Rien ne quitte l'appareil.
// SPDX-License-Identifier: MPL-2.0
import { $L, locale, dec } from '@suite/ui/i18n';
import { store } from '@suite/platform';

export interface LibraryEntry { id: string; name: string; format: string; date: number; size: number }
const KEY = 'tableur.library';
const MAX = 30;

export async function listLibrary(): Promise<LibraryEntry[]> {
  return ((await store.get<LibraryEntry[]>(KEY)) ?? []).sort((a, b) => b.date - a.date);
}

/** Ajoute ou met à jour un document. Renvoie son identifiant. */
export async function putLibrary(id: string | undefined, name: string, format: string, blob: Blob): Promise<string> {
  const entries = await listLibrary();
  const key = id ?? `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`;
  await store.set(`tableur.lib.${key}`, await blob.arrayBuffer());
  const rest = entries.filter((e) => e.id !== key);
  const next = [{ id: key, name, format, date: Date.now(), size: blob.size }, ...rest];
  // Au-delà de la limite, les plus anciens sont retirés.
  for (const old of next.splice(MAX)) await store.remove(`tableur.lib.${old.id}`);
  await store.set(KEY, next);
  return key;
}

export async function readLibrary(id: string): Promise<ArrayBuffer | undefined> {
  return store.get<ArrayBuffer>(`tableur.lib.${id}`);
}

export async function removeLibrary(id: string): Promise<void> {
  await store.remove(`tableur.lib.${id}`);
  await store.set(KEY, (await listLibrary()).filter((e) => e.id !== id));
}

export const formatDate = (t: number) => new Intl.DateTimeFormat(locale, { dateStyle: 'medium', timeStyle: 'short' }).format(t);
export const formatSize = (n: number) => (n < 1024 * 1024 ? $L('{0} Ko', Math.max(1, Math.round(n / 1024))) : $L('{0} Mo', dec((n / 1024 / 1024).toFixed(1))));
