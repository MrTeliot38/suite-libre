// Fichiers des trois applications : récents et épinglés, documents gardés sur l'appareil,
// versions précédentes et mots de passe. Rien ne quitte l'appareil.
// SPDX-License-Identifier: MPL-2.0
import { $L, dec, locale } from './i18n';
import { FolderOpen, History, KeyRound, Lock, LockOpen, Pin, PinOff, Trash2 } from 'lucide';
import { canSaveInPlace, store } from '@suite/platform';
import { isProtected, protect, seal, unprotect, unseal, UnknownProtection, WrongPassword, type Sealed } from '@suite/platform/crypt';
import { h, toast } from './dom';
import { icon, type IconNode } from './icons';
import { openDialog } from './dialog';
import type { BackstageItem } from './backstage';

export interface FileKitOptions {
  /** Préfixe des données gardées sur l'appareil : « texte », « tableur », « diapo ». */
  app: string;
  icon: IconNode;
  browseHint: string;
  emptyHint: string;
  browse(): void;
  /** `rid` : suivi du document dans les récents ; '' pour une copie à ne pas suivre. */
  open(name: string, data: ArrayBuffer, handle?: unknown, libId?: string, rid?: string): Promise<void>;
  current(): { name: string; rid?: string; password?: string; dirty: boolean };
  setPassword(password: string | undefined): void;
  /** Contenu actuel dans son format d'enregistrement (versions automatiques). */
  snapshot(): Promise<{ format: string; blob: Blob }>;
}
interface Recent { rid: string; name: string; date: number; pinned?: boolean; handle?: unknown; libId?: string; size: number }
interface LibEntry { id: string; name: string; format: string; date: number; size: number }
interface Version { id: string; rid: string; name: string; date: number; size: number; hash: string; why: 'open' | 'save' | 'auto' }

const MAX_RECENT = 30, MAX_PER_DOC = 15, MAX_TOTAL = 200 * 1024 * 1024, MAX_ONE = 60 * 1024 * 1024;
const AUTO_EVERY = 10 * 60_000;
const newId = () => `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 6)}`;
export const formatDate = (t: number) => new Intl.DateTimeFormat(locale, { dateStyle: 'medium', timeStyle: 'short' }).format(t);
export const formatSize = (n: number) => (n < 1024 * 1024 ? $L('{0} Ko', Math.max(1, Math.round(n / 1024))) : $L('{0} Mo', dec((n / 1024 / 1024).toFixed(1))));
/** Seuls les accès aux fichiers du navigateur se gardent d'une session à l'autre. */
const lasting = (hd: unknown) => (typeof FileSystemFileHandle !== 'undefined' && hd instanceof FileSystemFileHandle ? hd : undefined);
/** Empreinte rapide (FNV-1a), pour ne pas garder deux fois la même version. */
function fingerprint(b: Uint8Array): string {
  let x = 0x811c9dc5;
  for (let i = 0; i < b.length; i++) x = Math.imul(x ^ b[i], 0x01000193);
  return `${b.length}-${(x >>> 0).toString(36)}`;
}

export function createFileKit(o: FileKitOptions) {
  const K = { recents: `${o.app}.recents`, lib: `${o.app}.library`, vers: `${o.app}.versions`, off: `${o.app}.versions.off` };
  const libKey = (id: string) => `${o.app}.lib.${id}`, verKey = (id: string) => `${o.app}.ver.${id}`;
  // Une seule écriture à la fois : les listes sont relues puis réécrites.
  let queue: Promise<unknown> = Promise.resolve();
  const serial = <T>(fn: () => Promise<T>): Promise<T> => { const r = queue.then(fn, fn); queue = r.catch(() => undefined); return r; };
  const get = async <T>(k: string): Promise<T[]> => (await store.get<T[]>(k)) ?? [];

  // ---------- Documents gardés dans l'application (iPad, iPhone, Android) ----------
  async function dropLibrary(id: string): Promise<void> {
    await store.remove(libKey(id));
    await store.set(K.lib, (await get<LibEntry>(K.lib)).filter((e) => e.id !== id));
  }
  /** Ajoute ou met à jour un document. Renvoie son identifiant. */
  const putLibrary = (id: string | undefined, name: string, format: string, blob: Blob): Promise<string> => serial(async () => {
    const key = id ?? newId();
    await store.set(libKey(key), await blob.arrayBuffer());
    const next = [{ id: key, name, format, date: Date.now(), size: blob.size }, ...(await get<LibEntry>(K.lib)).filter((e) => e.id !== key).sort((a, b) => b.date - a.date)];
    // Au-delà de la limite, les plus anciens non épinglés sont retirés.
    const recents = await get<Recent>(K.recents), pinned = new Set(recents.filter((r) => r.pinned).map((r) => r.libId));
    for (let i = next.length - 1; i > 0 && next.length > MAX_RECENT; i--) {
      if (pinned.has(next[i].id)) continue;
      const [old] = next.splice(i, 1);
      await store.remove(libKey(old.id));
      await dropRecents(recents.filter((r) => r.libId === old.id).map((r) => r.rid));
    }
    await store.set(K.lib, next);
    return key;
  });

  // ---------- Récents ----------
  async function listRecents(): Promise<Recent[]> {
    const list = await get<Recent>(K.recents), known = new Set(list.map((r) => r.libId));
    for (const e of await get<LibEntry>(K.lib)) if (!known.has(e.id)) list.push({ rid: `lib-${e.id}`, name: e.name, date: e.date, libId: e.id, size: e.size });
    return list.sort((a, b) => b.date - a.date);
  }
  async function dropRecents(rids: string[]): Promise<void> {
    if (!rids.length) return;
    const gone = new Set(rids), vers = await get<Version>(K.vers);
    for (const v of vers) if (gone.has(v.rid)) await store.remove(verKey(v.id));
    await store.set(K.vers, vers.filter((v) => !gone.has(v.rid)));
    await store.set(K.recents, (await get<Recent>(K.recents)).filter((r) => !gone.has(r.rid)));
  }
  /** Note l'ouverture ou l'enregistrement d'un document, et en garde une version. Renvoie son suivi. */
  const note = (f: { name: string; handle?: unknown; libId?: string; rid?: string }, data: Blob | ArrayBuffer, why: Version['why']): Promise<string | undefined> => serial(async () => {
    try {
      const bytes = new Uint8Array(data instanceof Blob ? await data.arrayBuffer() : data), list = await listRecents(), handle = lasting(f.handle) as FileSystemFileHandle | undefined;
      let e: Recent | undefined;
      if (handle) for (const r of list) if (r.handle && await (r.handle as FileSystemFileHandle).isSameEntry(handle).catch(() => false)) { e = r; break; }
      e ??= list.find((r) => (f.libId ? r.libId === f.libId : !!f.rid && r.rid === f.rid && (!handle || !r.handle)));
      // Sans accès durable au fichier (Firefox, sélecteur de l'iPad), le nom sert de repère.
      if (!e && !handle && !f.libId && !f.rid) e = list.find((r) => !r.handle && !r.libId && r.name === f.name);
      if (!e) { e = { rid: newId(), name: f.name, date: 0, size: 0 }; list.push(e); }
      Object.assign(e, { name: f.name, date: Date.now(), size: bytes.length, handle: handle ?? e.handle, libId: f.libId ?? e.libId });
      list.sort((a, b) => b.date - a.date);
      const extra = list.filter((r) => !r.pinned && !r.libId).slice(MAX_RECENT);
      await store.set(K.recents, list);
      await dropRecents(extra.map((r) => r.rid));
      await keep(e, bytes, why);
      return e.rid;
    } catch (err) { console.error(err); return f.rid; }
  });

  // ---------- Versions précédentes ----------
  async function keep(e: { rid: string; name: string }, bytes: Uint8Array, why: Version['why']): Promise<void> {
    if (bytes.length > MAX_ONE || await store.get(K.off)) return;
    const vers = (await get<Version>(K.vers)).sort((a, b) => b.date - a.date), hash = fingerprint(bytes);
    if (vers.find((v) => v.rid === e.rid)?.hash === hash) return;
    const v: Version = { id: newId(), rid: e.rid, name: e.name, date: Date.now(), size: bytes.length, hash, why };
    await store.set(verKey(v.id), bytes.slice().buffer);
    vers.unshift(v);
    const drop = new Set(vers.filter((x) => x.rid === e.rid).slice(MAX_PER_DOC).map((x) => x.id));
    let total = 0;
    for (const x of vers) if (!drop.has(x.id)) { total += x.size; if (total > MAX_TOTAL && x !== v) drop.add(x.id); }
    for (const id of drop) await store.remove(verKey(id));
    await store.set(K.vers, vers.filter((x) => !drop.has(x.id)));
  }
  const versionsOf = async (rid: string | undefined) => (rid ? (await get<Version>(K.vers)).filter((v) => v.rid === rid).sort((a, b) => b.date - a.date) : []);
  setInterval(async () => {
    const c = o.current();
    if (!c.rid || !c.dirty || document.hidden) return;
    try {
      const { format, blob } = await o.snapshot(), locked = await lock(blob, c.password);
      if (o.current().rid === c.rid) await serial(async () => keep({ rid: c.rid!, name: c.name.endsWith(`.${format}`) ? c.name : `${c.name}.${format}` }, new Uint8Array(await locked.arrayBuffer()), 'auto'));
    } catch (e) { console.error(e); }
  }, AUTO_EVERY);

  // ---------- Mots de passe ----------
  /** Demande le mot de passe si le fichier est protégé. Renvoie null si l'on renonce. */
  async function unlock(name: string, data: ArrayBuffer): Promise<{ data: ArrayBuffer; password?: string } | null> {
    if (!(await isProtected(data))) return { data };
    let wrong = false;
    for (;;) {
      const password = await askPassword(name, wrong);
      if (password === null) return null;
      try { return { data: await working(() => unprotect(data, password)), password }; }
      catch (e) {
        if (e instanceof WrongPassword) { wrong = true; continue; }
        console.error(e);
        openDialog($L('Impossible d’ouvrir le fichier'), h('p', {}, e instanceof UnknownProtection
          ? $L('« {0} » est protégé par une méthode que la suite ne sait pas lire (droits d’accès d’entreprise, certificat ou ancien chiffrement).', name)
          : $L('« {0} » n’a pas pu être lu. Il est peut-être endommagé.', name)));
        return null;
      }
    }
  }
  /** Chiffre le fichier si le document a un mot de passe. */
  async function lock(blob: Blob, password: string | undefined): Promise<Blob> {
    return password ? new Blob([await working(async () => protect(await blob.arrayBuffer(), password))], { type: blob.type }) : blob;
  }
  /** Après l'enregistrement d'un document protégé : ce que les autres logiciels sauront en faire. */
  function lockNotice(format: string, password: string | undefined): string {
    if (!password) return '';
    if (/^od/.test(format)) return $L('Protégé par mot de passe. LibreOffice l’ouvre ; Microsoft Office n’ouvre pas les fichiers .{0} protégés.', format);
    if (!/^(docx|xlsx|pptx)$/.test(format)) return $L('Attention : le format .{0} ne se protège pas, ce fichier s’ouvre sans mot de passe.', format);
    return '';
  }

  // ---------- Fichier › Ouvrir ----------
  async function reopen(r: Recent, close: () => void): Promise<void> {
    const copy = async (why: string) => {
      const v = (await versionsOf(r.rid))[0], data = v && await store.get<ArrayBuffer>(verKey(v.id));
      if (!data) { toast($L('Ce document n’est plus disponible.')); return; }
      close();
      await o.open(r.name, data, undefined, undefined, r.rid);
      if (why) toast(why, 6000);
    };
    if (r.libId) {
      const data = await store.get<ArrayBuffer>(libKey(r.libId));
      if (data) { close(); await o.open(r.name, data, undefined, r.libId, r.rid); return; }
    }
    const handle = r.handle as (FileSystemFileHandle & { requestPermission?(p: { mode: string }): Promise<string> }) | undefined;
    if (!handle) return copy('');
    try {
      if (handle.requestPermission && await handle.requestPermission({ mode: 'readwrite' }) !== 'granted') return;
      const file = await handle.getFile(), data = await file.arrayBuffer();
      close();
      await o.open(file.name, data, handle, undefined, r.rid);
    } catch (e) {
      console.error(e);
      await copy($L('Le fichier a été déplacé, renommé ou supprimé. Voici la dernière copie gardée sur cet appareil : enregistrez-la où vous voulez.'));
    }
  }
  function openPanel(close: () => void): HTMLElement {
    const list = h('div', { class: 'bs-list lib-list' });
    const row = (r: Recent, fill: () => Promise<void>) => h('div', { class: `lib-row ${r.pinned ? 'pinned' : ''}` },
      h('button', { class: 'lib-open', onclick: () => void reopen(r, close) }, icon(o.icon, 22), h('div', {}, r.name,
        h('small', {}, `${formatDate(r.date)} · ${formatSize(r.size)}${r.libId ? ` · ${$L('gardé sur cet appareil')}` : ''}`))),
      h('button', { class: 'lib-pin', 'aria-pressed': String(!!r.pinned), title: r.pinned ? $L('Détacher « {0} »', r.name) : $L('Épingler « {0} » en haut de la liste', r.name), 'aria-label': r.pinned ? $L('Détacher « {0} »', r.name) : $L('Épingler « {0} » en haut de la liste', r.name),
        onclick: async () => {
          await serial(async () => { const all = await listRecents(), x = all.find((y) => y.rid === r.rid); if (x) { x.pinned = !r.pinned; await store.set(K.recents, all); } });
          await fill();
        } }, icon(r.pinned ? PinOff : Pin, 18)),
      h('button', { class: 'lib-del', title: $L('Retirer « {0} » de la liste', r.name), 'aria-label': $L('Retirer « {0} » de la liste', r.name),
        onclick: () => openDialog($L('Retirer de la liste'), h('p', {}, r.libId
          ? $L('« {0} » sera effacé de l’application, avec ses versions précédentes. Les copies enregistrées dans Fichiers ne sont pas touchées.', r.name)
          : $L('« {0} » sera retiré de la liste, avec les versions précédentes gardées par l’application. Le fichier lui-même n’est pas supprimé.', r.name)), [
          { label: $L('Annuler') },
          { label: $L('Retirer'), primary: true, action: () => { void serial(async () => { if (r.libId) await dropLibrary(r.libId); await dropRecents([r.rid]); }).then(fill); } },
        ]) }, icon(Trash2, 18)));
    const fill = async () => {
      const all = await listRecents(), pinned = all.filter((r) => r.pinned), rest = all.filter((r) => !r.pinned);
      list.replaceChildren(
        ...(pinned.length ? [h('h3', { class: 'bs-h' }, $L('Épinglés')), ...pinned.map((r) => row(r, fill))] : []),
        h('h3', { class: 'bs-h' }, $L('Récents')),
        ...(rest.length ? rest.map((r) => row(r, fill)) : [h('p', { class: 'bs-empty' }, all.length ? $L('Tous vos documents récents sont épinglés.') : o.emptyHint)]));
    };
    void fill();
    return h('div', { class: 'bs-open' },
      h('div', { class: 'bs-list' }, h('button', { onclick: () => { close(); o.browse(); } }, icon(FolderOpen, 22), h('div', {}, $L('Parcourir…'), h('small', {}, o.browseHint)))),
      list);
  }

  // ---------- Fichier › Versions précédentes ----------
  const WHY = { open: () => $L('à l’ouverture'), save: () => $L('à l’enregistrement'), auto: () => $L('automatique') };
  function versionsPanel(close: () => void): HTMLElement {
    const list = h('div', { class: 'bs-list lib-list' }), c = o.current();
    const box = h('input', { type: 'checkbox' }) as HTMLInputElement;
    void store.get(K.off).then((off) => { box.checked = !off; });
    box.onchange = () => void store.set(K.off, !box.checked);
    const fill = async () => {
      const vers = await versionsOf(c.rid);
      list.replaceChildren(...(vers.length ? vers.map((v) => h('div', { class: 'lib-row' },
        h('button', { class: 'lib-open', onclick: async () => {
          const data = await store.get<ArrayBuffer>(verKey(v.id));
          if (!data) { toast($L('Cette version n’est plus disponible.')); return; }
          close();
          const dot = v.name.lastIndexOf('.'), when = new Intl.DateTimeFormat(locale, { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }).format(v.date).replace(/[/:]/g, '-').replace(',', '');
          await o.open(`${v.name.slice(0, dot)} (${when})${v.name.slice(dot)}`, data, undefined, undefined, '');
          toast($L('Version précédente ouverte dans un nouvel onglet. Le document actuel n’a pas changé.'), 5000);
        } }, icon(History, 22), h('div', {}, formatDate(v.date), h('small', {}, `${WHY[v.why]()} · ${formatSize(v.size)}`))),
        h('button', { class: 'lib-del', title: $L('Effacer cette version'), 'aria-label': $L('Effacer la version du {0}', formatDate(v.date)),
          onclick: () => void serial(async () => { await store.remove(verKey(v.id)); await store.set(K.vers, (await get<Version>(K.vers)).filter((x) => x.id !== v.id)); }).then(fill) }, icon(Trash2, 18))))
        : [h('p', { class: 'bs-empty' }, c.rid ? $L('Aucune version précédente gardée pour ce document.') : $L('Enregistrez d’abord ce document : ses versions apparaîtront ici.'))]));
    };
    void fill();
    return h('div', { class: 'bs-open' },
      h('p', { class: 'bs-empty' }, $L('Une version est gardée à chaque ouverture et enregistrement, puis toutes les 10 minutes de travail (15 au plus par document). Elles restent sur cet appareil.')),
      list,
      h('label', { class: 'ui-check' }, box, $L('Garder les versions précédentes de mes documents')),
      h('div', { class: 'bs-list' }, h('button', { onclick: () => openDialog($L('Effacer toutes les versions'), h('p', {}, $L('Les versions précédentes de tous les documents de cette application seront effacées de cet appareil. Vos fichiers ne sont pas touchés.')), [
        { label: $L('Annuler') },
        { label: $L('Tout effacer'), primary: true, action: () => { void serial(async () => { for (const v of await get<Version>(K.vers)) await store.remove(verKey(v.id)); await store.set(K.vers, []); }).then(fill); } },
      ]) }, icon(Trash2, 22), h('div', {}, $L('Effacer toutes les versions'), h('small', {}, $L('Pour un ordinateur partagé, par exemple'))))));
  }

  // ---------- Fichier › Protéger ----------
  function protectPanel(close: () => void): HTMLElement {
    const c = o.current(), on = !!c.password;
    const item = (label: string, desc: string, ic: IconNode, fn: () => void) => h('button', { onclick: () => { close(); fn(); } }, icon(ic, 22), h('div', {}, label, h('small', {}, desc)));
    return h('div', { class: 'bs-open' },
      h('p', { class: 'bs-empty' }, on ? $L('« {0} » demande un mot de passe à l’ouverture.', c.name) : $L('« {0} » s’ouvre sans mot de passe.', c.name)),
      h('div', { class: 'bs-list' },
        item(on ? $L('Changer le mot de passe') : $L('Demander un mot de passe à l’ouverture'), $L('Le contenu est chiffré : sans le mot de passe, personne ne peut le lire.'), on ? KeyRound : Lock, () => void choosePassword().then((p) => {
          if (!p) return;
          o.setPassword(p);
          toast($L('Le mot de passe sera appliqué au prochain enregistrement.'), 5000);
        })),
        ...(on ? [item($L('Retirer le mot de passe'), $L('Le prochain enregistrement s’ouvrira sans mot de passe.'), LockOpen, () => { o.setPassword(undefined); toast($L('Mot de passe retiré. Enregistrez pour l’appliquer.'), 5000); })] : [])));
  }
  const items: { open: BackstageItem; versions: BackstageItem; protect: BackstageItem } = {
    open: { label: $L('Ouvrir'), icon: FolderOpen, panel: openPanel },
    versions: { label: $L('Versions précédentes'), icon: History, panel: versionsPanel },
    protect: { label: $L('Protéger'), icon: Lock, panel: protectPanel },
  };

  // ---------- Brouillons ----------
  /** Un brouillon de document protégé est chiffré lui aussi. */
  const sealDraft = async <T extends object>(draft: T, name: string, password: string | undefined): Promise<T | { name: string; sealed: Sealed }> => (password ? { name, sealed: await seal(draft, password) } : draft);
  async function openDrafts<T extends object>(drafts: (T | { name: string; sealed: Sealed })[]): Promise<(T & { password?: string })[]> {
    const out: (T & { password?: string })[] = [];
    for (const d of drafts) {
      if (!('sealed' in d)) { out.push(d as T); continue; }
      for (let wrong = false; ;) {
        const password = await askPassword(d.name, wrong, $L('« {0} » est protégé et n’avait pas été enregistré. Donnez son mot de passe pour le récupérer ; sinon, ce brouillon sera abandonné.', d.name));
        if (password === null) break;
        try { out.push({ ...(await unseal<T>(d.sealed, password)), password }); break; } catch { wrong = true; }
      }
    }
    return out;
  }

  /** Versions gardées d'un document, de la plus récente à la plus ancienne (pour « Comparer »). */
  const history = async (rid: string | undefined) => (await versionsOf(rid)).map((v) => ({ name: v.name, label: `${formatDate(v.date)} (${WHY[v.why]()})`, load: () => store.get<ArrayBuffer>(verKey(v.id)) }));

  return { history, putLibrary, note, unlock, lock, lockNotice, items, sealDraft, openDrafts };
}
export type FileKit = ReturnType<typeof createFileKit>;

/** Laisse l'écran se mettre à jour avant un calcul d'une seconde ou deux. */
async function working<T>(fn: () => Promise<T>): Promise<T> {
  document.body.style.cursor = 'progress';
  await new Promise((r) => setTimeout(r, 30));
  try { return await fn(); } finally { document.body.style.cursor = ''; }
}

function passwordField(label: string): { el: HTMLElement; input: HTMLInputElement } {
  const input = h('input', { class: 'ui-input', type: 'password', autocomplete: 'off', autocapitalize: 'off', spellcheck: 'false' }) as HTMLInputElement;
  return { input, el: h('label', { class: 'ui-field' }, label, input) };
}
function showToggle(...inputs: HTMLInputElement[]): HTMLElement {
  const box = h('input', { type: 'checkbox' }) as HTMLInputElement;
  box.onchange = () => { for (const i of inputs) i.type = box.checked ? 'text' : 'password'; };
  return h('label', { class: 'ui-check' }, box, $L('Afficher le mot de passe'));
}
function askPassword(name: string, wrong: boolean, intro = $L('« {0} » est protégé.', name)): Promise<string | null> {
  return new Promise((resolve) => {
    let value: string | null = null;
    const { input, el } = passwordField($L('Mot de passe'));
    const ok = () => { if (!input.value) return false; value = input.value; return true; };
    input.addEventListener('keydown', (e) => { if (e.key === 'Enter' && ok()) { e.preventDefault(); close(); } });
    const close = openDialog($L('Mot de passe'), h('div', {}, h('p', {}, intro), wrong ? h('p', { class: 'ui-error', role: 'alert' }, $L('Mot de passe incorrect. Vérifiez les majuscules.')) : '', el, showToggle(input)), [
      { label: $L('Annuler') }, { label: $L('Ouvrir'), primary: true, action: ok },
    ], () => resolve(value));
  });
}
function choosePassword(): Promise<string | null> {
  return new Promise((resolve) => {
    let value: string | null = null;
    const a = passwordField($L('Mot de passe')), b = passwordField($L('Le même, pour vérifier')), error = h('p', { class: 'ui-error', role: 'alert' });
    const ok = () => {
      if (!a.input.value) { error.textContent = $L('Tapez un mot de passe.'); return false; }
      if (a.input.value !== b.input.value) { error.textContent = $L('Les deux mots de passe sont différents.'); return false; }
      value = a.input.value;
      return true;
    };
    for (const i of [a.input, b.input]) i.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); if (ok()) close(); } });
    const close = openDialog($L('Protéger par mot de passe'), h('div', {},
      h('p', {}, $L('Notez ce mot de passe en lieu sûr : s’il est perdu, personne ne pourra rouvrir le document, pas même nous.')), a.el, b.el, showToggle(a.input, b.input), error), [
      { label: $L('Annuler') }, { label: $L('Protéger'), primary: true, action: ok },
    ], () => resolve(value));
  });
}
