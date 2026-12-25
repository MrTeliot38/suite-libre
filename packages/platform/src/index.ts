// Accès aux fichiers et au stockage local, indépendant de la plateforme.
// Navigateur et PWA ; application Tauri sur ordinateur (mêmes API web) et sur Android (fenêtres du système).
// SPDX-License-Identifier: MPL-2.0

export interface FileType { description: string; mime: string; extensions: string[] }
export interface OpenedFile { name: string; data: ArrayBuffer; handle?: unknown }
export interface SavedFile { name: string; handle?: unknown }

type Picker = Window & {
  showOpenFilePicker?: (o: unknown) => Promise<FileSystemFileHandle[]>;
  showSaveFilePicker?: (o: unknown) => Promise<FileSystemFileHandle>;
};
const w = window as Picker;
const toPickerTypes = (types: FileType[]) =>
  types.map((t) => ({ description: t.description, accept: { [t.mime]: t.extensions } }));

/** Ouvre un fichier local. Renvoie `null` si l'utilisateur annule. */
export async function openFile(types: FileType[]): Promise<OpenedFile | null> {
  if (w.showOpenFilePicker) {
    try {
      const [handle] = await w.showOpenFilePicker({ types: toPickerTypes(types), multiple: false });
      const file = await handle.getFile();
      return { name: file.name, data: await file.arrayBuffer(), handle };
    } catch (e) {
      if ((e as DOMException).name === 'AbortError') return null;
    }
  }
  // Repli universel (iOS, Android, Firefox) : sélecteur de fichiers classique.
  // Safari (iPad, iPhone) n'ouvre le sélecteur que si le champ est dans la page, et grise les fichiers
  // dont il ne connaît pas l'extension : on donne donc aussi les types MIME.
  return new Promise((resolve) => {
    const input = document.createElement('input');
    input.type = 'file';
    const exts = types.flatMap((t) => t.extensions);
    const mimes = exts.map((e) => MIME_OF[e]).filter(Boolean);
    input.accept = [...exts, ...mimes].join(',');
    input.style.cssText = 'position:fixed;left:-1000px;top:0;width:1px;height:1px;opacity:0';
    document.body.append(input);
    let done = false;
    const finish = (r: OpenedFile | null) => { if (done) return; done = true; input.remove(); resolve(r); };
    input.onchange = async () => {
      const file = input.files?.[0];
      if (!file) return finish(null);
      try { finish({ name: file.name, data: await file.arrayBuffer() }); } catch { finish(null); }
    };
    input.oncancel = () => finish(null);
    input.click();
  });
}

const MIME_OF: Record<string, string> = {
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.odt': 'application/vnd.oasis.opendocument.text',
  '.rtf': 'application/rtf',
  '.txt': 'text/plain',
  '.html': 'text/html',
  '.htm': 'text/html',
};

/** iPad et iPhone (l'iPad se présente comme un Mac dans Safari : on le reconnaît à son écran tactile). */
export const isIOS = () => /iPad|iPhone|iPod/.test(navigator.userAgent) || (/Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints > 1);
export const isAndroid = () => /Android/.test(navigator.userAgent);
/** Application Tauri sur Android ou iOS : la vue web n'a ni « Enregistrer sous » ni partage de fichiers. */
const nativeMobile = () => '__TAURI_INTERNALS__' in window && (isAndroid() || isIOS());

/** Application Tauri mobile : fenêtre « Enregistrer sous » du système, puis écriture du fichier choisi. */
async function saveNative(name: string, blob: Blob, type: FileType): Promise<SavedFile | null> {
  const { save } = await import('@tauri-apps/plugin-dialog');
  const path = await save({ defaultPath: name, filters: [{ name: type.description, extensions: type.extensions.map((e) => e.replace(/^\./, '')) }] });
  if (!path) return null;
  const { writeFile } = await import('@tauri-apps/plugin-fs');
  await writeFile(path, new Uint8Array(await blob.arrayBuffer()));
  return { name };
}

/** Ouvre une adresse dans le navigateur de l'appareil, à la demande de l'utilisateur. L'application, elle, n'accède à aucun réseau. */
export function openExternal(url: string): void {
  if (!/^(https?|mailto|tel):/i.test(url)) return;
  const w = window as unknown as Record<string, { openUrl?(u: string): void } | undefined>;
  const bridge = w.TexteAndroid ?? w.TableurAndroid ?? w.DiapoAndroid;
  if (bridge?.openUrl) { bridge.openUrl(url); return; }
  if ('__TAURI_INTERNALS__' in window) {
    void (window as unknown as { __TAURI_INTERNALS__: { invoke(cmd: string, args: object): Promise<unknown> } }).__TAURI_INTERNALS__.invoke('open_link', { url }).catch((e) => console.error(e));
    return;
  }
  window.open(url, '_blank', 'noopener,noreferrer');
}

/** Application installée sur l'écran d'accueil (ou fenêtre d'application sur ordinateur). */
export const isStandalone = () => matchMedia('(display-mode: standalone)').matches || (navigator as { standalone?: boolean }).standalone === true;

/**
 * Safari n'autorise la feuille de partage que juste après un geste de l'utilisateur. Si la création du fichier
 * a pris trop de temps, l'application affiche un bouton qui relance le partage (voir `setGestureFallback`).
 */
let gestureFallback: ((name: string, run: () => Promise<void>) => Promise<boolean>) | undefined;
export function setGestureFallback(fn: typeof gestureFallback): void { gestureFallback = fn; }

/** iOS : « Enregistrer dans Fichiers » via la feuille de partage. Renvoie null si annulé, undefined si impossible. */
async function shareToFiles(name: string, blob: Blob, type: FileType): Promise<SavedFile | null | undefined> {
  const file = new File([blob], name, { type: type.mime || blob.type });
  const nav = navigator as Navigator & { canShare?: (d: ShareData) => boolean };
  if (!nav.share || !nav.canShare?.({ files: [file] })) return undefined;
  const run = () => nav.share({ files: [file] });
  try {
    await run();
    return { name };
  } catch (e) {
    const n = (e as DOMException).name;
    if (n === 'AbortError') return null;
    if (n === 'NotAllowedError' && gestureFallback) return (await gestureFallback(name, run)) ? { name } : null;
    return undefined;
  }
}

/**
 * Enregistre un fichier. Avec un `handle` existant, écrase le fichier sans demander (Enregistrer).
 * Sans sélecteur natif, le fichier est téléchargé (dossier Téléchargements ou app Fichiers sur iOS).
 */
export async function saveFile(name: string, blob: Blob, type: FileType, handle?: unknown): Promise<SavedFile | null> {
  if (isNativeHandle(handle)) {
    try {
      await invoke()!('opened_write', new Uint8Array(await blob.arrayBuffer()), { headers: { id: String(handle.nativeId) } });
      return { name: handle.name, handle };
    } catch (e) { console.error(e); handle = undefined; /* fichier protégé ou retiré : on demande où enregistrer */ }
  }
  try {
    let h = handle as FileSystemFileHandle | undefined;
    if (!h && w.showSaveFilePicker) h = await w.showSaveFilePicker({ suggestedName: name, types: toPickerTypes([type]) });
    if (h) {
      const writable = await (h as FileSystemFileHandle & { createWritable(): Promise<FileSystemWritableFileStream> }).createWritable();
      await writable.write(blob);
      await writable.close();
      return { name: h.name, handle: h };
    }
  } catch (e) {
    if ((e as DOMException).name === 'AbortError') return null;
  }
  if (nativeMobile()) return saveNative(name, blob, type).catch((e) => { console.error(e); return null; });
  if (isIOS()) {
    const r = await shareToFiles(name, blob, type);
    if (r !== undefined) return r;
  }
  const url = URL.createObjectURL(blob);
  const a = Object.assign(document.createElement('a'), { href: url, download: name });
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10_000);
  return { name };
}

// ---------- Application Windows : fichiers ouverts par un double-clic ----------
type Invoke = <T>(cmd: string, args?: unknown, options?: { headers: Record<string, string> }) => Promise<T>;
const invoke = () => (window as unknown as { __TAURI_INTERNALS__?: { invoke: Invoke } }).__TAURI_INTERNALS__?.invoke;
interface NativeHandle { nativeId: number; name: string }
const isNativeHandle = (h: unknown): h is NativeHandle => typeof (h as NativeHandle | undefined)?.nativeId === 'number';

/** Reçoit les fichiers donnés par le système (au démarrage puis à chaque double-clic). Sans effet ailleurs que dans l'application de bureau. */
export async function receiveSystemFiles(open: (f: OpenedFile) => Promise<void>, failed: (name: string) => void): Promise<void> {
  const call = invoke();
  if (!call || isAndroid() || isIOS()) return;
  let queue = Promise.resolve();
  const take = async () => {
    for (const [nativeId, name] of await call<[number, string][]>('opened_take')) {
      try { await open({ name, data: await call<ArrayBuffer>('opened_read', { id: nativeId }), handle: { nativeId, name } satisfies NativeHandle }); }
      catch (e) { console.error(e); failed(name); }
    }
  };
  Object.assign(window as object, { __suiteIncoming: () => { queue = queue.then(take, take); } });
  queue = take();
  await queue;
}

export const canSaveInPlace = () => !!w.showSaveFilePicker;

/** Demande au navigateur de ne jamais effacer les données de l'application (documents de l'appareil, brouillons). */
export function persistStorage(): void {
  void navigator.storage?.persist?.().catch(() => undefined);
}

// ---------- Stockage local (IndexedDB), pour les brouillons, signatures et préférences ----------
let dbPromise: Promise<IDBDatabase> | undefined;
function db(): Promise<IDBDatabase> {
  return (dbPromise ??= new Promise((resolve, reject) => {
    const req = indexedDB.open('suite-libre', 1);
    req.onupgradeneeded = () => req.result.createObjectStore('kv');
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  }));
}
async function tx<T>(mode: IDBTransactionMode, fn: (s: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  const d = await db();
  return new Promise((resolve, reject) => {
    const r = fn(d.transaction('kv', mode).objectStore('kv'));
    r.onsuccess = () => resolve(r.result);
    r.onerror = () => reject(r.error);
  });
}
export const store = {
  get: <T>(key: string) => tx<T | undefined>('readonly', (s) => s.get(key)),
  set: (key: string, value: unknown) => tx('readwrite', (s) => s.put(value, key)).then(() => undefined),
  remove: (key: string) => tx('readwrite', (s) => s.delete(key)).then(() => undefined),
};

/** Lit un fichier binaire en URL de données (images). */
export function toDataUrl(data: ArrayBuffer, mime: string): Promise<string> {
  return new Promise((resolve) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result as string);
    r.readAsDataURL(new Blob([data], { type: mime }));
  });
}
