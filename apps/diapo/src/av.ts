// Vidéos et sons : fichiers gardés hors de la présentation (l'historique d'annulation ne les recopie pas),
// choix d'un fichier, image d'aperçu, lecture pendant le diaporama.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { h, icon } from '@suite/ui';
import { store } from '@suite/platform';
import * as I from 'lucide';
import type { MediaEl, Presentation } from './model';

export interface AvFile { blob: Blob; mime: string; url: string }
const files = new Map<string, AvFile>();

const EXT: Record<string, string> = {
  'video/mp4': 'mp4', 'video/webm': 'webm', 'video/quicktime': 'mov', 'video/x-m4v': 'm4v', 'video/ogg': 'ogv', 'video/x-ms-wmv': 'wmv', 'video/x-msvideo': 'avi', 'video/mpeg': 'mpg',
  'audio/mpeg': 'mp3', 'audio/mp4': 'm4a', 'audio/wav': 'wav', 'audio/ogg': 'ogg', 'audio/webm': 'weba', 'audio/aac': 'aac', 'audio/flac': 'flac', 'audio/x-ms-wma': 'wma', 'audio/midi': 'mid', 'audio/aiff': 'aiff',
};
const MIME: Record<string, string> = { ...Object.fromEntries(Object.entries(EXT).map(([m, e]) => [e, m])), mpeg: 'video/mpeg', oga: 'audio/ogg', opus: 'audio/ogg', aif: 'audio/aiff', midi: 'audio/midi' };
export const avExt = (mime: string) => EXT[mime] ?? (mime.startsWith('audio') ? 'mp3' : 'mp4');
export function avMime(name: string, type = ''): string {
  const ext = name.toLowerCase().split('.').pop() ?? '';
  if (MIME[ext]) return MIME[ext];
  const t = type.split(';')[0].replace('audio/x-wav', 'audio/wav').replace('audio/x-m4a', 'audio/mp4').replace('audio/mp3', 'audio/mpeg');
  return t || 'video/mp4';
}
export const isAvFile = (f: File) => /^(video|audio)\//.test(avMime(f.name, f.type)) && (/^(video|audio)\//.test(f.type) || !!MIME[f.name.toLowerCase().split('.').pop() ?? '']);

let seq = 0;
export function putAv(blob: Blob, mime: string, id = `av${Date.now().toString(36)}${(seq++).toString(36)}`): string {
  const b = blob.type === mime ? blob : new Blob([blob], { type: mime });
  files.set(id, { blob: b, mime, url: URL.createObjectURL(b) });
  return id;
}
export const getAv = (id: string): AvFile | undefined => files.get(id);

const usedBy = (list: Presentation[]): Set<string> =>
  new Set(list.flatMap((p) => p.slides.flatMap((s) => s.elements.filter((e): e is MediaEl => e.type === 'media').map((e) => e.media))));

// ---------- Brouillons : les fichiers sont écrits une seule fois, à côté du brouillon ----------
const KEY = 'diapo.av';
export async function saveDraftAv(list: Presentation[]): Promise<void> {
  const used = usedBy(list);
  const known = (await store.get<string[]>(KEY)) ?? [];
  if (!used.size && !known.length) return;
  for (const id of used) {
    const f = files.get(id);
    if (f && !known.includes(id)) await store.set(`${KEY}.${id}`, { mime: f.mime, data: await f.blob.arrayBuffer() });
  }
  for (const id of known) if (!used.has(id)) await store.remove(`${KEY}.${id}`);
  await store.set(KEY, [...used]);
}
export async function loadDraftAv(list: Presentation[]): Promise<void> {
  for (const id of usedBy(list)) {
    if (files.has(id)) continue;
    const f = await store.get<{ mime: string; data: ArrayBuffer }>(`${KEY}.${id}`);
    if (f) putAv(new Blob([f.data], { type: f.mime }), f.mime, id);
  }
}

// ---------- Choix et préparation d'un fichier ----------
export function pickAv(kind: 'video' | 'audio'): Promise<File | null> {
  return new Promise((resolve) => {
    const accept = kind === 'video' ? 'video/mp4,video/webm,video/quicktime,.mp4,.m4v,.mov,.webm' : 'audio/mpeg,audio/mp4,audio/wav,audio/ogg,audio/aac,.mp3,.m4a,.wav,.ogg,.aac,.flac';
    const input = h('input', { type: 'file', accept, style: 'display:none' }) as HTMLInputElement;
    input.addEventListener('change', () => { resolve(input.files?.[0] ?? null); input.remove(); });
    input.addEventListener('cancel', () => { resolve(null); input.remove(); });
    document.body.append(input);
    input.click();
  });
}

const once = (el: HTMLElement, ok: string, ms: number) => new Promise<void>((res, rej) => {
  const t = setTimeout(() => rej(new Error($L('délai dépassé'))), ms);
  el.addEventListener(ok, () => { clearTimeout(t); res(); }, { once: true });
  el.addEventListener('error', () => { clearTimeout(t); rej(new Error($L('format illisible'))); }, { once: true });
});

/** Lit la durée et la taille ; pour une vidéo, capture une image d'aperçu. Échoue si l'appareil ne sait pas lire le fichier. */
export async function probeAv(url: string, kind: 'video' | 'audio', at?: number): Promise<{ dur: number; w: number; h: number; poster?: string }> {
  const m = document.createElement(kind);
  m.preload = 'auto';
  m.muted = true;
  if (kind === 'video') (m as HTMLVideoElement).playsInline = true;
  m.src = url;
  if (m.readyState < 1) await once(m, 'loadedmetadata', 15000);
  let dur = Number.isFinite(m.duration) ? m.duration : 0;
  if (!dur) {
    // Certains enregistrements (WebM) n'annoncent leur durée qu'après un saut à la fin.
    m.currentTime = 1e7;
    await once(m, 'timeupdate', 4000).catch(() => {});
    dur = Number.isFinite(m.duration) ? m.duration : 0;
  }
  if (kind === 'audio') return { dur, w: 0, h: 0 };
  const v = m as HTMLVideoElement;
  if (!v.videoWidth) throw new Error($L('format illisible'));
  v.currentTime = at ?? Math.min(1, dur / 10);
  await once(v, 'seeked', 8000).catch(() => {});
  if (v.readyState < 2) await once(v, 'loadeddata', 4000).catch(() => {});
  const k = Math.min(1, 1280 / Math.max(v.videoWidth, v.videoHeight));
  const cv = h('canvas', { width: String(Math.round(v.videoWidth * k)), height: String(Math.round(v.videoHeight * k)) }) as HTMLCanvasElement;
  cv.getContext('2d')!.drawImage(v, 0, 0, cv.width, cv.height);
  const r = { dur, w: v.videoWidth, h: v.videoHeight, poster: cv.toDataURL('image/jpeg', 0.85) };
  v.removeAttribute('src');
  v.load();
  return r;
}

/** Icône de haut-parleur (image d'un son, lisible aussi par PowerPoint et LibreOffice). */
export function audioIcon(): string {
  const cv = h('canvas', { width: '192', height: '192' }) as HTMLCanvasElement;
  const c = cv.getContext('2d')!;
  c.fillStyle = '#5b6470';
  c.beginPath(); c.arc(96, 96, 92, 0, 7); c.fill();
  c.fillStyle = '#fff';
  c.beginPath(); c.moveTo(48, 78); c.lineTo(70, 78); c.lineTo(100, 52); c.lineTo(100, 140); c.lineTo(70, 114); c.lineTo(48, 114); c.closePath(); c.fill();
  c.strokeStyle = '#fff'; c.lineWidth = 9; c.lineCap = 'round';
  for (const r of [22, 42]) { c.beginPath(); c.arc(104, 96, r, -0.8, 0.8); c.stroke(); }
  return cv.toDataURL('image/png');
}

export const timeText = (s: number) => `${Math.floor(s / 60)}:${String(Math.floor(s % 60)).padStart(2, '0')}`;

// ---------- Lecture pendant le diaporama ----------
export interface Player { el: MediaEl; node: HTMLMediaElement; toggle(): void; play(): void; dispose(): void }

/** Remplace l'image d'aperçu d'un objet affiché par un vrai lecteur, avec une petite barre de commandes. */
export function mountPlayer(host: HTMLElement, e: MediaEl): Player | null {
  const f = files.get(e.media);
  if (!f) return null;
  const m = document.createElement(e.kind);
  m.src = f.url;
  m.preload = 'auto';
  m.volume = Math.max(0, Math.min(1, e.volume ?? 1));
  const from = e.from ?? 0;
  const end = () => e.to ?? (Number.isFinite(m.duration) ? m.duration : e.dur ?? 0);
  if (from) m.currentTime = from;
  if (e.kind === 'video') {
    const v = m as HTMLVideoElement;
    v.playsInline = true;
    v.poster = e.poster;
    host.querySelector('img')?.replaceWith(v);
  } else host.append(m);
  host.classList.add('live');
  let gone = false;
  const play = () => {
    if (gone) return;
    if (m.currentTime >= end() - 0.05 || m.currentTime < from) m.currentTime = from;
    m.play().catch(() => host.classList.add('blocked'));
  };
  const toggle = () => (m.paused ? play() : m.pause());
  const stop = (ev: Event) => ev.stopPropagation();
  const seek = h('input', { type: 'range', min: '0', max: '1000', value: '0', 'aria-label': 'Position' }) as HTMLInputElement;
  const time = h('span', { class: 'av-time' });
  const btn = h('button', { class: 'av-btn', title: $L('Lire ou mettre en pause (Alt+P)'), 'aria-label': $L('Lire ou mettre en pause'), onclick: toggle });
  const mute = h('button', { class: 'av-btn', title: $L('Couper ou rétablir le son'), 'aria-label': $L('Couper ou rétablir le son'), onclick: () => { m.muted = !m.muted; draw(); } });
  const bar = h('div', { class: 'av-bar', onpointerdown: stop, onpointerup: stop, onclick: stop }, btn, seek, time, mute);
  function draw(): void {
    btn.replaceChildren(icon(m.paused ? I.Play : I.Pause, 18));
    mute.replaceChildren(icon(m.muted ? I.VolumeX : I.Volume2, 18));
    host.classList.toggle('playing', !m.paused);
  }
  const progress = () => {
    const len = Math.max(0.01, end() - from);
    if (document.activeElement !== seek) seek.value = String(Math.round(((m.currentTime - from) / len) * 1000));
    time.textContent = `${timeText(Math.max(0, m.currentTime - from))} / ${timeText(len)}`;
  };
  seek.addEventListener('input', () => { m.currentTime = from + (Number(seek.value) / 1000) * (end() - from); });
  seek.addEventListener('change', () => seek.blur());
  const finished = () => { if (e.loop) { m.currentTime = from; play(); } else m.pause(); };
  m.addEventListener('timeupdate', () => { progress(); if (e.to !== undefined && m.currentTime >= e.to && !m.paused) finished(); });
  m.addEventListener('ended', finished);
  m.addEventListener('loadedmetadata', () => { if (from) m.currentTime = from; progress(); });
  m.addEventListener('play', () => { host.classList.remove('blocked'); draw(); });
  m.addEventListener('pause', draw);
  m.addEventListener('error', () => { host.classList.add('unreadable'); if (!gone) bar.replaceChildren($L('Cet appareil ne sait pas lire ce format.')); });
  host.append(bar);
  draw();
  progress();
  return { el: e, node: m, toggle, play, dispose: () => { gone = true; m.pause(); m.removeAttribute('src'); m.load(); } };
}
