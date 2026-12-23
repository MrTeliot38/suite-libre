// Enregistrement de la voix : microphone, commentaire diapositive par diapositive pendant le diaporama,
// et enregistrement simple d'un son. Tout reste sur l'appareil.
// SPDX-License-Identifier: MPL-2.0
import { $L, $LX } from '@suite/ui/i18n';
import { announce, h, icon } from '@suite/ui';
import * as I from 'lucide';
import type { El, MediaEl } from './model';
import { timeText } from './av';

export interface Clip { blob: Blob; mime: string; /** Durée en secondes. */ dur: number }
/** Voix d'une diapositive ; `advance` : temps entre la dernière animation et le passage à la suivante (ms). */
export interface Take extends Clip { advance: number }

export const NARRATION = 'Narration';
export const isNarration = (e: El): e is MediaEl => e.type === 'media' && e.kind === 'audio' && !!e.auto && !!e.hideIcon && (e.name ?? '').startsWith(NARRATION);

// Le format AAC est lu partout, PowerPoint compris. Sinon (Firefox), le son est converti en WAV.
const AAC = 'audio/mp4;codecs=mp4a.40.2';

/** Son décodé, mono, 24 kHz, 16 bits : un format que tous les logiciels savent lire. */
async function toWav(blob: Blob): Promise<Blob> {
  const rate = 24000;
  const src = await new OfflineAudioContext(1, 1, rate).decodeAudioData(await blob.arrayBuffer());
  const ctx = new OfflineAudioContext(1, Math.max(1, Math.ceil(src.duration * rate)), rate);
  const node = ctx.createBufferSource();
  node.buffer = src;
  node.connect(ctx.destination);
  node.start();
  const pcm = (await ctx.startRendering()).getChannelData(0);
  const v = new DataView(new ArrayBuffer(44 + pcm.length * 2));
  const str = (o: number, s: string) => { for (let i = 0; i < s.length; i++) v.setUint8(o + i, s.charCodeAt(i)); };
  str(0, 'RIFF'); v.setUint32(4, 36 + pcm.length * 2, true); str(8, 'WAVEfmt ');
  v.setUint32(16, 16, true); v.setUint16(20, 1, true); v.setUint16(22, 1, true);
  v.setUint32(24, rate, true); v.setUint32(28, rate * 2, true); v.setUint16(32, 2, true); v.setUint16(34, 16, true);
  str(36, 'data'); v.setUint32(40, pcm.length * 2, true);
  for (let i = 0; i < pcm.length; i++) v.setInt16(44 + i * 2, Math.max(-1, Math.min(1, pcm[i])) * 32767, true);
  return new Blob([v.buffer], { type: 'audio/wav' });
}

/** Message clair quand le microphone n'est pas disponible. */
export function micError(err: unknown): string {
  const n = (err as Error)?.name;
  if (n === 'NotAllowedError' || n === 'SecurityError') return $L('L’accès au microphone est refusé. Autorisez-le pour Diapo dans les réglages de l’appareil ou du navigateur, puis réessayez.');
  if (n === 'NotFoundError' || n === 'OverconstrainedError') return $L('Aucun microphone n’a été trouvé. Branchez-en un, puis réessayez.');
  if (n === 'NotReadableError' || n === 'AbortError') return $L('Le microphone est déjà utilisé par une autre application. Fermez-la, puis réessayez.');
  return $L('L’enregistrement du son n’est pas possible sur cet appareil.');
}

export class Mic {
  private rec: MediaRecorder | null = null;
  private chunks: Blob[] = [];
  private kept = 0;
  private since = 0;
  private ctx: AudioContext | null = null;
  private meter: AnalyserNode | null = null;
  private buf = new Uint8Array(512);
  /** Appelé si le microphone est débranché ou coupé par le système. */
  onlost?: () => void;

  private constructor(private stream: MediaStream) {
    stream.getAudioTracks()[0]?.addEventListener('ended', () => this.onlost?.());
    try {
      this.ctx = new AudioContext();
      this.meter = this.ctx.createAnalyser();
      this.meter.fftSize = 512;
      this.ctx.createMediaStreamSource(stream).connect(this.meter);
      void this.ctx.resume();
    } catch { /* sans indicateur de niveau */ }
  }
  static async open(): Promise<Mic> {
    if (!navigator.mediaDevices?.getUserMedia || typeof MediaRecorder === 'undefined') throw new Error('non pris en charge');
    return new Mic(await navigator.mediaDevices.getUserMedia({ audio: { channelCount: 1, echoCancellation: true, noiseSuppression: true, autoGainControl: true } }));
  }
  get active(): boolean { return this.rec?.state === 'recording'; }
  /** Temps enregistré, pauses déduites (ms). */
  get elapsed(): number { return this.kept + (this.active ? performance.now() - this.since : 0); }

  start(): void {
    const aac = MediaRecorder.isTypeSupported(AAC);
    const rec = new MediaRecorder(this.stream, { ...(aac ? { mimeType: AAC } : {}), audioBitsPerSecond: 96000 });
    const chunks: Blob[] = [];
    rec.addEventListener('dataavailable', (e) => { if (e.data.size) chunks.push(e.data); });
    rec.start();
    this.rec = rec;
    this.chunks = chunks;
    this.kept = 0;
    this.since = performance.now();
  }
  pause(): void { if (this.active) { this.kept = this.elapsed; this.rec!.pause(); } }
  resume(): void { if (this.rec?.state === 'paused') { this.rec.resume(); this.since = performance.now(); } }

  /** Termine l'enregistrement en cours. Un nouveau peut démarrer aussitôt, sans attendre le résultat. */
  stop(): Promise<Clip | null> {
    const rec = this.rec, chunks = this.chunks, dur = this.elapsed / 1000;
    this.rec = null;
    this.kept = 0;
    if (!rec) return Promise.resolve(null);
    const ended = rec.state === 'inactive' ? Promise.resolve() : new Promise<void>((r) => rec.addEventListener('stop', () => r(), { once: true }));
    if (rec.state !== 'inactive') rec.stop();
    return ended.then(async () => {
      if (!chunks.length) return null;
      const type = rec.mimeType || chunks[0].type;
      const blob = new Blob(chunks, { type });
      if (/^audio\/mp4/.test(type) && !/opus/.test(type)) return { blob: new Blob([blob], { type: 'audio/mp4' }), mime: 'audio/mp4', dur };
      return { blob: await toWav(blob), mime: 'audio/wav', dur };
    });
  }
  /** Niveau du son, de 0 à 1. */
  level(): number {
    if (!this.meter) return 0;
    this.meter.getByteTimeDomainData(this.buf);
    let m = 0;
    for (const v of this.buf) m = Math.max(m, Math.abs(v - 128));
    return Math.min(1, m / 90);
  }
  close(): void {
    this.onlost = undefined;
    if (this.rec && this.rec.state !== 'inactive') this.rec.stop();
    this.rec = null;
    for (const t of this.stream.getTracks()) t.stop();
    void this.ctx?.close().catch(() => {});
    this.ctx = null;
  }
}

/** Commentaire enregistré pendant le diaporama : un son par diapositive. */
export class Narrator {
  readonly takes = new Map<string, Take>();
  private saving: Promise<void>[] = [];
  private slide = '';
  private lastStep = 0;
  private state: 'idle' | 'count' | 'on' | 'pause' = 'idle';
  private countTimer = 0;
  private frame = 0;
  private main = h('button', { class: 'rec-main', type: 'button', onclick: () => this.toggle() });
  private time = h('span', { class: 'rec-time' });
  private note = h('span', { class: 'rec-note' });
  private meter = h('i', {});
  private big = h('div', { class: 'rec-count', hidden: true });
  readonly bar: HTMLElement;

  constructor(private mic: Mic, onStop: () => void) {
    const stop = (e: Event) => e.stopPropagation();
    this.bar = h('div', { class: 'rec-bar', role: 'toolbar', 'aria-label': $L('Enregistrement de la voix'), onpointerup: stop, onclick: stop,
      // Le clic ne prend pas le focus : la barre d'espace continue de passer à la diapositive suivante.
      onpointerdown: (e: Event) => { e.stopPropagation(); e.preventDefault(); }, onmousedown: (e: Event) => e.preventDefault() },
      this.main, h('span', { class: 'rec-meter', 'aria-hidden': 'true' }, this.meter), this.time, this.note,
      h('button', { class: 'rec-end', type: 'button', title: $L('Terminer l’enregistrement (Échap)'), onclick: onStop }, $L('Terminer')));
    mic.onlost = () => { this.cut(); this.set('idle'); this.note.textContent = $L('Le microphone n’est plus disponible.'); announce($L('Le microphone n’est plus disponible.')); };
    this.set('idle');
    const tick = () => {
      this.meter.style.width = `${Math.round(mic.level() * 100)}%`;
      this.time.textContent = timeText(this.state === 'on' || this.state === 'pause' ? mic.elapsed / 1000 : this.takes.get(this.slide)?.dur ?? 0);
      this.frame = requestAnimationFrame(tick);
    };
    tick();
  }
  mount(view: HTMLElement): void { view.append(this.bar, this.big); }

  private set(s: Narrator['state']): void {
    this.state = s;
    this.bar.dataset.state = s;
    const label = s === 'on' ? 'Pause' : s === 'pause' ? $L('Reprendre') : s === 'count' ? $L('Annuler') : $LX('Enregistrer', 'Record');
    this.main.replaceChildren(icon(s === 'on' ? I.Pause : s === 'count' ? I.X : I.Mic, 18), label);
    this.main.title = `${label} (R)`;
    this.big.hidden = s !== 'count';
    this.note.textContent = s === 'idle' && this.takes.has(this.slide) ? $L('Déjà enregistrée ; recommencer la remplace') : '';
    if (s !== 'count') clearInterval(this.countTimer);
  }
  /** Bouton principal et touche R. */
  toggle(): void {
    if (this.state === 'on') { this.mic.pause(); this.set('pause'); announce($L('Enregistrement en pause')); return; }
    if (this.state === 'pause') { this.mic.resume(); this.set('on'); announce($L('Enregistrement repris')); return; }
    if (this.state === 'count') { this.set('idle'); return; }
    if (!this.slide) return;
    let n = 3;
    this.set('count');
    this.big.textContent = String(n);
    announce($L('Enregistrement dans trois secondes'));
    this.countTimer = window.setInterval(() => {
      if (--n > 0) { this.big.textContent = String(n); return; }
      this.begin();
    }, 1000);
  }
  private begin(): void {
    try { this.mic.start(); } catch (err) { console.error(err); this.set('idle'); this.note.textContent = micError(err); return; }
    this.lastStep = 0;
    this.set('on');
  }
  /** Garde le son en cours pour la diapositive affichée (moins d'une seconde : ignoré). */
  private cut(): void {
    if (this.state !== 'on' && this.state !== 'pause') return;
    const id = this.slide, ms = this.mic.elapsed, last = this.lastStep;
    const p = this.mic.stop();
    if (ms < 1000) return;
    this.saving.push(p.then((c) => { if (c) this.takes.set(id, { ...c, advance: Math.round(ms - last) + 300 }); }).catch((err) => { console.error(err); }));
  }
  /** Une diapositive s'affiche. En avançant, l'enregistrement continue sur elle ; en revenant en arrière, il s'arrête. */
  enter(id: string, forward: boolean): void {
    if (id === this.slide) return;
    const go = this.state === 'on' && forward;
    this.cut();
    this.slide = id;
    if (go) this.begin(); else this.set('idle');
  }
  /** Une animation vient d'être lancée. */
  step(): void { this.lastStep = this.mic.elapsed; }
  /** Fin du diaporama. */
  leave(): void { this.cut(); this.slide = ''; this.set('idle'); }
  /** Libère le microphone et rend les sons, une fois tous écrits. */
  async finish(): Promise<Map<string, Take>> {
    this.leave();
    cancelAnimationFrame(this.frame);
    await Promise.all(this.saving);
    this.mic.close();
    return this.takes;
  }
}

/** Petit enregistreur dans une boîte de dialogue ; `clip` rend le dernier son enregistré. */
export function recorderBox(mic: Mic): { node: HTMLElement; clip: () => Promise<Clip | null>; close: () => void } {
  let last: Promise<Clip | null> = Promise.resolve(null), on = false, url = '';
  const player = h('audio', { controls: true, class: 'av-preview', hidden: true }) as HTMLAudioElement;
  const time = h('span', { class: 'rec-time' }, '0:00'), meter = h('i', {});
  const note = h('p', { class: 'dlg-hint', role: 'status' }, $L('Appuyez sur Enregistrer, puis parlez.'));
  const btn = h('button', { class: 'ui-button', type: 'button' });
  const draw = () => btn.replaceChildren(icon(on ? I.Square : I.Mic, 16), on ? $L(' Arrêter') : $L(' Enregistrer'));
  const halt = () => {
    if (!on) return;
    on = false;
    last = mic.stop();
    draw();
    void last.then((c) => {
      if (!c) return;
      if (url) URL.revokeObjectURL(url);
      player.src = url = URL.createObjectURL(c.blob);
      player.hidden = false;
      note.textContent = $L('Durée : {0}. Vous pouvez écouter, recommencer ou insérer.', timeText(c.dur));
    }).catch((err) => { note.textContent = micError(err); });
  };
  btn.addEventListener('click', () => {
    if (on) { halt(); return; }
    player.pause();
    player.hidden = true;
    try { mic.start(); on = true; note.textContent = $L('Enregistrement en cours…'); } catch (err) { note.textContent = micError(err); }
    draw();
  });
  mic.onlost = () => { halt(); note.textContent = $L('Le microphone n’est plus disponible.'); };
  draw();
  let frame = 0;
  const tick = () => { meter.style.width = `${Math.round(mic.level() * 100)}%`; if (on) time.textContent = timeText(mic.elapsed / 1000); frame = requestAnimationFrame(tick); };
  tick();
  return {
    node: h('div', {}, note, h('div', { class: 'rec-row' }, btn, h('span', { class: 'rec-meter', 'aria-hidden': 'true' }, meter), time), player),
    clip: () => { halt(); return last; },
    close: () => { cancelAnimationFrame(frame); player.pause(); if (url) URL.revokeObjectURL(url); mic.close(); },
  };
}
