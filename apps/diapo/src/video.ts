// Export en vidéo : le diaporama est joué sur un canevas et enregistré en direct (images, transitions, animations, sons).
// Tout se passe sur l'appareil ; la durée de l'enregistrement est celle de la vidéo.
// SPDX-License-Identifier: MPL-2.0
import { h } from '@suite/ui';
import { toCanvas } from 'html-to-image';
import { getAv } from './av';
import { bounds, outer } from './groups';
import { SIZES, type El, type MediaEl, type Presentation, type Slide, type Transition } from './model';
import { fitTexts, renderSlide } from './render';
import { REST, animGroups, durOf, poseAt, starts, type CueKind } from './timeline';

export interface VideoOptions { height: 720 | 1080; /** Durée d'une diapositive sans minutage (ms). */ each: number }
type Layer = { image: HTMLCanvasElement; el?: El };
interface Shot { slide: Slide; layers: Layer[]; when: Map<string, number>; anims: number; dur: number; media: { el: MediaEl; node: HTMLMediaElement; at: number; started?: boolean }[]; trans?: Transition }

/** Formats que cet appareil sait enregistrer, du plus répandu au moins répandu. */
export function videoFormat(): { mime: string; ext: 'mp4' | 'webm' } | null {
  if (typeof MediaRecorder === 'undefined' || !HTMLCanvasElement.prototype.captureStream) return null;
  for (const mime of ['video/mp4;codecs=avc1.640028,mp4a.40.2', 'video/mp4;codecs=avc1.42E01F,mp4a.40.2', 'video/mp4', 'video/webm;codecs=vp9,opus', 'video/webm;codecs=vp8,opus', 'video/webm'])
    if (MediaRecorder.isTypeSupported(mime)) return { mime, ext: mime.startsWith('video/mp4') ? 'mp4' : 'webm' };
  return null;
}
const PAUSE = 1200;

/** Déroulé d'une diapositive : départ de chaque animation (un clic attendu devient une courte pause) et durée totale. */
export function schedule(s: Slide, each: number): { when: Map<string, number>; end: number; dur: number; media: { el: MediaEl; at: number }[] } {
  const lead = s.transition && s.transition.effect !== 'none' ? s.transition.dur ?? 700 : 0;
  const when = new Map<string, number>(), media: { el: MediaEl; at: number }[] = [];
  let t = lead, end = lead;
  animGroups(s).forEach((g, i) => {
    const click = (g.items[0].cue.trigger ?? 'click') === 'click';
    if (click || i) t = end + (click ? PAUSE : 0);
    const at = starts(g.items);
    g.items.forEach((it, k) => { when.set(`${it.e.id}|${it.kind}`, t + at[k]); end = Math.max(end, t + at[k] + durOf(it.cue)); });
  });
  // Sons et vidéos : les automatiques à l'arrivée (ou avec leur entrée), les autres l'un après l'autre à la fin.
  let last = end;
  const len = (e: MediaEl) => Math.max(0, ((e.to ?? e.dur ?? 0) - (e.from ?? 0)) * 1000);
  const all = s.elements.filter((e): e is MediaEl => e.type === 'media');
  for (const e of all.filter((x) => x.auto)) { const at = when.get(`${e.id}|anim`) ?? lead; media.push({ el: e, at }); if (!e.across && !e.loop) last = Math.max(last, at + len(e)); }
  for (const e of all.filter((x) => !x.auto)) { const at = last + 300; media.push({ el: e, at }); last = at + len(e); }
  const advance = s.transition?.advance;
  return { when, end, media, dur: Math.max(lead + (advance ?? each), end + (end > lead ? 1000 : 0), last > end ? last + 300 : 0) };
}

export async function recordVideo(pres: Presentation, opt: VideoOptions, screen: HTMLElement, progress: (done: number, label: 'prepare' | 'record') => void, signal: AbortSignal): Promise<{ blob: Blob; ext: string }> {
  const fmt = videoFormat();
  if (!fmt) throw new Error('unsupported');
  const { w, h: hh } = SIZES[pres.size], W = Math.round((w * opt.height) / hh / 2) * 2, H = opt.height, z = W / w;
  const list = pres.slides.map((s, i) => ({ s, n: i + 1 })).filter((x) => !x.s.hidden);
  const canvas = h('canvas', { width: String(W), height: String(H), class: 'video-view' }) as HTMLCanvasElement, g = canvas.getContext('2d', { alpha: false })!;
  screen.replaceChildren(canvas);
  const host = h('div', { style: `position:fixed;left:-20000px;top:0;width:${w}px;height:${hh}px;overflow:hidden` });
  document.body.append(host);
  const nodes: HTMLMediaElement[] = [];
  let audio: AudioContext | null = null, rec: MediaRecorder | null = null;
  const stop = () => { for (const n of nodes) { n.pause(); n.removeAttribute('src'); n.load(); } host.remove(); void audio?.close().catch(() => {}); };
  const check = () => { if (signal.aborted) throw new DOMException('annulé', 'AbortError'); };

  try {
    // ----- Préparation : chaque diapositive devient des calques, un par objet animé et un pour ce qui ne bouge pas -----
    const shot = async (slide: Slide, n: number): Promise<Shot> => {
      const v = renderSlide(slide, pres, { number: n });
      host.replaceChildren(v);
      await document.fonts?.ready;
      await Promise.all([...v.querySelectorAll('img')].map((im) => (im.complete ? null : im.decode().catch(() => null))));
      fitTexts(v);
      const parts: { nodes: HTMLElement[]; el?: El }[] = [{ nodes: [] }];
      for (const k of [...v.children] as HTMLElement[]) {
        const e = slide.elements.find((x) => x.id === k.dataset.id);
        if (e?.type === 'media' && e.hideIcon) { k.style.display = 'none'; continue; }
        if (e && (e.anim || e.exit || e.motion || (e.type === 'media' && e.kind === 'video'))) { parts.push({ nodes: [k], el: e }); continue; }
        if (parts.at(-1)!.el) parts.push({ nodes: [] });
        parts.at(-1)!.nodes.push(k);
      }
      const layers: Layer[] = [], kids = [...v.children] as HTMLElement[], shown = kids.map((k) => k.style.display);
      for (const [i, p] of parts.entries()) {
        if (i && !p.nodes.length) continue;
        kids.forEach((k, j) => { k.style.display = p.nodes.includes(k) ? shown[j] : 'none'; });
        layers.push({ image: await toCanvas(v, { pixelRatio: z, width: w, height: hh, ...(i ? { style: { background: 'transparent', boxShadow: 'none' } } : {}) }), el: p.el });
      }
      const plan = schedule(slide, opt.each);
      const media: Shot['media'] = [];
      for (const { el, at } of plan.media) {
        const f = getAv(el.media);
        if (!f) continue;
        const node = h(el.kind, { src: f.url, preload: 'auto', playsinline: true }) as HTMLMediaElement;
        node.loop = !!el.loop;
        nodes.push(node);
        await new Promise<void>((ok) => { node.addEventListener('loadeddata', () => ok(), { once: true }); node.addEventListener('error', () => ok(), { once: true }); setTimeout(ok, 4000); node.load(); });
        if (el.from) node.currentTime = el.from;
        media.push({ el, node, at });
      }
      return { slide, layers, when: plan.when, anims: plan.end, dur: plan.dur, media, trans: slide.transition?.effect !== 'none' ? slide.transition : undefined };
    };
    const shots: Shot[] = [];
    for (const [i, x] of list.entries()) { check(); progress(i / list.length, 'prepare'); shots.push(await shot(x.s, x.n)); }
    check();

    // ----- Dessin d'un instant -----
    const paint = (c: CanvasRenderingContext2D, s: Shot, now: number) => {
      for (const l of s.layers) {
        const e = l.el;
        if (!e) { c.drawImage(l.image, 0, 0, W, H); continue; }
        const p = e.anim || e.exit || e.motion ? poseAt(e, now, pres.size, (k: CueKind) => s.when.get(`${e.id}|${k}`)) : REST;
        if (p.hidden) continue;
        const mate = outer(e) ? s.slide.elements.filter((k) => outer(k) === outer(e)) : [e], b = bounds(mate), cx = (b.x + b.w / 2) * z, cy = (b.y + b.h / 2) * z;
        c.save();
        c.globalAlpha = Math.max(0, Math.min(1, p.alpha));
        c.translate(p.dx * z + cx, p.dy * z + cy);
        c.scale(p.scale, p.scale);
        c.translate(-cx, -cy);
        const own = bounds([e]);
        if (p.reveal < 1) { c.beginPath(); c.rect((own.x - 10) * z, (own.y + own.h * (1 - p.reveal)) * z, (own.w + 20) * z, own.h * p.reveal * z + 10); c.clip(); }
        const m = s.media.find((k) => k.el.id === e.id);
        if (m && m.started && m.node instanceof HTMLVideoElement && m.node.readyState >= 2) {
          c.translate((e.x + e.w / 2) * z, (e.y + e.h / 2) * z);
          c.rotate(((e.rot ?? 0) * Math.PI) / 180);
          c.drawImage(m.node, (-e.w / 2) * z, (-e.h / 2) * z, e.w * z, e.h * z);
        } else c.drawImage(l.image, 0, 0, W, H);
        c.restore();
      }
    };
    const buf = () => { const k = document.createElement('canvas'); k.width = W; k.height = H; return k; };
    const A = buf(), B = buf(), ca = A.getContext('2d')!, cb = B.getContext('2d')!;
    /** Transition entre la fin de la précédente (A) et le début de la suivante (B). */
    const blend = (effect: Transition['effect'], t: number) => {
      const k = t < 0.5 ? 2 * t * t : 1 - (-2 * t + 2) ** 2 / 2;
      const clip = (x: number, ww: number) => { g.save(); g.beginPath(); g.rect(x, 0, ww, H); g.clip(); g.drawImage(B, 0, 0); g.restore(); };
      if (effect === 'push') { g.drawImage(A, -W * k, 0); g.drawImage(B, W * (1 - k), 0); return; }
      g.drawImage(A, 0, 0);
      if (effect === 'cover') g.drawImage(B, W * (1 - k), 0);
      else if (effect === 'wipe') clip(0, W * k);
      else if (effect === 'split') clip((W / 2) * (1 - k), W * k);
      else {
        g.save();
        g.globalAlpha = k;
        const s = effect === 'zoom' ? 0.3 + 0.7 * k : 1;
        g.translate((W / 2) * (1 - s), (H / 2) * (1 - s));
        g.scale(s, s);
        g.drawImage(B, 0, 0);
        g.restore();
      }
    };

    // ----- Enregistrement -----
    const stream = canvas.captureStream(30);
    if (nodes.length) {
      audio = new AudioContext();
      await audio.resume();
      const out = audio.createMediaStreamDestination();
      for (const s of shots) for (const m of s.media) {
        const vol = audio.createGain();
        vol.gain.value = m.el.volume ?? 1;
        audio.createMediaElementSource(m.node).connect(vol).connect(out);
      }
      for (const t of out.stream.getAudioTracks()) stream.addTrack(t);
    }
    const chunks: Blob[] = [];
    rec = new MediaRecorder(stream, { mimeType: fmt.mime, videoBitsPerSecond: opt.height === 1080 ? 10_000_000 : 6_000_000, audioBitsPerSecond: 160_000 });
    rec.ondataavailable = (e) => { if (e.data.size) chunks.push(e.data); };
    const total = shots.reduce((a, s) => a + s.dur, 0);
    paint(g, shots[0], 0);
    rec.start(1000);
    let i = 0, t0 = performance.now(), before = 0, frozen = 0;
    if (shots[0].trans) { ca.fillStyle = '#000'; ca.fillRect(0, 0, W, H); }
    const playing = () => shots.flatMap((s) => s.media.filter((m) => m.started && !m.node.ended));
    await new Promise<void>((resolve, reject) => {
      const fail = (e: unknown) => { cancelAnimationFrame(raf); reject(e); };
      let raf = 0;
      const tick = () => {
        try {
          check();
          // Fenêtre masquée : le navigateur ralentit l'affichage, l'enregistrement attend.
          if (document.hidden) {
            if (!frozen) { frozen = performance.now(); rec!.pause(); for (const m of playing()) m.node.pause(); setTimeout(tick, 300); } else setTimeout(tick, 300);
            return;
          }
          if (frozen) { t0 += performance.now() - frozen; frozen = 0; rec!.resume(); for (const m of playing()) void m.node.play().catch(() => {}); }
          let now = performance.now() - t0, s = shots[i];
          if (now >= s.dur) {
            ca.clearRect(0, 0, W, H);
            paint(ca, s, 1e9);
            for (const m of s.media) if (!(m.el.across && m.started)) m.node.pause();
            before += s.dur; t0 += s.dur; now -= s.dur; i++;
            if (i >= shots.length) { resolve(); return; }
            s = shots[i];
          }
          for (const m of s.media) {
            if (!m.started && now >= m.at) { m.started = true; void m.node.play().catch(() => {}); }
            if (m.started && m.el.to !== undefined && m.node.currentTime >= m.el.to) m.node.pause();
          }
          const lead = s.trans ? s.trans.dur ?? 700 : 0;
          if (s.trans && now < lead) { cb.clearRect(0, 0, W, H); paint(cb, s, 0); blend(s.trans.effect, now / lead); } else paint(g, s, now);
          progress((before + now) / total, 'record');
          raf = requestAnimationFrame(tick);
        } catch (e) { fail(e); }
      };
      rec!.onerror = (e) => fail((e as ErrorEvent).error ?? e);
      raf = requestAnimationFrame(tick);
    });
    const done = new Promise<void>((ok) => { rec!.onstop = () => ok(); });
    rec.stop();
    await done;
    return { blob: new Blob(chunks, { type: fmt.mime.split(';')[0] }), ext: fmt.ext };
  } finally {
    if (rec && rec.state !== 'inactive') rec.stop();
    stop();
  }
}
