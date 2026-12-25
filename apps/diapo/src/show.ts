// Diaporama plein écran : transitions, animations au clic, stylet et surligneur, pointeur laser,
// écran noir ou blanc, mode présentateur (notes, diapositive suivante, chronomètre).
// SPDX-License-Identifier: MPL-2.0
import { $L, locale } from '@suite/ui/i18n';
import { announce } from '@suite/ui';
import { h, icon } from '@suite/ui';
import { openExternal } from '@suite/platform';
import * as I from 'lucide';
import { SIZES, isTextual, plainText, type Link, type Presentation, type Slide, type Transition } from './model';
import { animate, animGroups, durOf, hiddenFirst, hiddenLast, samplePath, starts, type Group } from './timeline';
import { resolveLink, textLink } from './links';
import { fitTexts, renderSlide } from './render';
import { mountPlayer, type Player } from './av';
import { isNarration, type Narrator } from './voice';

const KEYS_NEXT = new Set(['ArrowRight', 'ArrowDown', ' ', 'Enter', 'PageDown', 'n', 'N']);
const KEYS_PREV = new Set(['ArrowLeft', 'ArrowUp', 'Backspace', 'PageUp', 'p', 'P']);

type Tool = 'none' | 'pen' | 'marker' | 'eraser' | 'laser';

export class Slideshow {
  private root: HTMLElement;
  private stage: HTMLElement;
  private ink: HTMLCanvasElement;
  private laser = h('div', { class: 'laser' });
  private slides: Slide[];
  private i = 0;
  /** Nombre de groupes d'animations déjà joués sur la diapositive. */
  private step = 0;
  private groups: Group[] = [];
  private current: HTMLElement | null = null;
  private tool: Tool = 'none';
  private strokes = new Map<string, { tool: Tool; pts: [number, number][] }[]>();
  private screen: 'none' | 'black' | 'white' = 'none';
  private ended = false;
  private typed = '';
  private timer: number | undefined;
  private autoTimer: number | undefined;
  private started = Date.now();
  private presenter: { root: HTMLElement; cur: HTMLElement; next: HTMLElement; notes: HTMLElement; count: HTMLElement; clock: HTMLElement; elapsed: HTMLElement; fontSize: number } | null = null;
  private keyHandler = (e: KeyboardEvent) => this.key(e);
  private resizeHandler = () => this.fitAll();
  private players: Player[] = [];
  /** Sons qui continuent d'une diapositive à l'autre. */
  private background: Player[] = [];
  private touch: { x: number; y: number; t: number } | null = null;

  constructor(private pres: Presentation, from: number, private opts: { presenter?: boolean; record?: Narrator; onExit: (lastIndex: number) => void }) {
    this.slides = pres.slides.filter((s) => !s.hidden);
    const startSlide = pres.slides[from];
    this.i = Math.max(0, startSlide?.hidden ? this.slides.findIndex((s) => pres.slides.indexOf(s) > from) : this.slides.indexOf(startSlide));
    if (this.i < 0) this.i = 0;
    this.stage = h('div', { class: 'show-stage' });
    this.ink = h('canvas', { class: 'show-ink' }) as HTMLCanvasElement;
    const bar = h('div', { class: 'show-bar', role: 'toolbar', 'aria-label': $L('Diaporama') },
      this.btn($L('Précédente'), I.ChevronLeft, () => this.prev()),
      this.btn($L('Suivante'), I.ChevronRight, () => this.next()),
      this.btn($L('Stylet'), I.PenLine, () => this.setTool('pen'), 'pen'),
      this.btn($L('Surligneur'), I.Highlighter, () => this.setTool('marker'), 'marker'),
      this.btn($L('Gomme'), I.Eraser, () => this.setTool('eraser'), 'eraser'),
      this.btn($L('Pointeur laser'), I.Pointer, () => this.setTool('laser'), 'laser'),
      this.btn($L('Effacer les annotations'), I.Trash2, () => { this.strokes.delete(this.slides[this.i].id); this.drawInk(); }),
      this.btn($L('Écran noir (B)'), I.Square, () => this.blank('black')),
      this.btn($L('Fin du diaporama (Échap)'), I.X, () => this.exit()));
    const view = h('div', { class: 'show-view' }, this.stage, this.ink, this.laser, bar);
    this.root = h('div', { class: 'show', tabindex: '-1' }, view);
    if (opts.presenter) this.buildPresenter(view);
    opts.record?.mount(this.root);
    document.body.append(this.root);
    document.documentElement.classList.add('in-show');
    this.root.focus();
    if (!opts.presenter) void this.root.requestFullscreen?.().catch(() => {});
    document.addEventListener('keydown', this.keyHandler, true);
    window.addEventListener('resize', this.resizeHandler);
    document.addEventListener('fullscreenchange', this.onFs);
    view.addEventListener('pointerdown', (e) => this.down(e, view));
    view.addEventListener('pointermove', (e) => this.moveInk(e, view));
    view.addEventListener('pointerup', (e) => this.upInk(e));
    view.addEventListener('click', (e) => { if ((e.target as HTMLElement).closest('a[href]')) e.preventDefault(); });
    view.addEventListener('contextmenu', (e) => { e.preventDefault(); this.prev(); });
    view.addEventListener('wheel', (e) => { if (Math.abs(e.deltaY) > 20) { if (e.deltaY > 0) this.next(); else this.prev(); } }, { passive: true });
    this.show(this.i, false, true);
    this.timer = window.setInterval(() => this.tick(), 1000);
  }

  /** Un lien vers un site a quitté le plein écran : le diaporama reste ouvert. */
  private away = false;
  private onFs = () => { if (this.away && !document.fullscreenElement) { this.away = false; return; } if (!document.fullscreenElement && !this.opts.presenter && !this.ended && this.root.isConnected) this.exit(); };

  private btn(label: string, ic: I.IconNode, fn: () => void, tool?: Tool): HTMLElement {
    return h('button', { class: 'show-btn', title: label, 'aria-label': label, 'data-tool': tool ?? '',
      onpointerdown: (e: Event) => e.stopPropagation(), onclick: (e: Event) => { e.stopPropagation(); fn(); } }, icon(ic, 18));
  }

  private size() { return SIZES[this.pres.size]; }

  private fitAll(): void {
    const view = this.stage.parentElement!;
    const { w, h: hh } = this.size();
    const k = Math.min(view.clientWidth / w, view.clientHeight / hh);
    for (const s of this.stage.querySelectorAll<HTMLElement>('.slide')) s.style.transform = `translate(-50%, -50%) scale(${k})`;
    this.ink.width = Math.round(w * k * devicePixelRatio);
    this.ink.height = Math.round(hh * k * devicePixelRatio);
    this.ink.style.width = `${w * k}px`;
    this.ink.style.height = `${hh * k}px`;
    this.drawInk();
    if (this.presenter) this.renderPresenter();
  }

  // ---------- Navigation ----------
  private show(i: number, animate: boolean, fresh = false, revealAll = false): void {
    clearTimeout(this.autoTimer);
    this.ended = false;
    this.root.classList.remove('ended');
    const s = this.slides[i];
    if (!s) return;
    this.opts.record?.enter(s.id, fresh || i > this.i);
    const old = this.current;
    const view = renderSlide(s, this.pres, { number: this.pres.slides.indexOf(s) + 1 });
    view.classList.add('show-slide');
    this.groups = animGroups(s);
    this.step = revealAll ? this.groups.length : 0;
    // Objets animés cachés jusqu'à leur tour.
    for (const e of s.elements) {
      const n = e.anim || e.exit || e.motion || e.link ? view.querySelector<HTMLElement>(`.el[data-id="${e.id}"]`) : null;
      if (!n) continue;
      if (revealAll ? hiddenLast(e) : hiddenFirst(e)) n.classList.add('anim-hidden');
      if (revealAll && e.motion) { const [x, y] = samplePath(e.motion.path, this.pres.size).at(-1)!; n.style.translate = `${x}px ${y}px`; }
      if (e.link) Object.assign(n, { tabIndex: 0 }).setAttribute('role', 'link');
    }
    this.dropPlayers(s);
    this.stage.append(view);
    this.current = view;
    this.mountPlayers(s, view);
    this.i = i;
    this.fitAll();
    fitTexts(view);
    const tr = s.transition;
    if (old && animate && tr && tr.effect !== 'none') this.transition(old, view, tr);
    else old?.remove();
    for (const x of this.stage.querySelectorAll('.slide')) if (x !== view && x !== old) x.remove();
    if (fresh) this.started = Date.now();
    // Les animations « avec » ou « après » la précédente, en tête, démarrent seules.
    const first = this.groups[0];
    const shown = this.current;
    const after = () => {
      if (this.current !== shown) return;
      for (const p of this.players) if (p.el.auto && !p.el.anim && p.node.paused) p.play();
      if (!revealAll && first && (first.items[0].cue.trigger ?? 'click') !== 'click') this.play();
      else this.scheduleAuto();
    };
    setTimeout(after, animate && tr && tr.effect !== 'none' ? tr.dur ?? 700 : 0);
    this.drawInk();
    if (this.presenter) this.renderPresenter();
    announce($L('Diapositive {0}. {1}', this.pres.slides.indexOf(s) + 1, s.elements.filter(isTextual).map((e) => plainText(e.html)).filter(Boolean).join('. ')));
  }

  private transition(from: HTMLElement, to: HTMLElement, tr: Transition): void {
    const dur = tr.dur ?? 700;
    const base = to.style.transform;
    const opt: KeyframeAnimationOptions = { duration: dur, easing: 'ease-in-out', fill: 'both' };
    const done = () => from.remove();
    const tx = (x: string, y = '0') => `${base} translate(${x}, ${y})`;
    switch (tr.effect) {
      case 'fade': to.animate([{ opacity: 0 }, { opacity: 1 }], opt).onfinish = done; break;
      case 'push':
        from.animate([{ transform: base }, { transform: tx('-100%') }], opt);
        to.animate([{ transform: tx('100%') }, { transform: base }], opt).onfinish = done; break;
      case 'cover': to.animate([{ transform: tx('100%') }, { transform: base }], opt).onfinish = done; break;
      case 'wipe': to.animate([{ clipPath: 'inset(0 100% 0 0)' }, { clipPath: 'inset(0 0 0 0)' }], opt).onfinish = done; break;
      case 'split': to.animate([{ clipPath: 'inset(0 50% 0 50%)' }, { clipPath: 'inset(0 0 0 0)' }], opt).onfinish = done; break;
      case 'zoom': to.animate([{ transform: `${base} scale(.3)`, opacity: 0 }, { transform: base, opacity: 1 }], opt).onfinish = done; break;
      default: done();
    }
  }

  /** Joue le groupe d'animations suivant (et ceux « après la précédente » qui suivent). */
  private play(): void {
    const g = this.groups[this.step];
    if (!g || !this.current) return;
    this.step++;
    this.opts.record?.step();
    const view = this.current, s = this.slides[this.i], at = starts(g.items);
    let end = 0;
    g.items.forEach((it, k) => {
      const n = view.querySelector<HTMLElement>(`.el[data-id="${it.e.id}"]`);
      if (!n) return;
      end = Math.max(end, at[k] + durOf(it.cue));
      const go = () => {
        if (this.current !== view) return;
        animate(n, it, s, this.pres.size);
        const p = this.players.find((x) => x.el.id === it.e.id);
        if (it.kind === 'anim' && p?.el.auto) p.play();
      };
      if (at[k]) setTimeout(go, at[k]); else go();
    });
    this.scheduleAuto(Math.max(0, end - durOf(g.items.at(-1)!.cue)));
    if (this.presenter) this.renderPresenter();
  }

  private scheduleAuto(extra = 0): void {
    clearTimeout(this.autoTimer);
    const adv = this.slides[this.i]?.transition?.advance;
    if (adv === undefined || this.opts.record || this.step < this.groups.length) return;
    this.autoTimer = window.setTimeout(() => this.next(), adv + extra);
  }

  next(): void {
    if (this.screen !== 'none') { this.blank('none'); return; }
    if (this.ended) { this.exit(); return; }
    if (this.step < this.groups.length) { this.play(); return; }
    if (this.i + 1 < this.slides.length) this.show(this.i + 1, true);
    else this.end();
  }
  prev(): void {
    if (this.screen !== 'none') { this.blank('none'); return; }
    if (this.ended) { this.show(this.i, false, false, true); return; }
    if (this.i > 0) this.show(this.i - 1, false, false, true);
  }
  goTo(i: number): void { if (i >= 0 && i < this.slides.length) this.show(i, true); }

  // ---------- Vidéos et sons ----------
  private dropPlayers(next?: Slide): void {
    for (const p of this.players) {
      // Un son « sur toutes les diapositives » déjà lancé continue ; il reprend sa place si l'on revient à sa diapositive.
      if (next && p.el.across && !p.node.paused) {
        // Un lecteur retiré de la page s'arrête : on le garde, invisible, dans le diaporama.
        p.node.hidden = true;
        this.root.append(p.node);
        this.background.push(p);
      } else p.dispose();
    }
    this.players = [];
    if (!next) { for (const p of this.background) { p.dispose(); p.node.remove(); } this.background = []; }
  }
  private mountPlayers(s: Slide, view: HTMLElement): void {
    for (const e of s.elements) {
      // Pendant un nouvel enregistrement, l'ancienne voix se tait.
      if (e.type !== 'media' || (this.opts.record && isNarration(e)) || this.background.some((p) => p.el.id === e.id)) continue;
      const host = view.querySelector<HTMLElement>(`.el[data-id="${e.id}"]`);
      const p = host && mountPlayer(host, e);
      if (!p) continue;
      if (e.kind === 'audio' && e.hideIcon) host.classList.add('av-hidden');
      this.players.push(p);
    }
  }
  // ---------- Liens ----------
  private linkAt(target: EventTarget | null): Link | null {
    const t = target as HTMLElement | null, a = t?.closest?.('.show-stage a[href]');
    if (a) return textLink(a.getAttribute('href')!);
    const id = t?.closest?.<HTMLElement>('.show-stage .el.linked')?.dataset.id;
    return this.slides[this.i]?.elements.find((e) => e.id === id)?.link ?? null;
  }
  /** Suit un lien : une diapositive (même masquée) ou une adresse, ouverte dans le navigateur de l'appareil. */
  private follow(l: Link): void {
    const r = resolveLink(l, this.pres);
    if (!r) return;
    if (r.url) {
      this.away = !!document.fullscreenElement;
      setTimeout(() => { this.away = false; }, 3000);
      openExternal(r.url);
      return;
    }
    if (r.slide) {
      if (!this.slides.includes(r.slide)) this.slides = this.pres.slides.filter((s) => !s.hidden || s === r.slide || s === this.slides[this.i]);
      this.goTo(this.slides.indexOf(r.slide));
      return;
    }
    if (l.go === 'next') { if (this.i + 1 < this.slides.length) this.show(this.i + 1, true); else this.end(); }
    else if (l.go === 'prev') this.goTo(this.i - 1);
    else this.goTo(l.go === 'first' ? 0 : this.slides.length - 1);
  }

  private toggleMedia(id?: string): void {
    const p = id ? this.players.find((x) => x.el.id === id) : this.players.find((x) => !x.node.paused) ?? this.players[0] ?? this.background.at(-1);
    p?.toggle();
  }

  private end(): void {
    clearTimeout(this.autoTimer);
    this.opts.record?.leave();
    this.dropPlayers();
    this.ended = true;
    this.root.classList.add('ended');
    this.current?.remove();
    this.current = null;
    this.stage.replaceChildren(h('div', { class: 'show-end' }, $L('Fin du diaporama. Cliquez ou appuyez sur Échap pour quitter.')));
    this.drawInk();
  }

  private blank(s: 'none' | 'black' | 'white'): void {
    this.screen = this.screen === s ? 'none' : s;
    this.root.dataset.screen = this.screen;
  }

  exit(): void {
    clearInterval(this.timer);
    clearTimeout(this.autoTimer);
    this.dropPlayers();
    document.removeEventListener('keydown', this.keyHandler, true);
    window.removeEventListener('resize', this.resizeHandler);
    document.removeEventListener('fullscreenchange', this.onFs);
    if (document.fullscreenElement) void document.exitFullscreen().catch(() => {});
    document.documentElement.classList.remove('in-show');
    this.root.remove();
    const s = this.slides[Math.min(this.i, this.slides.length - 1)];
    this.opts.onExit(Math.max(0, this.pres.slides.indexOf(s)));
  }

  private key(e: KeyboardEvent): void {
    e.stopPropagation();
    const k = e.key;
    // Boutons de l'enregistreur atteints au clavier.
    if ((k === 'Enter' || k === ' ' || k === 'Tab') && (e.target as HTMLElement).closest?.('.rec-bar')) return;
    if (this.opts.record && k.toLowerCase() === 'r' && !e.ctrlKey && !e.metaKey && !e.altKey) { e.preventDefault(); this.opts.record.toggle(); return; }
    if (e.altKey && k.toLowerCase() === 'p') { e.preventDefault(); this.toggleMedia(); return; }
    if (k === 'Escape') { e.preventDefault(); if (this.tool !== 'none') this.setTool('none'); else this.exit(); return; }
    if (/^\d$/.test(k)) { this.typed += k; return; }
    if (k === 'Enter' && this.typed) { e.preventDefault(); this.goTo(Number(this.typed) - 1); this.typed = ''; return; }
    this.typed = '';
    if (k === 'Tab') return;
    if (k === 'Enter') { const l = this.linkAt(document.activeElement); if (l) { e.preventDefault(); this.follow(l); return; } }
    if (KEYS_NEXT.has(k)) { e.preventDefault(); this.next(); return; }
    if (KEYS_PREV.has(k)) { e.preventDefault(); this.prev(); return; }
    if (k === 'Home') { e.preventDefault(); this.show(0, false); return; }
    if (k === 'End') { e.preventDefault(); this.show(this.slides.length - 1, false, false, true); return; }
    const l = k.toLowerCase();
    if (l === 'b' || k === '.') { e.preventDefault(); this.blank('black'); return; }
    if (l === 'w' || k === ',') { e.preventDefault(); this.blank('white'); return; }
    if ((e.ctrlKey || e.metaKey) && l === 'p') { e.preventDefault(); this.setTool('pen'); return; }
    if ((e.ctrlKey || e.metaKey) && l === 'l') { e.preventDefault(); this.setTool('laser'); return; }
    if ((e.ctrlKey || e.metaKey) && l === 'i') { e.preventDefault(); this.setTool('marker'); return; }
    if ((e.ctrlKey || e.metaKey) && l === 'e') { e.preventDefault(); this.setTool('eraser'); return; }
    if (l === 'e' && !e.ctrlKey) { this.strokes.delete(this.slides[this.i]?.id ?? ''); this.drawInk(); }
  }

  // ---------- Stylet, surligneur, laser ----------
  private setTool(t: Tool): void {
    this.tool = this.tool === t ? 'none' : t;
    this.root.dataset.tool = this.tool;
    for (const b of this.root.querySelectorAll<HTMLElement>('.show-btn[data-tool]')) b.classList.toggle('on', !!b.dataset.tool && b.dataset.tool === this.tool);
    this.laser.style.display = 'none';
  }
  private inkPt(e: PointerEvent): [number, number] {
    const r = this.ink.getBoundingClientRect();
    const { w, h: hh } = this.size();
    return [((e.clientX - r.left) / r.width) * w, ((e.clientY - r.top) / r.height) * hh];
  }
  private drawing: { tool: Tool; pts: [number, number][] } | null = null;
  private down(e: PointerEvent, view: HTMLElement): void {
    if ((e.target as HTMLElement).closest('.show-bar')) return;
    if (e.button === 2) return;
    if (this.tool === 'pen' || this.tool === 'marker') {
      view.setPointerCapture(e.pointerId);
      this.drawing = { tool: this.tool, pts: [this.inkPt(e)] };
      const id = this.slides[this.i]?.id;
      if (id) { const l = this.strokes.get(id) ?? []; l.push(this.drawing); this.strokes.set(id, l); }
      return;
    }
    if (this.tool === 'eraser') { view.setPointerCapture(e.pointerId); this.erase(this.inkPt(e)); this.drawing = { tool: 'eraser', pts: [] }; return; }
    if (this.tool === 'laser') return;
    // Clic sur une vidéo ou un son : lecture ou pause, sans changer de diapositive.
    const av = (e.target as HTMLElement).closest<HTMLElement>('.el-media.live');
    if (av) { if (!(e.target as HTMLElement).closest('.av-bar')) this.toggleMedia(av.dataset.id); return; }
    // Le navigateur ne doit pas suivre lui-même un lien du texte.
    const link = this.linkAt(e.target);
    if (link && e.pointerType !== 'touch') { this.follow(link); return; }
    if (e.pointerType === 'touch') { this.touch = { x: e.clientX, y: e.clientY, t: Date.now() }; return; }
    this.next();
  }
  private moveInk(e: PointerEvent, view: HTMLElement): void {
    if (this.tool === 'laser') {
      const r = view.getBoundingClientRect();
      Object.assign(this.laser.style, { display: 'block', left: `${e.clientX - r.left}px`, top: `${e.clientY - r.top}px` });
    }
    if (!this.drawing) return;
    if (this.drawing.tool === 'eraser') { this.erase(this.inkPt(e)); return; }
    this.drawing.pts.push(this.inkPt(e));
    this.drawInk();
  }
  private upInk(e: PointerEvent): void {
    this.drawing = null;
    const t = this.touch;
    this.touch = null;
    if (!t) return;
    // Doigt : balayer vers la gauche pour avancer, vers la droite pour revenir ; toucher pour avancer.
    const dx = e.clientX - t.x, dy = e.clientY - t.y;
    if (Math.abs(dx) > 50 && Math.abs(dx) > Math.abs(dy)) { if (dx < 0) this.next(); else this.prev(); }
    else if (Math.hypot(dx, dy) < 12) { const l = this.linkAt(e.target); if (l) this.follow(l); else this.next(); }
  }
  private erase([x, y]: [number, number]): void {
    const id = this.slides[this.i]?.id;
    const l = id ? this.strokes.get(id) : undefined;
    if (!l) return;
    const keep = l.filter((s) => !s.pts.some(([a, b]) => Math.hypot(a - x, b - y) < 18));
    if (keep.length !== l.length) { this.strokes.set(id!, keep); this.drawInk(); }
  }
  private drawInk(): void {
    const c = this.ink.getContext('2d')!;
    c.setTransform(1, 0, 0, 1, 0, 0);
    c.clearRect(0, 0, this.ink.width, this.ink.height);
    if (this.ended) return;
    const { w } = this.size();
    const k = this.ink.width / w;
    c.setTransform(k, 0, 0, k, 0, 0);
    for (const s of this.strokes.get(this.slides[this.i]?.id ?? '') ?? []) {
      c.lineCap = 'round'; c.lineJoin = 'round';
      c.strokeStyle = s.tool === 'marker' ? 'rgba(255, 230, 0, .45)' : '#E02020';
      c.lineWidth = s.tool === 'marker' ? 22 : 4;
      c.beginPath();
      s.pts.forEach(([x, y], j) => (j ? c.lineTo(x, y) : c.moveTo(x, y)));
      if (s.pts.length === 1) c.lineTo(s.pts[0][0] + 0.1, s.pts[0][1]);
      c.stroke();
    }
  }

  // ---------- Mode présentateur ----------
  private buildPresenter(view: HTMLElement): void {
    const cur = h('div', { class: 'pv-cur' });
    const next = h('div', { class: 'pv-next' });
    const notes = h('div', { class: 'pv-notes' });
    const count = h('div', { class: 'pv-count' });
    const clock = h('div', { class: 'pv-clock' });
    const elapsed = h('div', { class: 'pv-elapsed' });
    this.presenter = { root: h('div'), cur, next, notes, count, clock, elapsed, fontSize: 20 };
    const p = this.presenter;
    const zoomNotes = (d: number) => { p.fontSize = Math.max(12, Math.min(48, p.fontSize + d)); notes.style.fontSize = `${p.fontSize}px`; };
    const side = h('div', { class: 'pv-side' },
      h('div', { class: 'pv-label' }, $L('Diapositive suivante')), next,
      h('div', { class: 'pv-label' }, 'Notes', h('span', { class: 'pv-zoom' },
        h('button', { title: $L('Texte plus petit'), onclick: () => zoomNotes(-2) }, 'A−'), h('button', { title: $L('Texte plus grand'), onclick: () => zoomNotes(2) }, 'A+'))), notes);
    const top = h('div', { class: 'pv-top' }, elapsed,
      h('button', { class: 'pv-reset', title: $L('Remettre le chronomètre à zéro'), onclick: () => { this.started = Date.now(); this.tick(); } }, icon(I.RotateCcw, 16)),
      count, clock,
      h('button', { class: 'pv-end', onclick: () => this.exit() }, $L('Terminer le diaporama')));
    cur.append(view);
    p.root = h('div', { class: 'presenter' }, top, h('div', { class: 'pv-main' }, cur, side));
    this.root.append(p.root);
    this.root.classList.add('with-presenter');
    notes.style.fontSize = `${p.fontSize}px`;
  }
  private renderPresenter(): void {
    const p = this.presenter;
    if (!p) return;
    const s = this.slides[this.i];
    const following = this.step < this.groups.length ? s : this.slides[this.i + 1];
    p.next.replaceChildren();
    if (following) {
      const v = renderSlide(following, this.pres, { number: this.pres.slides.indexOf(following) + 1 });
      const { w, h: hh } = this.size();
      const k = (p.next.clientWidth || 320) / w;
      v.style.transform = `scale(${k})`;
      v.style.transformOrigin = '0 0';
      p.next.style.height = `${hh * k}px`;
      p.next.append(v);
      fitTexts(v);
    } else p.next.append(h('div', { class: 'pv-none' }, $L('Fin du diaporama')));
    p.notes.textContent = s?.notes || $L('Pas de notes pour cette diapositive.');
    p.notes.classList.toggle('muted', !s?.notes);
    p.count.textContent = $L('Diapositive {0} sur {1}', this.i + 1, this.slides.length);
    this.tick();
  }
  private tick(): void {
    const p = this.presenter;
    if (!p) return;
    const t = Math.floor((Date.now() - this.started) / 1000);
    const two = (n: number) => String(n).padStart(2, '0');
    p.elapsed.textContent = `${two(Math.floor(t / 3600))}:${two(Math.floor(t / 60) % 60)}:${two(t % 60)}`;
    p.clock.textContent = new Intl.DateTimeFormat(locale, { hour: '2-digit', minute: '2-digit' }).format(new Date());
  }
}
