// Zone d'édition de la diapositive : sélection, déplacement (avec repères d'alignement), redimensionnement,
// rotation, sélection au lasso, saisie du texte. Souris, stylet et doigt (appui long : menu).
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import type { Editor } from '@tiptap/core';
import { SpellChecker } from '@suite/spell/prose';
import { h } from '@suite/ui';
import type { Deck } from './doc';
import { SIZES, type El, type ShapeEl } from './model';
import { fitTexts, renderSlide } from './render';
import { isLine } from './shapes';
import { createTextEditor } from './text';

export interface EditorHooks {
  /** Menu contextuel (clic droit, appui long). */
  contextMenu(x: number, y: number): void;
  /** Double-clic sur un tableau, un graphique ou un média. */
  open(e: El): void;
  /** Sélection ou texte modifié : mise à jour du ruban. */
  changed(): void;
  /** Texte saisi : miniature à rafraîchir. */
  typed(): void;
}

type Drag =
  | { kind: 'move'; x0: number; y0: number; start: Map<string, { x: number; y: number }>; moved: boolean; hit: string | null; wasSelected: boolean; px: number; py: number }
  | { kind: 'resize'; id: string; dx: number; dy: number; e0: El; x0: number; y0: number }
  | { kind: 'rotate'; id: string; cx: number; cy: number }
  | { kind: 'end'; id: string; which: 1 | 2; e0: ShapeEl }
  | { kind: 'marquee'; x0: number; y0: number; box: HTMLElement; add: boolean; moved: boolean };

const HANDLES: [number, number, string][] = [[-1, -1, 'nwse'], [0, -1, 'ns'], [1, -1, 'nesw'], [1, 0, 'ew'], [1, 1, 'nwse'], [0, 1, 'ns'], [-1, 1, 'nesw'], [-1, 0, 'ew']];

export class SlideEditor {
  readonly el: HTMLElement;
  private stage: HTMLElement;
  private host: HTMLElement;
  private overlay: HTMLElement;
  private guides: HTMLElement;
  zoom = 1;
  fit = true;
  tiptap: Editor | null = null;
  readonly spell = new SpellChecker();
  editingId: string | null = null;
  private drag: Drag | null = null;
  private longPress: number | undefined;
  private pressedAt = 0;
  private slideEl: HTMLElement | null = null;

  constructor(public deck: Deck, private hooks: EditorHooks) {
    this.host = h('div', { class: 'stage-slide' });
    this.overlay = h('div', { class: 'stage-overlay' });
    this.guides = h('div', { class: 'stage-guides' });
    this.stage = h('div', { class: 'stage' }, this.host, this.guides, this.overlay);
    this.el = h('div', { class: 'canvas-wrap', tabindex: '0', role: 'group', 'aria-roledescription': $L('diapositive'), 'aria-label': $L('Diapositive : Tab passe d’un objet à l’autre, Entrée modifie le texte') }, this.stage);
    this.el.addEventListener('pointerdown', (e) => this.down(e));
    this.el.addEventListener('pointermove', (e) => this.move(e));
    this.el.addEventListener('pointerup', (e) => this.up(e));
    this.el.addEventListener('pointercancel', () => { this.endDrag(); });
    this.el.addEventListener('dblclick', (e) => this.dbl(e));
    this.el.addEventListener('contextmenu', (e) => this.context(e));
    this.el.addEventListener('wheel', (e) => {
      if (!(e.ctrlKey || e.metaKey)) return;
      e.preventDefault();
      this.setZoom(this.zoom * (e.deltaY < 0 ? 1.1 : 1 / 1.1));
    }, { passive: false });
    new ResizeObserver(() => { if (this.fit) this.layout(); }).observe(this.el);
  }

  get size() { return SIZES[this.deck.pres.size]; }

  setDeck(d: Deck): void { this.stopEdit(); this.deck = d; this.render(); }

  setZoom(z: number | 'fit'): void {
    this.fit = z === 'fit';
    if (z !== 'fit') this.zoom = Math.max(0.1, Math.min(4, z));
    this.layout();
    this.hooks.changed();
  }
  private layout(): void {
    const { w, h: hh } = this.size;
    if (this.fit) {
      const pad = innerWidth < 700 ? 16 : 48;
      const cw = this.el.clientWidth - pad, ch = this.el.clientHeight - pad;
      if (cw > 0 && ch > 0) this.zoom = Math.max(0.1, Math.min(cw / w, ch / hh));
    }
    this.stage.style.width = `${w * this.zoom}px`;
    this.stage.style.height = `${hh * this.zoom}px`;
    this.host.style.transform = `scale(${this.zoom})`;
    this.drawSelection();
  }

  /** Redessine la diapositive active (le texte en cours d'édition est gardé tel quel). */
  render(): void {
    const d = this.deck;
    const live = this.editingId ? this.slideEl?.querySelector<HTMLElement>(`.el[data-id="${this.editingId}"]`) : null;
    if (this.editingId && !d.el(this.editingId)) this.stopEdit(false);
    const s = renderSlide(d.slide, d.pres, { edit: true, number: d.cur + 1 });
    if (live && this.editingId) {
      const fresh = s.querySelector<HTMLElement>(`.el[data-id="${this.editingId}"]`);
      const e = d.el(this.editingId)!;
      if (fresh) {
        // Position, taille et rotation peuvent avoir changé pendant l'édition.
        live.style.left = fresh.style.left; live.style.top = fresh.style.top;
        live.style.width = fresh.style.width; live.style.height = fresh.style.height;
        live.style.transform = fresh.style.transform;
        const lt = live.querySelector<HTMLElement>('.el-text'), ft = fresh.querySelector<HTMLElement>('.el-text');
        if (lt && ft) { lt.style.cssText = ft.style.cssText; lt.dataset.valign = ft.dataset.valign; }
        const ls = live.querySelector('svg.shape-svg'), fs = fresh.querySelector('svg.shape-svg');
        if (ls && fs) ls.replaceWith(fs);
        fresh.replaceWith(live);
      }
      void e;
    }
    this.host.replaceChildren(s);
    this.slideEl = s;
    this.layout();
    requestAnimationFrame(() => fitTexts(s));
  }

  // ---------- Sélection ----------
  private pt(e: { clientX: number; clientY: number }): { x: number; y: number } {
    const r = this.stage.getBoundingClientRect();
    return { x: (e.clientX - r.left) / this.zoom, y: (e.clientY - r.top) / this.zoom };
  }
  drawSelection(): void {
    const d = this.deck;
    this.overlay.replaceChildren();
    const z = this.zoom;
    for (const e of d.selected) {
      if (e.type === 'shape' && isLine(e.shape)) {
        const [p1, p2] = ends(e);
        for (const [which, p] of [[1, p1], [2, p2]] as const)
          this.overlay.append(h('div', { class: 'handle end', 'data-end': String(which), 'data-id': e.id, style: `left:${p.x * z}px;top:${p.y * z}px` }));
        continue;
      }
      const frame = h('div', { class: `sel-frame${e.id === this.editingId ? ' editing' : ''}`, 'data-id': e.id,
        style: `left:${e.x * z}px;top:${e.y * z}px;width:${e.w * z}px;height:${e.h * z}px${e.rot ? `;transform:rotate(${e.rot}deg)` : ''}` });
      if (d.sel.length === 1) {
        for (const [dx, dy, cur] of HANDLES)
          frame.append(h('div', { class: 'handle', 'data-dx': String(dx), 'data-dy': String(dy), style: `left:${(dx + 1) * 50}%;top:${(dy + 1) * 50}%;cursor:${cur}-resize` }));
        if (e.type !== 'table') frame.append(h('div', { class: 'handle rot', title: $L('Faire pivoter') }));
      }
      this.overlay.append(frame);
    }
  }

  // ---------- Texte ----------
  startEdit(id: string, at?: { clientX: number; clientY: number } | 'end' | 'all'): void {
    const e = this.deck.el(id);
    if (e && at && typeof at === 'object' && (e.type === 'table' || e.type === 'chart' || e.type === 'media')) { this.hooks.open(e); return; }
    if (!e || (e.type !== 'text' && e.type !== 'shape') || (e.type === 'shape' && isLine(e.shape))) return;
    if (this.editingId === id) return;
    this.stopEdit();
    if (!this.deck.sel.includes(id) || this.deck.sel.length > 1) this.deck.sel = [id];
    this.editingId = id;
    this.render();
    const node = this.slideEl!.querySelector<HTMLElement>(`.el[data-id="${id}"]`)!;
    node.classList.add('editing');
    node.classList.remove('ph-empty');
    const box = node.querySelector<HTMLElement>('.el-text')!;
    box.classList.remove('prompt');
    const txt = box.querySelector<HTMLElement>('.txt')!;
    txt.replaceChildren();
    this.tiptap = createTextEditor(txt, e.html || '<p></p>', (html) => {
      this.deck.begin($L('Saisie'));
      this.deck.patchLive(id, { html });
      this.hooks.typed();
      fitTexts(this.slideEl!);
    }, [this.spell.extension]);
    this.spell.attach(this.tiptap);
    this.tiptap.on('selectionUpdate', () => this.hooks.changed());
    this.tiptap.on('transaction', () => this.hooks.changed());
    const ed = this.tiptap;
    requestAnimationFrame(() => {
      if (ed.isDestroyed) return;
      if (at === 'all') ed.commands.selectAll();
      else if (at && at !== 'end') {
        const pos = ed.view.posAtCoords({ left: at.clientX, top: at.clientY });
        if (pos) ed.commands.setTextSelection(pos.pos); else ed.commands.focus('end');
      } else ed.commands.focus('end');
      ed.view.focus();
    });
    this.drawSelection();
    this.hooks.changed();
  }
  stopEdit(rerender = true): void {
    if (!this.tiptap) return;
    const ed = this.tiptap;
    this.tiptap = null;
    this.editingId = null;
    ed.destroy();
    this.deck.flush();
    if (rerender) { this.render(); this.hooks.changed(); }
  }

  // ---------- Pointeur ----------
  private hitEl(target: EventTarget | null): string | null {
    const n = (target as HTMLElement | null)?.closest?.('.stage-slide .el[data-id]') as HTMLElement | null;
    return n?.dataset.id ?? null;
  }
  private down(ev: PointerEvent): void {
    if (ev.button !== 0) return;
    const t = ev.target as HTMLElement;
    // Clic dans le texte en cours d'édition : c'est l'éditeur de texte qui le traite.
    if (this.editingId && t.closest(`.stage-slide .el[data-id="${this.editingId}"] .txt-edit`)) return;
    const d = this.deck;
    const p = this.pt(ev);
    this.pressedAt = 0;
    if (ev.pointerType !== 'mouse') {
      clearTimeout(this.longPress);
      const cx = ev.clientX, cy = ev.clientY;
      this.longPress = window.setTimeout(() => {
        if (this.drag && this.drag.kind === 'move' && this.drag.moved) return;
        const hit = this.hitEl(document.elementFromPoint(cx, cy));
        if (hit && !d.sel.includes(hit)) { this.deck.sel = [hit]; this.drawSelection(); this.hooks.changed(); }
        this.drag = null;
        this.pressedAt = Date.now();
        this.hooks.contextMenu(cx, cy);
      }, 520);
    }
    if (t.classList.contains('handle')) {
      ev.preventDefault();
      this.el.setPointerCapture(ev.pointerId);
      if (t.classList.contains('end')) {
        const e = d.el(t.dataset.id!) as ShapeEl;
        this.drag = { kind: 'end', id: e.id, which: t.dataset.end === '1' ? 1 : 2, e0: { ...e } };
      } else {
        const id = (t.closest('.sel-frame') as HTMLElement).dataset.id!;
        const e = d.el(id)!;
        if (t.classList.contains('rot')) this.drag = { kind: 'rotate', id, cx: e.x + e.w / 2, cy: e.y + e.h / 2 };
        else this.drag = { kind: 'resize', id, dx: Number(t.dataset.dx), dy: Number(t.dataset.dy), e0: { ...e }, x0: p.x, y0: p.y };
      }
      this.stopEdit();
      d.begin(t.classList.contains('rot') ? 'Rotation' : $L('Taille'));
      return;
    }
    const frame = t.closest('.sel-frame') as HTMLElement | null;
    const hit = frame?.dataset.id ?? this.hitEl(t);
    if (this.editingId && hit !== this.editingId) this.stopEdit();
    if (!hit) {
      // Lasso de sélection (ou clic dans le vide : désélection).
      if (!ev.shiftKey && !ev.ctrlKey && !ev.metaKey && d.sel.length) { d.sel = []; this.drawSelection(); this.hooks.changed(); }
      const box = h('div', { class: 'marquee' });
      this.drag = { kind: 'marquee', x0: p.x, y0: p.y, box, add: ev.shiftKey || ev.ctrlKey || ev.metaKey, moved: false };
      this.el.setPointerCapture(ev.pointerId);
      return;
    }
    ev.preventDefault();
    this.el.focus({ preventScroll: true });
    const wasSelected = d.sel.includes(hit);
    if (ev.shiftKey || ev.ctrlKey || ev.metaKey) {
      d.sel = wasSelected ? d.sel.filter((x) => x !== hit) : [...d.sel, hit];
      this.drawSelection();
      this.hooks.changed();
      if (wasSelected) return;
    } else if (!wasSelected) {
      d.sel = [hit];
      this.drawSelection();
      this.hooks.changed();
    }
    const start = new Map(d.selected.map((e) => [e.id, { x: e.x, y: e.y }]));
    this.drag = { kind: 'move', x0: p.x, y0: p.y, start, moved: false, hit, wasSelected, px: ev.clientX, py: ev.clientY };
    this.el.setPointerCapture(ev.pointerId);
  }

  private move(ev: PointerEvent): void {
    const g = this.drag;
    if (!g) return;
    const d = this.deck;
    const p = this.pt(ev);
    if (g.kind === 'move') {
      if (!g.moved && Math.hypot(ev.clientX - g.px, ev.clientY - g.py) < (ev.pointerType === 'mouse' ? 3 : 8)) return;
      if (!g.moved) { g.moved = true; clearTimeout(this.longPress); d.begin($L('Déplacer')); }
      let dx = p.x - g.x0, dy = p.y - g.y0;
      // Repères d'alignement : bords et centres de la diapositive et des autres objets.
      const snapped = ev.altKey ? null : this.snap(g.start, dx, dy);
      if (snapped) { dx = snapped.dx; dy = snapped.dy; }
      if (ev.shiftKey) { if (Math.abs(dx) > Math.abs(dy)) dy = 0; else dx = 0; }
      for (const [id, s] of g.start) d.patchLive(id, { x: Math.round(s.x + dx), y: Math.round(s.y + dy) });
      this.moveLive();
      return;
    }
    if (g.kind === 'marquee') {
      if (!g.moved && Math.hypot(p.x - g.x0, p.y - g.y0) * this.zoom < 4) return;
      if (!g.moved) { g.moved = true; clearTimeout(this.longPress); this.overlay.append(g.box); }
      const z = this.zoom;
      const x = Math.min(p.x, g.x0), y = Math.min(p.y, g.y0), w = Math.abs(p.x - g.x0), hh = Math.abs(p.y - g.y0);
      Object.assign(g.box.style, { left: `${x * z}px`, top: `${y * z}px`, width: `${w * z}px`, height: `${hh * z}px` });
      return;
    }
    clearTimeout(this.longPress);
    if (g.kind === 'rotate') {
      let a = (Math.atan2(p.y - g.cy, p.x - g.cx) * 180) / Math.PI + 90;
      a = ((a % 360) + 360) % 360;
      if (ev.shiftKey) a = Math.round(a / 15) * 15;
      else for (const m of [0, 90, 180, 270, 360]) if (Math.abs(a - m) < 4) a = m;
      d.patchLive(g.id, { rot: a % 360 || undefined });
      this.moveLive();
      return;
    }
    if (g.kind === 'end') {
      const [p1, p2] = ends(g.e0);
      const q = { x: Math.round(p.x), y: Math.round(p.y) };
      if (ev.shiftKey) {
        // Ligne horizontale, verticale ou à 45°.
        const o = g.which === 1 ? p2 : p1;
        const a = Math.round(Math.atan2(q.y - o.y, q.x - o.x) / (Math.PI / 4)) * (Math.PI / 4);
        const len = Math.hypot(q.x - o.x, q.y - o.y);
        q.x = Math.round(o.x + len * Math.cos(a)); q.y = Math.round(o.y + len * Math.sin(a));
      }
      const a = g.which === 1 ? q : p1, b = g.which === 2 ? q : p2;
      d.patchLive(g.id, { x: Math.min(a.x, b.x), y: Math.min(a.y, b.y), w: Math.abs(b.x - a.x), h: Math.abs(b.y - a.y), flipH: b.x < a.x || undefined, flipV: b.y < a.y || undefined });
      this.moveLive();
      return;
    }
    // Redimensionnement dans le repère de l'objet (qui peut être tourné) ; le coin opposé ne bouge pas.
    const e0 = g.e0;
    const th = ((e0.rot ?? 0) * Math.PI) / 180, cos = Math.cos(th), sin = Math.sin(th);
    const mx = p.x - g.x0, my = p.y - g.y0;
    const lx = mx * cos + my * sin, ly = -mx * sin + my * cos;
    let w = Math.max(8, e0.w + g.dx * lx), hh = Math.max(8, e0.h + g.dy * ly);
    if (!g.dx) w = e0.w;
    if (!g.dy) hh = e0.h;
    const keep = g.dx && g.dy && (ev.shiftKey !== (e0.type === 'image' || e0.type === 'media'));
    if (keep) {
      const k = Math.max(w / e0.w, hh / e0.h);
      w = Math.max(8, e0.w * k); hh = Math.max(8, e0.h * k);
    }
    const ax = (-g.dx * e0.w) / 2, ay = (-g.dy * e0.h) / 2;
    const c0x = e0.x + e0.w / 2, c0y = e0.y + e0.h / 2;
    const awx = c0x + ax * cos - ay * sin, awy = c0y + ax * sin + ay * cos;
    const bx = (g.dx * w) / 2, by = (g.dy * hh) / 2;
    const cx = awx + bx * cos - by * sin, cy = awy + bx * sin + by * cos;
    d.patchLive(g.id, { x: Math.round(cx - w / 2), y: Math.round(cy - hh / 2), w: Math.round(w), h: Math.round(hh) });
    this.moveLive();
  }

  /** Pendant un glisser : on déplace les nœuds existants plutôt que de tout redessiner. */
  private moveLive(): void {
    for (const e of this.deck.selected) {
      const n = this.slideEl?.querySelector<HTMLElement>(`.el[data-id="${e.id}"]`);
      if (!n) continue;
      const resized = n.offsetWidth !== Math.max(1, e.w) || n.offsetHeight !== Math.max(1, e.h) || e.type === 'shape';
      if (resized) { this.render(); return; }
      n.style.left = `${e.x}px`; n.style.top = `${e.y}px`;
      n.style.transform = e.rot ? `rotate(${e.rot}deg)` : '';
    }
    this.drawSelection();
  }

  private snap(start: Map<string, { x: number; y: number }>, dx: number, dy: number): { dx: number; dy: number } | null {
    const d = this.deck;
    const { w: W, h: H } = this.size;
    const sel = d.selected;
    if (!sel.length) return null;
    const x1 = Math.min(...sel.map((e) => start.get(e.id)!.x)) + dx, y1 = Math.min(...sel.map((e) => start.get(e.id)!.y)) + dy;
    const x2 = Math.max(...sel.map((e) => start.get(e.id)!.x + e.w)) + dx, y2 = Math.max(...sel.map((e) => start.get(e.id)!.y + e.h)) + dy;
    const xs = [0, W / 2, W], ys = [0, H / 2, H];
    for (const o of d.slide.elements) {
      if (d.sel.includes(o.id)) continue;
      xs.push(o.x, o.x + o.w / 2, o.x + o.w); ys.push(o.y, o.y + o.h / 2, o.y + o.h);
    }
    const thr = 6 / this.zoom;
    const best = (vals: number[], lines: number[]) => {
      let r: { off: number; at: number } | null = null;
      for (const v of vals) for (const l of lines) { const off = l - v; if (Math.abs(off) <= thr && (!r || Math.abs(off) < Math.abs(r.off))) r = { off, at: l }; }
      return r;
    };
    const bx = best([x1, (x1 + x2) / 2, x2], xs), by = best([y1, (y1 + y2) / 2, y2], ys);
    this.guides.replaceChildren();
    const z = this.zoom;
    if (bx) this.guides.append(h('div', { class: 'guide v', style: `left:${bx.at * z}px` }));
    if (by) this.guides.append(h('div', { class: 'guide h', style: `top:${by.at * z}px` }));
    return { dx: dx + (bx?.off ?? 0), dy: dy + (by?.off ?? 0) };
  }

  private up(ev: PointerEvent): void {
    clearTimeout(this.longPress);
    const g = this.drag;
    this.drag = null;
    this.guides.replaceChildren();
    if (!g) return;
    if (this.pressedAt && Date.now() - this.pressedAt < 1500) return;
    const d = this.deck;
    if (g.kind === 'marquee') {
      g.box.remove();
      if (!g.moved) return;
      const p = this.pt(ev);
      const x1 = Math.min(p.x, g.x0), y1 = Math.min(p.y, g.y0), x2 = Math.max(p.x, g.x0), y2 = Math.max(p.y, g.y0);
      const inside = d.slide.elements.filter((e) => e.x >= x1 && e.y >= y1 && e.x + e.w <= x2 && e.y + e.h <= y2).map((e) => e.id);
      d.sel = g.add ? [...new Set([...d.sel, ...inside])] : inside;
      this.drawSelection();
      this.hooks.changed();
      return;
    }
    if (g.kind === 'move' && !g.moved) {
      // Simple clic : un texte passe en édition au point cliqué ; une forme au deuxième clic.
      const e = g.hit ? d.el(g.hit) : undefined;
      if (e && d.sel.length === 1 && !ev.shiftKey && !ev.ctrlKey && !ev.metaKey && (e.type === 'text' || (e.type === 'shape' && g.wasSelected)))
        this.startEdit(e.id, { clientX: ev.clientX, clientY: ev.clientY });
      return;
    }
    d.flush();
    this.render();
    d.emit(false);
  }
  private endDrag(): void {
    clearTimeout(this.longPress);
    if (this.drag?.kind === 'marquee') this.drag.box.remove();
    this.drag = null;
    this.guides.replaceChildren();
    this.deck.flush();
  }

  private dbl(ev: MouseEvent): void {
    const id = this.hitEl(ev.target) ?? (ev.target as HTMLElement).closest<HTMLElement>('.sel-frame')?.dataset.id;
    if (id && id !== this.editingId) this.startEdit(id, ev);
  }
  private context(ev: MouseEvent): void {
    if (this.editingId && (ev.target as HTMLElement).closest('.txt-edit')) {
      // Menu du navigateur dans le texte (correcteur orthographique, copier-coller).
      return;
    }
    ev.preventDefault();
    if (this.pressedAt && Date.now() - this.pressedAt < 1500) return;
    const id = this.hitEl(ev.target) ?? (ev.target as HTMLElement).closest<HTMLElement>('.sel-frame')?.dataset.id ?? null;
    if (id && !this.deck.sel.includes(id)) { this.deck.sel = [id]; this.drawSelection(); this.hooks.changed(); }
    if (!id && this.deck.sel.length) { this.deck.sel = []; this.drawSelection(); this.hooks.changed(); }
    this.hooks.contextMenu(ev.clientX, ev.clientY);
  }

  /** Flèches du clavier : déplace la sélection (1 px avec Ctrl, 8 px sinon). */
  nudge(dx: number, dy: number): void {
    const d = this.deck;
    if (!d.sel.length) return;
    d.change($L('Déplacer'), () => { for (const e of d.selected) { e.x += dx; e.y += dy; } });
  }
}

/** Extrémités d'une ligne (le sens est donné par les retournements). */
export function ends(e: El): [{ x: number; y: number }, { x: number; y: number }] {
  const s = e as ShapeEl;
  const x1 = s.flipH ? e.x + e.w : e.x, y1 = s.flipV ? e.y + e.h : e.y;
  const x2 = s.flipH ? e.x : e.x + e.w, y2 = s.flipV ? e.y : e.y + e.h;
  return [{ x: x1, y: y1 }, { x: x2, y: y2 }];
}
