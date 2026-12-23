// Volet des diapositives : miniatures numérotées, sélection multiple, glisser pour réordonner,
// menu (clic droit, appui long). À gauche sur grand écran, en bande horizontale sur téléphone.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { h } from '@suite/ui';
import type { Deck } from './doc';
import { SIZES } from './model';
import { slideTitle } from './a11y-check';
import { fitTexts, renderSlide } from './render';

export interface PanelHooks {
  contextMenu(x: number, y: number): void;
  /** Bouton « + » sous les miniatures. */
  add(): void;
}

export class SlidePanel {
  readonly el: HTMLElement;
  private list: HTMLElement;
  private thumbW = 168;
  private drag: { id: string; x0: number; y0: number; moved: boolean; over: number } | null = null;
  private longPress: number | undefined;
  private pressedAt = 0;
  private indicator = h('div', { class: 'drop-line' });

  constructor(public deck: Deck, private hooks: PanelHooks) {
    this.list = h('div', { class: 'thumbs', role: 'listbox', 'aria-label': $L('Diapositives'), tabindex: '0' });
    this.el = h('aside', { class: 'slide-panel' }, this.list,
      h('button', { class: 'thumb-add', title: $L('Nouvelle diapositive (Ctrl+M)'), 'aria-label': $L('Nouvelle diapositive'), onclick: () => hooks.add() }, '+'));
    this.list.addEventListener('pointerdown', (e) => this.down(e));
    this.list.addEventListener('pointermove', (e) => this.move(e));
    this.list.addEventListener('pointerup', (e) => this.up(e));
    this.list.addEventListener('pointercancel', () => { this.drag = null; this.indicator.remove(); clearTimeout(this.longPress); });
    this.list.addEventListener('contextmenu', (e) => {
      e.preventDefault();
      if (this.pressedAt && Date.now() - this.pressedAt < 1500) return;
      const id = this.idAt(e.target);
      if (id) this.pick(id, false, false);
      hooks.contextMenu(e.clientX, e.clientY);
    });
  }

  setDeck(d: Deck): void { this.deck = d; this.render(); }

  private idAt(t: EventTarget | null): string | null { return ((t as HTMLElement)?.closest?.('.thumb') as HTMLElement | null)?.dataset.id ?? null; }

  render(): void {
    const d = this.deck;
    const vertical = !this.el.classList.contains('horizontal');
    this.thumbW = vertical ? Math.max(100, this.el.clientWidth - 46) || 168 : 120;
    const { w } = SIZES[d.pres.size];
    const k = this.thumbW / w;
    let hiddenNo = 0;
    const items = d.pres.slides.map((s, i) => {
      if (s.hidden) hiddenNo++;
      const view = renderSlide(s, d.pres, { number: i + 1 });
      view.style.transform = `scale(${k})`;
      view.style.transformOrigin = '0 0';
      const box = h('div', { class: 'thumb-view', style: `width:${this.thumbW}px;height:${SIZES[d.pres.size].h * k}px` }, view);
      const active = i === d.cur;
      return h('div', { class: `thumb${active ? ' active' : ''}${d.slideSel.has(s.id) && d.slideSel.size > 1 ? ' picked' : ''}${s.hidden ? ' hidden-slide' : ''}`,
        'data-id': s.id, id: `th-${s.id}`, role: 'option', 'aria-selected': String(active), 'aria-label': $L('Diapositive {0}{1}, {2}', i + 1, s.hidden ? $L(' (masquée)') : '', slideTitle(s) || $L('sans titre')) },
      h('span', { class: 'thumb-no' }, String(i + 1), s.transition && s.transition.effect !== 'none' ? h('span', { class: 'thumb-fx', title: 'Transition' }, '★') : ''), box);
    });
    void hiddenNo;
    this.list.replaceChildren(...items);
    this.list.setAttribute('aria-activedescendant', `th-${d.slide.id}`);
    requestAnimationFrame(() => {
      for (const v of this.list.querySelectorAll<HTMLElement>('.slide')) fitTexts(v);
      this.list.querySelector('.thumb.active')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    });
  }

  /** Rafraîchit seulement la miniature de la diapositive active (pendant la saisie). */
  refreshCurrent(): void {
    const d = this.deck;
    const node = this.list.querySelector<HTMLElement>(`.thumb[data-id="${d.slide.id}"] .thumb-view`);
    if (!node) { this.render(); return; }
    const { w } = SIZES[d.pres.size];
    const view = renderSlide(d.slide, d.pres, { number: d.cur + 1 });
    view.style.transform = `scale(${this.thumbW / w})`;
    view.style.transformOrigin = '0 0';
    node.replaceChildren(view);
    requestAnimationFrame(() => fitTexts(view));
  }

  private pick(id: string, shift: boolean, ctrl: boolean): void {
    const d = this.deck;
    const i = d.pres.slides.findIndex((s) => s.id === id);
    if (ctrl) {
      if (!d.slideSel.size) d.slideSel.add(d.slide.id);
      if (d.slideSel.has(id) && d.slideSel.size > 1) d.slideSel.delete(id); else d.slideSel.add(id);
    } else if (shift) {
      const a = Math.min(i, d.cur), b = Math.max(i, d.cur);
      d.slideSel = new Set(d.pres.slides.slice(a, b + 1).map((s) => s.id));
    } else if (!d.slideSel.has(id)) d.slideSel.clear();
    if (i !== d.cur) {
      const keep = new Set(d.slideSel);
      d.go(i);
      d.slideSel = keep;
    }
    this.render();
  }

  private down(e: PointerEvent): void {
    const id = this.idAt(e.target);
    if (!id || e.button !== 0) return;
    this.pressedAt = 0;
    this.pick(id, e.shiftKey, e.ctrlKey || e.metaKey);
    this.drag = { id, x0: e.clientX, y0: e.clientY, moved: false, over: -1 };
    if (e.pointerType !== 'mouse') {
      clearTimeout(this.longPress);
      const x = e.clientX, y = e.clientY;
      this.longPress = window.setTimeout(() => {
        if (this.drag?.moved) return;
        this.drag = null;
        this.pressedAt = Date.now();
        this.hooks.contextMenu(x, y);
      }, 520);
    }
  }
  private move(e: PointerEvent): void {
    const g = this.drag;
    if (!g) return;
    const vertical = !this.el.classList.contains('horizontal');
    const dist = Math.hypot(e.clientX - g.x0, e.clientY - g.y0);
    if (!g.moved) {
      // Sur écran tactile, un glissement fait défiler le volet ; on réordonne après un appui maintenu.
      if (dist < 6) return;
      if (e.pointerType !== 'mouse') { clearTimeout(this.longPress); this.drag = null; return; }
      g.moved = true;
      this.list.setPointerCapture(e.pointerId);
    }
    const thumbs = [...this.list.querySelectorAll<HTMLElement>('.thumb')];
    let over = thumbs.length;
    for (let i = 0; i < thumbs.length; i++) {
      const r = thumbs[i].getBoundingClientRect();
      if (vertical ? e.clientY < r.top + r.height / 2 : e.clientX < r.left + r.width / 2) { over = i; break; }
    }
    g.over = over;
    const ref = thumbs[over];
    if (ref) this.list.insertBefore(this.indicator, ref); else this.list.append(this.indicator);
    const lr = this.list.getBoundingClientRect();
    if (vertical) { if (e.clientY < lr.top + 30) this.list.scrollTop -= 12; else if (e.clientY > lr.bottom - 30) this.list.scrollTop += 12; }
  }
  private up(_e: PointerEvent): void {
    clearTimeout(this.longPress);
    const g = this.drag;
    this.drag = null;
    this.indicator.remove();
    if (!g?.moved || g.over < 0) return;
    this.deck.moveSlides(g.over);
  }
}
