// Règles horizontale et verticale, comme dans Word.
// - Zones grises : marges de la page ; on les fait glisser pour changer les marges.
// - Marqueurs : retrait de 1re ligne (▽), retrait négatif (△), retrait gauche (▭), retrait droit (△).
// - Taquets de tabulation : un clic sur la règle en pose un (type choisi dans le coin), on les fait glisser,
//   et on les retire en les tirant hors de la règle. Double-clic : boîte « Tabulations ».
// Alt pendant le glissement : réglage fin, sans aimantation.
// SPDX-License-Identifier: MPL-2.0
import { $L, dec } from '@suite/ui/i18n';
import type { Editor } from '@tiptap/core';
import { h } from '@suite/ui';
import { MM_PX, type Margins, type PageGeometry, type PageSettings } from './page';
import { DEFAULT_TAB_MM, indentsOf, parseTabs, type TabAlign, type TabStop } from './editor';

export interface RulerHost {
  editor: Editor;
  workspace: HTMLElement;
  pageEl: HTMLElement;
  root: HTMLElement;
  settings(): PageSettings;
  /** Géométrie de la page affichée (la première est 0). */
  geometry(page: number): PageGeometry;
  active(): boolean;
  setMargins(m: Margins): void;
  openParagraph(): void;
  openTabs(): void;
}

const T = 22; // épaisseur des règles
const cm = (mm: number) => `${dec((mm / 10).toFixed(2))} cm`;
const TAB_NAMES: Record<TabAlign, string> = { left: $L('gauche'), center: $L('centrée'), right: $L('droite'), decimal: $L('décimale') };
const TAB_ICON: Record<TabAlign, string> = {
  left: '<path d="M4 2v8h7"/>',
  center: '<path d="M7 2v8M2 10h10"/>',
  right: '<path d="M10 2v8H3"/>',
  decimal: '<path d="M6 2v8M1 10h10"/><circle cx="10" cy="6" r="1.2" fill="currentColor" stroke="none"/>',
};
const svg = (inner: string, w = 14, hgt = 12) =>
  `<svg width="${w}" height="${hgt}" viewBox="0 0 ${w} ${hgt}" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true">${inner}</svg>`;

type Kind = 'first' | 'hanging' | 'left' | 'right' | 'tab' | 'margin-left' | 'margin-right' | 'margin-top' | 'margin-bottom' | 'new-tab';

interface Frame {
  sheet: DOMRect; scale: number; g: PageGeometry;
  /** Bords (écran) de la colonne de texte du paragraphe courant : origine des retraits et des taquets. */
  originX: number; rightX: number;
  block: { pos: number; attrs: Record<string, unknown> } | null;
}

export class Rulers {
  private hr = h('div', { class: 'ruler ruler-h', 'aria-hidden': 'true' });
  private vr = h('div', { class: 'ruler ruler-v', 'aria-hidden': 'true' });
  private hc = h('canvas', {}) as HTMLCanvasElement;
  private vc = h('canvas', {}) as HTMLCanvasElement;
  private marks = h('div', { class: 'ruler-marks' });
  private corner: HTMLButtonElement;
  private guide = h('div', { class: 'ruler-guide', hidden: true });
  private tip = h('div', { class: 'ruler-tip', hidden: true });
  private tabType: TabAlign = 'left';
  private frame: Frame | null = null;
  private raf = 0;
  private dragging = false;
  private on: boolean;

  constructor(private host: RulerHost) {
    this.on = localStorage.getItem('texte.ruler') !== '0';
    this.corner = h('button', { class: 'ruler-corner', onclick: () => this.cycleTab() }) as HTMLButtonElement;
    this.hr.append(this.hc, this.marks);
    this.vr.append(this.vc);
    host.root.append(this.hr, this.vr, this.corner, this.guide, this.tip);
    this.cycleTab(this.tabType);
    this.hr.addEventListener('pointerdown', (e) => this.downH(e));
    this.vr.addEventListener('pointerdown', (e) => this.downV(e));
    this.hr.addEventListener('dblclick', (e) => {
      const t = (e.target as HTMLElement).closest<HTMLElement>('.rm');
      if (t?.dataset.kind === 'tab') host.openTabs(); else if (t) host.openParagraph();
    });
    host.workspace.addEventListener('scroll', () => this.schedule(), { passive: true });
    new ResizeObserver(() => this.schedule()).observe(host.workspace);
    host.editor.on('selectionUpdate', () => this.schedule());
    host.editor.on('transaction', () => this.schedule());
    window.addEventListener('resize', () => this.schedule());
    this.schedule();
  }

  get visible(): boolean { return this.on; }
  toggle(on = !this.on): void {
    this.on = on;
    localStorage.setItem('texte.ruler', on ? '1' : '0');
    this.schedule();
  }
  schedule(): void {
    cancelAnimationFrame(this.raf);
    this.raf = requestAnimationFrame(() => this.update());
  }

  private cycleTab(set?: TabAlign): void {
    const order: TabAlign[] = ['left', 'center', 'right', 'decimal'];
    this.tabType = set ?? order[(order.indexOf(this.tabType) + 1) % order.length];
    this.corner.innerHTML = svg(TAB_ICON[this.tabType]);
    this.corner.title = $L('Tabulation {0} — cliquez pour changer de type, puis cliquez sur la règle pour poser un taquet', TAB_NAMES[this.tabType]);
    this.corner.setAttribute('aria-label', $L('Type de tabulation : {0}', TAB_NAMES[this.tabType]));
  }

  // ---------- Géométrie ----------
  private computeFrame(): Frame | null {
    const { editor, pageEl, workspace } = this.host;
    const sheets = [...pageEl.querySelectorAll<HTMLElement>('.pg-sheet')];
    if (!sheets.length) return null;
    let point: { x: number; y: number } | null = null;
    try {
      const c = editor.view.coordsAtPos(editor.state.selection.head);
      point = { x: (c.left + c.right) / 2, y: (c.top + c.bottom) / 2 };
    } catch { /* sélection hors du document affiché */ }
    const wr = workspace.getBoundingClientRect();
    const rects = sheets.map((s) => s.getBoundingClientRect());
    let i = point ? rects.findIndex((r) => point!.y >= r.top - 1 && point!.y <= r.bottom + 1 && point!.x >= r.left - 1 && point!.x <= r.right + 1) : -1;
    if (i < 0 || rects[i].bottom < wr.top || rects[i].top > wr.bottom) {
      // Curseur hors de vue : la page la plus visible.
      let best = 0;
      rects.forEach((r, k) => {
        const vis = Math.min(r.bottom, wr.bottom) - Math.max(r.top, wr.top);
        if (vis > best) { best = vis; i = k; }
      });
      if (i < 0) i = 0;
    }
    const sheet = rects[i], g = this.host.geometry(i);
    const scale = sheet.width / g.pageW;
    let originX = sheet.left + g.mLeft * scale, rightX = sheet.right - g.mRight * scale;
    let block: Frame['block'] = null;
    const $from = editor.state.selection.$from;
    const parent = $from.parent;
    if (parent.type.name === 'paragraph' || parent.type.name === 'heading') {
      const pos = $from.before();
      const dom = editor.view.nodeDOM(pos) as HTMLElement | null;
      if (dom instanceof HTMLElement) {
        const r = dom.getBoundingClientRect();
        const cs = getComputedStyle(dom);
        // Les coordonnées viennent de la page du curseur : on ne recale que si le paragraphe y est.
        if (r.top < sheet.bottom && r.bottom > sheet.top) {
          originX = r.left - (parseFloat(cs.marginLeft) || 0) * scale;
          rightX = r.right + (parseFloat(cs.marginRight) || 0) * scale;
        }
        block = { pos, attrs: parent.attrs };
      }
    }
    return { sheet, scale, g, originX, rightX, block };
  }

  private update(): void {
    const show = this.on && this.host.active();
    this.host.root.classList.toggle('rulers-on', show);
    for (const el of [this.hr, this.vr, this.corner]) el.hidden = !show;
    if (!show) return;
    const wr = this.host.workspace.getBoundingClientRect();
    Object.assign(this.hr.style, { left: `${wr.left}px`, top: `${wr.top - T}px`, width: `${wr.width}px`, height: `${T}px` });
    Object.assign(this.vr.style, { left: `${wr.left - T}px`, top: `${wr.top}px`, width: `${T}px`, height: `${wr.height}px` });
    Object.assign(this.corner.style, { left: `${wr.left - T}px`, top: `${wr.top - T}px`, width: `${T}px`, height: `${T}px` });
    if (this.dragging) return;
    this.frame = this.computeFrame();
    this.drawH(wr);
    this.drawV(wr);
    this.placeMarks(wr);
  }

  private colors() {
    const cs = getComputedStyle(document.documentElement);
    const v = (n: string, d: string) => cs.getPropertyValue(n).trim() || d;
    const dark = document.documentElement.dataset.theme === 'dark' || (document.documentElement.dataset.theme !== 'light' && matchMedia('(prefers-color-scheme: dark)').matches);
    return { bg: v('--bg-chrome', '#f3f4f7'), margin: dark ? '#3a3f4b' : '#c9ced8', text: dark ? '#e9ebf0' : '#ffffff', ink: v('--text-muted', '#555'), line: v('--border', '#ccc') };
  }
  private prep(c: HTMLCanvasElement, w: number, hgt: number): CanvasRenderingContext2D {
    const dpr = devicePixelRatio || 1;
    if (c.width !== Math.round(w * dpr) || c.height !== Math.round(hgt * dpr)) {
      c.width = Math.round(w * dpr); c.height = Math.round(hgt * dpr);
      c.style.width = `${w}px`; c.style.height = `${hgt}px`;
    }
    const ctx = c.getContext('2d')!;
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    ctx.clearRect(0, 0, w, hgt);
    return ctx;
  }

  /** Graduations : chiffres tous les centimètres depuis la marge, traits aux demi- et quarts de centimètre. */
  private ticks(ctx: CanvasRenderingContext2D, from: number, to: number, zero: number, scale: number, horizontal: boolean, ink: string): void {
    const step = 2.5 * MM_PX * scale; // 0,25 cm
    if (step < 2) return;
    ctx.fillStyle = ink; ctx.strokeStyle = ink;
    ctx.font = '9px system-ui, sans-serif';
    ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
    const first = Math.ceil((from - zero) / step), last = Math.floor((to - zero) / step);
    const everyCm = step * 4 < 18 ? 2 : 1; // zoom très réduit : un chiffre sur deux
    for (let k = first; k <= last; k++) {
      const p = Math.round(zero + k * step) + 0.5;
      if (k % 4 === 0) {
        if (k === 0) continue;
        const n = Math.abs(k / 4);
        if (n % everyCm) continue;
        if (horizontal) ctx.fillText(String(n), p, T / 2 + 1);
        else { ctx.save(); ctx.translate(T / 2, p); ctx.fillText(String(n), 0, 0); ctx.restore(); }
      } else {
        const len = k % 2 === 0 ? 6 : 3;
        ctx.beginPath();
        if (horizontal) { ctx.moveTo(p, T / 2 - len / 2); ctx.lineTo(p, T / 2 + len / 2); }
        else { ctx.moveTo(T / 2 - len / 2, p); ctx.lineTo(T / 2 + len / 2, p); }
        ctx.lineWidth = 1; ctx.stroke();
      }
    }
  }

  private drawH(wr: DOMRect): void {
    const ctx = this.prep(this.hc, wr.width, T);
    const c = this.colors();
    ctx.fillStyle = c.bg; ctx.fillRect(0, 0, wr.width, T);
    const f = this.frame;
    if (!f) return;
    const x = (sx: number) => sx - wr.left;
    const s = f.sheet, tl = s.left + f.g.mLeft * f.scale, tr = s.right - f.g.mRight * f.scale;
    ctx.fillStyle = c.margin; ctx.fillRect(x(s.left), 3, s.width, T - 6);
    ctx.fillStyle = c.text; ctx.fillRect(x(tl), 3, tr - tl, T - 6);
    this.ticks(ctx, x(s.left), x(s.right), x(tl), f.scale, true, c.ink);
    // Taquets par défaut (tous les 1,25 cm après le dernier taquet posé) : petits traits en bas.
    if (f.block) {
      const tabs = parseTabs(f.block.attrs.tabs);
      const def = DEFAULT_TAB_MM * MM_PX * f.scale;
      const startMm = tabs.length ? tabs[tabs.length - 1].pos : 0;
      ctx.fillStyle = c.ink;
      for (let p = f.originX + (Math.floor(startMm / DEFAULT_TAB_MM) + 1) * def; p < f.rightX; p += def) ctx.fillRect(Math.round(x(p)), T - 5, 1, 3);
    }
  }

  private drawV(wr: DOMRect): void {
    const ctx = this.prep(this.vc, T, wr.height);
    const c = this.colors();
    ctx.fillStyle = c.bg; ctx.fillRect(0, 0, T, wr.height);
    const f = this.frame;
    if (!f) return;
    const y = (sy: number) => sy - wr.top;
    const s = f.sheet, tt = s.top + f.g.mTop * f.scale, tb = s.bottom - f.g.mBottom * f.scale;
    ctx.fillStyle = c.margin; ctx.fillRect(3, y(s.top), T - 6, s.height);
    ctx.fillStyle = c.text; ctx.fillRect(3, y(tt), T - 6, tb - tt);
    this.ticks(ctx, y(s.top), y(s.bottom), y(tt), f.scale, false, c.ink);
  }

  private placeMarks(wr: DOMRect): void {
    this.marks.replaceChildren();
    const f = this.frame;
    if (!f?.block) return;
    const i = indentsOf(f.block.attrs);
    const px = (mm: number) => mm * MM_PX * f.scale;
    const at = (kind: Kind, sx: number, cls: string, inner: string, title: string, extra: Record<string, string> = {}) => {
      const m = h('div', { class: `rm rm-${cls}`, title, 'data-kind': kind, ...extra });
      m.innerHTML = inner;
      m.style.left = `${sx - wr.left}px`;
      this.marks.append(m);
    };
    const down = '<path d="M1 1h10v3L6 8 1 4z" fill="var(--ruler-mark)"/>';
    const up = '<path d="M1 8h10V5L6 1 1 5z" fill="var(--ruler-mark)"/>';
    at('first', f.originX + px(i.left + i.first), 'first', svg(down, 12, 9), $L('Retrait de 1re ligne : {0}', cm(i.left + i.first)));
    at('hanging', f.originX + px(i.left), 'hanging', svg(up, 12, 9), $L('Retrait négatif : {0}', cm(i.left)));
    at('left', f.originX + px(i.left), 'left', svg('<rect x="1" y="1" width="10" height="5" fill="var(--ruler-mark)"/>', 12, 7), $L('Retrait gauche : {0}', cm(i.left)));
    at('right', f.rightX - px(i.right), 'right', svg(up, 12, 9), $L('Retrait droit : {0}', cm(i.right)));
    parseTabs(f.block.attrs.tabs).forEach((t, k) =>
      at('tab', f.originX + px(t.pos), 'tab', svg(TAB_ICON[t.align]), $L('Tabulation {0} : {1} — glissez hors de la règle pour la retirer', TAB_NAMES[t.align], cm(t.pos)), { 'data-index': String(k) }));
  }

  // ---------- Glisser-déposer ----------
  private showGuide(vertical: boolean, at: number, text: string, px: number, py: number): void {
    const wr = this.host.workspace.getBoundingClientRect();
    this.guide.hidden = false;
    this.guide.className = `ruler-guide ${vertical ? 'v' : 'h'}`;
    Object.assign(this.guide.style, vertical
      ? { left: `${at}px`, top: `${wr.top}px`, height: `${wr.height}px`, width: '0' }
      : { top: `${at}px`, left: `${wr.left}px`, width: `${wr.width}px`, height: '0' });
    this.tip.hidden = false;
    this.tip.textContent = text;
    this.tip.style.left = `${Math.min(px + 12, innerWidth - 200)}px`;
    this.tip.style.top = `${py + 14}px`;
  }
  private hideGuide(): void { this.guide.hidden = true; this.tip.hidden = true; }

  private drag(e: PointerEvent, el: HTMLElement, move: (ev: PointerEvent) => void, end: (ev: PointerEvent, cancelled: boolean) => void): void {
    e.preventDefault();
    this.dragging = true;
    el.setPointerCapture(e.pointerId);
    const mv = (ev: PointerEvent) => move(ev);
    const up = (ev: PointerEvent) => {
      el.removeEventListener('pointermove', mv);
      el.removeEventListener('pointerup', up);
      el.removeEventListener('pointercancel', up);
      this.dragging = false;
      this.hideGuide();
      end(ev, ev.type === 'pointercancel');
      this.schedule();
    };
    el.addEventListener('pointermove', mv);
    el.addEventListener('pointerup', up);
    el.addEventListener('pointercancel', up);
    move(e);
  }

  private downH(e: PointerEvent): void {
    const f = this.frame;
    if (!f || e.button > 0) return;
    const { editor } = this.host;
    const mmPx = MM_PX * f.scale;
    const snap = (mm: number, ev: PointerEvent, grid = 2.5) => (ev.altKey ? Math.round(mm * 10) / 10 : Math.round(mm / grid) * grid);
    const target = (e.target as HTMLElement).closest<HTMLElement>('.rm');
    const kind = (target?.dataset.kind as Kind | undefined) ?? null;
    const s = f.sheet, tl = s.left + f.g.mLeft * f.scale, tr = s.right - f.g.mRight * f.scale;
    const m = this.host.settings().margins;
    const textMm = (f.g.textW) / MM_PX;

    if (kind && f.block) {
      const i0 = indentsOf(f.block.attrs);
      const tabs0 = parseTabs(f.block.attrs.tabs);
      const idx = Number(target!.dataset.index);
      let result: (() => void) | null = null;
      target!.classList.add('dragging');
      this.drag(e, this.hr, (ev) => {
        const mm = snap((ev.clientX - f.originX) / mmPx, ev);
        const x = f.originX + mm * mmPx;
        target!.style.left = `${x - this.hr.getBoundingClientRect().left}px`;
        const clampL = (v: number) => Math.max(-m.left, Math.min(textMm - 10, v));
        if (kind === 'first') {
          const abs = clampL(mm);
          this.showGuide(true, f.originX + abs * mmPx, $L('Retrait de 1re ligne : {0}', cm(abs)), ev.clientX, ev.clientY);
          result = () => editor.chain().focus().setIndents({ first: abs - i0.left }).run();
        } else if (kind === 'hanging' || kind === 'left') {
          const left = clampL(mm);
          // Le rectangle entraîne la 1re ligne avec lui ; le triangle du bas la laisse en place.
          const first = kind === 'left' ? i0.first : i0.left + i0.first - left;
          this.showGuide(true, f.originX + left * mmPx, `${kind === 'left' ? $L('Retrait gauche') : $L('Retrait négatif')} : ${cm(left)}`, ev.clientX, ev.clientY);
          result = () => editor.chain().focus().setIndents({ left, first }).run();
        } else if (kind === 'right') {
          const fromRight = snap((f.rightX - ev.clientX) / mmPx, ev);
          const right = Math.max(-m.right, Math.min(textMm - 10, fromRight));
          target!.style.left = `${f.rightX - right * mmPx - this.hr.getBoundingClientRect().left}px`;
          this.showGuide(true, f.rightX - right * mmPx, $L('Retrait droit : {0}', cm(right)), ev.clientX, ev.clientY);
          result = () => editor.chain().focus().setIndents({ right }).run();
        } else if (kind === 'tab') {
          const away = Math.abs(ev.clientY - (this.hr.getBoundingClientRect().top + T / 2)) > T * 1.5;
          target!.classList.toggle('removing', away);
          const pos = Math.max(0, mm);
          this.showGuide(true, f.originX + pos * mmPx, away ? $L('Relâchez pour retirer la tabulation') : $L('Tabulation {0} : {1}', TAB_NAMES[tabs0[idx].align], cm(pos)), ev.clientX, ev.clientY);
          result = () => {
            const list = tabs0.filter((_, k) => k !== idx);
            if (!away) list.push({ ...tabs0[idx], pos });
            editor.chain().focus().setTabStops(list).run();
          };
        }
      }, (_ev, cancelled) => { if (!cancelled) result?.(); });
      return;
    }

    // Marges : on attrape la zone grise.
    if (e.clientX >= s.left - 4 && e.clientX < tl + 3 || e.clientX > tr - 3 && e.clientX <= s.right + 4) {
      const left = e.clientX < (tl + tr) / 2;
      let value = left ? m.left : m.right;
      this.drag(e, this.hr, (ev) => {
        // On suit le déplacement depuis le point saisi (la zone grise entière sert de poignée).
        const raw = (left ? m.left : m.right) + (left ? ev.clientX - e.clientX : e.clientX - ev.clientX) / mmPx;
        const other = left ? m.right : m.left;
        value = Math.max(0, Math.min(f.g.pageW / MM_PX - other - 10, ev.altKey ? Math.round(raw * 10) / 10 : Math.round(raw)));
        const at = left ? s.left + value * mmPx : s.right - value * mmPx;
        this.showGuide(true, at, `${left ? $L('Marge de gauche') : $L('Marge de droite')} : ${cm(value)}`, ev.clientX, ev.clientY);
      }, (_ev, cancelled) => { if (!cancelled) this.host.setMargins({ ...m, [left ? 'left' : 'right']: value }); });
      return;
    }

    // Zone de texte : nouveau taquet du type choisi dans le coin.
    if (f.block && e.clientX > tl && e.clientX < tr) {
      const tabs0 = parseTabs(f.block.attrs.tabs);
      let pos = 0, away = false;
      this.drag(e, this.hr, (ev) => {
        pos = Math.max(0, snap((ev.clientX - f.originX) / mmPx, ev));
        away = Math.abs(ev.clientY - (this.hr.getBoundingClientRect().top + T / 2)) > T * 1.5;
        this.showGuide(true, f.originX + pos * mmPx, away ? $L('Relâchez pour annuler') : $L('Tabulation {0} : {1}', TAB_NAMES[this.tabType], cm(pos)), ev.clientX, ev.clientY);
      }, (_ev, cancelled) => {
        if (cancelled || away || pos <= 0) return;
        const list: TabStop[] = tabs0.filter((t) => Math.abs(t.pos - pos) > 0.5);
        list.push({ pos, align: this.tabType, leader: 'none' });
        editor.chain().focus().setTabStops(list).run();
      });
    }
  }

  private downV(e: PointerEvent): void {
    const f = this.frame;
    if (!f || e.button > 0) return;
    const s = f.sheet, mmPx = MM_PX * f.scale;
    const tt = s.top + f.g.mTop * f.scale, tb = s.bottom - f.g.mBottom * f.scale;
    const m = this.host.settings().margins;
    const top = e.clientY < (tt + tb) / 2;
    if (!(top ? e.clientY >= s.top - 4 && e.clientY < tt + 3 : e.clientY > tb - 3 && e.clientY <= s.bottom + 4)) return;
    let value = top ? m.top : m.bottom;
    this.drag(e, this.vr, (ev) => {
      const raw = (top ? m.top : m.bottom) + (top ? ev.clientY - e.clientY : e.clientY - ev.clientY) / mmPx;
      const other = top ? m.bottom : m.top;
      value = Math.max(0, Math.min(f.g.pageH / MM_PX - other - 20, ev.altKey ? Math.round(raw * 10) / 10 : Math.round(raw)));
      const at = top ? s.top + value * mmPx : s.bottom - value * mmPx;
      this.showGuide(false, at, `${top ? $L('Marge du haut') : $L('Marge du bas')} : ${cm(value)}`, ev.clientX, ev.clientY);
    }, (_ev, cancelled) => { if (!cancelled) this.host.setMargins({ ...m, [top ? 'top' : 'bottom']: value }); });
  }
}
