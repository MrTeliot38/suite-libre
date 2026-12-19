// Encre numérique : dessin au doigt, à la souris ou au stylet (avec pression).
// Utilisé pour les signatures et, plus tard, le dessin à main levée dans les 3 applications.
// SPDX-License-Identifier: MPL-2.0
import { store } from '@suite/platform';

interface Pt { x: number; y: number; p: number }

export class InkPad {
  readonly canvas: HTMLCanvasElement;
  private ctx: CanvasRenderingContext2D;
  private strokes: Pt[][] = [];
  private current: Pt[] | null = null;
  color = '#1a237e';
  width = 2.6;

  constructor(width: number, height: number) {
    this.canvas = document.createElement('canvas');
    const dpr = devicePixelRatio || 1;
    this.canvas.width = width * dpr;
    this.canvas.height = height * dpr;
    Object.assign(this.canvas.style, { width: `${width}px`, height: `${height}px`, touchAction: 'none' });
    this.canvas.className = 'ink-pad';
    this.ctx = this.canvas.getContext('2d')!;
    this.ctx.scale(dpr, dpr);
    this.ctx.lineCap = 'round';
    this.ctx.lineJoin = 'round';

    const pos = (e: PointerEvent): Pt => {
      const r = this.canvas.getBoundingClientRect();
      // Souris : pression fixe. Stylet : pression réelle. Doigt : souvent 0 ou 1, on normalise.
      const p = e.pointerType === 'pen' && e.pressure > 0 ? e.pressure : 0.5;
      return { x: e.clientX - r.left, y: e.clientY - r.top, p };
    };
    this.canvas.addEventListener('pointerdown', (e) => {
      this.canvas.setPointerCapture(e.pointerId);
      this.current = [pos(e)];
      this.strokes.push(this.current);
      this.redraw();
    });
    this.canvas.addEventListener('pointermove', (e) => {
      if (!this.current) return;
      // Les événements groupés améliorent la fluidité avec l'Apple Pencil et le S Pen.
      for (const ev of e.getCoalescedEvents?.() ?? [e]) this.current.push(pos(ev));
      this.redraw();
    });
    const end = () => { this.current = null; };
    this.canvas.addEventListener('pointerup', end);
    this.canvas.addEventListener('pointercancel', end);
  }

  get isEmpty(): boolean { return this.strokes.length === 0; }
  clear(): void { this.strokes = []; this.redraw(); }
  undo(): void { this.strokes.pop(); this.redraw(); }

  private redraw(): void {
    const { ctx } = this;
    ctx.clearRect(0, 0, this.canvas.width, this.canvas.height);
    ctx.strokeStyle = ctx.fillStyle = this.color;
    for (const s of this.strokes) {
      if (s.length === 1) {
        ctx.beginPath(); ctx.arc(s[0].x, s[0].y, this.width * s[0].p, 0, Math.PI * 2); ctx.fill();
        continue;
      }
      // Courbes lissées par points milieux, épaisseur selon la pression.
      for (let i = 1; i < s.length; i++) {
        const a = s[i - 1], b = s[i], m = { x: (a.x + b.x) / 2, y: (a.y + b.y) / 2 };
        ctx.lineWidth = this.width * (0.6 + b.p * 0.9);
        ctx.beginPath();
        const prev = i > 1 ? { x: (s[i - 2].x + a.x) / 2, y: (s[i - 2].y + a.y) / 2 } : a;
        ctx.moveTo(prev.x, prev.y);
        ctx.quadraticCurveTo(a.x, a.y, m.x, m.y);
        ctx.stroke();
      }
    }
  }

  /** Image PNG transparente, recadrée au plus près du tracé. */
  toPng(): string {
    const pts = this.strokes.flat();
    const pad = 6;
    const minX = Math.max(0, Math.min(...pts.map((p) => p.x)) - pad);
    const minY = Math.max(0, Math.min(...pts.map((p) => p.y)) - pad);
    const maxX = Math.max(...pts.map((p) => p.x)) + pad;
    const maxY = Math.max(...pts.map((p) => p.y)) + pad;
    const dpr = this.canvas.width / parseFloat(this.canvas.style.width);
    const out = document.createElement('canvas');
    out.width = (maxX - minX) * dpr;
    out.height = (maxY - minY) * dpr;
    out.getContext('2d')!.drawImage(this.canvas, minX * dpr, minY * dpr, out.width, out.height, 0, 0, out.width, out.height);
    return out.toDataURL('image/png');
  }
}

// ---------- Signatures enregistrées sur l'appareil uniquement ----------
export interface Signature { id: string; name: string; png: string; created: number }
const KEY = 'signatures';

export const signatures = {
  list: async (): Promise<Signature[]> => (await store.get<Signature[]>(KEY)) ?? [],
  async add(name: string, png: string): Promise<Signature> {
    const sig: Signature = { id: crypto.randomUUID(), name, png, created: Date.now() };
    await store.set(KEY, [...(await this.list()), sig]);
    return sig;
  },
  async remove(id: string): Promise<void> {
    await store.set(KEY, (await this.list()).filter((s) => s.id !== id));
  },
};
