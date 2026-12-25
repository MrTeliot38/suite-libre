// Présentation ouverte : contenu, diapositive active, sélection et historique (annuler / rétablir).
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { newSlide, themeOf } from './design';
import { copyEls, reroute, withGroups } from './groups';
import { uid, type El, type LayoutKey, type Presentation, type Slide } from './model';

interface Step { label: string; before: string; after: string; cur: number }

export class Deck {
  pres: Presentation;
  cur = 0;
  /** Augmente à chaque modification du contenu (sert à savoir s'il reste des changements à enregistrer). */
  version = 0;
  /** Objets sélectionnés sur la diapositive active. */
  sel: string[] = [];
  /** Diapositives sélectionnées dans le volet (pour supprimer, dupliquer, masquer plusieurs à la fois). */
  slideSel = new Set<string>();
  /** Mode masque : les « diapositives » sont les dispositions, leur nombre et leur ordre ne changent pas. */
  fixed = false;
  private undoStack: Step[] = [];
  private redoStack: Step[] = [];
  private listeners = new Set<(structural: boolean) => void>();
  /** Instantané pris au début d'une modification en plusieurs temps (glisser, saisie). */
  private pending: { label: string; before: string; cur: number } | null = null;

  constructor(pres: Presentation) { this.pres = pres; }

  get slide(): Slide { return this.pres.slides[this.cur]; }
  get selected(): El[] { return this.slide.elements.filter((e) => this.sel.includes(e.id)); }
  el(id: string): El | undefined { return this.slide.elements.find((e) => e.id === id); }

  onChange(fn: (structural: boolean) => void): () => void { this.listeners.add(fn); return () => this.listeners.delete(fn); }
  emit(structural = false): void { for (const f of this.listeners) f(structural); }

  get canUndo(): boolean { return this.undoStack.length > 0; }
  get canRedo(): boolean { return this.redoStack.length > 0; }
  get undoLabel(): string { return this.undoStack.at(-1)?.label ?? ''; }

  private snap(): string { return JSON.stringify(this.pres); }

  /** Modifie la présentation en une étape d'annulation. */
  change(label: string, fn: (p: Presentation) => void, structural = false): void {
    this.flush();
    const before = this.snap();
    const cur = this.cur;
    fn(this.pres);
    if (this.slide) reroute(this.slide);
    const after = this.snap();
    if (after === before) return;
    this.version++;
    this.undoStack.push({ label, before, after, cur });
    if (this.undoStack.length > 200) this.undoStack.shift();
    this.redoStack = [];
    this.emit(structural);
  }
  /** Début d'une modification continue (glisser, redimensionner, saisir) : une seule étape à la fin. */
  begin(label: string): void { if (!this.pending) this.pending = { label, before: this.snap(), cur: this.cur }; }
  /** Fin de la modification continue. */
  flush(): void {
    const p = this.pending;
    if (!p) return;
    this.pending = null;
    const after = this.snap();
    if (after === p.before) return;
    this.undoStack.push({ label: p.label, before: p.before, after, cur: p.cur });
    this.redoStack = [];
  }

  undo(): void {
    this.flush();
    const s = this.undoStack.pop();
    if (!s) return;
    this.redoStack.push(s);
    this.restore(s.before, s.cur);
  }
  redo(): void {
    const s = this.redoStack.pop();
    if (!s) return;
    this.undoStack.push(s);
    this.restore(s.after, s.cur);
  }
  private restore(json: string, cur: number): void {
    this.version++;
    this.pres = JSON.parse(json) as Presentation;
    this.cur = Math.max(0, Math.min(cur, this.pres.slides.length - 1));
    this.sel = this.sel.filter((id) => this.el(id));
    this.emit(true);
  }

  go(i: number): void {
    const n = Math.max(0, Math.min(i, this.pres.slides.length - 1));
    if (n === this.cur) return;
    this.flush();
    this.cur = n;
    this.sel = [];
    this.emit(true);
  }
  select(ids: string[]): void { this.sel = ids; this.emit(false); }

  // ---------- Diapositives ----------
  addSlide(layout?: LayoutKey, at = this.cur + 1): void {
    if (this.fixed) return;
    // Après la diapositive de titre, PowerPoint propose « Titre et contenu » ; sinon la même disposition que la diapositive active.
    const l = layout ?? (this.slide?.layout === 'title' ? 'titleContent' : this.slide?.layout ?? 'titleContent');
    this.change($L('Nouvelle diapositive'), (p) => { p.slides.splice(at, 0, newSlide(l, p.size, themeOf(p))); }, true);
    this.cur = at;
    this.sel = [];
    this.emit(true);
  }
  /** Indices des diapositives visées : la sélection du volet si elle contient la diapositive active, sinon celle-ci. */
  targets(): number[] {
    const ids = this.slideSel.size > 1 && this.slideSel.has(this.slide.id) ? this.slideSel : new Set([this.slide.id]);
    return this.pres.slides.map((s, i) => (ids.has(s.id) ? i : -1)).filter((i) => i >= 0);
  }
  duplicateSlides(): void {
    if (this.fixed) return;
    const idx = this.targets();
    const last = idx.at(-1)!;
    this.change($L('Dupliquer la diapositive'), (p) => {
      const copies = idx.map((i) => cloneSlide(p.slides[i]));
      p.slides.splice(last + 1, 0, ...copies);
    }, true);
    this.cur = last + 1;
    this.slideSel.clear();
    this.sel = [];
    this.emit(true);
  }
  deleteSlides(): void {
    if (this.fixed) return;
    const idx = this.targets();
    if (idx.length >= this.pres.slides.length) {
      // Une présentation garde toujours au moins une diapositive.
      this.change($L('Supprimer la diapositive'), (p) => { p.slides = [newSlide('title', p.size, themeOf(p))]; this.cur = 0; }, true);
    } else {
      this.change(idx.length > 1 ? $L('Supprimer les diapositives') : $L('Supprimer la diapositive'), (p) => { p.slides = p.slides.filter((_, i) => !idx.includes(i)); this.cur = Math.min(idx[0], p.slides.length - 1); }, true);
    }
    this.slideSel.clear();
    this.sel = [];
    this.emit(true);
  }
  moveSlides(to: number): void {
    if (this.fixed) return;
    const idx = this.targets();
    const ids = idx.map((i) => this.pres.slides[i].id);
    const curId = this.slide.id;
    this.change($L('Déplacer la diapositive'), (p) => {
      const moving = idx.map((i) => p.slides[i]);
      const before = idx.filter((i) => i < to).length;
      const rest = p.slides.filter((_, i) => !idx.includes(i));
      rest.splice(Math.max(0, Math.min(rest.length, to - before)), 0, ...moving);
      p.slides = rest;
    }, true);
    this.cur = this.pres.slides.findIndex((s) => s.id === curId);
    this.slideSel = new Set(ids.length > 1 ? ids : []);
    this.emit(true);
  }

  // ---------- Objets ----------
  addElement(e: El, label: string): void {
    this.change(label, () => { this.slide.elements.push(e); });
    this.sel = [e.id];
    this.emit(false);
  }
  update(id: string, patch: Partial<El>, label: string): void {
    this.change(label, () => {
      const e = this.el(id);
      if (e) Object.assign(e, patch);
    });
  }
  /** Modifie tous les objets sélectionnés. */
  updateSel(fn: (e: El) => void, label: string): void {
    this.change(label, () => { for (const e of this.selected) fn(e); });
  }
  /** Ajoute des copies d'objets à la diapositive active et les sélectionne. */
  addCopies(els: El[], label: string, shift = 0, diagrams?: Slide['diagrams']): void {
    const c = copyEls(els, diagrams);
    for (const e of c.els) { e.x += shift; e.y += shift; if (e.type === 'text') delete e.ph; }
    this.change(label, () => { this.slide.elements.push(...c.els); if (c.diagrams) this.slide.diagrams = { ...this.slide.diagrams, ...c.diagrams }; });
    this.sel = c.els.map((e) => e.id);
    this.emit(false);
  }
  /** Sélectionne des objets avec leurs groupes entiers. */
  pick(ids: string[]): void { this.sel = withGroups(this.slide.elements, ids); }
  /** Modification directe, sans étape d'annulation propre (à encadrer par begin/flush). */
  patchLive(id: string, patch: Partial<El>): void {
    this.version++;
    const e = this.el(id);
    if (e) Object.assign(e, patch);
    if (!('html' in patch)) reroute(this.slide);
  }
  removeSel(): void {
    const ids = new Set(this.sel);
    if (!ids.size) return;
    this.change($L('Supprimer'), () => { this.slide.elements = this.slide.elements.filter((e) => !ids.has(e.id)); });
    this.sel = [];
    this.emit(false);
  }
  /** Premier plan, arrière-plan, avancer, reculer. */
  order(dir: 'front' | 'back' | 'forward' | 'backward'): void {
    const ids = new Set(this.sel);
    if (!ids.size) return;
    this.change($L('Organiser'), () => {
      const els = this.slide.elements;
      const sel = els.filter((e) => ids.has(e.id));
      const rest = els.filter((e) => !ids.has(e.id));
      if (dir === 'front') this.slide.elements = [...rest, ...sel];
      else if (dir === 'back') this.slide.elements = [...sel, ...rest];
      else {
        const arr = [...els];
        const step = dir === 'forward' ? 1 : -1;
        const order = dir === 'forward' ? [...arr.keys()].reverse() : [...arr.keys()];
        for (const i of order) {
          if (!ids.has(arr[i].id)) continue;
          const j = i + step;
          if (j < 0 || j >= arr.length || ids.has(arr[j].id)) continue;
          [arr[i], arr[j]] = [arr[j], arr[i]];
        }
        this.slide.elements = arr;
      }
    });
  }
}

export function cloneSlide(s: Slide): Slide {
  const c = structuredClone(s);
  c.id = uid('s');
  const copy = copyEls(c.elements, c.diagrams);
  c.elements = copy.els;
  if (copy.diagrams) c.diagrams = copy.diagrams; else delete c.diagrams;
  return c;
}
