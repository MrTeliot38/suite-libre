// Diapo : application principale (ruban, volet des diapositives, zone d'édition, notes, fichiers, diaporama).
// SPDX-License-Identifier: MPL-2.0
import '@suite/ui';
import './fonts';
import './diapo.css';
import { askText, accessibilityDialog, announce, Shell, Ribbon, h, icon, openBackstage, openDialog, toast, applyTheme, getTheme, APP_COLORS, createCommandSearch,
  offerInstall, offerUpdates, quitApp, DocTabs, openMenu, type RibbonTab, type BackstageItem, type IconNode, type MenuControl,
} from '@suite/ui';
import { receiveSystemFiles, openFile, saveFile, store, canSaveInPlace, setGestureFallback, persistStorage, isIOS, type FileType } from '@suite/platform';
import * as I from 'lucide';
import type { ChainedCommands } from '@tiptap/core';
import { Deck, cloneSlide } from './doc';
import { FONTS, FONT_SIZES, LAYOUTS, THEMES, applyLayout, slideBg, themeOf } from './design';
import { SIZES, isTextual, plainText, uid, type Anim, type Background, type El, type LayoutKey, type MediaEl, type PicEl, type Presentation, type ShapeEl, type ShapeKind, type Slide, type SlideSize, type TableEl, type TextEl, type Transition, type ChartEl, emptyHtml } from './model';
import { SlideEditor } from './editor';
import { SlidePanel } from './panel';
import { Slideshow, animateIn } from './show';
import { Mic, NARRATION, Narrator, isNarration, micError, recorderBox, type Take } from './voice';
import { SHAPE_GROUPS, isLine, shapeLabel, shapePath } from './shapes';
import { htmlState, transformHtml } from './text';
import { TEMPLATES } from './templates';
import { loadPicture, pickImage } from './media';
import { audioIcon, avExt, avMime, getAv, isAvFile, loadDraftAv, pickAv, probeAv, putAv, saveDraftAv, timeText } from './av';
import { createPictureTools } from './picture-tools';
import { CHART_KINDS, chartSources, chartSummary, fromGrid, sampleChart, toGrid, type ChartKind } from './chart';
import { buildPrint, slidesToImages, type PrintMode } from './export';
import { readPptx, writePptx } from './pptx';
import { readOdp, writeOdp } from './odp';
import { checkDeck, describeObject, slideTitle } from './a11y-check';
import { listLibrary, putLibrary, readLibrary, removeLibrary, formatDate, formatSize } from './library';

type SaveFormat = 'pptx' | 'odp';
const TYPES: Record<SaveFormat, FileType> = {
  pptx: { description: 'Présentation PowerPoint', mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', extensions: ['.pptx'] },
  odp: { description: 'Présentation OpenDocument', mime: 'application/vnd.oasis.opendocument.presentation', extensions: ['.odp'] },
};
const OPENABLE: FileType[] = [{ description: 'Présentations', mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', extensions: ['.pptx', '.ppsx', '.odp'] }];
const baseName = (n: string) => n.replace(/\.[^.]+$/, '');

// ---------- Documents ouverts ----------
interface DocRec { id: number; name: string; handle?: unknown; libId?: string; format: SaveFormat; saved: number; deck: Deck; off: () => void }
let nextId = 1, counter = 1;
const docs: DocRec[] = [];
let cur: DocRec;
const dirty = (d: DocRec) => d.deck.version !== d.saved;
/** Pont vers l'application Android (MainActivity.kt) ; absent ailleurs. */
const android = (window as unknown as { DiapoAndroid?: { quit?(): void; takeFile?(): string; print?(title: string, landscape: boolean): void; show?(on: boolean): void } }).DiapoAndroid;

const shell = new Shell({
  appName: 'Diapo', badge: 'D', accent: APP_COLORS.diapo,
  quickActions: { save: () => void save(), undo: () => undo(), redo: () => redo() },
  onRename: (name) => { cur.name = name; shell.setTitle(name); cur.saved = -1; updateUI(); },
});

const blank = (): Presentation => TEMPLATES[0].make();
cur = makeDoc(new Deck(blank()), `Présentation${counter++}`);
docs.push(cur);

const editor = new SlideEditor(cur.deck, {
  contextMenu: (x, y) => elementMenu(x, y),
  open: (e) => openElement(e),
  changed: () => updateUI(),
  typed: () => { scheduleThumb(); scheduleDraft(); docTabs.render(); },
});
const panel = new SlidePanel(cur.deck, {
  contextMenu: (x, y) => slideMenu(x, y),
  add: () => cur.deck.addSlide(),
});
let thumbTimer: number | undefined;
function scheduleThumb(): void { clearTimeout(thumbTimer); thumbTimer = window.setTimeout(() => panel.refreshCurrent(), 250); }

// Notes du présentateur, sous la diapositive.
const notes = h('textarea', { class: 'notes-input', placeholder: 'Cliquez pour ajouter des notes', 'aria-label': 'Notes du présentateur', spellcheck: 'true' }) as HTMLTextAreaElement;
notes.addEventListener('input', () => { cur.deck.begin('Notes'); cur.deck.slide.notes = notes.value; cur.deck.version++; scheduleDraft(); docTabs.render(); });
notes.addEventListener('blur', () => cur.deck.flush());
const notesPane = h('div', { class: 'notes-pane' }, notes);
const mainArea = h('div', { class: 'main-area' }, editor.el, notesPane);
shell.workspace.classList.add('di-workspace');
shell.workspace.append(panel.el, mainArea);
shell.regions({ document: () => editor.el, focusDocument: () => editor.el.focus(), panes: () => [panel.el, notesPane] });

function makeDoc(deck: Deck, name: string, format: SaveFormat = 'pptx', handle?: unknown, libId?: string): DocRec {
  const rec: DocRec = { id: nextId++, name, format, handle, libId, saved: deck.version, deck, off: () => {} };
  rec.off = deck.onChange((structural) => {
    if (rec !== cur) return;
    if (structural) panel.render(); else scheduleThumb();
    editor.render();
    updateUI();
    scheduleDraft();
  });
  return rec;
}
function show(rec: DocRec): void {
  if (!docs.includes(rec)) docs.push(rec);
  activate(rec);
}
function activate(rec: DocRec): void {
  if (cur && cur !== rec) { editor.stopEdit(); cur.deck.flush(); }
  cur = rec;
  editor.setDeck(rec.deck);
  panel.setDeck(rec.deck);
  shell.setTitle(rec.name);
  updateUI();
}
function newDoc(p?: Presentation, name?: string): void {
  show(makeDoc(new Deck(p ?? blank()), name ?? `Présentation${counter++}`));
  scheduleDraft();
}
function confirmDiscard(d: DocRec): Promise<'save' | 'discard' | 'cancel'> {
  return new Promise((resolve) => {
    let done = false;
    openDialog('Diapo', h('p', {}, `Voulez-vous enregistrer les modifications apportées à « ${d.name} » ?`), [
      { label: 'Annuler', action: () => { done = true; resolve('cancel'); } },
      { label: 'Ne pas enregistrer', action: () => { done = true; resolve('discard'); } },
      { label: 'Enregistrer', primary: true, action: () => { done = true; resolve('save'); } },
    ], () => { if (!done) resolve('cancel'); });
  });
}
async function closeDoc(d: DocRec = cur): Promise<void> {
  if (dirty(d)) {
    if (d !== cur) activate(d);
    const r = await confirmDiscard(d);
    if (r === 'cancel') return;
    if (r === 'save' && !(await save())) return;
  }
  d.off();
  const i = docs.indexOf(d);
  docs.splice(i, 1);
  if (docs.length) { cur = undefined as unknown as DocRec; activate(docs[Math.min(i, docs.length - 1)]); }
  else { cur = undefined as unknown as DocRec; show(makeDoc(new Deck(blank()), `Présentation${counter++}`)); }
  scheduleDraft();
}
const docTabs = new DocTabs({
  tabs: () => docs.map((d) => ({ id: d.id, name: d.name, dirty: dirty(d), active: d === cur })),
  select: (id) => { const d = docs.find((x) => x.id === id); if (d) activate(d); },
  close: (id) => { const d = docs.find((x) => x.id === id); if (d) void closeDoc(d); },
  add: () => newDoc(),
});
shell.tabsSlot.append(docTabs.el);
shell.root.classList.add('has-tabs');

// ---------- Barre d'état ----------
const slideNo = h('span', { class: 'st-mode' });
const zoomLabel = h('button', { class: 'st-zoom', title: 'Zoom', onclick: () => zoomMenu(zoomLabel) }, '100 %');
const notesBtn = h('button', { class: 'st-btn with-label', title: 'Afficher ou masquer les notes', onclick: () => toggleNotes() }, icon(I.NotebookPen, 14), h('span', {}, 'Notes'));
shell.statusLeft.append(slideNo);
shell.statusRight.append(notesBtn,
  h('button', { class: 'st-btn', title: 'Mode Normal', 'aria-label': 'Mode Normal', onclick: () => setView('normal') }, icon(I.PanelLeft, 14)),
  h('button', { class: 'st-btn', title: 'Trieuse de diapositives', 'aria-label': 'Trieuse de diapositives', onclick: () => setView('sorter') }, icon(I.LayoutGrid, 14)),
  h('button', { class: 'st-btn', title: 'Diaporama à partir de la diapositive actuelle (Maj+F5)', 'aria-label': 'Diaporama', onclick: () => startShow(cur.deck.cur) }, icon(I.Presentation, 14)),
  h('button', { class: 'st-btn', title: 'Zoom arrière', 'aria-label': 'Zoom arrière', onclick: () => editor.setZoom(editor.zoom - 0.1) }, icon(I.Minus, 14)),
  zoomLabel,
  h('button', { class: 'st-btn', title: 'Zoom avant', 'aria-label': 'Zoom avant', onclick: () => editor.setZoom(editor.zoom + 0.1) }, icon(I.Plus, 14)),
  h('button', { class: 'st-btn', title: 'Ajuster la diapositive à la fenêtre', 'aria-label': 'Ajuster à la fenêtre', onclick: () => editor.setZoom('fit') }, icon(I.Maximize, 14)));
function zoomMenu(anchor: HTMLElement): void {
  openMenu(anchor, [
    { label: 'Ajuster à la fenêtre', action: () => editor.setZoom('fit'), isActive: () => editor.fit },
    ...[33, 50, 66, 75, 100, 150, 200].map((z) => ({ label: `${z} %`, action: () => editor.setZoom(z / 100), isActive: () => !editor.fit && Math.round(editor.zoom * 100) === z })),
  ]);
}
let notesOpen = innerWidth >= 700 && localStorage.getItem('diapo.notes') !== '0';
function toggleNotes(on = !notesOpen): void {
  notesOpen = on;
  mainArea.classList.toggle('no-notes', !on);
  notesBtn.classList.toggle('active', on);
  localStorage.setItem('diapo.notes', on ? '1' : '0');
}
toggleNotes(notesOpen);
let view: 'normal' | 'sorter' = 'normal';
function setView(v: 'normal' | 'sorter'): void {
  view = v;
  editor.stopEdit();
  shell.workspace.classList.toggle('sorter', v === 'sorter');
  panel.el.classList.toggle('sorter', v === 'sorter');
  panel.render();
  if (v === 'normal') editor.setZoom('fit');
  updateUI();
}
// Sur téléphone, le volet passe sous la diapositive, en bande horizontale.
const narrow = matchMedia('(max-width: 700px)');
const applyNarrow = () => { panel.el.classList.toggle('horizontal', narrow.matches); panel.render(); };
narrow.addEventListener('change', applyNarrow);
panel.el.classList.toggle('horizontal', narrow.matches);

// ---------- Mise à jour de l'interface ----------
let uiQueued = false;
function updateUI(): void {
  if (uiQueued) return;
  uiQueued = true;
  requestAnimationFrame(() => {
    uiQueued = false;
    const d = cur.deck;
    ribbon.update();
    docTabs.render();
    slideNo.textContent = `Diapositive ${d.cur + 1} sur ${d.pres.slides.length}${d.slide.hidden ? ' (masquée)' : ''}`;
    zoomLabel.textContent = `${Math.round(editor.zoom * 100)} %`;
    if (document.activeElement !== notes) notes.value = d.slide.notes;
    document.title = `${dirty(cur) ? '• ' : ''}${cur.name}`;
    speak();
  });
}

/** Dit au lecteur d'écran la diapositive ou l'objet qui vient d'être sélectionné. */
let spoken = '';
function speak(): void {
  const d = cur.deck, one = d.selected.length === 1 ? d.selected[0] : null;
  const key = `${d.slide.id}/${d.sel.join()}`;
  if (key === spoken || editor.tiptap) return;
  spoken = key;
  announce(one ? describeObject(one) : d.sel.length > 1 ? `${d.sel.length} objets sélectionnés` : `Diapositive ${d.cur + 1}, ${slideTitle(d.slide) || 'sans titre'}`);
}
/** Couleur unie la plus proche du fond, pour vérifier les contrastes (vide si le fond est une image). */
const backColor = (s: Slide): string => { const b = slideBg(s, themeOf(cur.deck.pres)); return b.type === 'color' ? b.color : b.type === 'gradient' ? b.from : ''; };

// ---------- Annuler, rétablir ----------
function undo(): void { if (editor.tiptap) { editor.tiptap.commands.undo(); return; } cur.deck.undo(); }
function redo(): void { if (editor.tiptap) { editor.tiptap.commands.redo(); return; } cur.deck.redo(); }

// ---------- Mise en forme du texte ----------
const sel = () => cur.deck.selected;
const textSel = () => sel().filter(isTextual).filter((e) => !(e.type === 'shape' && isLine(e.shape))) as (TextEl | ShapeEl)[];
const hasText = () => !!editor.tiptap || textSel().length > 0;
/** Applique une commande au texte sélectionné (édition en cours) ou à tout le texte des objets sélectionnés. */
function fmt(label: string, cmd: (c: ChainedCommands) => ChainedCommands, whole?: (e: TextEl | ShapeEl) => void): void {
  const ed = editor.tiptap;
  if (ed) { cmd(ed.chain().focus()).run(); return; }
  const els = textSel();
  if (!els.length) { toast('Sélectionnez d’abord une zone de texte ou une forme.'); return; }
  cur.deck.change(label, () => { for (const e of els) { if (whole) whole(e); else e.html = transformHtml(e.html || '<p></p>', cmd); } });
}
function textState(read: (ed: NonNullable<typeof editor.tiptap>) => boolean): boolean {
  const ed = editor.tiptap;
  if (ed) return read(ed);
  const e = textSel()[0];
  if (!e || !e.html) return false;
  return htmlState(e.html, read);
}
function curFontSize(): string {
  const ed = editor.tiptap;
  const e = textSel()[0];
  if (ed) { const v = ed.getAttributes('textStyle').fontSize as string | undefined; if (v) return String(parseFloat(v)); }
  return e ? String(e.size ?? 18) : '';
}
function curFont(): string {
  const ed = editor.tiptap;
  const e = textSel()[0];
  if (ed) { const v = ed.getAttributes('textStyle').fontFamily as string | undefined; if (v) return v.replace(/["']/g, '').split(',')[0]; }
  if (!e) return '';
  if (e.font) return e.font;
  const t = themeOf(cur.deck.pres);
  return e.type === 'text' && (e.ph === 'title' || e.ph === 'ctrTitle') ? t.heading : t.body;
}
function setFontSize(n: number): void {
  if (!(n > 0)) return;
  fmt('Taille de police', (c) => c.setFontSize(`${n}pt`), (e) => { e.size = n; e.html = transformHtml(e.html || '<p></p>', (c) => c.unsetFontSize()); e.autofit = false; });
}
function growFont(dir: 1 | -1): void {
  const curN = parseFloat(curFontSize()) || 18;
  const next = dir > 0 ? FONT_SIZES.find((s) => s > curN) ?? curN + 8 : [...FONT_SIZES].reverse().find((s) => s < curN) ?? Math.max(1, curN - 1);
  setFontSize(next);
}
function setFont(f: string): void { fmt('Police', (c) => c.setFontFamily(f), (e) => { e.font = f; e.html = transformHtml(e.html || '<p></p>', (c) => c.unsetFontFamily()); }); }
function setColor(c: string): void { fmt('Couleur de police', (x) => x.setColor(c), (e) => { e.color = c; e.html = transformHtml(e.html || '<p></p>', (x) => x.unsetColor()); }); }
function setAlign(a: 'left' | 'center' | 'right' | 'justify'): void {
  fmt('Aligner', (c) => c.setTextAlign(a), (e) => { e.align = a; e.html = transformHtml(e.html || '<p></p>', (c) => c.unsetTextAlign()); });
}
function curAlign(): string {
  const ed = editor.tiptap;
  if (ed) for (const a of ['center', 'right', 'justify']) if (ed.isActive({ textAlign: a })) return a;
  const e = textSel()[0];
  if (!ed && e) return e.align ?? (e.type === 'shape' ? 'center' : 'left');
  return 'left';
}
function setValign(v: 'top' | 'middle' | 'bottom'): void { const els = textSel(); if (els.length) cur.deck.change('Alignement vertical', () => { for (const e of els) e.valign = v; }); }
function clearFormat(): void { fmt('Effacer la mise en forme', (c) => c.unsetAllMarks(), (e) => { e.html = transformHtml(e.html || '<p></p>', (c) => c.unsetAllMarks()); delete e.color; delete e.font; e.bold = false; }); }
function list(kind: 'bullet' | 'ordered'): void { fmt('Liste', (c) => (kind === 'bullet' ? c.toggleBulletList() : c.toggleOrderedList())); }
function indent(dir: 1 | -1): void { fmt('Niveau de liste', (c) => (dir > 0 ? c.sinkListItem('listItem') : c.liftListItem('listItem'))); }

// ---------- Insertion ----------
function center(w: number, hh: number): { x: number; y: number } {
  const { w: W, h: H } = SIZES[cur.deck.pres.size];
  return { x: Math.round((W - w) / 2), y: Math.round((H - hh) / 2) };
}
function insertTextBox(): void {
  editor.stopEdit();
  const e: TextEl = { id: uid(), type: 'text', ...center(480, 60), w: 480, h: 60, html: '<p></p>', size: 18 };
  cur.deck.addElement(e, 'Zone de texte');
  editor.startEdit(e.id, 'end');
}
function insertShape(kind: ShapeKind): void {
  editor.stopEdit();
  const line = isLine(kind);
  const w = line ? 300 : kind === 'rightArrow' || kind === 'leftArrow' || kind === 'leftRightArrow' || kind === 'homePlate' || kind === 'chevron' ? 260 : 220;
  const hh = line ? 0 : kind === 'rect' || kind === 'roundRect' || kind.includes('Callout') ? 140 : kind.includes('Arrow') && !kind.startsWith('up') && !kind.startsWith('down') ? 120 : 200;
  const e: ShapeEl = { id: uid(), type: 'shape', shape: kind, ...center(w, hh), w, h: hh, html: '<p></p>', size: 18, name: shapeLabel(kind) };
  if (kind === 'upArrow' || kind === 'downArrow') { e.w = 120; e.h = 220; Object.assign(e, center(120, 220)); }
  cur.deck.addElement(e, 'Insérer une forme');
  editor.el.focus({ preventScroll: true });
}
async function insertPicture(file?: Blob | null): Promise<void> {
  const f = file ?? await pickImage();
  if (!f) return;
  try {
    const p = await loadPicture(f);
    const { w: W, h: H } = SIZES[cur.deck.pres.size];
    // Une image posée sur un espace réservé de contenu vide prend sa place, comme dans PowerPoint.
    const ph = sel().find((e) => e.type === 'text' && (e.ph === 'body' || e.ph === 'body2') && !plainText(e.html)) as TextEl | undefined;
    const box = ph ?? { x: W * 0.15, y: H * 0.15, w: W * 0.7, h: H * 0.7 };
    const k = Math.min(1, box.w / p.w, box.h / p.h);
    const w = Math.round(p.w * k), hh = Math.round(p.h * k);
    const e: PicEl = { id: uid(), type: 'image', src: p.src, x: Math.round(box.x + (box.w - w) / 2), y: Math.round(box.y + (box.h - hh) / 2), w, h: hh,
      name: f instanceof File ? f.name.replace(/\.[^.]+$/, '') : 'Image' };
    editor.stopEdit();
    if (ph) cur.deck.change('Insérer une image', () => { const s = cur.deck.slide; s.elements.splice(s.elements.indexOf(ph), 1, e); });
    else cur.deck.addElement(e, 'Insérer une image');
    cur.deck.sel = [e.id];
    cur.deck.emit();
  } catch (err) { console.error(err); toast('Cette image n’a pas pu être lue.'); }
}
// ---------- Vidéos et sons ----------
const mb = (n: number) => `${(n / 1048576).toFixed(n < 10485760 ? 1 : 0).replace('.', ',')} Mo`;
/** Prépare un fichier ; prévient si l'appareil ne sait pas le lire. */
async function loadAv(f: File): Promise<Pick<MediaEl, 'kind' | 'media' | 'poster' | 'dur' | 'name'> & { w: number; h: number } | null> {
  const mime = avMime(f.name, f.type);
  const kind = mime.startsWith('audio') ? 'audio' as const : 'video' as const;
  const media = putAv(f, mime);
  try {
    const p = await probeAv(getAv(media)!.url, kind);
    if (f.size > 100 * 1048576) toast(`Ce fichier pèse ${mb(f.size)} : la présentation sera lourde à enregistrer et à envoyer.`, 6000);
    return { kind, media, poster: p.poster ?? audioIcon(), dur: p.dur, name: f.name.replace(/\.[^.]+$/, ''), w: p.w, h: p.h };
  } catch (err) {
    console.error(err);
    openDialog('Format non pris en charge', h('p', {}, `« ${f.name} » ne peut pas être lu sur cet appareil. Convertissez-le en ${kind === 'video' ? 'MP4 (vidéo H.264, son AAC)' : 'MP3 ou M4A'}, le format lu partout.`));
    return null;
  }
}
async function insertAv(kind: 'video' | 'audio', file?: File | null): Promise<void> {
  const f = file ?? await pickAv(kind);
  if (!f) return;
  const a = await loadAv(f);
  if (!a) return;
  const { w: W, h: H } = SIZES[cur.deck.pres.size];
  const k = a.kind === 'video' ? Math.min(1, (W * 0.7) / a.w, (H * 0.7) / a.h) : 1;
  const w = a.kind === 'video' ? Math.round(a.w * k) : 96, hh = a.kind === 'video' ? Math.round(a.h * k) : 96;
  const e: MediaEl = { id: uid(), type: 'media', kind: a.kind, media: a.media, poster: a.poster, dur: a.dur, name: a.name, ...center(w, hh), w, h: hh };
  editor.stopEdit();
  cur.deck.addElement(e, a.kind === 'video' ? 'Insérer une vidéo' : 'Insérer un son');
}
/** Enregistre un son au microphone et l'insère sur la diapositive. */
async function recordSound(): Promise<void> {
  editor.stopEdit();
  let mic: Mic;
  try { mic = await Mic.open(); } catch (err) { console.error(err); openDialog('Enregistrer un son', h('p', {}, micError(err))); return; }
  const box = recorderBox(mic);
  const { w: W, h: H } = SIZES[cur.deck.pres.size];
  const deck = cur.deck;
  openDialog('Enregistrer un son', box.node, [
    { label: 'Annuler' },
    { label: 'Insérer', primary: true, action: () => {
      void box.clip().then((c) => {
        if (!c) { toast('Aucun son n’a été enregistré.'); return; }
        deck.addElement({ id: uid(), type: 'media', kind: 'audio', media: putAv(c.blob, c.mime), poster: audioIcon(), dur: c.dur, name: 'Son enregistré', x: (W - 96) / 2, y: (H - 96) / 2, w: 96, h: 96 }, 'Enregistrer un son');
      }).catch((err) => { console.error(err); toast(micError(err)); });
    } },
  ], box.close);
}
/** Diaporama avec enregistrement de la voix, diapositive par diapositive. */
async function recordShow(from: number): Promise<void> {
  if (showing) return;
  if (cur.deck.pres.slides.every((s) => s.hidden)) { toast('Toutes les diapositives sont masquées.'); return; }
  let mic: Mic;
  try { mic = await Mic.open(); } catch (err) { console.error(err); openDialog('Enregistrer la voix', h('p', {}, micError(err))); return; }
  if (showing) { mic.close(); return; }
  const deck = cur.deck;
  const rec = new Narrator(mic, () => showing?.exit());
  startShow(from, false, rec, () => void rec.finish().then((takes) => keepTakes(deck, takes)));
}
function keepTakes(deck: typeof cur.deck, takes: Map<string, Take>): void {
  if (!takes.size) { toast('Aucune voix n’a été enregistrée.'); return; }
  const auto = h('input', { type: 'checkbox', checked: true }) as HTMLInputElement;
  const total = [...takes.values()].reduce((a, t) => a + t.dur, 0);
  openDialog('Garder l’enregistrement ?', h('div', {},
    h('p', {}, `${takes.size > 1 ? `${takes.size} diapositives enregistrées` : 'Une diapositive enregistrée'}, durée totale ${timeText(total)}. Pendant le diaporama, votre voix démarrera seule sur chacune.`),
    h('label', { style: 'display:flex;gap:8px;align-items:center' }, auto, ' Passer à la diapositive suivante à la fin de la voix')), [
    { label: 'Ne pas garder' },
    { label: 'Garder', primary: true, action: () => {
      const { w: W, h: H } = SIZES[deck.pres.size];
      const icon = audioIcon();
      const media = new Map([...takes].map(([id, t]) => [id, putAv(t.blob, t.mime)]));
      deck.change('Enregistrer la voix', (p) => {
        for (const s of p.slides) {
          const t = takes.get(s.id);
          if (!t) continue;
          s.elements = s.elements.filter((e) => !isNarration(e));
          s.elements.push({ id: uid(), type: 'media', kind: 'audio', media: media.get(s.id)!, poster: icon, dur: t.dur, auto: true, hideIcon: true, name: NARRATION, x: W - 88, y: H - 88, w: 64, h: 64 });
          if (auto.checked) s.transition = { ...(s.transition ?? { effect: 'none' }), advance: t.advance };
        }
      }, true);
    } },
  ]);
}
function clearNarration(all: boolean): void {
  const idx = all ? cur.deck.pres.slides.map((_, i) => i) : cur.deck.targets();
  if (!idx.some((i) => cur.deck.pres.slides[i].elements.some(isNarration))) { toast(all ? 'Cette présentation ne contient pas de voix enregistrée.' : 'Cette diapositive ne contient pas de voix enregistrée.'); return; }
  cur.deck.change('Effacer la voix', (p) => {
    for (const i of idx) {
      const s = p.slides[i];
      if (!s.elements.some(isNarration)) continue;
      s.elements = s.elements.filter((e) => !isNarration(e));
      // Le minutage venait de la voix.
      if (s.transition) delete s.transition.advance;
    }
  }, true);
}
const avSel = (): MediaEl | undefined => { const s = sel(); return s.length === 1 && s[0].type === 'media' ? s[0] : undefined; };
function setAv(patch: Partial<MediaEl>, label: string): void { const e = avSel(); if (e) cur.deck.update(e.id, patch, label); }
/** Lecteur dans une boîte de dialogue : écouter, découper, choisir l'image d'aperçu. */
function avDialog(mode: 'play' | 'trim' | 'poster', e = avSel()): void {
  if (!e) return;
  const f = getAv(e.media);
  if (!f) { toast('Le fichier de cet objet n’est plus disponible.'); return; }
  const m = h(e.kind, { controls: true, src: f.url, class: 'av-preview', playsinline: true }) as HTMLMediaElement;
  m.volume = e.volume ?? 1;
  const start = e.from ?? 0;
  m.addEventListener('loadedmetadata', () => { m.currentTime = start; });
  const stop = () => { m.pause(); m.removeAttribute('src'); m.load(); };
  if (mode === 'play') { openDialog(e.name ?? 'Lecture', h('div', {}, m), [{ label: 'Fermer' }], stop); void m.play().catch(() => {}); return; }
  if (mode === 'poster') {
    openDialog('Image d’aperçu', h('div', {}, m, h('p', { class: 'muted' }, 'Arrêtez la vidéo sur l’image à montrer avant la lecture.')), [
      { label: 'Annuler' },
      { label: 'Utiliser cette image', primary: true, action: () => {
        void probeAv(f.url, 'video', m.currentTime).then((p) => { if (p.poster) cur.deck.update(e.id, { poster: p.poster } as Partial<El>, 'Image d’aperçu'); }).catch(() => toast('Cette image n’a pas pu être capturée.'));
      } },
    ], stop);
    return;
  }
  const dur = e.dur ?? 0;
  const num = (v: number) => h('input', { type: 'number', class: 'ui-input', min: '0', max: String(dur), step: '0.1', value: String(Math.round(v * 10) / 10) }) as HTMLInputElement;
  const from = num(start), to = num(e.to ?? dur);
  const here = (i: HTMLInputElement) => h('button', { class: 'ui-btn', onclick: () => { i.value = String(Math.round(m.currentTime * 10) / 10); } }, 'Position actuelle');
  openDialog(e.kind === 'video' ? 'Découper la vidéo' : 'Découper le son', h('div', { class: 'fc-grid' }, m,
    h('label', { class: 'ui-field' }, 'Début (secondes) : ', from), here(from), h('label', { class: 'ui-field' }, 'Fin (secondes) : ', to), here(to),
    h('p', { class: 'muted' }, `Durée du fichier : ${timeText(dur)}. Le fichier n’est pas modifié : seul le passage choisi est lu.`)), [
    { label: 'Annuler' },
    { label: 'OK', primary: true, action: () => {
      const a = Math.max(0, Number(from.value) || 0), b = Math.min(dur, Number(to.value) || dur);
      if (b - a < 0.2) { toast('La fin doit être après le début.'); return false; }
      cur.deck.update(e.id, { from: a > 0.05 ? a : undefined, to: b < dur - 0.06 ? b : undefined } as Partial<El>, 'Découper');
    } },
  ], stop);
}
async function replaceAv(): Promise<void> {
  const e = avSel();
  const f = e && await pickAv(e.kind);
  const a = f && await loadAv(f);
  if (!e || !a) return;
  if (a.kind !== e.kind) { toast(e.kind === 'video' ? 'Choisissez une vidéo.' : 'Choisissez un son.'); return; }
  cur.deck.update(e.id, { media: a.media, poster: a.poster, dur: a.dur, name: a.name, from: undefined, to: undefined,
    ...(a.kind === 'video' ? { h: Math.round(e.w * (a.h / a.w)) } : {}) } as Partial<El>, 'Remplacer le fichier');
}
function saveAv(): void {
  const e = avSel(), f = e && getAv(e.media);
  if (!e || !f) return;
  const ext = avExt(f.mime);
  void saveFile(`${e.name ?? 'media'}.${ext}`, f.blob, { description: e.kind === 'video' ? 'Vidéo' : 'Son', mime: f.mime, extensions: [`.${ext}`] });
}

function insertTable(): void {
  const rows = h('input', { type: 'number', class: 'ui-input', min: '1', max: '30', value: '4' }) as HTMLInputElement;
  const cols = h('input', { type: 'number', class: 'ui-input', min: '1', max: '12', value: '3' }) as HTMLInputElement;
  openDialog('Insérer un tableau', h('div', { class: 'fc-grid' },
    h('label', { class: 'ui-field' }, 'Nombre de colonnes : ', cols), h('label', { class: 'ui-field' }, 'Nombre de lignes : ', rows)), [
    { label: 'Annuler' },
    { label: 'OK', primary: true, action: () => {
      const r = Math.max(1, Math.min(30, Number(rows.value) || 4)), c = Math.max(1, Math.min(12, Number(cols.value) || 3));
      const W = SIZES[cur.deck.pres.size].w;
      const w = Math.min(W - 176, c * 240), hh = r * 46;
      const e: TableEl = { id: uid(), type: 'table', ...center(w, hh), w, h: hh, rows: Array.from({ length: r }, () => Array.from({ length: c }, () => '')), cols: Array.from({ length: c }, () => 1), header: true, banded: true, size: 18 };
      editor.stopEdit();
      cur.deck.addElement(e, 'Insérer un tableau');
      editTable(e);
    } },
  ]);
}
/**
 * Grille de saisie : une grille de champs, plus simple au doigt qu'une sélection de cellules.
 * Entrée et les flèches haut/bas changent de ligne ; des cellules copiées dans Tableur ou Excel se collent d'un coup.
 */
function gridEditor(rows: string[][], min: number, label = (i: number, j: number) => `Ligne ${i + 1}, colonne ${j + 1}`): HTMLElement {
  const grid = h('div', { class: 'tbl-edit' });
  const field = (i: number, j: number) => grid.querySelectorAll('tr')[i]?.querySelectorAll('input')[j];
  const go = (i: number, j: number) => { const f = field(i, j); f?.focus(); f?.select(); };
  const draw = () => {
    grid.replaceChildren(h('table', {}, ...rows.map((r, i) => h('tr', {}, ...r.map((c, j) => {
      const inp = h('input', { class: 'ui-input', value: c, 'aria-label': label(i, j) }) as HTMLInputElement;
      inp.addEventListener('input', () => { rows[i][j] = inp.value; });
      inp.addEventListener('keydown', (e) => {
        const d = e.key === 'Enter' || e.key === 'ArrowDown' ? 1 : e.key === 'ArrowUp' ? -1 : 0;
        if (d && !e.ctrlKey && !e.altKey) { e.preventDefault(); go(i + d, j); }
      });
      inp.addEventListener('paste', (e) => {
        const t = e.clipboardData?.getData('text/plain').replace(/\r\n?/g, '\n').replace(/\n$/, '') ?? '';
        if (!/[\t\n]/.test(t)) return;
        e.preventDefault();
        const cells = t.split('\n').slice(0, 200).map((l) => l.split('\t').slice(0, 30));
        while (rows.length < i + cells.length) rows.push(rows[0].map(() => ''));
        const wide = Math.max(rows[0].length, j + Math.max(...cells.map((l) => l.length)));
        for (const x of rows) while (x.length < wide) x.push('');
        cells.forEach((l, a) => l.forEach((v, b) => { rows[i + a][j + b] = v.trim(); }));
        draw();
        go(i, j);
      });
      return h('td', {}, inp);
    })))));
  };
  draw();
  const btn = (text: string, fn: () => void) => h('button', { class: 'ui-btn', onclick: () => { fn(); draw(); } }, text);
  return h('div', {}, h('div', { class: 'tbl-tools' },
    btn('+ Ligne', () => rows.push(rows[0].map(() => ''))), btn('− Ligne', () => { if (rows.length > min) rows.pop(); }),
    btn('+ Colonne', () => { for (const r of rows) r.push(''); }), btn('− Colonne', () => { if (rows[0].length > min) for (const r of rows) r.pop(); })), grid);
}
function openElement(e: El): void {
  if (e.type === 'table') editTable(e);
  else if (e.type === 'chart') editChart(e);
  else if (e.type === 'media') avDialog('play');
}
function editTable(t: TableEl): void {
  const rows = t.rows.map((r) => [...r]);
  openDialog('Modifier le tableau', gridEditor(rows, 1), [
    { label: 'Annuler' },
    { label: 'OK', primary: true, action: () => {
      const hh = Math.max(t.h, rows.length * 40);
      const cols = rows[0].map((_, j) => t.cols[j] ?? 1);
      cur.deck.update(t.id, { rows, cols, h: rows.length === t.rows.length ? t.h : hh } as Partial<El>, 'Modifier le tableau');
    } },
  ]);
}

// ---------- Graphiques ----------
const chartSel = (): ChartEl | undefined => { const s = sel(); return s.length === 1 && s[0].type === 'chart' ? s[0] : undefined; };
const setChart = (patch: Partial<ChartEl>, label: string) => { const c = chartSel(); if (c) cur.deck.update(c.id, patch as Partial<El>, label); };
function addChart(c: Pick<ChartEl, 'kind' | 'cats' | 'series'> & Partial<ChartEl>): ChartEl {
  const { w: W, h: H } = SIZES[cur.deck.pres.size];
  // Un espace réservé de contenu vide laisse sa place au graphique, comme dans PowerPoint.
  const free = cur.deck.slide.elements.find((e): e is TextEl => e.type === 'text' && (e.ph === 'body' || e.ph === 'body2') && emptyHtml(e.html));
  const w = Math.round(W * 0.7), hh = Math.round(H * 0.62);
  const box = free ? { x: free.x, y: free.y, w: free.w, h: free.h } : { ...center(w, hh), w, h: hh };
  const e: ChartEl = { id: uid(), type: 'chart', ...box, ...c };
  editor.stopEdit();
  cur.deck.addElement(e, 'Insérer un graphique');
  if (free) { cur.deck.change('Insérer un graphique', () => { const els = cur.deck.slide.elements; els.splice(els.indexOf(free), 1); }); cur.deck.sel = [e.id]; cur.deck.emit(); }
  return e;
}
const insertChart = (kind: ChartKind) => editChart(addChart({ kind, ...sampleChart(kind) }));
/** Pose un graphique d'un classeur (déjà fait dans Tableur ou Excel), ou en crée un d'après une feuille. */
async function chartFromFile(target?: ChartEl): Promise<void> {
  const f = await openFile([{ description: 'Classeur', mime: 'application/octet-stream', extensions: ['.xlsx', '.xlsm', '.ods', '.csv', '.tsv'] }]);
  if (f) await useChartFile(f.name, f.data, target);
}
async function useChartFile(name: string, data: ArrayBuffer, target?: ChartEl): Promise<void> {
  let list: { label: string; c: NonNullable<ReturnType<Awaited<ReturnType<typeof chartSources>>[number]['make']>> }[];
  try { list = (await chartSources(name, data)).flatMap((s) => { const c = s.make(); return c ? [{ label: s.label, c }] : []; }); } catch (e) {
    console.error(e);
    openDialog('Impossible d’ouvrir le classeur', h('p', {}, `« ${name} » n’a pas pu être lu. Choisissez un fichier .xlsx, .ods ou .csv.`));
    return;
  }
  if (!list.length) { openDialog('Aucune donnée à représenter', h('p', {}, `« ${name} » ne contient ni graphique, ni colonne de nombres.`)); return; }
  const use = (c: (typeof list)[number]['c']) => {
    if (target) cur.deck.update(target.id, { cats: c.cats, series: c.series, fmt: c.fmt } as Partial<El>, 'Données du graphique');
    else addChart(c);
  };
  if (list.length === 1) { use(list[0].c); return; }
  const pick = h('select', { class: 'ui-input', size: String(Math.min(8, list.length)), 'aria-label': 'Graphique ou feuille' }, ...list.map((x, i) => h('option', { value: String(i), selected: i === 0 }, x.label))) as HTMLSelectElement;
  openDialog('Choisir dans le classeur', h('label', { class: 'ui-field' }, `Contenu de « ${name} »`, pick), [{ label: 'Annuler' }, { label: 'OK', primary: true, action: () => use(list[Math.max(0, pick.selectedIndex)].c) }]);
}
function editChart(c: ChartEl): void {
  const rows = toGrid(c), scatter = c.kind === 'scatter';
  openDialog('Données du graphique', h('div', {},
    h('p', { class: 'dlg-hint' }, `${scatter ? 'Première colonne : les abscisses.' : 'Première colonne : les catégories.'} Première ligne : le nom des séries. Vous pouvez coller des cellules copiées dans Tableur ou Excel.`),
    gridEditor(rows, 2, (i, j) => (i === 0 ? (j === 0 ? 'Coin de la grille' : `Nom de la série ${j}`) : j === 0 ? `Catégorie ${i}` : `Série ${j}, valeur ${i}`))), [
    { label: 'Annuler' },
    { label: 'OK', primary: true, action: () => {
      const d = fromGrid(rows, c.series);
      if (!d.series.some((s) => s.values.some((v) => v !== null))) { toast('Saisissez au moins un nombre.'); return false; }
      cur.deck.update(c.id, d as Partial<El>, 'Données du graphique');
      return true;
    } },
  ]);
}
async function chartTitle(): Promise<void> {
  const c = chartSel();
  const t = c && await askText('Titre du graphique', 'Laissez vide pour ne pas afficher de titre', c.title ?? '');
  if (c && t !== null && t !== undefined) cur.deck.update(c.id, { title: t.trim() || undefined } as Partial<El>, 'Titre du graphique');
}
async function chartAlt(): Promise<void> {
  const c = chartSel();
  const t = c && await askText('Texte de remplacement', 'Décrivez ce que montre le graphique pour les personnes qui utilisent un lecteur d’écran', c.alt ?? chartSummary(c));
  if (c && t !== null && t !== undefined) cur.deck.update(c.id, { alt: t.trim() && t.trim() !== chartSummary(c) ? t.trim() : undefined } as Partial<El>, 'Texte de remplacement');
}

// ---------- Objets : forme, organisation ----------
function setFill(c: string | null): void { const els = sel().filter((e) => e.type === 'shape' || e.type === 'text'); if (els.length) cur.deck.change('Remplissage', () => { for (const e of els) (e as ShapeEl).fill = c; }); }
function setLine(patch: { color?: string; width?: number; dash?: 'solid' | 'dash' | 'dot' } | null): void {
  const els = sel().filter((e) => e.type === 'shape' || e.type === 'text') as (ShapeEl | TextEl)[];
  if (!els.length) return;
  const t = themeOf(cur.deck.pres);
  cur.deck.change('Contour', () => {
    for (const e of els) {
      if (!patch) { e.line = null; continue; }
      const base = e.line ?? { color: e.type === 'shape' && isLine(e.shape) ? t.accents[0] : '#404040', width: e.type === 'shape' && isLine(e.shape) ? 2 : 1.5 };
      e.line = { ...base, ...patch };
    }
  });
}
function rotateSel(deg: number): void { cur.deck.updateSel((e) => { e.rot = (((e.rot ?? 0) + deg) % 360 + 360) % 360 || undefined; }, 'Faire pivoter'); }
function flipSel(hz: boolean): void {
  cur.deck.updateSel((e) => { if (e.type === 'shape') { if (hz) e.flipH = !e.flipH || undefined; else e.flipV = !e.flipV || undefined; } }, 'Retourner');
}
function align(how: 'left' | 'hcenter' | 'right' | 'top' | 'vcenter' | 'bottom'): void {
  const els = sel();
  if (!els.length) return;
  const { w: W, h: H } = SIZES[cur.deck.pres.size];
  // Un seul objet : par rapport à la diapositive ; plusieurs : par rapport à leur ensemble.
  const box = els.length === 1 ? { x1: 0, y1: 0, x2: W, y2: H } : {
    x1: Math.min(...els.map((e) => e.x)), y1: Math.min(...els.map((e) => e.y)), x2: Math.max(...els.map((e) => e.x + e.w)), y2: Math.max(...els.map((e) => e.y + e.h)) };
  cur.deck.updateSel((e) => {
    if (how === 'left') e.x = box.x1; else if (how === 'right') e.x = box.x2 - e.w; else if (how === 'hcenter') e.x = Math.round((box.x1 + box.x2 - e.w) / 2);
    else if (how === 'top') e.y = box.y1; else if (how === 'bottom') e.y = box.y2 - e.h; else e.y = Math.round((box.y1 + box.y2 - e.h) / 2);
  }, 'Aligner');
}
function distribute(hz: boolean): void {
  const els = [...sel()].sort((a, b) => (hz ? a.x - b.x : a.y - b.y));
  if (els.length < 3) { toast('Sélectionnez au moins trois objets.'); return; }
  const first = els[0], last = els.at(-1)!;
  const total = els.reduce((s, e) => s + (hz ? e.w : e.h), 0);
  const gap = ((hz ? last.x + last.w - first.x : last.y + last.h - first.y) - total) / (els.length - 1);
  cur.deck.change('Distribuer', () => {
    let pos = hz ? first.x : first.y;
    for (const e of els) { const live = cur.deck.el(e.id)!; if (hz) live.x = Math.round(pos); else live.y = Math.round(pos); pos += (hz ? e.w : e.h) + gap; }
  });
}
function sizeDialog(): void {
  const e = sel()[0];
  if (!e) return;
  const num = (v: number) => h('input', { type: 'number', class: 'ui-input', value: String(Math.round(v)), step: '1' }) as HTMLInputElement;
  const cm = (px: number) => Math.round((px / 96) * 2.54 * 100) / 100;
  const fromCm = (v: string) => Math.round((Number(v.replace(',', '.')) / 2.54) * 96);
  const w = h('input', { class: 'ui-input', value: String(cm(e.w)).replace('.', ',') }) as HTMLInputElement;
  const hh = h('input', { class: 'ui-input', value: String(cm(e.h)).replace('.', ',') }) as HTMLInputElement;
  const rot = num(e.rot ?? 0);
  const keep = h('input', { type: 'checkbox', checked: e.type === 'image' || e.type === 'media' }) as HTMLInputElement;
  const ratio = e.w / Math.max(1, e.h);
  w.addEventListener('input', () => { if (keep.checked) hh.value = String(cm(fromCm(w.value) / ratio)).replace('.', ','); });
  hh.addEventListener('input', () => { if (keep.checked) w.value = String(cm(fromCm(hh.value) * ratio)).replace('.', ','); });
  openDialog('Taille et position', h('div', { class: 'fc-grid' },
    h('label', { class: 'ui-field' }, 'Largeur (cm) : ', w), h('label', { class: 'ui-field' }, 'Hauteur (cm) : ', hh),
    h('label', { class: 'ui-check' }, keep, 'Conserver les proportions'),
    h('label', { class: 'ui-field' }, 'Rotation (°) : ', rot)), [
    { label: 'Annuler' },
    { label: 'OK', primary: true, action: () => {
      const nw = fromCm(w.value), nh = fromCm(hh.value);
      if (!(nw > 0) || !(nh >= 0)) return;
      cur.deck.update(e.id, { w: nw, h: nh, x: Math.round(e.x + (e.w - nw) / 2), y: Math.round(e.y + (e.h - nh) / 2), rot: ((Number(rot.value) % 360) + 360) % 360 || undefined }, 'Taille et position');
    } },
  ]);
}
function changeShape(kind: ShapeKind): void { cur.deck.updateSel((e) => { if (e.type === 'shape' && !isLine(e.shape) && !isLine(kind)) { e.shape = kind; e.name = shapeLabel(kind); } }, 'Modifier la forme'); }

// ---------- Presse-papiers ----------
let clip: { els: El[]; stamp: string } | null = null;
let pasteCount = 0;
function copySel(cut = false): void {
  const els = sel();
  if (!els.length) return;
  clip = { els: structuredClone(els), stamp: `diapo:${uid()}` };
  pasteCount = 0;
  const text = els.filter(isTextual).map((e) => plainText(e.html)).filter(Boolean).join('\n') || clip.stamp;
  void navigator.clipboard?.writeText(text).catch(() => {});
  clip.stamp = text;
  if (cut) cur.deck.removeSel();
}
function pasteEls(): void {
  if (!clip) return;
  pasteCount++;
  const copies = clip.els.map((e) => ({ ...structuredClone(e), id: uid(), x: e.x + 16 * pasteCount, y: e.y + 16 * pasteCount, ph: undefined } as El));
  for (const c of copies) if (c.type === 'text' && clip.els.find((x) => x.type === 'text' && x.ph)) delete (c as TextEl).ph;
  cur.deck.change('Coller', () => { cur.deck.slide.elements.push(...copies); });
  cur.deck.sel = copies.map((c) => c.id);
  cur.deck.emit();
}
function duplicateSel(): void {
  const els = sel();
  if (!els.length) { cur.deck.duplicateSlides(); return; }
  const copies = els.map((e) => ({ ...structuredClone(e), id: uid(), x: e.x + 20, y: e.y + 20 } as El));
  for (const c of copies) if (c.type === 'text') delete c.ph;
  cur.deck.change('Dupliquer', () => { cur.deck.slide.elements.push(...copies); });
  cur.deck.sel = copies.map((c) => c.id);
  cur.deck.emit();
}
async function pasteFromSystem(): Promise<void> {
  try {
    const items = await navigator.clipboard.read();
    for (const it of items) {
      const type = it.types.find((t) => t.startsWith('image/'));
      if (type) { await insertPicture(await it.getType(type)); return; }
    }
    const text = await navigator.clipboard.readText();
    if (clip && text === clip.stamp) { pasteEls(); return; }
    if (text) pasteText(text);
  } catch { if (clip) pasteEls(); else toast('Utilisez Ctrl+V pour coller.'); }
}
function pasteText(text: string): void {
  const lines = text.replace(/\r/g, '').split('\n');
  const e: TextEl = { id: uid(), type: 'text', ...center(640, Math.min(500, 40 * lines.length + 20)), w: 640, h: Math.min(500, 40 * lines.length + 20),
    html: lines.map((l) => `<p>${l.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</p>`).join(''), size: 18, autofit: true };
  cur.deck.addElement(e, 'Coller');
}
document.addEventListener('copy', (e) => {
  if (editor.tiptap || isField(document.activeElement) || !sel().length) return;
  e.preventDefault();
  copySel();
  const text = clip!.stamp;
  e.clipboardData?.setData('text/plain', text);
});
document.addEventListener('cut', (e) => {
  if (editor.tiptap || isField(document.activeElement) || !sel().length) return;
  e.preventDefault();
  copySel(true);
  e.clipboardData?.setData('text/plain', clip!.stamp);
});
document.addEventListener('paste', (e) => {
  if (editor.tiptap || isField(document.activeElement) || document.querySelector('.ui-overlay, .backstage, .show')) return;
  const dt = e.clipboardData;
  if (!dt) return;
  const file = [...dt.files].find((f) => f.type.startsWith('image/'));
  e.preventDefault();
  if (file) { void insertPicture(file); return; }
  const av = [...dt.files].find(isAvFile);
  if (av) { void insertAv('video', av); return; }
  const text = dt.getData('text/plain');
  if (clip && text === clip.stamp) { pasteEls(); return; }
  if (text.trim()) pasteText(text);
});
// Image, vidéo, son ou présentation glissés depuis l'explorateur de fichiers.
document.addEventListener('dragover', (e) => { if (e.dataTransfer?.types.includes('Files')) e.preventDefault(); });
document.addEventListener('drop', (e) => {
  const list = [...(e.dataTransfer?.files ?? [])];
  if (!list.length) return;
  e.preventDefault();
  if (showing || document.querySelector('.ui-overlay, .backstage')) return;
  void (async () => {
    for (const f of list) {
      if (/\.(pptx|ppsx|odp)$/i.test(f.name)) await openData(f.name, await f.arrayBuffer());
      else if (f.type.startsWith('image/')) await insertPicture(f);
      else if (isAvFile(f)) await insertAv('video', f);
      else toast(`« ${f.name} » : ce type de fichier ne peut pas être inséré.`);
    }
  })();
});
const isField = (n: Element | null) => !!n && (n instanceof HTMLInputElement || n instanceof HTMLTextAreaElement || n instanceof HTMLSelectElement || (n as HTMLElement).isContentEditable);

// ---------- Création : thème, taille, arrière-plan ----------
function setTheme(key: string): void {
  editor.stopEdit();
  cur.deck.change('Thème', (p) => {
    // Quitter le thème d'un fichier ouvert : son décor de masque part avec lui.
    if (p.theme === 'custom' && key !== 'custom') { for (const s of p.slides) delete s.under; delete p.customTheme; }
    p.theme = key;
    delete p.themeOverride;
  }, true);
}
function setSize(s: SlideSize): void {
  const p = cur.deck.pres;
  if (p.size === s) return;
  editor.stopEdit();
  const k = SIZES[s].w / SIZES[p.size].w;
  cur.deck.change('Taille des diapositives', (pp) => {
    pp.size = s;
    // Les objets sont mis à l'échelle en largeur et recentrés, comme « Ajuster » dans PowerPoint.
    for (const sl of pp.slides) for (const e of [...sl.elements, ...(sl.under ?? [])]) {
      const ratio = e.type === 'image' || e.type === 'media';
      const nw = ratio ? e.w * Math.min(1, k) : e.w * k;
      const nh = ratio ? e.h * Math.min(1, k) : e.h;
      e.x = Math.round(e.x * k + (e.w * k - nw) / 2); e.w = Math.round(nw); e.h = Math.round(nh);
    }
  }, true);
  editor.setZoom('fit');
}
function backgroundDialog(): void {
  const d = cur.deck;
  const t = themeOf(d.pres);
  const cb: Background = d.slide.bg ?? t.bg;
  const kind = h('select', { class: 'ui-input' }, h('option', { value: 'theme' }, 'Celui du thème'), h('option', { value: 'color' }, 'Couleur unie'),
    h('option', { value: 'gradient' }, 'Dégradé'), h('option', { value: 'image' }, 'Image')) as HTMLSelectElement;
  kind.value = d.slide.bg ? d.slide.bg.type : 'theme';
  const c1 = h('input', { type: 'color', value: cb.type === 'color' ? cb.color : cb.type === 'gradient' ? cb.from : '#ffffff' }) as HTMLInputElement;
  const c2 = h('input', { type: 'color', value: cb.type === 'gradient' ? cb.to : '#dddddd' }) as HTMLInputElement;
  const angle = h('input', { type: 'number', class: 'ui-input', value: String(cb.type === 'gradient' ? cb.angle : 135), min: '0', max: '359' }) as HTMLInputElement;
  let img = d.slide.bg?.type === 'image' ? d.slide.bg.src : '';
  const pick = h('button', { class: 'ui-btn', onclick: async () => { const f = await pickImage(); if (f) { img = (await loadPicture(f)).src; kind.value = 'image'; sync(); } } }, 'Choisir une image…');
  const all = h('input', { type: 'checkbox' }) as HTMLInputElement;
  const rows = { c1: h('label', { class: 'ui-field' }, 'Couleur : ', c1), c2: h('label', { class: 'ui-field' }, 'Deuxième couleur : ', c2), angle: h('label', { class: 'ui-field' }, 'Angle (°) : ', angle), pick };
  const sync = () => {
    rows.c1.hidden = !['color', 'gradient'].includes(kind.value);
    rows.c2.hidden = rows.angle.hidden = kind.value !== 'gradient';
    rows.pick.hidden = kind.value !== 'image';
  };
  kind.addEventListener('change', sync);
  sync();
  openDialog('Format de l’arrière-plan', h('div', { class: 'fc-grid' }, h('label', { class: 'ui-field' }, 'Remplissage : ', kind), rows.c1, rows.c2, rows.angle, rows.pick,
    h('label', { class: 'ui-check' }, all, 'Appliquer à toutes les diapositives')), [
    { label: 'Annuler' },
    { label: 'OK', primary: true, action: () => {
      const bg: Background | undefined = kind.value === 'color' ? { type: 'color', color: c1.value } : kind.value === 'gradient' ? { type: 'gradient', from: c1.value, to: c2.value, angle: Number(angle.value) || 0 }
        : kind.value === 'image' && img ? { type: 'image', src: img } : undefined;
      d.change('Arrière-plan', (p) => { for (const s of all.checked ? p.slides : [d.slide]) { if (bg) s.bg = structuredClone(bg); else delete s.bg; } }, true);
    } },
  ]);
}
function footerDialog(): void {
  const p = cur.deck.pres;
  const f = p.footer ?? {};
  const date = h('input', { type: 'checkbox', checked: !!f.date }) as HTMLInputElement;
  const num = h('input', { type: 'checkbox', checked: !!f.number }) as HTMLInputElement;
  const hasText = h('input', { type: 'checkbox', checked: !!f.text }) as HTMLInputElement;
  const text = h('input', { class: 'ui-input', value: f.text ?? '' }) as HTMLInputElement;
  const notTitle = h('input', { type: 'checkbox', checked: f.notOnTitle !== false }) as HTMLInputElement;
  text.addEventListener('input', () => { hasText.checked = !!text.value; });
  openDialog('En-tête et pied de page', h('div', { class: 'fc-grid' },
    h('label', { class: 'ui-check' }, date, 'Date du jour'), h('label', { class: 'ui-check' }, num, 'Numéro de diapositive'),
    h('label', { class: 'ui-check' }, hasText, 'Pied de page :'), text,
    h('label', { class: 'ui-check' }, notTitle, 'Ne pas afficher sur la diapositive de titre')), [
    { label: 'Annuler' },
    { label: 'Appliquer partout', primary: true, action: () => {
      const nf = { date: date.checked || undefined, number: num.checked || undefined, text: hasText.checked && text.value.trim() ? text.value.trim() : undefined, notOnTitle: notTitle.checked || undefined };
      cur.deck.change('En-tête et pied de page', (pp) => { if (nf.date || nf.number || nf.text) pp.footer = nf; else delete pp.footer; }, true);
    } },
  ]);
}
function themeFonts(heading: string, body: string): void {
  cur.deck.change('Polices du thème', (p) => { p.themeOverride = { ...(p.themeOverride ?? {}), heading, body }; }, true);
}

// ---------- Transitions et animations ----------
const TRANSITIONS: { v: Transition['effect']; label: string; ic: IconNode }[] = [
  { v: 'none', label: 'Aucune', ic: I.Ban }, { v: 'fade', label: 'Fondu', ic: I.Blend }, { v: 'push', label: 'Pousser', ic: I.ArrowLeftToLine },
  { v: 'wipe', label: 'Balayer', ic: I.PanelRightOpen }, { v: 'cover', label: 'Couvrir', ic: I.Layers }, { v: 'split', label: 'Fractionner', ic: I.Columns2 },
  { v: 'zoom', label: 'Zoom', ic: I.ZoomIn },
];
function setTransition(patch: Partial<Transition>): void {
  const idx = cur.deck.targets();
  cur.deck.change('Transition', (p) => { for (const i of idx) { const s = p.slides[i]; s.transition = { ...(s.transition ?? { effect: 'none' }), ...patch }; } }, true);
  if (patch.effect && patch.effect !== 'none') previewTransition();
}
function transitionAll(): void {
  const t = cur.deck.slide.transition;
  cur.deck.change('Appliquer à toutes', (p) => { for (const s of p.slides) { if (t) s.transition = { ...t }; else delete s.transition; } }, true);
  toast('Transition appliquée à toutes les diapositives.');
}
function previewTransition(): void {
  const node = editor.el.querySelector<HTMLElement>('.stage-slide .slide');
  const t = cur.deck.slide.transition;
  if (!node || !t || t.effect === 'none') return;
  const dur = t.dur ?? 700;
  const opt = { duration: dur, easing: 'ease-in-out' };
  const map: Record<string, Keyframe[]> = {
    fade: [{ opacity: 0 }, { opacity: 1 }], push: [{ translate: '100% 0' }, { translate: '0 0' }], cover: [{ translate: '100% 0' }, { translate: '0 0' }],
    wipe: [{ clipPath: 'inset(0 100% 0 0)' }, { clipPath: 'inset(0 0 0 0)' }], split: [{ clipPath: 'inset(0 50% 0 50%)' }, { clipPath: 'inset(0 0 0 0)' }],
    zoom: [{ scale: '.3', opacity: 0 }, { scale: '1', opacity: 1 }],
  };
  node.animate(map[t.effect], opt);
}
const ANIMS: { v: Anim['effect'] | 'none'; label: string; ic: IconNode }[] = [
  { v: 'none', label: 'Aucune', ic: I.Ban }, { v: 'appear', label: 'Apparaître', ic: I.Sparkle }, { v: 'fade', label: 'Fondu', ic: I.Blend },
  { v: 'flyBottom', label: 'Entrée par le bas', ic: I.ArrowUp }, { v: 'flyLeft', label: 'Entrée par la gauche', ic: I.ArrowRight },
  { v: 'flyRight', label: 'Entrée par la droite', ic: I.ArrowLeft }, { v: 'flyTop', label: 'Entrée par le haut', ic: I.ArrowDown },
  { v: 'zoom', label: 'Zoom', ic: I.ZoomIn }, { v: 'wipe', label: 'Balayage', ic: I.PanelBottomOpen },
];
function setAnim(effect: Anim['effect'] | 'none'): void {
  const els = sel();
  if (!els.length) { toast('Sélectionnez d’abord un objet de la diapositive.'); return; }
  editor.stopEdit();
  cur.deck.change('Animation', () => {
    let max = Math.max(0, ...cur.deck.slide.elements.map((e) => e.anim?.order ?? 0));
    for (const e of cur.deck.selected) {
      if (effect === 'none') { delete e.anim; continue; }
      e.anim = e.anim ? { ...e.anim, effect } : { effect, order: ++max, trigger: 'click', dur: 500 };
    }
    renumber();
  });
  if (effect !== 'none') previewAnims(els.map((e) => e.id));
}
function renumber(): void {
  const list = cur.deck.slide.elements.filter((e) => e.anim).sort((a, b) => a.anim!.order - b.anim!.order);
  list.forEach((e, i) => { e.anim!.order = i + 1; });
}
function setAnimProp(patch: Partial<Anim>, label: string): void {
  cur.deck.change(label, () => { for (const e of cur.deck.selected) if (e.anim) Object.assign(e.anim, patch); });
}
function moveAnim(dir: -1 | 1): void {
  const e = sel()[0];
  if (!e?.anim) return;
  cur.deck.change('Ordre des animations', () => {
    const list = cur.deck.slide.elements.filter((x) => x.anim).sort((a, b) => a.anim!.order - b.anim!.order);
    const i = list.findIndex((x) => x.id === e.id), j = i + dir;
    if (j < 0 || j >= list.length) return;
    [list[i].anim!.order, list[j].anim!.order] = [list[j].anim!.order, list[i].anim!.order];
  });
}
function previewAnims(only?: string[]): void {
  const s = cur.deck.slide;
  const list = s.elements.filter((e) => e.anim && (!only || only.includes(e.id))).sort((a, b) => a.anim!.order - b.anim!.order);
  let t = 0;
  for (const e of list) {
    const n = editor.el.querySelector<HTMLElement>(`.stage-slide .el[data-id="${e.id}"]`);
    if (!n) continue;
    n.classList.add('anim-hidden');
    setTimeout(() => animateIn(n, e.anim!), t);
    t += (e.anim!.dur ?? 500) * 0.8 + 150;
  }
}

// ---------- Diaporama ----------
let showing: Slideshow | null = null;
function startShow(from = 0, presenter = false, record?: Narrator, after?: () => void): void {
  if (showing) return;
  editor.stopEdit();
  cur.deck.flush();
  if (cur.deck.pres.slides.every((s) => s.hidden)) { toast('Toutes les diapositives sont masquées.'); return; }
  showing = new Slideshow(structuredClone(cur.deck.pres), from, { presenter, record, onExit: (i) => {
    showing = null;
    void keepAwake();
    android?.show?.(false);
    if (android && history.state === 'diaporama') history.back();
    cur.deck.go(i);
    editor.setZoom('fit');
    after?.();
  } });
  void keepAwake();
  // Android : barres du système masquées ; le bouton Retour termine le diaporama au lieu de quitter l'application.
  android?.show?.(true);
  if (android) history.pushState('diaporama', '');
}
window.addEventListener('popstate', () => showing?.exit());
/** L'écran ne se met pas en veille pendant un diaporama. */
let awake: WakeLockSentinel | null = null;
async function keepAwake(): Promise<void> {
  try {
    if (showing && !document.hidden && (!awake || awake.released)) awake = await navigator.wakeLock?.request('screen') ?? null;
    if (!showing && awake) { const a = awake; awake = null; await a.release(); }
  } catch { /* refusé (batterie faible) ou non pris en charge */ }
}
document.addEventListener('visibilitychange', () => void keepAwake());
function toggleHidden(): void {
  const idx = cur.deck.targets();
  const hide = !cur.deck.slide.hidden;
  cur.deck.change(hide ? 'Masquer la diapositive' : 'Afficher la diapositive', (p) => { for (const i of idx) { if (hide) p.slides[i].hidden = true; else delete p.slides[i].hidden; } }, true);
}

// ---------- Rechercher et remplacer ----------
function findDialog(replace: boolean): void {
  editor.stopEdit();
  const what = h('input', { class: 'ui-input', placeholder: 'Rechercher' }) as HTMLInputElement;
  const by = h('input', { class: 'ui-input', placeholder: 'Remplacer par' }) as HTMLInputElement;
  const caseS = h('input', { type: 'checkbox' }) as HTMLInputElement;
  const info = h('p', { class: 'muted' });
  let pos = { s: cur.deck.cur, e: -1 };
  const matches = () => {
    const q = what.value;
    if (!q) return [];
    const out: { s: number; id: string }[] = [];
    const norm = (t: string) => (caseS.checked ? t : t.toLowerCase());
    cur.deck.pres.slides.forEach((s, si) => {
      for (const e of s.elements) {
        const txt = isTextual(e) ? plainText(e.html) : e.type === 'table' ? e.rows.flat().join('\n') : e.type === 'chart' ? [e.title ?? '', ...e.cats, ...e.series.map((x) => x.name)].join('\n') : '';
        if (norm(txt).includes(norm(q))) out.push({ s: si, id: e.id });
      }
      if (norm(s.notes).includes(norm(q))) out.push({ s: si, id: '' });
    });
    return out;
  };
  const next = () => {
    const m = matches();
    if (!m.length) { info.textContent = 'Aucun résultat.'; return; }
    const flat = m.map((x) => ({ ...x, k: x.s * 10000 + cur.deck.pres.slides[x.s].elements.findIndex((e) => e.id === x.id) }));
    const curK = pos.s * 10000 + pos.e;
    const hit = flat.find((x) => x.k > curK) ?? flat[0];
    pos = { s: hit.s, e: hit.k % 10000 };
    cur.deck.go(hit.s);
    cur.deck.sel = hit.id ? [hit.id] : [];
    cur.deck.emit();
    info.textContent = `${m.length} résultat${m.length > 1 ? 's' : ''}.`;
  };
  const replaceAll = () => {
    const q = what.value;
    if (!q) return;
    const re = new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), caseS.checked ? 'g' : 'gi');
    let n = 0;
    cur.deck.change('Remplacer', (p) => {
      for (const s of p.slides) {
        for (const e of s.elements) {
          if (isTextual(e) && e.html) {
            const doc = new DOMParser().parseFromString(`<div>${e.html}</div>`, 'text/html');
            const walker = doc.createTreeWalker(doc.body, NodeFilter.SHOW_TEXT);
            for (let t = walker.nextNode(); t; t = walker.nextNode()) {
              const v = t.nodeValue ?? '';
              const r = v.replace(re, () => { n++; return by.value; });
              if (r !== v) t.nodeValue = r;
            }
            e.html = doc.body.firstElementChild!.innerHTML;
          } else if (e.type === 'table') e.rows = e.rows.map((r) => r.map((c) => c.replace(re, () => { n++; return by.value; })));
          else if (e.type === 'chart') {
            const swap = (t: string) => t.replace(re, () => { n++; return by.value; });
            e.cats = e.cats.map(swap);
            e.series = e.series.map((x) => ({ ...x, name: swap(x.name) }));
            if (e.title) e.title = swap(e.title);
          }
        }
        s.notes = s.notes.replace(re, () => { n++; return by.value; });
      }
    });
    info.textContent = n ? `${n} remplacement${n > 1 ? 's' : ''}.` : 'Aucun résultat.';
  };
  what.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); next(); } });
  openDialog(replace ? 'Remplacer' : 'Rechercher', h('div', { class: 'fc-grid find-dlg' }, what, replace ? by : '', h('label', { class: 'ui-check' }, caseS, 'Respecter la casse'), info), [
    { label: 'Fermer' },
    ...(replace ? [{ label: 'Remplacer tout', action: () => { replaceAll(); return false; } }] : []),
    { label: 'Suivant', primary: true, action: () => { next(); return false; } },
  ]);
  setTimeout(() => what.focus(), 30);
}

// ---------- Menus contextuels ----------
function menuAt(x: number, y: number, items: MenuControl['items']): void {
  const a = h('div', { style: `position:fixed;left:${x}px;top:${y}px;width:1px;height:1px` });
  document.body.append(a);
  openMenu(a, items);
  setTimeout(() => a.remove(), 0);
}
function elementMenu(x: number, y: number): void {
  const els = sel();
  if (!els.length) {
    menuAt(x, y, [
      ...(clip ? [{ label: 'Coller', action: pasteEls }] : []),
      { label: 'Nouvelle diapositive', action: () => cur.deck.addSlide() },
      { label: 'Disposition…', action: () => setTimeout(() => menuAt(x, y, layoutItems()), 0) },
      { label: 'Format de l’arrière-plan…', action: backgroundDialog },
      { label: 'Zone de texte', action: insertTextBox },
    ]);
    return;
  }
  const e = els[0];
  const pic = e.type === 'image' && els.length === 1;
  menuAt(x, y, [
    { label: 'Couper', action: () => copySel(true) },
    { label: 'Copier', action: () => copySel() },
    ...(clip ? [{ label: 'Coller', action: pasteEls }] : []),
    { label: 'Dupliquer', action: duplicateSel },
    ...(isTextual(e) && els.length === 1 && !(e.type === 'shape' && isLine(e.shape)) ? [{ label: 'Modifier le texte', action: () => editor.startEdit(e.id, 'end') }] : []),
    ...(e.type === 'table' ? [{ label: 'Modifier le tableau…', action: () => editTable(e) }] : []),
    ...(e.type === 'chart' ? [{ label: 'Modifier les données…', action: () => editChart(e) }] : []),
    ...(avSel() ? [{ label: 'Lire', action: () => avDialog('play') }, { label: 'Découper…', action: () => avDialog('trim') }] : []),
    ...(pic ? pictureTools.menu() : [{ label: 'Supprimer', action: () => cur.deck.removeSel() }]),
    { label: 'Premier plan', action: () => cur.deck.order('front') },
    { label: 'Arrière-plan', action: () => cur.deck.order('back') },
    { label: 'Taille et position…', action: sizeDialog },
  ]);
}
function layoutItems(): MenuControl['items'] {
  return LAYOUTS.map((l) => ({ label: l.name, isActive: () => cur.deck.slide.layout === l.key, action: () => setLayout(l.key) }));
}
function setLayout(k: LayoutKey): void {
  editor.stopEdit();
  const idx = cur.deck.targets();
  cur.deck.change('Disposition', (p) => { for (const i of idx) p.slides[i] = applyLayout(p.slides[i], k, p.size); }, true);
}
function resetSlide(): void {
  editor.stopEdit();
  cur.deck.change('Rétablir', (p) => { const s = p.slides[cur.deck.cur]; p.slides[cur.deck.cur] = applyLayout(s, s.layout, p.size); }, true);
}
function slideMenu(x: number, y: number): void {
  const d = cur.deck;
  menuAt(x, y, [
    { label: 'Nouvelle diapositive', action: () => d.addSlide() },
    { label: 'Dupliquer la diapositive', action: () => d.duplicateSlides() },
    { label: 'Supprimer la diapositive', action: () => d.deleteSlides() },
    { label: d.slide.hidden ? 'Afficher la diapositive' : 'Masquer la diapositive', action: toggleHidden },
    { label: 'Disposition…', action: () => setTimeout(() => menuAt(x, y, layoutItems()), 0) },
    { label: 'Format de l’arrière-plan…', action: backgroundDialog },
    ...(d.cur > 0 ? [{ label: 'Monter', action: () => d.moveSlides(d.cur - 1) }] : []),
    ...(d.cur < d.pres.slides.length - 1 ? [{ label: 'Descendre', action: () => d.moveSlides(d.cur + 2) }] : []),
  ]);
}

// ---------- Ruban ----------
const editing = () => !!editor.tiptap;
const anySel = () => sel().length > 0;
/** Galerie des formes (icônes), comme dans PowerPoint ; s'ouvre sous le bouton du ruban. */
function shapePicker(label: string, fn: (k: ShapeKind) => void, noLines = false): void {
  document.querySelector('.shape-picker')?.remove();
  const anchor = [...document.querySelectorAll<HTMLElement>(`.ribbon [aria-label="${label}"], .ribbon [title="${label}"]`)].find((b) => b.offsetParent);
  const close = () => { pop.remove(); document.removeEventListener('pointerdown', outside, true); document.removeEventListener('keydown', esc, true); };
  const outside = (e: Event) => { if (!pop.contains(e.target as Node)) close(); };
  const esc = (e: KeyboardEvent) => { if (e.key === 'Escape') { e.stopPropagation(); close(); } };
  const pop = h('div', { class: 'shape-picker', role: 'dialog', 'aria-label': label },
    ...SHAPE_GROUPS.filter((g) => !noLines || g.label !== 'Lignes').map((g) => h('div', { class: 'sp-group' }, h('div', { class: 'sp-label' }, g.label),
      h('div', { class: 'sp-grid' }, ...g.items.map((it) => {
        const ico = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
        ico.setAttribute('viewBox', '-2 -2 28 28'); ico.setAttribute('width', '26'); ico.setAttribute('height', '26');
        const p = document.createElementNS('http://www.w3.org/2000/svg', 'path');
        const [w, hh] = it.kind === 'line' || it.kind === 'arrow' || it.kind === 'doubleArrow' ? [24, 24] : it.kind.includes('Arrow') && (it.kind.startsWith('up') || it.kind.startsWith('down')) ? [14, 24] : [24, it.kind === 'rect' || it.kind === 'roundRect' || it.kind.includes('Callout') ? 17 : 24];
        p.setAttribute('d', shapePath(it.kind, w, hh));
        p.setAttribute('transform', `translate(${(24 - w) / 2},${(24 - hh) / 2})`);
        p.setAttribute('fill', isLine(it.kind) ? 'none' : 'currentColor'); p.setAttribute('fill-opacity', '.18');
        p.setAttribute('stroke', 'currentColor'); p.setAttribute('stroke-width', '1.4'); p.setAttribute('stroke-linejoin', 'round');
        ico.append(p);
        if (it.kind === 'arrow' || it.kind === 'doubleArrow') {
          const head = document.createElementNS('http://www.w3.org/2000/svg', 'path');
          head.setAttribute('d', 'M24,24L16,22.5L22.5,16Z' + (it.kind === 'doubleArrow' ? 'M0,0L8,1.5L1.5,8Z' : '')); head.setAttribute('fill', 'currentColor');
          ico.append(head);
        }
        return h('button', { class: 'sp-item', title: it.label, 'aria-label': it.label, onclick: () => { close(); fn(it.kind); } }, ico);
      })))));
  document.body.append(pop);
  const r = anchor?.getBoundingClientRect() ?? { left: 100, bottom: 120 } as DOMRect;
  pop.style.left = `${Math.max(4, Math.min(r.left, innerWidth - pop.offsetWidth - 4))}px`;
  pop.style.top = `${Math.min(r.bottom + 4, Math.max(4, innerHeight - pop.offsetHeight - 4))}px`;
  setTimeout(() => { document.addEventListener('pointerdown', outside, true); document.addEventListener('keydown', esc, true); });
  (pop.querySelector('button') as HTMLElement | null)?.focus();
}
const colorPresets = (fn: (c: string) => void): MenuControl['items'] => {
  const t = themeOf(cur?.deck.pres ?? blank());
  return [
    ...t.accents.map((c, i) => ({ label: `Couleur du thème ${i + 1}`, action: () => fn(c) })),
    { label: 'Blanc', action: () => fn('#FFFFFF') }, { label: 'Noir', action: () => fn('#000000') }, { label: 'Gris', action: () => fn('#7F7F7F') },
  ];
};
const firstShape = () => sel().find((e) => e.type === 'shape' || e.type === 'text') as ShapeEl | TextEl | undefined;
const shapeSel = () => sel().some((e) => e.type === 'shape' || (e.type === 'text' && !editing()));

const tabs: RibbonTab[] = [
  { id: 'home', label: 'Accueil', groups: [
    { label: 'Presse-papiers', collapse: 3, controls: [
      { type: 'button', label: 'Coller', icon: I.ClipboardPaste, size: 'large', shortcut: 'Ctrl+V', action: () => void pasteFromSystem() },
      { type: 'button', label: 'Couper', icon: I.Scissors, shortcut: 'Ctrl+X', action: () => (editing() ? document.execCommand('cut') : copySel(true)) },
      { type: 'button', label: 'Copier', icon: I.Copy, shortcut: 'Ctrl+C', action: () => (editing() ? document.execCommand('copy') : copySel()) },
      { type: 'button', label: 'Dupliquer', icon: I.CopyPlus, shortcut: 'Ctrl+D', action: duplicateSel },
    ] },
    { label: 'Diapositives', collapse: 6, controls: [
      { type: 'menu', label: 'Nouvelle diapositive', icon: I.SquarePlus, size: 'large', items: LAYOUTS.map((l) => ({ label: l.name, action: () => cur.deck.addSlide(l.key) })) },
      { type: 'menu', label: 'Disposition', icon: I.LayoutTemplate, items: [] },
      { type: 'button', label: 'Rétablir', icon: I.RotateCcw, showLabel: true, action: resetSlide },
      { type: 'button', label: 'Supprimer', icon: I.Trash2, showLabel: true, action: () => cur.deck.deleteSlides() },
    ] },
    { label: 'Police', collapse: 8, controls: [
      { type: 'select', label: 'Police', width: 140, options: FONTS.map((f) => ({ value: f, label: f })), getValue: curFont, onChange: setFont },
      { type: 'select', label: 'Taille de police', width: 62, options: FONT_SIZES.map((s) => ({ value: String(s), label: String(s) })), getValue: curFontSize, onChange: (v) => setFontSize(Number(v)) },
      { type: 'button', label: 'Augmenter la taille de police', icon: I.AArrowUp, shortcut: 'Ctrl+Maj+>', action: () => growFont(1) },
      { type: 'button', label: 'Diminuer la taille de police', icon: I.AArrowDown, shortcut: 'Ctrl+Maj+<', action: () => growFont(-1) },
      { type: 'button', label: 'Effacer la mise en forme', icon: I.RemoveFormatting, action: clearFormat },
      { type: 'break' },
      { type: 'button', label: 'Gras', icon: I.Bold, shortcut: 'Ctrl+G', isActive: () => textState((e) => e.isActive('bold')), action: () => fmt('Gras', (c) => c.toggleBold()) },
      { type: 'button', label: 'Italique', icon: I.Italic, shortcut: 'Ctrl+I', isActive: () => textState((e) => e.isActive('italic')), action: () => fmt('Italique', (c) => c.toggleItalic()) },
      { type: 'button', label: 'Souligné', icon: I.Underline, shortcut: 'Ctrl+U', isActive: () => textState((e) => e.isActive('underline')), action: () => fmt('Souligné', (c) => c.toggleUnderline()) },
      { type: 'button', label: 'Barré', icon: I.Strikethrough, isActive: () => textState((e) => e.isActive('strike')), action: () => fmt('Barré', (c) => c.toggleStrike()) },
      { type: 'color', label: 'Couleur de police', icon: I.Baseline, getValue: () => (editor.tiptap?.getAttributes('textStyle').color as string) ?? textSel()[0]?.color ?? '#C00000', onChange: setColor },
      { type: 'color', label: 'Surlignage', icon: I.Highlighter, getValue: () => '#FFFF00', onChange: (c) => fmt('Surlignage', (x) => x.setBackgroundColor(c)) },
    ] },
    { label: 'Paragraphe', collapse: 7, controls: [
      { type: 'button', label: 'Puces', icon: I.List, isActive: () => textState((e) => e.isActive('bulletList')), action: () => list('bullet') },
      { type: 'button', label: 'Numérotation', icon: I.ListOrdered, isActive: () => textState((e) => e.isActive('orderedList')), action: () => list('ordered') },
      { type: 'button', label: 'Diminuer le niveau de liste', icon: I.IndentDecrease, shortcut: 'Maj+Tab', action: () => indent(-1) },
      { type: 'button', label: 'Augmenter le niveau de liste', icon: I.IndentIncrease, shortcut: 'Tab', action: () => indent(1) },
      { type: 'break' },
      { type: 'button', label: 'Aligner à gauche', icon: I.AlignLeft, shortcut: 'Ctrl+L', isActive: () => hasText() && curAlign() === 'left', action: () => setAlign('left') },
      { type: 'button', label: 'Centrer', icon: I.AlignCenter, shortcut: 'Ctrl+E', isActive: () => hasText() && curAlign() === 'center', action: () => setAlign('center') },
      { type: 'button', label: 'Aligner à droite', icon: I.AlignRight, shortcut: 'Ctrl+R', isActive: () => hasText() && curAlign() === 'right', action: () => setAlign('right') },
      { type: 'button', label: 'Justifier', icon: I.AlignJustify, shortcut: 'Ctrl+J', isActive: () => hasText() && curAlign() === 'justify', action: () => setAlign('justify') },
      { type: 'menu', label: 'Aligner le texte verticalement', icon: I.AlignVerticalJustifyCenter, size: 'small', items: [
        { label: 'En haut', action: () => setValign('top'), isActive: () => (textSel()[0]?.valign ?? 'top') === 'top' },
        { label: 'Au milieu', action: () => setValign('middle'), isActive: () => textSel()[0]?.valign === 'middle' },
        { label: 'En bas', action: () => setValign('bottom'), isActive: () => textSel()[0]?.valign === 'bottom' },
      ] },
    ] },
    { label: 'Dessin', collapse: 5, controls: [
      { type: 'button', label: 'Formes', icon: I.Shapes, size: 'large', action: () => shapePicker('Formes', insertShape) },
      { type: 'menu', label: 'Organiser', icon: I.Layers, size: 'large', items: [
        { label: 'Mettre au premier plan', action: () => cur.deck.order('front') }, { label: 'Mettre à l’arrière-plan', action: () => cur.deck.order('back') },
        { label: 'Avancer', action: () => cur.deck.order('forward') }, { label: 'Reculer', action: () => cur.deck.order('backward') },
        { label: 'Aligner à gauche', action: () => align('left') }, { label: 'Centrer horizontalement', action: () => align('hcenter') }, { label: 'Aligner à droite', action: () => align('right') },
        { label: 'Aligner en haut', action: () => align('top') }, { label: 'Centrer verticalement', action: () => align('vcenter') }, { label: 'Aligner en bas', action: () => align('bottom') },
        { label: 'Distribuer horizontalement', action: () => distribute(true) }, { label: 'Distribuer verticalement', action: () => distribute(false) },
      ] },
      { type: 'color', label: 'Remplissage de la forme', icon: I.PaintBucket, isEnabled: shapeSel, getValue: () => firstShape()?.fill ?? themeOf(cur.deck.pres).accents[0], onChange: (c) => setFill(c) },
      { type: 'color', label: 'Contour de la forme', icon: I.PenLine, isEnabled: shapeSel, getValue: () => firstShape()?.line?.color ?? '#404040', onChange: (c) => setLine({ color: c }) },
    ] },
    { label: 'Modification', collapse: 2, controls: [
      { type: 'button', label: 'Rechercher', icon: I.Search, showLabel: true, shortcut: 'Ctrl+F', action: () => findDialog(false) },
      { type: 'button', label: 'Remplacer', icon: I.Replace, showLabel: true, shortcut: 'Ctrl+H', action: () => findDialog(true) },
      { type: 'button', label: 'Sélectionner tout', icon: I.SquareDashedMousePointer, showLabel: true, action: () => selectAll() },
    ] },
  ] },
  { id: 'insert', label: 'Insertion', groups: [
    { label: 'Diapositives', controls: [
      { type: 'menu', label: 'Nouvelle diapositive', icon: I.SquarePlus, size: 'large', items: LAYOUTS.map((l) => ({ label: l.name, action: () => cur.deck.addSlide(l.key) })) },
      { type: 'button', label: 'Dupliquer la diapositive', icon: I.Copy, showLabel: true, action: () => cur.deck.duplicateSlides() },
    ] },
    { label: 'Tableaux', controls: [{ type: 'button', label: 'Tableau', icon: I.Table, size: 'large', action: insertTable }] },
    { label: 'Images', controls: [{ type: 'button', label: 'Images', icon: I.Image, size: 'large', action: () => void insertPicture() }] },
    { label: 'Multimédia', controls: [
      { type: 'button', label: 'Vidéo', icon: I.Film, size: 'large', action: () => void insertAv('video') },
      { type: 'menu', label: 'Audio', icon: I.Volume2, size: 'large', items: [
        { label: 'À partir d’un fichier…', action: () => void insertAv('audio') }, { label: 'Enregistrer un son…', action: () => void recordSound() }] },
    ] },
    { label: 'Illustrations', controls: [
      { type: 'button', label: 'Formes', icon: I.Shapes, size: 'large', action: () => shapePicker('Formes', insertShape) },
      { type: 'menu', label: 'Graphique', icon: I.ChartColumn, size: 'large', items: [
        ...CHART_KINDS.map((k) => ({ label: k.label, action: () => insertChart(k.kind) })), { label: 'Depuis un classeur…', action: () => void chartFromFile() }] },
    ] },
    { label: 'Texte', controls: [
      { type: 'button', label: 'Zone de texte', icon: I.TextCursorInput, size: 'large', action: insertTextBox },
      { type: 'button', label: 'En-tête et pied de page', icon: I.PanelBottom, size: 'large', action: footerDialog },
      { type: 'button', label: 'Date', icon: I.CalendarDays, showLabel: true, action: () => insertTextAt(new Intl.DateTimeFormat('fr-FR', { dateStyle: 'long' }).format(new Date())) },
      { type: 'button', label: 'Numéro de diapositive', icon: I.Hash, showLabel: true, action: () => insertTextAt(String(cur.deck.cur + 1)) },
    ] },
  ] },
  { id: 'design', label: 'Création', groups: [
    { label: 'Thèmes', controls: [
      { type: 'gallery', label: 'Thèmes', items: THEMES.map((t) => ({ value: t.key, label: t.name, className: `theme-swatch th-${t.key}` })), getValue: () => cur.deck.pres.theme, onChange: setTheme },
    ] },
    { label: 'Variantes', collapse: 2, controls: [
      { type: 'menu', label: 'Polices', icon: I.Type, items: [
        { label: 'Celles du thème', action: () => cur.deck.change('Polices du thème', (p) => { if (p.themeOverride) { delete p.themeOverride.heading; delete p.themeOverride.body; } }, true) },
        { label: 'Calibri Light / Calibri', action: () => themeFonts('Calibri Light', 'Calibri') },
        { label: 'Arial', action: () => themeFonts('Arial', 'Arial') },
        { label: 'Cambria / Calibri', action: () => themeFonts('Cambria', 'Calibri') },
        { label: 'Times New Roman', action: () => themeFonts('Times New Roman', 'Times New Roman') },
        { label: 'Verdana', action: () => themeFonts('Verdana', 'Verdana') },
      ] },
      { type: 'color', label: 'Couleur principale', icon: I.Palette, getValue: () => themeOf(cur.deck.pres).accents[0], onChange: (c) => cur.deck.change('Couleur du thème', (p) => { p.themeOverride = { ...(p.themeOverride ?? {}), accent: c }; }, true) },
    ] },
    { label: 'Personnaliser', controls: [
      { type: 'menu', label: 'Taille des diapositives', icon: I.RectangleHorizontal, size: 'large', items: [
        { label: 'Grand écran (16:9)', action: () => setSize('16:9'), isActive: () => cur.deck.pres.size === '16:9' },
        { label: 'Standard (4:3)', action: () => setSize('4:3'), isActive: () => cur.deck.pres.size === '4:3' },
      ] },
      { type: 'button', label: 'Format de l’arrière-plan', icon: I.PaintRoller, size: 'large', action: backgroundDialog },
    ] },
  ] },
  { id: 'transitions', label: 'Transitions', groups: [
    { label: 'Aperçu', controls: [{ type: 'button', label: 'Aperçu', icon: I.Play, size: 'large', action: previewTransition }] },
    { label: 'Transition vers cette diapositive', controls: TRANSITIONS.map((t) => ({ type: 'button' as const, label: t.label, icon: t.ic, size: 'large' as const,
      isActive: () => (cur.deck.slide.transition?.effect ?? 'none') === t.v, action: () => setTransition({ effect: t.v }) })) },
    { label: 'Minutage', collapse: 1, controls: [
      { type: 'select', label: 'Durée', width: 110, options: [['400', 'Rapide (0,4 s)'], ['700', 'Moyenne (0,7 s)'], ['1200', 'Lente (1,2 s)'], ['2000', 'Très lente (2 s)']].map(([value, label]) => ({ value, label })),
        getValue: () => String(cur.deck.slide.transition?.dur ?? 700), onChange: (v) => setTransition({ dur: Number(v) }) },
      { type: 'select', label: 'Passer à la diapositive suivante', width: 150, options: [['', 'Manuellement'], ['3000', 'Après 3 s'], ['5000', 'Après 5 s'], ['10000', 'Après 10 s'], ['30000', 'Après 30 s'], ['60000', 'Après 1 min']].map(([value, label]) => ({ value, label })),
        getValue: () => String(cur.deck.slide.transition?.advance ?? ''), onChange: (v) => setTransition({ advance: v ? Number(v) : undefined }) },
      { type: 'button', label: 'Appliquer partout', icon: I.CopyCheck, showLabel: true, action: transitionAll },
    ] },
  ] },
  { id: 'animations', label: 'Animations', groups: [
    { label: 'Aperçu', controls: [{ type: 'button', label: 'Aperçu', icon: I.Play, size: 'large', action: () => previewAnims() }] },
    { label: 'Animation', controls: ANIMS.map((a) => ({ type: 'button' as const, label: a.label, icon: a.ic, size: 'large' as const,
      isActive: () => anySel() && (a.v === 'none' ? !sel()[0].anim : sel()[0].anim?.effect === a.v), action: () => setAnim(a.v) })) },
    { label: 'Minutage', collapse: 1, controls: [
      { type: 'select', label: 'Démarrer', width: 170, options: [['click', 'Au clic'], ['with', 'Avec la précédente'], ['after', 'Après la précédente']].map(([value, label]) => ({ value, label })),
        getValue: () => sel()[0]?.anim?.trigger ?? 'click', onChange: (v) => setAnimProp({ trigger: v as Anim['trigger'] }, 'Démarrage de l’animation') },
      { type: 'select', label: 'Durée', width: 110, options: [['300', 'Rapide (0,3 s)'], ['500', 'Moyenne (0,5 s)'], ['1000', 'Lente (1 s)'], ['2000', 'Très lente (2 s)']].map(([value, label]) => ({ value, label })),
        getValue: () => String(sel()[0]?.anim?.dur ?? 500), onChange: (v) => setAnimProp({ dur: Number(v) }, 'Durée de l’animation') },
      { type: 'button', label: 'Déplacer avant', icon: I.ArrowUp, showLabel: true, action: () => moveAnim(-1) },
      { type: 'button', label: 'Déplacer après', icon: I.ArrowDown, showLabel: true, action: () => moveAnim(1) },
    ] },
  ] },
  { id: 'show', label: 'Diaporama', groups: [
    { label: 'Démarrage du diaporama', controls: [
      { type: 'button', label: 'À partir du début', icon: I.Play, size: 'large', shortcut: 'F5', action: () => startShow(0) },
      { type: 'button', label: 'À partir de la diapositive actuelle', icon: I.Presentation, size: 'large', shortcut: 'Maj+F5', action: () => startShow(cur.deck.cur) },
    ] },
    { label: 'Configuration', controls: [
      { type: 'button', label: 'Mode présentateur', icon: I.MonitorSpeaker, size: 'large', shortcut: 'Alt+F5', action: () => startShow(cur.deck.cur, true) },
      { type: 'button', label: 'Masquer la diapositive', icon: I.EyeOff, size: 'large', isActive: () => !!cur.deck.slide.hidden, action: toggleHidden },
    ] },
    { label: 'Voix', controls: [
      { type: 'menu', label: 'Enregistrer la voix', icon: I.Mic, size: 'large', items: [
        { label: 'À partir du début', action: () => void recordShow(0) },
        { label: 'À partir de la diapositive actuelle', action: () => void recordShow(cur.deck.cur) }] },
      { type: 'menu', label: 'Effacer la voix', icon: I.MicOff, items: [
        { label: 'De cette diapositive', action: () => clearNarration(false) },
        { label: 'De toutes les diapositives', action: () => clearNarration(true) }] },
    ] },
  ] },
  { id: 'review', label: 'Révision', groups: [
    { label: 'Vérification', controls: [
      { type: 'button', label: 'Vérifier l’accessibilité', icon: I.PersonStanding, size: 'large', action: () => accessibilityDialog(() => checkDeck(cur.deck, backColor)) },
      { type: 'button', label: 'Rechercher', icon: I.Search, size: 'large', shortcut: 'Ctrl+F', action: () => findDialog(false) },
    ] },
  ] },
  { id: 'view', label: 'Affichage', groups: [
    { label: 'Modes d’affichage', controls: [
      { type: 'button', label: 'Normal', icon: I.PanelLeft, size: 'large', isActive: () => view === 'normal', action: () => setView('normal') },
      { type: 'button', label: 'Trieuse de diapositives', icon: I.LayoutGrid, size: 'large', isActive: () => view === 'sorter', action: () => setView('sorter') },
    ] },
    { label: 'Afficher', controls: [{ type: 'button', label: 'Notes', icon: I.NotebookPen, size: 'large', isActive: () => notesOpen, action: () => toggleNotes() }] },
    { label: 'Zoom', controls: [
      { type: 'button', label: 'Zoom avant', icon: I.ZoomIn, size: 'large', action: () => editor.setZoom(editor.zoom + 0.1) },
      { type: 'button', label: 'Zoom arrière', icon: I.ZoomOut, size: 'large', action: () => editor.setZoom(editor.zoom - 0.1) },
      { type: 'button', label: 'Ajuster à la fenêtre', icon: I.Scan, size: 'large', action: () => editor.setZoom('fit') },
    ] },
  ] },
  { id: 'shape', label: 'Format de la forme', contextual: () => sel().some((e) => e.type === 'shape' || e.type === 'text' || e.type === 'table') && !sel().some((e) => e.type === 'image'), groups: [
    { label: 'Insérer des formes', collapse: 1, controls: [
      { type: 'button', label: 'Modifier la forme', icon: I.Shapes, size: 'large', action: () => shapePicker('Modifier la forme', changeShape, true) },
    ] },
    { label: 'Styles de forme', collapse: 4, controls: [
      { type: 'color', label: 'Remplissage', icon: I.PaintBucket, getValue: () => firstShape()?.fill ?? themeOf(cur.deck.pres).accents[0], onChange: (c) => setFill(c) },
      { type: 'menu', label: 'Remplissage', icon: I.PaintBucket, size: 'small', items: [{ label: 'Aucun remplissage', action: () => setFill(null) }, ...colorPresets((c) => setFill(c))] },
      { type: 'color', label: 'Contour', icon: I.PenLine, getValue: () => firstShape()?.line?.color ?? '#404040', onChange: (c) => setLine({ color: c }) },
      { type: 'menu', label: 'Contour', icon: I.PenLine, size: 'small', items: [
        { label: 'Aucun contour', action: () => setLine(null) },
        ...[0.75, 1.5, 2.25, 3, 4.5, 6].map((w) => ({ label: `Épaisseur ${String(w).replace('.', ',')} pt`, action: () => setLine({ width: Math.round(w * (96 / 72) * 10) / 10 }) })),
        { label: 'Trait plein', action: () => setLine({ dash: 'solid' }) }, { label: 'Tirets', action: () => setLine({ dash: 'dash' }) }, { label: 'Pointillés', action: () => setLine({ dash: 'dot' }) },
      ] },
      { type: 'button', label: 'Ombre', icon: I.Layers2, showLabel: true, isActive: () => !!(firstShape() as ShapeEl | undefined)?.shadow,
        action: () => cur.deck.updateSel((e) => { if (e.type === 'shape') e.shadow = !e.shadow || undefined; }, 'Ombre') },
      { type: 'button', label: 'Ajuster le texte', icon: I.Shrink, showLabel: true, isActive: () => !!firstShape()?.autofit,
        action: () => cur.deck.updateSel((e) => { if (isTextual(e)) e.autofit = !e.autofit || undefined; }, 'Ajuster le texte') },
    ] },
    { label: 'Organiser', collapse: 3, controls: [
      { type: 'button', label: 'Premier plan', icon: I.BringToFront, showLabel: true, action: () => cur.deck.order('front') },
      { type: 'button', label: 'Arrière-plan', icon: I.SendToBack, showLabel: true, action: () => cur.deck.order('back') },
      { type: 'menu', label: 'Aligner', icon: I.AlignHorizontalJustifyCenter, items: [
        { label: 'Aligner à gauche', action: () => align('left') }, { label: 'Centrer', action: () => align('hcenter') }, { label: 'Aligner à droite', action: () => align('right') },
        { label: 'Aligner en haut', action: () => align('top') }, { label: 'Au milieu', action: () => align('vcenter') }, { label: 'Aligner en bas', action: () => align('bottom') },
        { label: 'Distribuer horizontalement', action: () => distribute(true) }, { label: 'Distribuer verticalement', action: () => distribute(false) },
      ] },
      { type: 'menu', label: 'Faire pivoter', icon: I.RotateCw, items: [
        { label: 'Faire pivoter à droite de 90°', action: () => rotateSel(90) }, { label: 'Faire pivoter à gauche de 90°', action: () => rotateSel(-90) },
        { label: 'Retourner horizontalement', action: () => flipSel(true) }, { label: 'Retourner verticalement', action: () => flipSel(false) },
      ] },
    ] },
    { label: 'Taille', collapse: 2, controls: [{ type: 'button', label: 'Taille et position', icon: I.Scaling, size: 'large', action: sizeDialog }] },
  ] },
];
// Le menu « Disposition » est calculé à l'ouverture (coche de la disposition active).
const layoutCtl = tabs[0].groups[1].controls[1] as MenuControl;
Object.defineProperty(layoutCtl, 'items', { get: layoutItems });
const pictureTools = createPictureTools({
  pic: () => { const s = sel(); return s.length === 1 && s[0].type === 'image' ? s[0] : undefined; },
  update: (id, patch, label) => cur.deck.update(id, patch, label),
  remove: () => cur.deck.removeSel(),
  all: () => cur.deck.pres.slides.flatMap((s) => s.elements.filter((e): e is PicEl => e.type === 'image')),
  replaceAll: (patches, label) => cur.deck.change(label, (p) => { for (const s of p.slides) for (const e of s.elements) { const x = patches.get(e.id); if (x) Object.assign(e, x); } }),
});
tabs.push(pictureTools.tab);
tabs.push({ id: 'media', label: 'Lecture', contextual: () => !!avSel(), groups: [
  { label: 'Aperçu', controls: [{ type: 'button', label: 'Lire', icon: I.Play, size: 'large', action: () => avDialog('play') }] },
  { label: 'Modification', collapse: 2, controls: [
    { type: 'button', label: 'Découper', icon: I.Scissors, size: 'large', action: () => avDialog('trim') },
    { type: 'button', label: 'Image d’aperçu', icon: I.Image, size: 'large', isEnabled: () => avSel()?.kind === 'video', action: () => avDialog('poster') },
  ] },
  { label: 'Options de lecture', collapse: 1, controls: [
    { type: 'select', label: 'Démarrage', width: 170, options: [{ value: 'click', label: 'Au clic sur l’objet' }, { value: 'auto', label: 'Automatiquement' }],
      getValue: () => (avSel()?.auto ? 'auto' : 'click'), onChange: (v) => setAv({ auto: v === 'auto' || undefined }, 'Démarrage') },
    { type: 'select', label: 'Volume', width: 100, options: [['1', 'Fort'], ['0.6', 'Moyen'], ['0.3', 'Faible'], ['0', 'Muet']].map(([value, label]) => ({ value, label })),
      getValue: () => { const v = avSel()?.volume ?? 1; return v > 0.8 ? '1' : v > 0.45 ? '0.6' : v > 0.05 ? '0.3' : '0'; }, onChange: (v) => setAv({ volume: v === '1' ? undefined : Number(v) }, 'Volume') },
    { type: 'button', label: 'Lire en boucle', icon: I.Repeat, showLabel: true, isActive: () => !!avSel()?.loop, action: () => setAv({ loop: !avSel()?.loop || undefined }, 'Lire en boucle') },
    { type: 'button', label: 'Sur toutes les diapositives', icon: I.Layers, showLabel: true, isEnabled: () => avSel()?.kind === 'audio', isActive: () => !!avSel()?.across, action: () => setAv({ across: !avSel()?.across || undefined, ...(avSel()?.across ? {} : { auto: true }) }, 'Sur toutes les diapositives') },
    { type: 'button', label: 'Masquer l’icône', icon: I.EyeOff, showLabel: true, isEnabled: () => avSel()?.kind === 'audio', isActive: () => !!avSel()?.hideIcon, action: () => setAv({ hideIcon: !avSel()?.hideIcon || undefined }, 'Masquer l’icône') },
  ] },
  { label: 'Fichier', collapse: 2, controls: [
    { type: 'button', label: 'Remplacer', icon: I.RefreshCw, showLabel: true, action: () => void replaceAv() },
    { type: 'button', label: 'Enregistrer le fichier', icon: I.FileDown, showLabel: true, action: saveAv },
    { type: 'button', label: 'Taille et position', icon: I.Scaling, showLabel: true, action: sizeDialog },
  ] },
] });
tabs.push({ id: 'chart', label: 'Graphique', contextual: () => !!chartSel(), groups: [
  { label: 'Données', controls: [
    { type: 'button', label: 'Modifier les données', icon: I.Table2, size: 'large', action: () => { const c = chartSel(); if (c) editChart(c); } },
    { type: 'button', label: 'Depuis un classeur', icon: I.FileSpreadsheet, size: 'large', action: () => void chartFromFile(chartSel()) },
  ] },
  { label: 'Type', controls: [
    { type: 'menu', label: 'Type de graphique', icon: I.ChartColumn, size: 'large', items: CHART_KINDS.map((k) => ({ label: k.label, action: () => setChart({ kind: k.kind }, 'Type de graphique'), isActive: () => chartSel()?.kind === k.kind })) },
    { type: 'button', label: 'Empilé', icon: I.ChartColumnStacked, showLabel: true, isEnabled: () => ['col', 'bar', 'area'].includes(chartSel()?.kind ?? ''), isActive: () => !!chartSel()?.stacked, action: () => setChart({ stacked: !chartSel()?.stacked || undefined }, 'Empilé') },
  ] },
  { label: 'Présentation', collapse: 2, controls: [
    { type: 'button', label: 'Titre', icon: I.Heading, size: 'large', action: () => void chartTitle() },
    { type: 'select', label: 'Légende', width: 150, options: [{ value: 'auto', label: 'Légende automatique' }, { value: 'bottom', label: 'Légende en bas' }, { value: 'right', label: 'Légende à droite' }, { value: 'top', label: 'Légende en haut' }, { value: 'none', label: 'Sans légende' }],
      getValue: () => chartSel()?.legend ?? 'auto', onChange: (v) => setChart({ legend: v === 'auto' ? undefined : v as ChartEl['legend'] }, 'Légende') },
    { type: 'select', label: 'Taille du texte', width: 80, options: [10, 12, 14, 16, 18, 20, 24].map((n) => ({ value: String(n), label: `${n} pt` })), getValue: () => String(chartSel()?.size ?? 14), onChange: (v) => setChart({ size: Number(v) }, 'Taille du texte') },
    { type: 'button', label: 'Afficher les valeurs', icon: I.Tag, showLabel: true, isActive: () => { const c = chartSel(); return !!c && (c.labels ?? (c.kind === 'pie' || c.kind === 'doughnut')); },
      action: () => { const c = chartSel(); if (c) setChart({ labels: !(c.labels ?? (c.kind === 'pie' || c.kind === 'doughnut')) }, 'Afficher les valeurs'); } },
  ] },
  { label: 'Objet', collapse: 3, controls: [
    { type: 'button', label: 'Texte de remplacement', icon: I.MessageSquareText, size: 'large', action: () => void chartAlt() },
    { type: 'button', label: 'Taille et position', icon: I.Scaling, showLabel: true, action: sizeDialog },
    { type: 'button', label: 'Premier plan', icon: I.BringToFront, showLabel: true, action: () => cur.deck.order('front') },
    { type: 'button', label: 'Arrière-plan', icon: I.SendToBack, showLabel: true, action: () => cur.deck.order('back') },
  ] },
] });
const ribbon = new Ribbon({ tabs, onFile: () => backstage() });
shell.ribbonSlot.append(ribbon.el);

function insertTextAt(text: string): void {
  const ed = editor.tiptap;
  if (ed) { ed.chain().focus().insertContent(text).run(); return; }
  const e: TextEl = { id: uid(), type: 'text', ...center(400, 50), w: 400, h: 50, html: `<p>${text}</p>`, size: 18 };
  cur.deck.addElement(e, 'Insérer');
}
function selectAll(): void {
  if (editor.tiptap) { editor.tiptap.commands.selectAll(); return; }
  cur.deck.sel = cur.deck.slide.elements.map((e) => e.id);
  editor.drawSelection();
  updateUI();
}

// ---------- Fichiers ----------
async function open(): Promise<void> {
  const f = await openFile(OPENABLE);
  if (f) await openData(f.name, f.data, f.handle);
}
async function openData(name: string, data: ArrayBuffer, handle?: unknown, libId?: string): Promise<void> {
  const already = libId && docs.find((d) => d.libId === libId);
  if (already) { activate(already); return; }
  const ext = name.toLowerCase().split('.').pop() ?? '';
  if (ext === 'ppt') {
    openDialog('Format non pris en charge', h('p', {}, `« ${name} » est une ancienne présentation PowerPoint (.ppt, avant 2007). Ouvrez-la dans PowerPoint ou LibreOffice et enregistrez-la en .pptx ou .odp.`));
    return;
  }
  try {
    toast('Ouverture…', 1200);
    const r = ext === 'odp' ? await readOdp(data) : await readPptx(data);
    const format: SaveFormat = ext === 'odp' ? 'odp' : 'pptx';
    // Un diaporama PowerPoint (.ppsx) s'ouvre et s'enregistre comme présentation .pptx.
    const rec = makeDoc(new Deck(r.pres), baseName(name), format, ext === 'ppsx' ? undefined : handle, libId);
    // Une présentation vierge non modifiée est remplacée par celle qu'on ouvre.
    const replace = docs.length === 1 && !dirty(cur) && cur.deck.pres.slides.length === 1 && cur.deck.version === 0 && !cur.handle && !cur.libId;
    if (replace) { const old = cur; old.off(); docs.splice(0, 1); }
    show(rec);
    if (r.warnings.length) toast(`Présentation ouverte : ${r.warnings.join(' · ')}.`, 6000);
  } catch (e) {
    console.error(e);
    openDialog('Impossible d’ouvrir le fichier', h('p', {}, `« ${name} » n’a pas pu être lu. Il est peut-être endommagé ou protégé par un mot de passe.`));
  }
}
async function save(saveAs = false, format: SaveFormat = cur.format): Promise<boolean> {
  editor.stopEdit();
  const d = cur;
  d.deck.flush();
  let blob: Blob;
  try { blob = format === 'odp' ? await writeOdp(d.deck.pres) : await writePptx(d.deck.pres); }
  catch (e) { console.error(e); toast('L’enregistrement a échoué.'); return false; }
  const version = d.deck.version;
  if (!canSaveInPlace()) {
    const update = !saveAs && format === d.format && d.libId;
    try {
      d.libId = await putLibrary(update ? d.libId : undefined, `${d.name}.${format}`, format, blob);
      d.format = format;
      d.saved = version;
      scheduleDraft();
      updateUI();
    } catch (e) { console.error(e); }
    if (update) { toast(`Enregistré sur cet appareil : ${d.name}.${format}`); return true; }
  }
  const handle = !saveAs && format === d.format ? d.handle : undefined;
  const res = await saveFile(`${d.name}.${format}`, blob, TYPES[format], handle);
  if (!res) {
    if (d.libId && !dirty(d)) toast('Gardé sur cet appareil (Fichier › Ouvrir). Aucune copie envoyée vers Fichiers.', 5000);
    return !!(d.libId && !dirty(d));
  }
  d.handle = res.handle;
  d.format = format;
  d.name = baseName(res.name);
  shell.setTitle(d.name);
  d.saved = version;
  scheduleDraft();
  updateUI();
  return true;
}
async function exportImages(format: 'png' | 'jpeg', all: boolean): Promise<void> {
  editor.stopEdit();
  toast('Préparation des images…', 2500);
  try {
    const r = await slidesToImages(cur.deck.pres, format, all ? undefined : cur.deck.cur);
    const name = all ? cur.name : `${cur.name} - diapositive ${cur.deck.cur + 1}`;
    await saveFile(`${name}.${r.ext}`, r.blob, r.ext === 'zip' ? { description: 'Archive ZIP', mime: 'application/zip', extensions: ['.zip'] }
      : { description: format === 'png' ? 'Image PNG' : 'Image JPEG', mime: format === 'png' ? 'image/png' : 'image/jpeg', extensions: [`.${r.ext}`] });
  } catch (e) { console.error(e); toast('L’export a échoué.'); }
}
function printDialog(pdf = false): void {
  editor.stopEdit();
  const mode = h('select', { class: 'ui-input' }, h('option', { value: 'slides' }, 'Diapositives en pleine page'), h('option', { value: 'notes' }, 'Pages de notes'),
    h('option', { value: 'handout3' }, 'Documents : 3 diapositives par page (avec lignes)'), h('option', { value: 'handout6' }, 'Documents : 6 diapositives par page')) as HTMLSelectElement;
  const hidden = h('input', { type: 'checkbox' }) as HTMLInputElement;
  openDialog(pdf ? 'Exporter en PDF' : 'Imprimer', h('div', { class: 'fc-grid' },
    h('label', { class: 'ui-field' }, 'Imprimer : ', mode), h('label', { class: 'ui-check' }, hidden, 'Inclure les diapositives masquées'),
    h('p', { class: 'muted' }, 'Pour un PDF, choisissez « Enregistrer au format PDF » (ou « Microsoft Print to PDF ») comme imprimante.')), [
    { label: 'Annuler' },
    { label: pdf ? 'Créer le PDF' : 'Imprimer', primary: true, action: () => runPrint(mode.value as PrintMode, hidden.checked) },
  ]);
}
function runPrint(mode: PrintMode, hidden: boolean): void {
  const done = buildPrint(cur.deck.pres, mode, hidden, !!android?.print);
  if (android?.print) {
    (window as unknown as { __diapoPrintDone?: () => void }).__diapoPrintDone = done;
    setTimeout(() => android.print!(cur.name, mode === 'slides'), 300);
    return;
  }
  window.addEventListener('afterprint', done, { once: true });
  // Le temps que les images et les polices des diapositives soient prêtes.
  setTimeout(() => { window.print(); setTimeout(() => { if (document.getElementById('print-root') && !matchMedia('print').matches) done(); }, 1000); }, 300);
}
function outlineText(): void {
  const text = cur.deck.pres.slides.map((s, i) => {
    const parts = s.elements.filter(isTextual).map((e) => plainText(e.html)).filter(Boolean);
    return `${i + 1}. ${parts.join('\n   ')}`;
  }).join('\n\n');
  void saveFile(`${cur.name} - plan.txt`, new Blob([text], { type: 'text/plain;charset=utf-8' }), { description: 'Texte', mime: 'text/plain', extensions: ['.txt'] });
}

// ---------- Raccourcis clavier ----------
document.addEventListener('keydown', (e) => {
  if (showing || document.querySelector('.ui-overlay, .backstage')) return;
  const mod = e.ctrlKey || e.metaKey;
  const k = e.key.toLowerCase();
  const run = (fn: () => void) => { e.preventDefault(); fn(); };
  const inField = isField(document.activeElement) && !editor.tiptap;
  if (e.key === 'F5') return run(() => (e.altKey ? startShow(cur.deck.cur, true) : startShow(e.shiftKey ? cur.deck.cur : 0)));
  if (e.key === 'F12') return run(() => void save(true));
  if (e.altKey && k === 'q') return run(() => cmdSearch.focus());
  if (mod) {
    switch (k) {
      case 's': return run(() => void save());
      case 'o': return run(() => void open());
      case 'n': return run(() => newDoc());
      case 'p': return run(() => printDialog());
      case 'w': return run(() => void closeDoc());
      case 'm': return run(() => cur.deck.addSlide());
      case 'f': return run(() => findDialog(false));
      case 'h': return run(() => findDialog(true));
      case 'tab': return run(() => { const i = docs.indexOf(cur); activate(docs[(i + (e.shiftKey ? -1 : 1) + docs.length) % docs.length]); });
    }
  }
  if (inField) return;
  if (mod) {
    switch (k) {
      case 'z': return run(e.shiftKey ? redo : undo);
      case 'y': return run(redo);
      case 'd': return run(duplicateSel);
      case 'a': if (!editor.tiptap) return run(selectAll); return;
      case 'b': case 'g': return run(() => fmt('Gras', (c) => c.toggleBold()));
      case 'i': return run(() => fmt('Italique', (c) => c.toggleItalic()));
      case 'u': return run(() => fmt('Souligné', (c) => c.toggleUnderline()));
      case 'l': return run(() => setAlign('left'));
      case 'e': return run(() => setAlign('center'));
      case 'r': return run(() => setAlign('right'));
      case 'j': return run(() => setAlign('justify'));
      case ']': return run(() => growFont(1));
      case '[': return run(() => growFont(-1));
      case '>': case '.': if (e.shiftKey) return run(() => growFont(1)); return;
      case '<': case ',': if (e.shiftKey) return run(() => growFont(-1)); return;
    }
    if (e.shiftKey && e.code === 'Period') return run(() => growFont(1));
    if (e.shiftKey && e.code === 'Comma') return run(() => growFont(-1));
    return;
  }
  if (editor.tiptap) {
    if (e.key === 'Escape') run(() => { const id = editor.editingId!; editor.stopEdit(); cur.deck.sel = [id]; editor.drawSelection(); updateUI(); editor.el.focus(); });
    // Tab dans une liste : l'éditeur de texte change le niveau lui-même ; ailleurs, Tab ne quitte pas la zone.
    else if (e.key === 'Tab' && !editor.tiptap.isActive('listItem')) e.preventDefault();
    return;
  }
  // Une commande a le focus (ruban, barre d'état…) : Entrée, Espace et les flèches sont pour elle.
  if (document.activeElement?.matches(':focus-visible') && document.activeElement.closest('.ribbon, .titlebar, .statusbar, .doc-tabs, .ui-menu')) return;
  const d = cur.deck;
  const panelFocus = panel.el.contains(document.activeElement);
  if (e.key === 'Escape') return run(() => { d.sel = []; editor.drawSelection(); updateUI(); });
  if (e.key === 'Delete' || e.key === 'Backspace') return run(() => (d.sel.length && !panelFocus ? d.removeSel() : d.deleteSlides()));
  if (d.sel.length && !panelFocus && e.key.startsWith('Arrow')) {
    const step = e.altKey || e.shiftKey ? 1 : 8;
    return run(() => editor.nudge(e.key === 'ArrowLeft' ? -step : e.key === 'ArrowRight' ? step : 0, e.key === 'ArrowUp' ? -step : e.key === 'ArrowDown' ? step : 0));
  }
  if (e.key === 'PageDown' || (!d.sel.length && (e.key === 'ArrowDown' || e.key === 'ArrowRight'))) return run(() => d.go(d.cur + 1));
  if (e.key === 'PageUp' || (!d.sel.length && (e.key === 'ArrowUp' || e.key === 'ArrowLeft'))) return run(() => d.go(d.cur - 1));
  if (e.key === 'Home' && !d.sel.length) return run(() => d.go(0));
  if (e.key === 'End' && !d.sel.length) return run(() => d.go(d.pres.slides.length - 1));
  if (e.key === 'Tab') return run(() => {
    // Tab : objet suivant de la diapositive, comme dans PowerPoint.
    const els = d.slide.elements;
    if (!els.length) return;
    const i = els.findIndex((x) => x.id === d.sel[0]);
    d.sel = [els[(i + (e.shiftKey ? -1 : 1) + els.length) % els.length].id];
    editor.drawSelection();
    updateUI();
  });
  if ((e.key === 'Enter' || e.key === 'F2') && d.sel.length === 1) {
    const x = d.selected[0];
    if (x.type === 'table' || x.type === 'chart' || x.type === 'media') return run(() => openElement(x));
    return run(() => editor.startEdit(x.id, 'all'));
  }
  // Une lettre tapée sur un objet sélectionné remplace son texte, comme dans PowerPoint.
  if (e.key.length === 1 && !e.altKey && d.sel.length === 1 && isTextual(d.selected[0]) && !(d.selected[0].type === 'shape' && isLine((d.selected[0] as ShapeEl).shape))) {
    const id = d.sel[0];
    e.preventDefault();
    editor.startEdit(id, 'all');
    const ch = e.key;
    requestAnimationFrame(() => requestAnimationFrame(() => editor.tiptap?.chain().focus().insertContent(ch).run()));
  }
});

// ---------- Brouillons ----------
let draftTimer: number | undefined;
let leaving = false;
function scheduleDraft(): void { clearTimeout(draftTimer); draftTimer = window.setTimeout(() => void writeDraft(), 1500); }
function writeDraft(): Promise<void> {
  clearTimeout(draftTimer);
  const list = docs.filter(dirty).map((d) => ({ name: d.name, format: d.format, cur: d.deck.cur, pres: d.deck.pres }));
  void saveDraftAv(list.map((d) => d.pres)).catch((e) => console.error(e));
  return list.length ? store.set('diapo.drafts', list) : store.remove('diapo.drafts');
}
window.addEventListener('beforeunload', (e) => { if (!leaving && docs.some(dirty)) e.preventDefault(); });

// ---------- Backstage ----------
function openPanel(close: () => void): HTMLElement {
  const listEl = h('div', { class: 'bs-list lib-list' });
  const wrap = h('div', { class: 'bs-open' },
    h('div', { class: 'bs-list' }, h('button', { onclick: () => { close(); void open(); } }, icon(I.FolderOpen, 22),
      h('div', {}, 'Parcourir…', h('small', {}, isIOS() ? 'App Fichiers : iPad, iCloud Drive, clé USB, dossiers synchronisés' : 'PowerPoint (.pptx, .ppsx), OpenDocument (.odp)')))),
    listEl);
  const fill = async () => {
    const entries = await listLibrary();
    listEl.replaceChildren(h('h3', { class: 'bs-h' }, 'Sur cet appareil'),
      ...(entries.length ? entries.map((en) => h('div', { class: 'lib-row' },
        h('button', { class: 'lib-open', onclick: async () => {
          const data = await readLibrary(en.id);
          close();
          if (data) await openData(en.name, data, undefined, en.id); else toast('Cette présentation n’est plus disponible.');
        } }, icon(I.Presentation, 22), h('div', {}, en.name, h('small', {}, `${formatDate(en.date)} · ${formatSize(en.size)}`))),
        h('button', { class: 'lib-del', title: `Retirer « ${en.name} » de cet appareil`, 'aria-label': `Retirer ${en.name}`,
          onclick: () => openDialog('Retirer de cet appareil', h('p', {}, `« ${en.name} » sera retirée de la liste et effacée de l’application. Les copies enregistrées dans Fichiers ne sont pas touchées.`), [
            { label: 'Annuler' }, { label: 'Retirer', primary: true, action: () => { removeLibrary(en.id).then(fill); } },
          ]) }, icon(I.Trash2, 18))))
        : [h('p', { class: 'bs-empty' }, canSaveInPlace()
          ? 'Sur cet ordinateur, vos présentations sont enregistrées directement dans vos dossiers.'
          : 'Les présentations que vous enregistrez apparaîtront ici, pour les reprendre d’un geste.')]));
  };
  void fill();
  return wrap;
}
function backstage(): void {
  editor.stopEdit();
  const formatBtn = (label: string, desc: string, ic: IconNode, fn: () => void) =>
    h('button', { onclick: () => { close(); fn(); } }, icon(ic, 22), h('div', {}, label, h('small', {}, desc)));
  const items: BackstageItem[] = [
    { label: 'Nouveau', icon: I.FilePlus, panel: () => h('div', { class: 'bs-list' }, ...TEMPLATES.map((t, i) =>
      formatBtn(t.name, t.desc, I.Presentation, () => newDoc(t.make(), i === 0 ? `Présentation${counter++}` : t.name)))) },
    { label: 'Ouvrir', icon: I.FolderOpen, panel: openPanel },
    { label: 'Enregistrer', icon: I.Save, action: () => void save() },
    { label: 'Enregistrer sous', icon: I.SaveAll, panel: () => h('div', { class: 'bs-list' },
      formatBtn('Présentation PowerPoint (.pptx)', 'Recommandé : PowerPoint, LibreOffice, Keynote, Google Slides…', I.FileDown, () => void save(true, 'pptx')),
      formatBtn('Présentation OpenDocument (.odp)', 'Format libre : LibreOffice Impress, Collabora, OnlyOffice…', I.FileDown, () => void save(true, 'odp'))) },
    { label: 'Exporter', icon: I.FileOutput, panel: () => h('div', { class: 'bs-list' },
      formatBtn('PDF', 'Choisissez « Enregistrer au format PDF » comme imprimante', I.FileType, () => printDialog(true)),
      formatBtn('Images PNG (toutes les diapositives)', 'Une image par diapositive, dans une archive .zip', I.Images, () => void exportImages('png', true)),
      formatBtn('Image PNG (diapositive actuelle)', 'Pour un réseau social, un courriel, un document', I.Image, () => void exportImages('png', false)),
      formatBtn('Images JPEG (toutes les diapositives)', 'Plus légères, pour les photos', I.Images, () => void exportImages('jpeg', true)),
      formatBtn('Plan en texte (.txt)', 'Le texte de chaque diapositive, sans mise en forme', I.FileText, outlineText)) },
    { label: 'Imprimer', icon: I.Printer, action: () => printDialog() },
    { label: 'Fermer', icon: I.X, action: () => void closeDoc() },
    { label: 'Quitter Diapo', icon: I.Power, action: quit },
    { label: 'Options', icon: I.Settings, panel: () => h('div', { class: 'bs-list' },
      ...([['auto', 'Automatique (comme le système)'], ['light', 'Clair'], ['dark', 'Sombre']] as const).map(([v, l]) =>
        h('button', { class: getTheme() === v ? 'active' : '', onclick: () => { applyTheme(v); close(); } }, icon(I.SunMoon, 22), h('div', {}, `Thème : ${l}`)))) },
    { label: 'Aide', icon: I.Keyboard, panel: () => h('div', { class: 'bs-list' },
      formatBtn('Raccourcis clavier', 'Les mêmes que PowerPoint ; ⌘ à la place de Ctrl sur iPad', I.Keyboard, shortcutsDialog),
      formatBtn('Rechercher une commande', 'Tapez ce que vous voulez faire dans le champ Rechercher (Alt+Q)', I.Search, () => cmdSearch.focus())) },
    { label: 'À propos', icon: I.Info, panel: () => h('div', { class: 'bs-note' },
      h('p', {}, 'Diapo 0.2 — fait partie de la suite libre Texte, Tableur et Diapo.'),
      h('p', {}, 'Logiciel libre sous licence MPL-2.0. Fonctionne entièrement hors ligne : aucune donnée ne quitte votre appareil, aucune télémétrie, aucun compte.'),
      h('p', {}, 'Ouvre et enregistre les présentations PowerPoint (.pptx) et OpenDocument (.odp). Exporte en PDF et en images.'),
      h('p', {}, 'Composants libres : TipTap, JSZip, html-to-image, Lucide, polices Carlito, Caladea, Arimo, Tinos et Cousine.')) },
  ];
  const close = openBackstage('Diapo', items);
}
function shortcutsDialog(): void {
  const rows: [string, string][] = [
    ['F5', 'Diaporama à partir du début'], ['Maj+F5', 'Diaporama à partir de la diapositive actuelle'], ['Alt+F5', 'Mode présentateur'],
    ['Ctrl+M', 'Nouvelle diapositive'], ['Ctrl+D', 'Dupliquer'], ['Suppr', 'Supprimer l’objet ou la diapositive'],
    ['Entrée, F2', 'Modifier le texte de l’objet'], ['Échap', 'Quitter la saisie, désélectionner'], ['Tab', 'Objet suivant'],
    ['Flèches', 'Déplacer l’objet (Maj : pas fin)'], ['Ctrl+G, I, U', 'Gras, italique, souligné'], ['Ctrl+L, E, R, J', 'Aligner à gauche, centrer, à droite, justifier'],
    ['Ctrl+Maj+> / <', 'Agrandir, réduire le texte'], ['Ctrl+F, Ctrl+H', 'Rechercher, remplacer'], ['Ctrl+Z, Ctrl+Y', 'Annuler, rétablir'],
    ['Pendant le diaporama', 'Espace ou → : suivant ; ← : précédent ; B : écran noir ; W : écran blanc ; numéro + Entrée : aller à ; Ctrl+P : stylet ; Ctrl+L : laser ; E : effacer l’encre ; Échap : terminer'],
  ];
  openDialog('Raccourcis clavier', h('table', { class: 'kbd-table' }, ...rows.map(([k, v]) => h('tr', {}, h('th', {}, k), h('td', {}, v)))));
}
function quit(): void {
  void quitApp({
    appName: 'Diapo',
    unsaved: () => docs.filter(dirty).length,
    discard: async () => { leaving = true; clearTimeout(draftTimer); await store.remove('diapo.drafts'); },
    nativeQuit: () => { if (!android?.quit) return false; android.quit(); return true; },
  });
}

// ---------- Recherche de commandes ----------
const cmdSearch = createCommandSearch({
  commands: () => ribbon.commands(),
  onFindText: (q) => { findDialog(false); setTimeout(() => { const i = document.querySelector<HTMLInputElement>('.find-dlg input'); if (i) { i.value = q; i.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' })); } }, 30); },
  synonyms: {
    'nouvelle diapositive': ['page', 'ajouter', 'slide'], 'à partir du début': ['présenter', 'lancer', 'projeter', 'plein écran'],
    images: ['photo', 'illustration'], vidéo: ['film', 'mp4'], audio: ['son', 'musique', 'mp3'], formes: ['rectangle', 'cercle', 'flèche', 'dessin'], 'zone de texte': ['texte', 'écrire'],
    transitions: ['passage', 'effet'], animation: ['apparition', 'effet'], thèmes: ['modèle', 'couleurs', 'style'],
    'format de l’arrière-plan': ['fond', 'couleur de fond'], 'mode présentateur': ['notes', 'chronomètre'],
  },
});
shell.searchSlot.append(cmdSearch.el);

// ---------- Plateformes ----------
setGestureFallback((name, run) => new Promise((resolve) => {
  let done = false;
  openDialog('Présentation prête', h('p', {}, `« ${name} » est prête. Touchez le bouton, puis choisissez « Enregistrer dans Fichiers ».`), [
    { label: 'Annuler' },
    { label: 'Enregistrer dans Fichiers', primary: true, action: () => { done = true; run().then(() => resolve(true), () => resolve(false)); } },
  ], () => { if (!done) resolve(false); });
}));
persistStorage();
offerInstall('Diapo');
offerUpdates('Diapo', async () => { await writeDraft(); leaving = true; });
(window as unknown as { launchQueue?: { setConsumer(fn: (p: { files: FileSystemFileHandle[] }) => void): void } }).launchQueue?.setConsumer(async (p) => {
  for (const fh of p.files) { const file = await fh.getFile(); await openData(file.name, await file.arrayBuffer(), fh); }
});
// Android : présentation reçue par « Ouvrir avec » ou « Partager ».
async function receiveAndroidFile(): Promise<void> {
  const raw = android?.takeFile?.();
  if (!raw) return;
  const f = JSON.parse(raw) as { name?: string; mime?: string; data?: string; error?: string };
  if (f.error || !f.data) {
    openDialog('Impossible d’ouvrir le fichier', h('p', {}, 'La présentation reçue n’a pas pu être lue. Enregistrez-la d’abord dans Fichiers, puis ouvrez-la depuis Fichier › Ouvrir.'));
    return;
  }
  let name = f.name || 'Présentation';
  const ext = ({ 'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'pptx', 'application/vnd.openxmlformats-officedocument.presentationml.slideshow': 'ppsx', 'application/vnd.oasis.opendocument.presentation': 'odp' } as Record<string, string>)[f.mime ?? ''];
  if (ext && !/\.(pptx|ppsx|odp)$/i.test(name)) name += `.${ext}`;
  const bin = atob(f.data);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  await openData(name, bytes.buffer);
}
Object.assign(window as object, { __diapoIncoming: () => void receiveAndroidFile() });

// ---------- Démarrage ----------
(async () => {
  type Draft = { name: string; format: SaveFormat; cur: number; pres: Presentation };
  const drafts = (await store.get<Draft[]>('diapo.drafts')) ?? [];
  if (drafts.length) {
    await loadDraftAv(drafts.map((d) => d.pres)).catch((e) => console.error(e));
    const first = cur;
    for (const d of drafts) {
      const deck = new Deck(d.pres);
      deck.cur = Math.min(d.cur, d.pres.slides.length - 1);
      const rec = makeDoc(deck, d.name, d.format);
      rec.saved = -1;
      show(rec);
    }
    first.off();
    docs.splice(docs.indexOf(first), 1);
    docTabs.render();
    toast(drafts.length > 1 ? `${drafts.length} présentations non enregistrées ont été récupérées.` : 'Votre dernière présentation non enregistrée a été récupérée.', 4000);
  } else activate(cur);
  await receiveAndroidFile();
  await receiveSystemFiles((f) => openData(f.name, f.data, f.handle), (name) => toast(`« ${name} » n’a pas pu être lu.`));
})();

// Pour les tests automatisés et le débogage.
Object.assign(window as object, { __diapo: { useChartFile, editor, panel, docs, get cur() { return cur; }, cloneSlide } });
