// Diapo : application principale (ruban, volet des diapositives, zone d'édition, notes, fichiers, diaporama).
// SPDX-License-Identifier: MPL-2.0
import { $L, $LX, locale, dec, lang, many, pct } from '@suite/ui/i18n';
import '@suite/ui';
import './fonts';
import './diapo.css';
import { askText, accessibilityDialog, announce, Shell, Ribbon, h, icon, openBackstage, openDialog, toast, applyTheme, getTheme, APP_COLORS, createCommandSearch,
  offerInstall, offerUpdates, quitApp, DocTabs, openMenu, type RibbonTab, type BackstageItem, type IconNode, type MenuControl, langButtons, createFileKit } from '@suite/ui';
import { receiveSystemFiles, openFile, saveFile, store, canSaveInPlace, setGestureFallback, persistStorage, isIOS, type FileType } from '@suite/platform';
import * as I from 'lucide';
import { spellDialog, type Lang, type SpellUnit } from '@suite/spell';
import { htmlTexts } from './text';
import type { ChainedCommands } from '@tiptap/core';
import { Deck, cloneSlide } from './doc';
import { FONTS, FONT_SIZES, LAYOUTS, THEMES, applyLayout, slideBg, themeOf } from './design';
import { SIZES, isTextual, plainText, uid, type Background, type El, type LayoutKey, type MediaEl, type PicEl, type Presentation, type ShapeEl, type ShapeKind, type Slide, type SlideSize, type TableEl, type TextEl, type Transition, type CustomTheme, type ChartEl, emptyHtml } from './model';
import { SlideEditor } from './editor';
import { SlidePanel } from './panel';
import { Slideshow } from './show';
import { createAnimTools } from './anim-tools';
import { createObjectTools } from './object-tools';
import { DIAGRAMS } from './diagrams';
import { MASTER_ALL, applyTheme as applyDeckTheme, followFrames, layoutName, loadThemes, masterDeck, masterTheme, myThemes, removeTheme, saveTheme } from './masters';
import { recordVideo, videoFormat } from './video';
import { Mic, NARRATION, Narrator, isNarration, micError, recorderBox, type Take } from './voice';
import { SHAPE_GROUPS, isLine, linePath, shapeLabel, shapePath, type ShapeItem } from './shapes';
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

type SaveFormat = 'pptx' | 'odp';
const TYPES: Record<SaveFormat, FileType> = {
  pptx: { description: $L('Présentation PowerPoint'), mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', extensions: ['.pptx'] },
  odp: { description: $L('Présentation OpenDocument'), mime: 'application/vnd.oasis.opendocument.presentation', extensions: ['.odp'] },
};
const OPENABLE: FileType[] = [{ description: $L('Présentations'), mime: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', extensions: ['.pptx', '.ppsx', '.odp'] }];
const baseName = (n: string) => n.replace(/\.[^.]+$/, '');

// ---------- Documents ouverts ----------
interface DocRec { id: number; name: string; handle?: unknown; libId?: string; rid?: string; password?: string; format: SaveFormat; saved: number; deck: Deck; off: () => void; /** Mode masque : la présentation dont on modifie le masque. */ master?: DocRec }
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
cur = makeDoc(new Deck(blank()), $L('Présentation{0}', counter++));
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
const notes = h('textarea', { class: 'notes-input', placeholder: $L('Cliquez pour ajouter des notes'), 'aria-label': $L('Notes du présentateur'), spellcheck: 'true' }) as HTMLTextAreaElement;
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
  show(makeDoc(new Deck(p ?? blank()), name ?? $L('Présentation{0}', counter++)));
  scheduleDraft();
}
function confirmDiscard(d: DocRec): Promise<'save' | 'discard' | 'cancel'> {
  return new Promise((resolve) => {
    let done = false;
    openDialog('Diapo', h('p', {}, $L('Voulez-vous enregistrer les modifications apportées à « {0} » ?', d.name)), [
      { label: $L('Annuler'), action: () => { done = true; resolve('cancel'); } },
      { label: $L('Ne pas enregistrer'), action: () => { done = true; resolve('discard'); } },
      { label: $L('Enregistrer'), primary: true, action: () => { done = true; resolve('save'); } },
    ], () => { if (!done) resolve('cancel'); });
  });
}
async function closeDoc(d: DocRec = cur): Promise<void> {
  if (d.master) {
    if (d !== cur) activate(d);
    if (!dirty(d)) { closeMaster(false); return; }
    openDialog($L('Fermer le masque'), h('p', {}, $L('Appliquer les modifications du masque à la présentation ?')), [
      { label: $L('Annuler') }, { label: $L('Ne pas appliquer'), action: () => closeMaster(false) }, { label: $L('Appliquer'), primary: true, action: () => closeMaster(true) }]);
    return;
  }
  // Une présentation ne se ferme pas en laissant son masque ouvert derrière elle.
  const open = docs.find((x) => x.master === d);
  if (open) { activate(open); toast($L('Fermez d’abord le masque de cette présentation.')); return; }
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
  else { cur = undefined as unknown as DocRec; show(makeDoc(new Deck(blank()), $L('Présentation{0}', counter++))); }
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
const zoomLabel = h('button', { class: 'st-zoom', title: 'Zoom', onclick: () => zoomMenu(zoomLabel) }, pct(100));
const notesBtn = h('button', { class: 'st-btn with-label', title: $L('Afficher ou masquer les notes'), onclick: () => toggleNotes() }, icon(I.NotebookPen, 14), h('span', {}, 'Notes'));
shell.statusLeft.append(slideNo);
shell.statusRight.append(notesBtn,
  h('button', { class: 'st-btn', title: $L('Mode Normal'), 'aria-label': $L('Mode Normal'), onclick: () => setView('normal') }, icon(I.PanelLeft, 14)),
  h('button', { class: 'st-btn', title: $L('Trieuse de diapositives'), 'aria-label': $L('Trieuse de diapositives'), onclick: () => setView('sorter') }, icon(I.LayoutGrid, 14)),
  h('button', { class: 'st-btn', title: $L('Diaporama à partir de la diapositive actuelle (Maj+F5)'), 'aria-label': $L('Diaporama'), onclick: () => startShow(cur.deck.cur) }, icon(I.Presentation, 14)),
  h('button', { class: 'st-btn', title: $L('Zoom arrière'), 'aria-label': $L('Zoom arrière'), onclick: () => editor.setZoom(editor.zoom - 0.1) }, icon(I.Minus, 14)),
  zoomLabel,
  h('button', { class: 'st-btn', title: $L('Zoom avant'), 'aria-label': $L('Zoom avant'), onclick: () => editor.setZoom(editor.zoom + 0.1) }, icon(I.Plus, 14)),
  h('button', { class: 'st-btn', title: $L('Ajuster la diapositive à la fenêtre'), 'aria-label': $L('Ajuster à la fenêtre'), onclick: () => editor.setZoom('fit') }, icon(I.Maximize, 14)));
function zoomMenu(anchor: HTMLElement): void {
  openMenu(anchor, [
    { label: $L('Ajuster à la fenêtre'), action: () => editor.setZoom('fit'), isActive: () => editor.fit },
    ...[33, 50, 66, 75, 100, 150, 200].map((z) => ({ label: pct(z), action: () => editor.setZoom(z / 100), isActive: () => !editor.fit && Math.round(editor.zoom * 100) === z })),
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
    document.body.classList.toggle('master-mode', !!cur.master);
    ribbon.update();
    docTabs.render();
    slideNo.textContent = cur.master ? $L('Masque : {0}', layoutName(d.slide)) : $L('Diapositive {0} sur {1}{2}', d.cur + 1, d.pres.slides.length, d.slide.hidden ? $L(' (masquée)') : '');
    zoomLabel.textContent = pct(Math.round(editor.zoom * 100));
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
  announce(one ? describeObject(one) : d.sel.length > 1 ? $L('{0} objets sélectionnés', d.sel.length) : cur.master ? $L('Masque : {0}', layoutName(d.slide)) : $L('Diapositive {0}, {1}', d.cur + 1, slideTitle(d.slide) || $L('sans titre')));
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
  if (!els.length) { toast($L('Sélectionnez d’abord une zone de texte ou une forme.')); return; }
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
  fmt($L('Taille de police'), (c) => c.setFontSize(`${n}pt`), (e) => { e.size = n; e.html = transformHtml(e.html || '<p></p>', (c) => c.unsetFontSize()); e.autofit = false; });
}
function growFont(dir: 1 | -1): void {
  const curN = parseFloat(curFontSize()) || 18;
  const next = dir > 0 ? FONT_SIZES.find((s) => s > curN) ?? curN + 8 : [...FONT_SIZES].reverse().find((s) => s < curN) ?? Math.max(1, curN - 1);
  setFontSize(next);
}
function setFont(f: string): void { fmt($L('Police'), (c) => c.setFontFamily(f), (e) => { e.font = f; e.html = transformHtml(e.html || '<p></p>', (c) => c.unsetFontFamily()); }); }
function setColor(c: string): void { fmt($L('Couleur de police'), (x) => x.setColor(c), (e) => { e.color = c; e.html = transformHtml(e.html || '<p></p>', (x) => x.unsetColor()); }); }
function setAlign(a: 'left' | 'center' | 'right' | 'justify'): void {
  fmt($L('Aligner'), (c) => c.setTextAlign(a), (e) => { e.align = a; e.html = transformHtml(e.html || '<p></p>', (c) => c.unsetTextAlign()); });
}
function curAlign(): string {
  const ed = editor.tiptap;
  if (ed) for (const a of ['center', 'right', 'justify']) if (ed.isActive({ textAlign: a })) return a;
  const e = textSel()[0];
  if (!ed && e) return e.align ?? (e.type === 'shape' ? 'center' : 'left');
  return 'left';
}
function setValign(v: 'top' | 'middle' | 'bottom'): void { const els = textSel(); if (els.length) cur.deck.change($L('Alignement vertical'), () => { for (const e of els) e.valign = v; }); }
function clearFormat(): void { fmt($L('Effacer la mise en forme'), (c) => c.unsetAllMarks(), (e) => { e.html = transformHtml(e.html || '<p></p>', (c) => c.unsetAllMarks()); delete e.color; delete e.font; e.bold = false; }); }
function list(kind: 'bullet' | 'ordered'): void { fmt($L('Liste'), (c) => (kind === 'bullet' ? c.toggleBulletList() : c.toggleOrderedList())); }
function indent(dir: 1 | -1): void { fmt($L('Niveau de liste'), (c) => (dir > 0 ? c.sinkListItem('listItem') : c.liftListItem('listItem'))); }

// ---------- Insertion ----------
function center(w: number, hh: number): { x: number; y: number } {
  const { w: W, h: H } = SIZES[cur.deck.pres.size];
  return { x: Math.round((W - w) / 2), y: Math.round((H - hh) / 2) };
}
function insertTextBox(): void {
  editor.stopEdit();
  const e: TextEl = { id: uid(), type: 'text', ...center(480, 60), w: 480, h: 60, html: '<p></p>', size: 18 };
  cur.deck.addElement(e, $L('Zone de texte'));
  editor.startEdit(e.id, 'end');
}
function insertShape({ kind, elbow, label }: ShapeItem): void {
  editor.stopEdit();
  const line = isLine(kind);
  const w = line ? 300 : kind === 'rightArrow' || kind === 'leftArrow' || kind === 'leftRightArrow' || kind === 'homePlate' || kind === 'chevron' ? 260 : 220;
  const hh = line ? 0 : kind === 'rect' || kind === 'roundRect' || kind.includes('Callout') ? 140 : kind.includes('Arrow') && !kind.startsWith('up') && !kind.startsWith('down') ? 120 : 200;
  const e: ShapeEl = { id: uid(), type: 'shape', shape: kind, ...center(w, hh), w, h: hh, html: '<p></p>', size: 18, name: label || shapeLabel(kind) };
  if (elbow) { e.elbow = 'h'; e.h = 120; e.w = 240; Object.assign(e, center(240, 120)); }
  if (kind === 'upArrow' || kind === 'downArrow') { e.w = 120; e.h = 220; Object.assign(e, center(120, 220)); }
  cur.deck.addElement(e, $L('Insérer une forme'));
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
    if (ph) cur.deck.change($L('Insérer une image'), () => { const s = cur.deck.slide; s.elements.splice(s.elements.indexOf(ph), 1, e); });
    else cur.deck.addElement(e, $L('Insérer une image'));
    cur.deck.sel = [e.id];
    cur.deck.emit();
  } catch (err) { console.error(err); toast($L('Cette image n’a pas pu être lue.')); }
}
// ---------- Vidéos et sons ----------
const mb = (n: number) => $L('{0} Mo', dec((n / 1048576).toFixed(n < 10485760 ? 1 : 0)));
/** Prépare un fichier ; prévient si l'appareil ne sait pas le lire. */
async function loadAv(f: File): Promise<Pick<MediaEl, 'kind' | 'media' | 'poster' | 'dur' | 'name'> & { w: number; h: number } | null> {
  const mime = avMime(f.name, f.type);
  const kind = mime.startsWith('audio') ? 'audio' as const : 'video' as const;
  const media = putAv(f, mime);
  try {
    const p = await probeAv(getAv(media)!.url, kind);
    if (f.size > 100 * 1048576) toast($L('Ce fichier pèse {0} : la présentation sera lourde à enregistrer et à envoyer.', mb(f.size)), 6000);
    return { kind, media, poster: p.poster ?? audioIcon(), dur: p.dur, name: f.name.replace(/\.[^.]+$/, ''), w: p.w, h: p.h };
  } catch (err) {
    console.error(err);
    openDialog($L('Format non pris en charge'), h('p', {}, $L('« {0} » ne peut pas être lu sur cet appareil. Convertissez-le en {1}, le format lu partout.', f.name, kind === 'video' ? $L('MP4 (vidéo H.264, son AAC)') : $L('MP3 ou M4A'))));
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
  cur.deck.addElement(e, a.kind === 'video' ? $L('Insérer une vidéo') : $L('Insérer un son'));
}
/** Enregistre un son au microphone et l'insère sur la diapositive. */
async function recordSound(): Promise<void> {
  editor.stopEdit();
  let mic: Mic;
  try { mic = await Mic.open(); } catch (err) { console.error(err); openDialog($L('Enregistrer un son'), h('p', {}, micError(err))); return; }
  const box = recorderBox(mic);
  const { w: W, h: H } = SIZES[cur.deck.pres.size];
  const deck = cur.deck;
  openDialog($L('Enregistrer un son'), box.node, [
    { label: $L('Annuler') },
    { label: $L('Insérer'), primary: true, action: () => {
      void box.clip().then((c) => {
        if (!c) { toast($L('Aucun son n’a été enregistré.')); return; }
        deck.addElement({ id: uid(), type: 'media', kind: 'audio', media: putAv(c.blob, c.mime), poster: audioIcon(), dur: c.dur, name: $L('Son enregistré'), x: (W - 96) / 2, y: (H - 96) / 2, w: 96, h: 96 }, $L('Enregistrer un son'));
      }).catch((err) => { console.error(err); toast(micError(err)); });
    } },
  ], box.close);
}
/** Diaporama avec enregistrement de la voix, diapositive par diapositive. */
async function recordShow(from: number): Promise<void> {
  if (showing) return;
  if (cur.deck.pres.slides.every((s) => s.hidden)) { toast($L('Toutes les diapositives sont masquées.')); return; }
  let mic: Mic;
  try { mic = await Mic.open(); } catch (err) { console.error(err); openDialog($L('Enregistrer la voix'), h('p', {}, micError(err))); return; }
  if (showing) { mic.close(); return; }
  const deck = cur.deck;
  const rec = new Narrator(mic, () => showing?.exit());
  startShow(from, false, rec, () => void rec.finish().then((takes) => keepTakes(deck, takes)));
}
function keepTakes(deck: typeof cur.deck, takes: Map<string, Take>): void {
  if (!takes.size) { toast($L('Aucune voix n’a été enregistrée.')); return; }
  const auto = h('input', { type: 'checkbox', checked: true }) as HTMLInputElement;
  const total = [...takes.values()].reduce((a, t) => a + t.dur, 0);
  openDialog($L('Garder l’enregistrement ?'), h('div', {},
    h('p', {}, $L('{0}, durée totale {1}. Pendant le diaporama, votre voix démarrera seule sur chacune.', takes.size > 1 ? $L('{0} diapositives enregistrées', takes.size) : $L('Une diapositive enregistrée'), timeText(total))),
    h('label', { style: 'display:flex;gap:8px;align-items:center' }, auto, $L(' Passer à la diapositive suivante à la fin de la voix'))), [
    { label: $L('Ne pas garder') },
    { label: $L('Garder'), primary: true, action: () => {
      const { w: W, h: H } = SIZES[deck.pres.size];
      const icon = audioIcon();
      const media = new Map([...takes].map(([id, t]) => [id, putAv(t.blob, t.mime)]));
      deck.change($L('Enregistrer la voix'), (p) => {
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
  if (!idx.some((i) => cur.deck.pres.slides[i].elements.some(isNarration))) { toast(all ? $L('Cette présentation ne contient pas de voix enregistrée.') : $L('Cette diapositive ne contient pas de voix enregistrée.')); return; }
  cur.deck.change($L('Effacer la voix'), (p) => {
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
  if (!f) { toast($L('Le fichier de cet objet n’est plus disponible.')); return; }
  const m = h(e.kind, { controls: true, src: f.url, class: 'av-preview', playsinline: true }) as HTMLMediaElement;
  m.volume = e.volume ?? 1;
  const start = e.from ?? 0;
  m.addEventListener('loadedmetadata', () => { m.currentTime = start; });
  const stop = () => { m.pause(); m.removeAttribute('src'); m.load(); };
  if (mode === 'play') { openDialog(e.name ?? $L('Lecture'), h('div', {}, m), [{ label: $L('Fermer') }], stop); void m.play().catch(() => {}); return; }
  if (mode === 'poster') {
    openDialog($L('Image d’aperçu'), h('div', {}, m, h('p', { class: 'muted' }, $L('Arrêtez la vidéo sur l’image à montrer avant la lecture.'))), [
      { label: $L('Annuler') },
      { label: $L('Utiliser cette image'), primary: true, action: () => {
        void probeAv(f.url, 'video', m.currentTime).then((p) => { if (p.poster) cur.deck.update(e.id, { poster: p.poster } as Partial<El>, $L('Image d’aperçu')); }).catch(() => toast($L('Cette image n’a pas pu être capturée.')));
      } },
    ], stop);
    return;
  }
  const dur = e.dur ?? 0;
  const num = (v: number) => h('input', { type: 'number', class: 'ui-input', min: '0', max: String(dur), step: '0.1', value: String(Math.round(v * 10) / 10) }) as HTMLInputElement;
  const from = num(start), to = num(e.to ?? dur);
  const here = (i: HTMLInputElement) => h('button', { class: 'ui-btn', onclick: () => { i.value = String(Math.round(m.currentTime * 10) / 10); } }, $L('Position actuelle'));
  openDialog(e.kind === 'video' ? $L('Découper la vidéo') : $L('Découper le son'), h('div', { class: 'fc-grid' }, m,
    h('label', { class: 'ui-field' }, $L('Début (secondes) : '), from), here(from), h('label', { class: 'ui-field' }, $L('Fin (secondes) : '), to), here(to),
    h('p', { class: 'muted' }, $L('Durée du fichier : {0}. Le fichier n’est pas modifié : seul le passage choisi est lu.', timeText(dur)))), [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      const a = Math.max(0, Number(from.value) || 0), b = Math.min(dur, Number(to.value) || dur);
      if (b - a < 0.2) { toast($L('La fin doit être après le début.')); return false; }
      cur.deck.update(e.id, { from: a > 0.05 ? a : undefined, to: b < dur - 0.06 ? b : undefined } as Partial<El>, $L('Découper'));
    } },
  ], stop);
}
async function replaceAv(): Promise<void> {
  const e = avSel();
  const f = e && await pickAv(e.kind);
  const a = f && await loadAv(f);
  if (!e || !a) return;
  if (a.kind !== e.kind) { toast(e.kind === 'video' ? $L('Choisissez une vidéo.') : $L('Choisissez un son.')); return; }
  cur.deck.update(e.id, { media: a.media, poster: a.poster, dur: a.dur, name: a.name, from: undefined, to: undefined,
    ...(a.kind === 'video' ? { h: Math.round(e.w * (a.h / a.w)) } : {}) } as Partial<El>, $L('Remplacer le fichier'));
}
function saveAv(): void {
  const e = avSel(), f = e && getAv(e.media);
  if (!e || !f) return;
  const ext = avExt(f.mime);
  void saveFile(`${e.name ?? 'media'}.${ext}`, f.blob, { description: e.kind === 'video' ? $L('Vidéo') : $L('Son'), mime: f.mime, extensions: [`.${ext}`] });
}

function insertTable(): void {
  const rows = h('input', { type: 'number', class: 'ui-input', min: '1', max: '30', value: '4' }) as HTMLInputElement;
  const cols = h('input', { type: 'number', class: 'ui-input', min: '1', max: '12', value: '3' }) as HTMLInputElement;
  openDialog($L('Insérer un tableau'), h('div', { class: 'fc-grid' },
    h('label', { class: 'ui-field' }, $L('Nombre de colonnes : '), cols), h('label', { class: 'ui-field' }, $L('Nombre de lignes : '), rows)), [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      const r = Math.max(1, Math.min(30, Number(rows.value) || 4)), c = Math.max(1, Math.min(12, Number(cols.value) || 3));
      const W = SIZES[cur.deck.pres.size].w;
      const w = Math.min(W - 176, c * 240), hh = r * 46;
      const e: TableEl = { id: uid(), type: 'table', ...center(w, hh), w, h: hh, rows: Array.from({ length: r }, () => Array.from({ length: c }, () => '')), cols: Array.from({ length: c }, () => 1), header: true, banded: true, size: 18 };
      editor.stopEdit();
      cur.deck.addElement(e, $L('Insérer un tableau'));
      editTable(e);
    } },
  ]);
}
/**
 * Grille de saisie : une grille de champs, plus simple au doigt qu'une sélection de cellules.
 * Entrée et les flèches haut/bas changent de ligne ; des cellules copiées dans Tableur ou Excel se collent d'un coup.
 */
function gridEditor(rows: string[][], min: number, label = (i: number, j: number) => $L('Ligne {0}, colonne {1}', i + 1, j + 1)): HTMLElement {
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
    btn($L('+ Ligne'), () => rows.push(rows[0].map(() => ''))), btn($L('− Ligne'), () => { if (rows.length > min) rows.pop(); }),
    btn($L('+ Colonne'), () => { for (const r of rows) r.push(''); }), btn($L('− Colonne'), () => { if (rows[0].length > min) for (const r of rows) r.pop(); })), grid);
}
function openElement(e: El): void {
  if (e.type === 'table') editTable(e);
  else if (e.type === 'chart') editChart(e);
  else if (e.type === 'media') avDialog('play');
}
function editTable(t: TableEl): void {
  const rows = t.rows.map((r) => [...r]);
  openDialog($L('Modifier le tableau'), gridEditor(rows, 1), [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      const hh = Math.max(t.h, rows.length * 40);
      const cols = rows[0].map((_, j) => t.cols[j] ?? 1);
      cur.deck.update(t.id, { rows, cols, h: rows.length === t.rows.length ? t.h : hh } as Partial<El>, $L('Modifier le tableau'));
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
  cur.deck.addElement(e, $L('Insérer un graphique'));
  if (free) { cur.deck.change($L('Insérer un graphique'), () => { const els = cur.deck.slide.elements; els.splice(els.indexOf(free), 1); }); cur.deck.sel = [e.id]; cur.deck.emit(); }
  return e;
}
const insertChart = (kind: ChartKind) => editChart(addChart({ kind, ...sampleChart(kind) }));
/** Pose un graphique d'un classeur (déjà fait dans Tableur ou Excel), ou en crée un d'après une feuille. */
async function chartFromFile(target?: ChartEl): Promise<void> {
  const f = await openFile([{ description: $L('Classeur'), mime: 'application/octet-stream', extensions: ['.xlsx', '.xlsm', '.ods', '.csv', '.tsv'] }]);
  if (f) await useChartFile(f.name, f.data, target);
}
async function useChartFile(name: string, data: ArrayBuffer, target?: ChartEl): Promise<void> {
  let list: { label: string; c: NonNullable<ReturnType<Awaited<ReturnType<typeof chartSources>>[number]['make']>> }[];
  try { list = (await chartSources(name, data)).flatMap((s) => { const c = s.make(); return c ? [{ label: s.label, c }] : []; }); } catch (e) {
    console.error(e);
    openDialog($L('Impossible d’ouvrir le classeur'), h('p', {}, $L('« {0} » n’a pas pu être lu. Choisissez un fichier .xlsx, .ods ou .csv.', name)));
    return;
  }
  if (!list.length) { openDialog($L('Aucune donnée à représenter'), h('p', {}, $L('« {0} » ne contient ni graphique, ni colonne de nombres.', name))); return; }
  const use = (c: (typeof list)[number]['c']) => {
    if (target) cur.deck.update(target.id, { cats: c.cats, series: c.series, fmt: c.fmt } as Partial<El>, $L('Données du graphique'));
    else addChart(c);
  };
  if (list.length === 1) { use(list[0].c); return; }
  const pick = h('select', { class: 'ui-input', size: String(Math.min(8, list.length)), 'aria-label': $L('Graphique ou feuille') }, ...list.map((x, i) => h('option', { value: String(i), selected: i === 0 }, x.label))) as HTMLSelectElement;
  openDialog($L('Choisir dans le classeur'), h('label', { class: 'ui-field' }, $L('Contenu de « {0} »', name), pick), [{ label: $L('Annuler') }, { label: 'OK', primary: true, action: () => use(list[Math.max(0, pick.selectedIndex)].c) }]);
}
function editChart(c: ChartEl): void {
  const rows = toGrid(c), scatter = c.kind === 'scatter';
  openDialog($L('Données du graphique'), h('div', {},
    h('p', { class: 'dlg-hint' }, $L('{0} Première ligne : le nom des séries. Vous pouvez coller des cellules copiées dans Tableur ou Excel.', scatter ? $L('Première colonne : les abscisses.') : $L('Première colonne : les catégories.'))),
    gridEditor(rows, 2, (i, j) => (i === 0 ? (j === 0 ? $L('Coin de la grille') : $L('Nom de la série {0}', j)) : j === 0 ? $L('Catégorie {0}', i) : $L('Série {0}, valeur {1}', j, i)))), [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      const d = fromGrid(rows, c.series);
      if (!d.series.some((s) => s.values.some((v) => v !== null))) { toast($L('Saisissez au moins un nombre.')); return false; }
      cur.deck.update(c.id, d as Partial<El>, $L('Données du graphique'));
      return true;
    } },
  ]);
}
async function chartTitle(): Promise<void> {
  const c = chartSel();
  const t = c && await askText($L('Titre du graphique'), $L('Laissez vide pour ne pas afficher de titre'), c.title ?? '');
  if (c && t !== null && t !== undefined) cur.deck.update(c.id, { title: t.trim() || undefined } as Partial<El>, $L('Titre du graphique'));
}
async function chartAlt(): Promise<void> {
  const c = chartSel();
  const t = c && await askText($L('Texte de remplacement'), $L('Décrivez ce que montre le graphique pour les personnes qui utilisent un lecteur d’écran'), c.alt ?? chartSummary(c));
  if (c && t !== null && t !== undefined) cur.deck.update(c.id, { alt: t.trim() && t.trim() !== chartSummary(c) ? t.trim() : undefined } as Partial<El>, $L('Texte de remplacement'));
}

// ---------- Objets : forme, organisation ----------
function setFill(c: string | null): void { const els = sel().filter((e) => e.type === 'shape' || e.type === 'text'); if (els.length) cur.deck.change($L('Remplissage'), () => { for (const e of els) (e as ShapeEl).fill = c; }); }
function setLine(patch: { color?: string; width?: number; dash?: 'solid' | 'dash' | 'dot' } | null): void {
  const els = sel().filter((e) => e.type === 'shape' || e.type === 'text') as (ShapeEl | TextEl)[];
  if (!els.length) return;
  const t = themeOf(cur.deck.pres);
  cur.deck.change($L('Contour'), () => {
    for (const e of els) {
      if (!patch) { e.line = null; continue; }
      const base = e.line ?? { color: e.type === 'shape' && isLine(e.shape) ? t.accents[0] : '#404040', width: e.type === 'shape' && isLine(e.shape) ? 2 : 1.5 };
      e.line = { ...base, ...patch };
    }
  });
}
function rotateSel(deg: number): void { cur.deck.updateSel((e) => { e.rot = (((e.rot ?? 0) + deg) % 360 + 360) % 360 || undefined; }, $L('Faire pivoter')); }
function flipSel(hz: boolean): void {
  cur.deck.updateSel((e) => { if (e.type === 'shape') { if (hz) e.flipH = !e.flipH || undefined; else e.flipV = !e.flipV || undefined; } }, $L('Retourner'));
}
function sizeDialog(): void {
  const e = sel()[0];
  if (!e) return;
  const num = (v: number) => h('input', { type: 'number', class: 'ui-input', value: String(Math.round(v)), step: '1' }) as HTMLInputElement;
  const cm = (px: number) => Math.round((px / 96) * 2.54 * 100) / 100;
  const fromCm = (v: string) => Math.round((Number(v.replace(',', '.')) / 2.54) * 96);
  const w = h('input', { class: 'ui-input', value: dec(cm(e.w)) }) as HTMLInputElement;
  const hh = h('input', { class: 'ui-input', value: dec(cm(e.h)) }) as HTMLInputElement;
  const rot = num(e.rot ?? 0);
  const keep = h('input', { type: 'checkbox', checked: e.type === 'image' || e.type === 'media' }) as HTMLInputElement;
  const ratio = e.w / Math.max(1, e.h);
  w.addEventListener('input', () => { if (keep.checked) hh.value = dec(cm(fromCm(w.value) / ratio)); });
  hh.addEventListener('input', () => { if (keep.checked) w.value = dec(cm(fromCm(hh.value) * ratio)); });
  openDialog($L('Taille et position'), h('div', { class: 'fc-grid' },
    h('label', { class: 'ui-field' }, $L('Largeur (cm) : '), w), h('label', { class: 'ui-field' }, $L('Hauteur (cm) : '), hh),
    h('label', { class: 'ui-check' }, keep, $L('Conserver les proportions')),
    h('label', { class: 'ui-field' }, $L('Rotation (°) : '), rot)), [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      const nw = fromCm(w.value), nh = fromCm(hh.value);
      if (!(nw > 0) || !(nh >= 0)) return;
      cur.deck.update(e.id, { w: nw, h: nh, x: Math.round(e.x + (e.w - nw) / 2), y: Math.round(e.y + (e.h - nh) / 2), rot: ((Number(rot.value) % 360) + 360) % 360 || undefined }, $L('Taille et position'));
    } },
  ]);
}
function changeShape({ kind }: ShapeItem): void { cur.deck.updateSel((e) => { if (e.type === 'shape' && !isLine(e.shape) && !isLine(kind)) { e.shape = kind; delete e.free; e.name = shapeLabel(kind); } }, $L('Modifier la forme')); }

// ---------- Presse-papiers ----------
let clip: { els: El[]; stamp: string; diagrams?: Slide['diagrams'] } | null = null;
let pasteCount = 0;
function copySel(cut = false): void {
  const els = sel();
  if (!els.length) return;
  clip = { ...objects.take(), stamp: `diapo:${uid()}` };
  pasteCount = 0;
  const text = els.filter(isTextual).map((e) => plainText(e.html)).filter(Boolean).join('\n') || clip.stamp;
  void navigator.clipboard?.writeText(text).catch(() => {});
  clip.stamp = text;
  if (cut) cur.deck.removeSel();
}
function pasteEls(): void {
  if (clip) cur.deck.addCopies(clip.els, $L('Coller'), 16 * ++pasteCount, clip.diagrams);
}
function duplicateSel(): void {
  if (!sel().length) { cur.deck.duplicateSlides(); return; }
  cur.deck.addCopies(sel(), $L('Dupliquer'), 20, cur.deck.slide.diagrams);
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
  } catch { if (clip) pasteEls(); else toast($L('Utilisez Ctrl+V pour coller.')); }
}
function pasteText(text: string): void {
  const lines = text.replace(/\r/g, '').split('\n');
  const e: TextEl = { id: uid(), type: 'text', ...center(640, Math.min(500, 40 * lines.length + 20)), w: 640, h: Math.min(500, 40 * lines.length + 20),
    html: lines.map((l) => `<p>${l.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</p>`).join(''), size: 18, autofit: true };
  cur.deck.addElement(e, $L('Coller'));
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
      else toast($L('« {0} » : ce type de fichier ne peut pas être inséré.', f.name));
    }
  })();
});
const isField = (n: Element | null) => !!n && (n instanceof HTMLInputElement || n instanceof HTMLTextAreaElement || n instanceof HTMLSelectElement || (n as HTMLElement).isContentEditable);

// ---------- Création : thème, taille, arrière-plan ----------
function setTheme(key: string): void {
  editor.stopEdit();
  if (cur.master) {
    const p = masterDeck({ size: cur.deck.pres.size, theme: key, slides: [] });
    cur.deck.change($L('Thème'), (x) => { x.customTheme = p.customTheme; x.slides = p.slides; }, true);
    return;
  }
  cur.deck.change($L('Thème'), (p) => followFrames(p, () => {
    // Quitter le thème d'un fichier ouvert : son décor de masque part avec lui.
    if (p.theme === 'custom' && key !== 'custom') { for (const s of p.slides) delete s.under; delete p.customTheme; }
    p.theme = key;
    delete p.themeOverride;
  }), true);
}
function setSize(s: SlideSize): void {
  const p = cur.deck.pres;
  if (p.size === s) return;
  if (cur.master) { toast($L('Fermez d’abord le masque.')); return; }
  editor.stopEdit();
  const k = SIZES[s].w / SIZES[p.size].w;
  cur.deck.change($L('Taille des diapositives'), (pp) => {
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
  const kind = h('select', { class: 'ui-input' }, h('option', { value: 'theme' }, $L('Celui du thème')), h('option', { value: 'color' }, $L('Couleur unie')),
    h('option', { value: 'gradient' }, $L('Dégradé')), h('option', { value: 'image' }, 'Image')) as HTMLSelectElement;
  kind.value = d.slide.bg ? d.slide.bg.type : 'theme';
  const c1 = h('input', { type: 'color', value: cb.type === 'color' ? cb.color : cb.type === 'gradient' ? cb.from : '#ffffff' }) as HTMLInputElement;
  const c2 = h('input', { type: 'color', value: cb.type === 'gradient' ? cb.to : '#dddddd' }) as HTMLInputElement;
  const angle = h('input', { type: 'number', class: 'ui-input', value: String(cb.type === 'gradient' ? cb.angle : 135), min: '0', max: '359' }) as HTMLInputElement;
  let img = d.slide.bg?.type === 'image' ? d.slide.bg.src : '';
  const pick = h('button', { class: 'ui-btn', onclick: async () => { const f = await pickImage(); if (f) { img = (await loadPicture(f)).src; kind.value = 'image'; sync(); } } }, $L('Choisir une image…'));
  const all = h('input', { type: 'checkbox' }) as HTMLInputElement;
  const rows = { c1: h('label', { class: 'ui-field' }, $L('Couleur : '), c1), c2: h('label', { class: 'ui-field' }, $L('Deuxième couleur : '), c2), angle: h('label', { class: 'ui-field' }, $L('Angle (°) : '), angle), pick };
  const sync = () => {
    rows.c1.hidden = !['color', 'gradient'].includes(kind.value);
    rows.c2.hidden = rows.angle.hidden = kind.value !== 'gradient';
    rows.pick.hidden = kind.value !== 'image';
  };
  kind.addEventListener('change', sync);
  sync();
  openDialog($L('Format de l’arrière-plan'), h('div', { class: 'fc-grid' }, h('label', { class: 'ui-field' }, $L('Remplissage : '), kind), rows.c1, rows.c2, rows.angle, rows.pick,
    h('label', { class: 'ui-check' }, all, $L('Appliquer à toutes les diapositives'))), [
    { label: $L('Annuler') },
    { label: 'OK', primary: true, action: () => {
      const bg: Background | undefined = kind.value === 'color' ? { type: 'color', color: c1.value } : kind.value === 'gradient' ? { type: 'gradient', from: c1.value, to: c2.value, angle: Number(angle.value) || 0 }
        : kind.value === 'image' && img ? { type: 'image', src: img } : undefined;
      d.change($L('Arrière-plan'), (p) => { for (const s of all.checked ? p.slides : [d.slide]) { if (bg) s.bg = structuredClone(bg); else delete s.bg; } }, true);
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
  openDialog($L('En-tête et pied de page'), h('div', { class: 'fc-grid' },
    h('label', { class: 'ui-check' }, date, $L('Date du jour')), h('label', { class: 'ui-check' }, num, $L('Numéro de diapositive')),
    h('label', { class: 'ui-check' }, hasText, $L('Pied de page :')), text,
    h('label', { class: 'ui-check' }, notTitle, $L('Ne pas afficher sur la diapositive de titre'))), [
    { label: $L('Annuler') },
    { label: $L('Appliquer partout'), primary: true, action: () => {
      const nf = { date: date.checked || undefined, number: num.checked || undefined, text: hasText.checked && text.value.trim() ? text.value.trim() : undefined, notOnTitle: notTitle.checked || undefined };
      cur.deck.change($L('En-tête et pied de page'), (pp) => { if (nf.date || nf.number || nf.text) pp.footer = nf; else delete pp.footer; }, true);
    } },
  ]);
}
function themeFonts(heading: string, body: string): void {
  cur.deck.change($L('Polices du thème'), (p) => { p.themeOverride = { ...(p.themeOverride ?? {}), heading, body }; }, true);
}

// ---------- Masque et thèmes de l'utilisateur ----------
function openMaster(): void {
  if (cur.master) return;
  const parent = cur, had = docs.find((d) => d.master === parent);
  editor.stopEdit();
  if (had) { activate(had); return; }
  const rec = makeDoc(new Deck(masterDeck(parent.deck.pres)), $L('Masque - {0}', parent.name));
  rec.master = parent;
  rec.deck.fixed = true;
  rec.deck.cur = Math.max(0, 1 + LAYOUTS.findIndex((l) => l.key === parent.deck.slide.layout));
  show(rec);
  ribbon.select('master');
  toast($L('Modifiez les dispositions, puis choisissez « Appliquer et fermer ». La première porte les objets communs à toutes.'), 6000);
}
function closeMaster(apply: boolean): void {
  const rec = cur, parent = rec.master;
  if (!parent) return;
  editor.stopEdit();
  rec.deck.flush();
  if (apply) parent.deck.change($L('Masque des diapositives'), (p) => applyDeckTheme(p, masterTheme(rec.deck.pres)), true);
  rec.off();
  docs.splice(docs.indexOf(rec), 1);
  cur = undefined as unknown as DocRec;
  activate(docs.includes(parent) ? parent : docs[0]);
  editor.setZoom('fit');
  if (apply) toast($L('Le masque est appliqué à la présentation.'));
}
function masterPatch(patch: Partial<CustomTheme>): void { cur.deck.change($L('Thème'), (p) => { Object.assign(p.customTheme!, patch); }, true); }
function masterColors(): void {
  const t = themeOf(cur.deck.pres);
  const pick = (v: string) => h('input', { type: 'color', value: v }) as HTMLInputElement;
  const title = pick(t.title), text = pick(t.text), acc = t.accents.slice(0, 6).map(pick);
  openDialog($L('Couleurs du thème'), h('div', {}, h('div', { class: 'color-grid' }, h('label', { class: 'ui-field' }, $L('Titres : '), title), h('label', { class: 'ui-field' }, $L('Texte : '), text),
    ...acc.map((c, i) => h('label', { class: 'ui-field' }, $L('Couleur {0} : ', i + 1), c))),
    h('p', { class: 'muted' }, $L('La couleur 1 sert aux formes, aux graphiques et aux tableaux. L’arrière-plan se règle sur la première disposition.'))), [
    { label: $L('Annuler') }, { label: 'OK', primary: true, action: () => masterPatch({ title: title.value.toUpperCase(), text: text.value.toUpperCase(), accents: acc.map((c) => c.value.toUpperCase()) }) }]);
}
async function keepTheme(t: CustomTheme): Promise<void> {
  const name = (await askText($L('Enregistrer comme mon thème'), $L('Nom du thème'), t.name))?.trim();
  if (!name) return;
  try { await saveTheme({ ...t, name }); toast($L('Thème « {0} » enregistré sur cet appareil : il est dans Création › Mes thèmes.', name)); }
  catch (e) { console.error(e); toast($L('L’enregistrement a échoué.')); }
}
/** Thème de la présentation active, masque compris. */
const currentTheme = (): CustomTheme => masterTheme(cur.master ? cur.deck.pres : masterDeck(cur.deck.pres));
function themeItems(): MenuControl['items'] {
  return [
    ...myThemes.map((t) => ({ label: t.name, isActive: () => cur.deck.pres.customTheme?.name === t.name, action: () => {
      editor.stopEdit();
      if (cur.master) { const d = cur.deck, p = masterDeck({ size: d.pres.size, theme: 'custom', customTheme: t, slides: [] }); d.change($L('Thème'), (x) => { x.customTheme = p.customTheme; x.slides = p.slides; }, true); return; }
      cur.deck.change($L('Thème'), (p) => applyDeckTheme(p, t), true);
    } })),
    { label: $L('Enregistrer le thème actuel…'), action: () => void keepTheme(currentTheme()) },
    ...(myThemes.length ? [{ label: $L('Supprimer un thème…'), action: () => {
      const which = h('select', { class: 'ui-input' }, ...myThemes.map((t) => h('option', {}, t.name))) as HTMLSelectElement;
      openDialog($L('Supprimer un thème'), h('div', {}, h('label', { class: 'ui-field' }, $L('Thème : '), which), h('p', { class: 'muted' }, $L('Les présentations qui l’utilisent ne changent pas.'))), [
        { label: $L('Annuler') }, { label: $L('Supprimer'), primary: true, action: () => void removeTheme(which.value) }]);
    } }] : []),
  ];
}
void loadThemes().catch((e) => console.error(e));

// ---------- Transitions et animations ----------
const TRANSITIONS: { v: Transition['effect']; label: string; ic: IconNode }[] = [
  { v: 'none', label: $L('Aucune'), ic: I.Ban }, { v: 'fade', label: $L('Fondu'), ic: I.Blend }, { v: 'push', label: $L('Pousser'), ic: I.ArrowLeftToLine },
  { v: 'wipe', label: $L('Balayer'), ic: I.PanelRightOpen }, { v: 'cover', label: $L('Couvrir'), ic: I.Layers }, { v: 'split', label: $L('Fractionner'), ic: I.Columns2 },
  { v: 'zoom', label: 'Zoom', ic: I.ZoomIn },
];
function setTransition(patch: Partial<Transition>): void {
  const idx = cur.deck.targets();
  cur.deck.change('Transition', (p) => { for (const i of idx) { const s = p.slides[i]; s.transition = { ...(s.transition ?? { effect: 'none' }), ...patch }; } }, true);
  if (patch.effect && patch.effect !== 'none') previewTransition();
}
function transitionAll(): void {
  const t = cur.deck.slide.transition;
  cur.deck.change($L('Appliquer à toutes'), (p) => { for (const s of p.slides) { if (t) s.transition = { ...t }; else delete s.transition; } }, true);
  toast($L('Transition appliquée à toutes les diapositives.'));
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
// ---------- Diaporama ----------
let showing: Slideshow | null = null;
function startShow(from = 0, presenter = false, record?: Narrator, after?: () => void): void {
  if (showing) return;
  if (cur.master) { toast($L('Fermez d’abord le masque.')); return; }
  editor.stopEdit();
  cur.deck.flush();
  if (cur.deck.pres.slides.every((s) => s.hidden)) { toast($L('Toutes les diapositives sont masquées.')); return; }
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
  cur.deck.change(hide ? $L('Masquer la diapositive') : $L('Afficher la diapositive'), (p) => { for (const i of idx) { if (hide) p.slides[i].hidden = true; else delete p.slides[i].hidden; } }, true);
}

// ---------- Rechercher et remplacer ----------
function findDialog(replace: boolean): void {
  editor.stopEdit();
  const what = h('input', { class: 'ui-input', placeholder: $L('Rechercher') }) as HTMLInputElement;
  const by = h('input', { class: 'ui-input', placeholder: $L('Remplacer par') }) as HTMLInputElement;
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
    if (!m.length) { info.textContent = $L('Aucun résultat.'); return; }
    const flat = m.map((x) => ({ ...x, k: x.s * 10000 + cur.deck.pres.slides[x.s].elements.findIndex((e) => e.id === x.id) }));
    const curK = pos.s * 10000 + pos.e;
    const hit = flat.find((x) => x.k > curK) ?? flat[0];
    pos = { s: hit.s, e: hit.k % 10000 };
    cur.deck.go(hit.s);
    cur.deck.sel = hit.id ? [hit.id] : [];
    cur.deck.emit();
    info.textContent = $L('{0} résultat{1}.', m.length, many(m.length) ? 's' : '');
  };
  const replaceAll = () => {
    const q = what.value;
    if (!q) return;
    const re = new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), caseS.checked ? 'g' : 'gi');
    let n = 0;
    cur.deck.change($L('Remplacer'), (p) => {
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
    info.textContent = n ? $L('{0} remplacement{1}.', n, many(n) ? 's' : '') : $L('Aucun résultat.');
  };
  what.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); next(); } });
  openDialog(replace ? $L('Remplacer') : $L('Rechercher'), h('div', { class: 'fc-grid find-dlg' }, what, replace ? by : '', h('label', { class: 'ui-check' }, caseS, $L('Respecter la casse')), info), [
    { label: $L('Fermer') },
    ...(replace ? [{ label: $L('Remplacer tout'), action: () => { replaceAll(); return false; } }] : []),
    { label: $L('Suivant'), primary: true, action: () => { next(); return false; } },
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
      ...(clip ? [{ label: $L('Coller'), action: pasteEls }] : []),
      { label: $L('Nouvelle diapositive'), action: () => cur.deck.addSlide() },
      { label: $L('Disposition…'), action: () => setTimeout(() => menuAt(x, y, layoutItems()), 0) },
      { label: $L('Format de l’arrière-plan…'), action: backgroundDialog },
      { label: $L('Zone de texte'), action: insertTextBox },
    ]);
    return;
  }
  const e = els[0];
  const pic = e.type === 'image' && els.length === 1;
  menuAt(x, y, [
    { label: $L('Couper'), action: () => copySel(true) },
    { label: $L('Copier'), action: () => copySel() },
    ...(clip ? [{ label: $L('Coller'), action: pasteEls }] : []),
    { label: $L('Dupliquer'), action: duplicateSel },
    ...(isTextual(e) && els.length === 1 && !(e.type === 'shape' && isLine(e.shape)) ? [{ label: $L('Modifier le texte'), action: () => editor.startEdit(e.id, 'end') }] : []),
    ...(e.type === 'table' ? [{ label: $L('Modifier le tableau…'), action: () => editTable(e) }] : []),
    ...(e.type === 'chart' ? [{ label: $L('Modifier les données…'), action: () => editChart(e) }] : []),
    ...(avSel() ? [{ label: $L('Lire'), action: () => avDialog('play') }, { label: $L('Découper…'), action: () => avDialog('trim') }] : []),
    ...(objects.canGroup() ? [{ label: $L('Grouper'), action: objects.groupSel }] : []),
    ...(objects.canUngroup() ? [{ label: $L('Dissocier'), action: objects.ungroupSel }] : []),
    ...(objects.diagramSel() ? [{ label: $L('Modifier le diagramme…'), action: () => objects.diagramDialog('org', true) }] : []),
    { label: objects.currentLink() ? $L('Modifier le lien…') : $L('Lien…'), action: objects.linkDialog },
    ...(objects.currentLink() ? [{ label: $L('Ouvrir le lien'), action: () => objects.openLink() }] : []),
    ...(pic ? pictureTools.menu() : [{ label: $L('Supprimer'), action: () => cur.deck.removeSel() }]),
    { label: $L('Premier plan'), action: () => cur.deck.order('front') },
    { label: $L('Arrière-plan'), action: () => cur.deck.order('back') },
    { label: $L('Taille et position…'), action: sizeDialog },
  ]);
}
function layoutItems(): MenuControl['items'] {
  return LAYOUTS.map((l) => ({ label: l.name, isActive: () => cur.deck.slide.layout === l.key, action: () => setLayout(l.key) }));
}
function setLayout(k: LayoutKey): void {
  if (cur.master) return;
  editor.stopEdit();
  const idx = cur.deck.targets();
  cur.deck.change($L('Disposition'), (p) => { for (const i of idx) p.slides[i] = applyLayout(p.slides[i], k, p.size, themeOf(p)); }, true);
}
function resetSlide(): void {
  editor.stopEdit();
  if (cur.master) {
    // Masque : les emplacements reprennent leur place d'origine, ceux qui manquent reviennent.
    const s = cur.deck.slide, fresh = masterDeck({ size: cur.deck.pres.size, theme: 'office', slides: [] }).slides.find((x) => x.id === s.id);
    if (fresh && s.id !== MASTER_ALL) cur.deck.change($L('Rétablir la disposition'), () => { s.elements = [...s.elements.filter((e) => !(e.type === 'text' && e.ph)), ...fresh.elements.filter((e) => e.type === 'text' && e.ph)]; }, true);
    return;
  }
  cur.deck.change($LX('Rétablir', 'Reset'), (p) => { const s = p.slides[cur.deck.cur]; p.slides[cur.deck.cur] = applyLayout(s, s.layout, p.size, themeOf(p)); }, true);
}
function slideMenu(x: number, y: number): void {
  const d = cur.deck;
  if (cur.master) { menuAt(x, y, [{ label: $L('Format de l’arrière-plan…'), action: backgroundDialog }, { label: $L('Rétablir la disposition'), action: resetSlide }]); return; }
  menuAt(x, y, [
    { label: $L('Nouvelle diapositive'), action: () => d.addSlide() },
    { label: $L('Dupliquer la diapositive'), action: () => d.duplicateSlides() },
    { label: $L('Supprimer la diapositive'), action: () => d.deleteSlides() },
    { label: d.slide.hidden ? $L('Afficher la diapositive') : $L('Masquer la diapositive'), action: toggleHidden },
    { label: $L('Disposition…'), action: () => setTimeout(() => menuAt(x, y, layoutItems()), 0) },
    { label: $L('Format de l’arrière-plan…'), action: backgroundDialog },
    ...(d.cur > 0 ? [{ label: $L('Monter'), action: () => d.moveSlides(d.cur - 1) }] : []),
    ...(d.cur < d.pres.slides.length - 1 ? [{ label: $L('Descendre'), action: () => d.moveSlides(d.cur + 2) }] : []),
  ]);
}

// ---------- Ruban ----------
const editing = () => !!editor.tiptap;
const anySel = () => sel().length > 0;
/** Galerie des formes (icônes), comme dans PowerPoint ; s'ouvre sous le bouton du ruban. */
function shapePicker(label: string, fn: (k: ShapeItem) => void, noLines = false): void {
  document.querySelector('.shape-picker')?.remove();
  const anchor = [...document.querySelectorAll<HTMLElement>(`.ribbon [aria-label="${label}"], .ribbon [title="${label}"]`)].find((b) => b.offsetParent);
  const close = () => { pop.remove(); document.removeEventListener('pointerdown', outside, true); document.removeEventListener('keydown', esc, true); };
  const outside = (e: Event) => { if (!pop.contains(e.target as Node)) close(); };
  const esc = (e: KeyboardEvent) => { if (e.key === 'Escape') { e.stopPropagation(); close(); } };
  const pop = h('div', { class: 'shape-picker', role: 'dialog', 'aria-label': label },
    ...SHAPE_GROUPS.filter((g) => !noLines || g.label !== $LX('Lignes', 'Lines')).map((g) => h('div', { class: 'sp-group' }, h('div', { class: 'sp-label' }, g.label),
      h('div', { class: 'sp-grid' }, ...g.items.map((it) => {
        const ico = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
        ico.setAttribute('viewBox', '-2 -2 28 28'); ico.setAttribute('width', '26'); ico.setAttribute('height', '26');
        const p = document.createElementNS('http://www.w3.org/2000/svg', 'path');
        const [w, hh] = it.kind === 'line' || it.kind === 'arrow' || it.kind === 'doubleArrow' ? [24, 24] : it.kind.includes('Arrow') && (it.kind.startsWith('up') || it.kind.startsWith('down')) ? [14, 24] : [24, it.kind === 'rect' || it.kind === 'roundRect' || it.kind.includes('Callout') ? 17 : 24];
        p.setAttribute('d', it.elbow ? linePath(w, hh, 'h') : shapePath(it.kind, w, hh));
        p.setAttribute('transform', `translate(${(24 - w) / 2},${(24 - hh) / 2})`);
        p.setAttribute('fill', isLine(it.kind) ? 'none' : 'currentColor'); p.setAttribute('fill-opacity', '.18');
        p.setAttribute('stroke', 'currentColor'); p.setAttribute('stroke-width', '1.4'); p.setAttribute('stroke-linejoin', 'round');
        ico.append(p);
        if (it.kind === 'arrow' || it.kind === 'doubleArrow') {
          const head = document.createElementNS('http://www.w3.org/2000/svg', 'path');
          head.setAttribute('d', (it.elbow ? 'M24,24L17,20.5L17,27.5Z' : 'M24,24L16,22.5L22.5,16Z') + (it.kind === 'doubleArrow' ? 'M0,0L8,1.5L1.5,8Z' : '')); head.setAttribute('fill', 'currentColor');
          ico.append(head);
        }
        return h('button', { class: 'sp-item', title: it.label, 'aria-label': it.label, onclick: () => { close(); fn(it); } }, ico);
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
    ...t.accents.map((c, i) => ({ label: $L('Couleur du thème {0}', i + 1), action: () => fn(c) })),
    { label: $L('Blanc'), action: () => fn('#FFFFFF') }, { label: $L('Noir'), action: () => fn('#000000') }, { label: $L('Gris'), action: () => fn('#7F7F7F') },
  ];
};
const firstShape = () => sel().find((e) => e.type === 'shape' || e.type === 'text') as ShapeEl | TextEl | undefined;
const shapeSel = () => sel().some((e) => e.type === 'shape' || (e.type === 'text' && !editing()));

const objects = createObjectTools(() => cur.deck, editor);
const { align, distribute } = objects;
const anims = createAnimTools(() => cur.deck, editor, objects.units, updateUI);
const tabs: RibbonTab[] = [
  { id: 'home', label: $L('Accueil'), groups: [
    { label: $L('Presse-papiers'), collapse: 3, controls: [
      { type: 'button', label: $L('Coller'), icon: I.ClipboardPaste, size: 'large', shortcut: 'Ctrl+V', action: () => void pasteFromSystem() },
      { type: 'button', label: $L('Couper'), icon: I.Scissors, shortcut: 'Ctrl+X', action: () => (editing() ? document.execCommand('cut') : copySel(true)) },
      { type: 'button', label: $L('Copier'), icon: I.Copy, shortcut: 'Ctrl+C', action: () => (editing() ? document.execCommand('copy') : copySel()) },
      { type: 'button', label: $L('Dupliquer'), icon: I.CopyPlus, shortcut: 'Ctrl+D', action: duplicateSel },
    ] },
    { label: $L('Diapositives'), collapse: 6, controls: [
      { type: 'menu', label: $L('Nouvelle diapositive'), icon: I.SquarePlus, size: 'large', items: LAYOUTS.map((l) => ({ label: l.name, action: () => cur.deck.addSlide(l.key) })) },
      { type: 'menu', label: $L('Disposition'), icon: I.LayoutTemplate, items: [] },
      { type: 'button', label: $LX('Rétablir', 'Reset'), icon: I.RotateCcw, showLabel: true, action: resetSlide },
      { type: 'button', label: $L('Supprimer'), icon: I.Trash2, showLabel: true, action: () => cur.deck.deleteSlides() },
    ] },
    { label: $L('Police'), collapse: 8, controls: [
      { type: 'select', label: $L('Police'), width: 140, options: FONTS.map((f) => ({ value: f, label: f })), getValue: curFont, onChange: setFont },
      { type: 'select', label: $L('Taille de police'), width: 62, options: FONT_SIZES.map((s) => ({ value: String(s), label: String(s) })), getValue: curFontSize, onChange: (v) => setFontSize(Number(v)) },
      { type: 'button', label: $L('Augmenter la taille de police'), icon: I.AArrowUp, shortcut: $L('Ctrl+Maj+>'), action: () => growFont(1) },
      { type: 'button', label: $L('Diminuer la taille de police'), icon: I.AArrowDown, shortcut: $L('Ctrl+Maj+<'), action: () => growFont(-1) },
      { type: 'button', label: $L('Effacer la mise en forme'), icon: I.RemoveFormatting, action: clearFormat },
      { type: 'break' },
      { type: 'button', label: $L('Gras'), icon: I.Bold, shortcut: $L('Ctrl+G'), isActive: () => textState((e) => e.isActive('bold')), action: () => fmt($L('Gras'), (c) => c.toggleBold()) },
      { type: 'button', label: $L('Italique'), icon: I.Italic, shortcut: 'Ctrl+I', isActive: () => textState((e) => e.isActive('italic')), action: () => fmt($L('Italique'), (c) => c.toggleItalic()) },
      { type: 'button', label: $L('Souligné'), icon: I.Underline, shortcut: 'Ctrl+U', isActive: () => textState((e) => e.isActive('underline')), action: () => fmt($L('Souligné'), (c) => c.toggleUnderline()) },
      { type: 'button', label: $L('Barré'), icon: I.Strikethrough, isActive: () => textState((e) => e.isActive('strike')), action: () => fmt($L('Barré'), (c) => c.toggleStrike()) },
      { type: 'color', label: $L('Couleur de police'), icon: I.Baseline, getValue: () => (editor.tiptap?.getAttributes('textStyle').color as string) ?? textSel()[0]?.color ?? '#C00000', onChange: setColor },
      { type: 'color', label: $L('Surlignage'), icon: I.Highlighter, getValue: () => '#FFFF00', onChange: (c) => fmt($L('Surlignage'), (x) => x.setBackgroundColor(c)) },
    ] },
    { label: $L('Paragraphe'), collapse: 7, controls: [
      { type: 'button', label: $L('Puces'), icon: I.List, isActive: () => textState((e) => e.isActive('bulletList')), action: () => list('bullet') },
      { type: 'button', label: $L('Numérotation'), icon: I.ListOrdered, isActive: () => textState((e) => e.isActive('orderedList')), action: () => list('ordered') },
      { type: 'button', label: $L('Diminuer le niveau de liste'), icon: I.IndentDecrease, shortcut: $L('Maj+Tab'), action: () => indent(-1) },
      { type: 'button', label: $L('Augmenter le niveau de liste'), icon: I.IndentIncrease, shortcut: 'Tab', action: () => indent(1) },
      { type: 'break' },
      { type: 'button', label: $L('Aligner à gauche'), icon: I.AlignLeft, shortcut: 'Ctrl+L', isActive: () => hasText() && curAlign() === 'left', action: () => setAlign('left') },
      { type: 'button', label: $L('Centrer'), icon: I.AlignCenter, shortcut: 'Ctrl+E', isActive: () => hasText() && curAlign() === 'center', action: () => setAlign('center') },
      { type: 'button', label: $L('Aligner à droite'), icon: I.AlignRight, shortcut: 'Ctrl+R', isActive: () => hasText() && curAlign() === 'right', action: () => setAlign('right') },
      { type: 'button', label: $L('Justifier'), icon: I.AlignJustify, shortcut: 'Ctrl+J', isActive: () => hasText() && curAlign() === 'justify', action: () => setAlign('justify') },
      { type: 'menu', label: $L('Aligner le texte verticalement'), icon: I.AlignVerticalJustifyCenter, size: 'small', items: [
        { label: $L('En haut'), action: () => setValign('top'), isActive: () => (textSel()[0]?.valign ?? 'top') === 'top' },
        { label: $L('Au milieu'), action: () => setValign('middle'), isActive: () => textSel()[0]?.valign === 'middle' },
        { label: $L('En bas'), action: () => setValign('bottom'), isActive: () => textSel()[0]?.valign === 'bottom' },
      ] },
    ] },
    { label: $L('Dessin'), collapse: 5, controls: [
      { type: 'button', label: $L('Formes'), icon: I.Shapes, size: 'large', action: () => shapePicker($L('Formes'), insertShape) },
      { type: 'menu', label: $L('Organiser'), icon: I.Layers, size: 'large', items: [
        { label: $L('Mettre au premier plan'), action: () => cur.deck.order('front') }, { label: $L('Mettre à l’arrière-plan'), action: () => cur.deck.order('back') },
        { label: $L('Avancer'), action: () => cur.deck.order('forward') }, { label: $L('Reculer'), action: () => cur.deck.order('backward') },
        { label: $L('Aligner à gauche'), action: () => align('left') }, { label: $L('Centrer horizontalement'), action: () => align('hcenter') }, { label: $L('Aligner à droite'), action: () => align('right') },
        { label: $L('Aligner en haut'), action: () => align('top') }, { label: $L('Centrer verticalement'), action: () => align('vcenter') }, { label: $L('Aligner en bas'), action: () => align('bottom') },
        { label: $L('Distribuer horizontalement'), action: () => distribute(true) }, { label: $L('Distribuer verticalement'), action: () => distribute(false) },
        { label: $L('Grouper'), action: () => objects.groupSel() }, { label: $L('Dissocier'), action: () => objects.ungroupSel() },
      ] },
      { type: 'color', label: $L('Remplissage de la forme'), icon: I.PaintBucket, isEnabled: shapeSel, getValue: () => firstShape()?.fill ?? themeOf(cur.deck.pres).accents[0], onChange: (c) => setFill(c) },
      { type: 'color', label: $L('Contour de la forme'), icon: I.PenLine, isEnabled: shapeSel, getValue: () => firstShape()?.line?.color ?? '#404040', onChange: (c) => setLine({ color: c }) },
    ] },
    { label: $L('Modification'), collapse: 2, controls: [
      { type: 'button', label: $L('Rechercher'), icon: I.Search, showLabel: true, shortcut: 'Ctrl+F', action: () => findDialog(false) },
      { type: 'button', label: $L('Remplacer'), icon: I.Replace, showLabel: true, shortcut: 'Ctrl+H', action: () => findDialog(true) },
      { type: 'button', label: $L('Sélectionner tout'), icon: I.SquareDashedMousePointer, showLabel: true, action: () => selectAll() },
    ] },
  ] },
  { id: 'insert', label: $L('Insertion'), groups: [
    { label: $L('Diapositives'), controls: [
      { type: 'menu', label: $L('Nouvelle diapositive'), icon: I.SquarePlus, size: 'large', items: LAYOUTS.map((l) => ({ label: l.name, action: () => cur.deck.addSlide(l.key) })) },
      { type: 'button', label: $L('Dupliquer la diapositive'), icon: I.Copy, showLabel: true, isEnabled: () => !cur.master, action: () => cur.deck.duplicateSlides() },
    ] },
    { label: $L('Tableaux'), controls: [{ type: 'button', label: $L('Tableau'), icon: I.Table, size: 'large', action: insertTable }] },
    { label: $L('Images'), controls: [{ type: 'button', label: $L('Images'), icon: I.Image, size: 'large', action: () => void insertPicture() }] },
    { label: $L('Multimédia'), controls: [
      { type: 'button', label: $L('Vidéo'), icon: I.Film, size: 'large', action: () => void insertAv('video') },
      { type: 'menu', label: 'Audio', icon: I.Volume2, size: 'large', items: [
        { label: $L('À partir d’un fichier…'), action: () => void insertAv('audio') }, { label: $L('Enregistrer un son…'), action: () => void recordSound() }] },
    ] },
    { label: 'Illustrations', controls: [
      { type: 'button', label: $L('Formes'), icon: I.Shapes, size: 'large', action: () => shapePicker($L('Formes'), insertShape) },
      { type: 'menu', label: $L('Graphique'), icon: I.ChartColumn, size: 'large', items: [
        ...CHART_KINDS.map((k) => ({ label: k.label, action: () => insertChart(k.kind) })), { label: $L('Depuis un classeur…'), action: () => void chartFromFile() }] },
      { type: 'menu', label: $L('Diagramme'), icon: I.Network, size: 'large', items: DIAGRAMS.map((d) => ({ label: `${d.label}…`, action: () => objects.diagramDialog(d.kind) })) },
    ] },
    { label: $L('Liens'), controls: [{ type: 'button', label: $L('Lien'), icon: I.Link, size: 'large', shortcut: 'Ctrl+K', isActive: () => !!objects.currentLink(), action: () => objects.linkDialog() }] },
    { label: $L('Texte'), controls: [
      { type: 'button', label: $L('Zone de texte'), icon: I.TextCursorInput, size: 'large', action: insertTextBox },
      { type: 'button', label: $L('En-tête et pied de page'), icon: I.PanelBottom, size: 'large', action: footerDialog },
      { type: 'button', label: 'Date', icon: I.CalendarDays, showLabel: true, action: () => insertTextAt(new Intl.DateTimeFormat(locale, { dateStyle: 'long' }).format(new Date())) },
      { type: 'button', label: $L('Numéro de diapositive'), icon: I.Hash, showLabel: true, action: () => insertTextAt(String(cur.deck.cur + 1)) },
    ] },
  ] },
  { id: 'design', label: $L('Création'), groups: [
    { label: $L('Thèmes'), controls: [
      { type: 'gallery', label: $L('Thèmes'), items: THEMES.map((t) => ({ value: t.key, label: t.name, className: `theme-swatch th-${t.key}` })), getValue: () => cur.deck.pres.theme, onChange: setTheme },
    ] },
    { label: $L('Mon thème'), controls: [
      { type: 'button', label: $L('Masque des diapositives'), icon: I.PencilRuler, size: 'large', action: openMaster },
      { type: 'menu', label: $L('Mes thèmes'), icon: I.SwatchBook, size: 'large', items: [] },
    ] },
    { label: $L('Variantes'), collapse: 2, controls: [
      { type: 'menu', label: $L('Polices'), icon: I.Type, items: [
        { label: $L('Celles du thème'), action: () => cur.deck.change($L('Polices du thème'), (p) => { if (p.themeOverride) { delete p.themeOverride.heading; delete p.themeOverride.body; } }, true) },
        { label: 'Calibri Light / Calibri', action: () => themeFonts('Calibri Light', 'Calibri') },
        { label: 'Arial', action: () => themeFonts('Arial', 'Arial') },
        { label: 'Cambria / Calibri', action: () => themeFonts('Cambria', 'Calibri') },
        { label: 'Times New Roman', action: () => themeFonts('Times New Roman', 'Times New Roman') },
        { label: 'Verdana', action: () => themeFonts('Verdana', 'Verdana') },
      ] },
      { type: 'color', label: $L('Couleur principale'), icon: I.Palette, getValue: () => themeOf(cur.deck.pres).accents[0], onChange: (c) => cur.deck.change($L('Couleur du thème'), (p) => { p.themeOverride = { ...(p.themeOverride ?? {}), accent: c }; }, true) },
    ] },
    { label: $L('Personnaliser'), controls: [
      { type: 'menu', label: $L('Taille des diapositives'), icon: I.RectangleHorizontal, size: 'large', items: [
        { label: $L('Grand écran (16:9)'), action: () => setSize('16:9'), isActive: () => cur.deck.pres.size === '16:9' },
        { label: 'Standard (4:3)', action: () => setSize('4:3'), isActive: () => cur.deck.pres.size === '4:3' },
      ] },
      { type: 'button', label: $L('Format de l’arrière-plan'), icon: I.PaintRoller, size: 'large', action: backgroundDialog },
    ] },
  ] },
  { id: 'transitions', label: 'Transitions', groups: [
    { label: $L('Aperçu'), controls: [{ type: 'button', label: $L('Aperçu'), icon: I.Play, size: 'large', action: previewTransition }] },
    { label: $L('Transition vers cette diapositive'), controls: TRANSITIONS.map((t) => ({ type: 'button' as const, label: t.label, icon: t.ic, size: 'large' as const,
      isActive: () => (cur.deck.slide.transition?.effect ?? 'none') === t.v, action: () => setTransition({ effect: t.v }) })) },
    { label: $L('Minutage'), collapse: 1, controls: [
      { type: 'select', label: $L('Durée'), width: 110, options: [['400', $L('Rapide (0,4 s)')], ['700', $L('Moyenne (0,7 s)')], ['1200', $L('Lente (1,2 s)')], ['2000', $L('Très lente (2 s)')]].map(([value, label]) => ({ value, label })),
        getValue: () => String(cur.deck.slide.transition?.dur ?? 700), onChange: (v) => setTransition({ dur: Number(v) }) },
      { type: 'select', label: $L('Passer à la diapositive suivante'), width: 150, options: [['', $L('Manuellement')], ['3000', $L('Après 3 s')], ['5000', $L('Après 5 s')], ['10000', $L('Après 10 s')], ['30000', $L('Après 30 s')], ['60000', $L('Après 1 min')]].map(([value, label]) => ({ value, label })),
        getValue: () => String(cur.deck.slide.transition?.advance ?? ''), onChange: (v) => setTransition({ advance: v ? Number(v) : undefined }) },
      { type: 'button', label: $L('Appliquer partout'), icon: I.CopyCheck, showLabel: true, action: transitionAll },
    ] },
  ] },
  anims.tab,
  { id: 'show', label: $L('Diaporama'), groups: [
    { label: $L('Démarrage du diaporama'), controls: [
      { type: 'button', label: $L('À partir du début'), icon: I.Play, size: 'large', shortcut: 'F5', action: () => startShow(0) },
      { type: 'button', label: $L('À partir de la diapositive actuelle'), icon: I.Presentation, size: 'large', shortcut: $L('Maj+F5'), action: () => startShow(cur.deck.cur) },
    ] },
    { label: $L('Configuration'), controls: [
      { type: 'button', label: $L('Mode présentateur'), icon: I.MonitorSpeaker, size: 'large', shortcut: 'Alt+F5', action: () => startShow(cur.deck.cur, true) },
      { type: 'button', label: $L('Masquer la diapositive'), icon: I.EyeOff, size: 'large', isActive: () => !!cur.deck.slide.hidden, action: toggleHidden },
    ] },
    { label: $L('Voix'), controls: [
      { type: 'menu', label: $L('Enregistrer la voix'), icon: I.Mic, size: 'large', items: [
        { label: $L('À partir du début'), action: () => void recordShow(0) },
        { label: $L('À partir de la diapositive actuelle'), action: () => void recordShow(cur.deck.cur) }] },
      { type: 'menu', label: $L('Effacer la voix'), icon: I.MicOff, items: [
        { label: $L('De cette diapositive'), action: () => clearNarration(false) },
        { label: $L('De toutes les diapositives'), action: () => clearNarration(true) }] },
    ] },
  ] },
  { id: 'review', label: $L('Révision'), groups: [
    { label: $L('Orthographe'), controls: [
      { type: 'button', label: $L('Orthographe'), icon: I.SpellCheck2, size: 'large', shortcut: 'F7', action: () => spelling() },
      { type: 'button', label: $L('Vérification automatique'), icon: I.SpellCheck, size: 'large', isActive: () => editor.spell.enabled, action: () => {
        editor.spell.setEnabled(!editor.spell.enabled);
        localStorage.setItem('diapo.spell.off', editor.spell.enabled ? '0' : '1');
        toast(editor.spell.enabled ? $L('Vérification orthographique activée.') : $L('Vérification orthographique désactivée.'));
      } },
    ] },
    { label: $L('Vérification'), controls: [
      { type: 'button', label: $L('Vérifier l’accessibilité'), icon: I.PersonStanding, size: 'large', action: () => accessibilityDialog(() => checkDeck(cur.deck, backColor)) },
      { type: 'button', label: $L('Rechercher'), icon: I.Search, size: 'large', shortcut: 'Ctrl+F', action: () => findDialog(false) },
    ] },
  ] },
  { id: 'view', label: $L('Affichage'), groups: [
    { label: $L('Modes d’affichage'), controls: [
      { type: 'button', label: 'Normal', icon: I.PanelLeft, size: 'large', isActive: () => view === 'normal', action: () => setView('normal') },
      { type: 'button', label: $L('Trieuse de diapositives'), icon: I.LayoutGrid, size: 'large', isActive: () => view === 'sorter', action: () => setView('sorter') },
    ] },
    { label: $L('Afficher'), controls: [{ type: 'button', label: 'Notes', icon: I.NotebookPen, size: 'large', isActive: () => notesOpen, action: () => toggleNotes() }] },
    { label: 'Zoom', controls: [
      { type: 'button', label: $L('Zoom avant'), icon: I.ZoomIn, size: 'large', action: () => editor.setZoom(editor.zoom + 0.1) },
      { type: 'button', label: $L('Zoom arrière'), icon: I.ZoomOut, size: 'large', action: () => editor.setZoom(editor.zoom - 0.1) },
      { type: 'button', label: $L('Ajuster à la fenêtre'), icon: I.Scan, size: 'large', action: () => editor.setZoom('fit') },
    ] },
  ] },
  { id: 'shape', label: $L('Format de la forme'), contextual: () => sel().some((e) => e.type === 'shape' || e.type === 'text' || e.type === 'table') && !sel().some((e) => e.type === 'image'), groups: [
    { label: $L('Insérer des formes'), collapse: 1, controls: [
      { type: 'button', label: $L('Modifier la forme'), icon: I.Shapes, size: 'large', action: () => shapePicker($L('Modifier la forme'), changeShape, true) },
    ] },
    { label: $L('Styles de forme'), collapse: 4, controls: [
      { type: 'color', label: $L('Remplissage'), icon: I.PaintBucket, getValue: () => firstShape()?.fill ?? themeOf(cur.deck.pres).accents[0], onChange: (c) => setFill(c) },
      { type: 'menu', label: $L('Remplissage'), icon: I.PaintBucket, size: 'small', items: [{ label: $L('Aucun remplissage'), action: () => setFill(null) }, ...colorPresets((c) => setFill(c))] },
      { type: 'color', label: $L('Contour'), icon: I.PenLine, getValue: () => firstShape()?.line?.color ?? '#404040', onChange: (c) => setLine({ color: c }) },
      { type: 'menu', label: $L('Contour'), icon: I.PenLine, size: 'small', items: [
        { label: $L('Aucun contour'), action: () => setLine(null) },
        ...[0.75, 1.5, 2.25, 3, 4.5, 6].map((w) => ({ label: $L('Épaisseur {0} pt', dec(w)), action: () => setLine({ width: Math.round(w * (96 / 72) * 10) / 10 }) })),
        { label: $L('Trait plein'), action: () => setLine({ dash: 'solid' }) }, { label: $L('Tirets'), action: () => setLine({ dash: 'dash' }) }, { label: $L('Pointillés'), action: () => setLine({ dash: 'dot' }) },
      ] },
      { type: 'button', label: $L('Ombre'), icon: I.Layers2, showLabel: true, isActive: () => !!(firstShape() as ShapeEl | undefined)?.shadow,
        action: () => cur.deck.updateSel((e) => { if (e.type === 'shape') e.shadow = !e.shadow || undefined; }, $L('Ombre')) },
      { type: 'button', label: $L('Ajuster le texte'), icon: I.Shrink, showLabel: true, isActive: () => !!firstShape()?.autofit,
        action: () => cur.deck.updateSel((e) => { if (isTextual(e)) e.autofit = !e.autofit || undefined; }, $L('Ajuster le texte')) },
    ] },
    { label: $L('Organiser'), collapse: 3, controls: [
      { type: 'button', label: $L('Premier plan'), icon: I.BringToFront, showLabel: true, action: () => cur.deck.order('front') },
      { type: 'button', label: $L('Arrière-plan'), icon: I.SendToBack, showLabel: true, action: () => cur.deck.order('back') },
      { type: 'menu', label: $L('Aligner'), icon: I.AlignHorizontalJustifyCenter, items: [
        { label: $L('Aligner à gauche'), action: () => align('left') }, { label: $L('Centrer'), action: () => align('hcenter') }, { label: $L('Aligner à droite'), action: () => align('right') },
        { label: $L('Aligner en haut'), action: () => align('top') }, { label: $L('Au milieu'), action: () => align('vcenter') }, { label: $L('Aligner en bas'), action: () => align('bottom') },
        { label: $L('Distribuer horizontalement'), action: () => distribute(true) }, { label: $L('Distribuer verticalement'), action: () => distribute(false) },
      ] },
      { type: 'button', label: $L('Grouper'), icon: I.Group, showLabel: true, shortcut: 'Ctrl+Alt+G', isEnabled: () => objects.canGroup(), action: () => objects.groupSel() },
      { type: 'button', label: $L('Dissocier'), icon: I.Ungroup, showLabel: true, shortcut: $L('Ctrl+Maj+Alt+G'), isEnabled: () => objects.canUngroup(), action: () => objects.ungroupSel() },
      { type: 'menu', label: $L('Relier'), icon: I.Spline, items: [
        { label: $L('Trait droit'), action: () => objects.connect('line', false) }, { label: $L('Flèche droite'), action: () => objects.connect('arrow', false) },
        { label: $L('Trait en angle'), action: () => objects.connect('line', true) }, { label: $L('Flèche en angle'), action: () => objects.connect('arrow', true) },
      ] },
      { type: 'menu', label: $L('Faire pivoter'), icon: I.RotateCw, items: [
        { label: $L('Faire pivoter à droite de 90°'), action: () => rotateSel(90) }, { label: $L('Faire pivoter à gauche de 90°'), action: () => rotateSel(-90) },
        { label: $L('Retourner horizontalement'), action: () => flipSel(true) }, { label: $L('Retourner verticalement'), action: () => flipSel(false) },
      ] },
    ] },
    { label: $L('Taille'), collapse: 2, controls: [{ type: 'button', label: $L('Taille et position'), icon: I.Scaling, size: 'large', action: sizeDialog }] },
  ] },
];
// Le menu « Disposition » est calculé à l'ouverture (coche de la disposition active).
Object.defineProperty(tabs[2].groups[1].controls[1] as MenuControl, 'items', { get: themeItems });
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
tabs.push({ id: 'media', label: $L('Lecture'), contextual: () => !!avSel(), groups: [
  { label: $L('Aperçu'), controls: [{ type: 'button', label: $L('Lire'), icon: I.Play, size: 'large', action: () => avDialog('play') }] },
  { label: $L('Modification'), collapse: 2, controls: [
    { type: 'button', label: $L('Découper'), icon: I.Scissors, size: 'large', action: () => avDialog('trim') },
    { type: 'button', label: $L('Image d’aperçu'), icon: I.Image, size: 'large', isEnabled: () => avSel()?.kind === 'video', action: () => avDialog('poster') },
  ] },
  { label: $L('Options de lecture'), collapse: 1, controls: [
    { type: 'select', label: $L('Démarrage'), width: 170, options: [{ value: 'click', label: $L('Au clic sur l’objet') }, { value: 'auto', label: $L('Automatiquement') }],
      getValue: () => (avSel()?.auto ? 'auto' : 'click'), onChange: (v) => setAv({ auto: v === 'auto' || undefined }, $L('Démarrage')) },
    { type: 'select', label: 'Volume', width: 100, options: [['1', $L('Fort')], ['0.6', $L('Moyen')], ['0.3', $L('Faible')], ['0', $L('Muet')]].map(([value, label]) => ({ value, label })),
      getValue: () => { const v = avSel()?.volume ?? 1; return v > 0.8 ? '1' : v > 0.45 ? '0.6' : v > 0.05 ? '0.3' : '0'; }, onChange: (v) => setAv({ volume: v === '1' ? undefined : Number(v) }, 'Volume') },
    { type: 'button', label: $L('Lire en boucle'), icon: I.Repeat, showLabel: true, isActive: () => !!avSel()?.loop, action: () => setAv({ loop: !avSel()?.loop || undefined }, $L('Lire en boucle')) },
    { type: 'button', label: $L('Sur toutes les diapositives'), icon: I.Layers, showLabel: true, isEnabled: () => avSel()?.kind === 'audio', isActive: () => !!avSel()?.across, action: () => setAv({ across: !avSel()?.across || undefined, ...(avSel()?.across ? {} : { auto: true }) }, $L('Sur toutes les diapositives')) },
    { type: 'button', label: $L('Masquer l’icône'), icon: I.EyeOff, showLabel: true, isEnabled: () => avSel()?.kind === 'audio', isActive: () => !!avSel()?.hideIcon, action: () => setAv({ hideIcon: !avSel()?.hideIcon || undefined }, $L('Masquer l’icône')) },
  ] },
  { label: $L('Fichier'), collapse: 2, controls: [
    { type: 'button', label: $L('Remplacer'), icon: I.RefreshCw, showLabel: true, action: () => void replaceAv() },
    { type: 'button', label: $L('Enregistrer le fichier'), icon: I.FileDown, showLabel: true, action: saveAv },
    { type: 'button', label: $L('Taille et position'), icon: I.Scaling, showLabel: true, action: sizeDialog },
  ] },
] });
tabs.push({ id: 'diagram', label: $L('Diagramme'), contextual: () => !!objects.diagramSel(), groups: [
  { label: $L('Contenu'), controls: [{ type: 'button', label: $L('Modifier le diagramme'), icon: I.ListTree, size: 'large', action: () => objects.diagramDialog('org', true) }] },
  { label: $L('Formes'), controls: [{ type: 'button', label: $L('Convertir en formes libres'), icon: I.Ungroup, size: 'large', action: () => objects.ungroupSel() }] },
] });
tabs.push({ id: 'master', label: $L('Masque'), contextual: () => !!cur.master, groups: [
  { label: $L('Thème'), controls: [
    { type: 'button', label: $L('Couleurs du thème'), icon: I.Palette, size: 'large', action: masterColors },
    { type: 'select', label: $L('Police des titres'), width: 140, options: FONTS.map((f) => ({ value: f, label: f })), getValue: () => themeOf(cur.deck.pres).heading, onChange: (f) => masterPatch({ heading: f }) },
    { type: 'select', label: $L('Police du texte'), width: 140, options: FONTS.map((f) => ({ value: f, label: f })), getValue: () => themeOf(cur.deck.pres).body, onChange: (f) => masterPatch({ body: f }) },
  ] },
  { label: $L('Disposition'), controls: [
    { type: 'button', label: $L('Format de l’arrière-plan'), icon: I.PaintRoller, size: 'large', action: backgroundDialog },
    { type: 'button', label: $L('Masquer les objets communs'), icon: I.EyeOff, size: 'large', isEnabled: () => cur.deck.slide.id !== MASTER_ALL, isActive: () => !!cur.deck.slide.plain, action: () => cur.deck.change($L('Masquer les objets communs'), () => { const s = cur.deck.slide; if (s.plain) delete s.plain; else s.plain = true; }, true) },
    { type: 'button', label: $L('Rétablir la disposition'), icon: I.RotateCcw, size: 'large', isEnabled: () => cur.deck.slide.id !== MASTER_ALL, action: resetSlide },
  ] },
  { label: $L('Fermer'), controls: [
    { type: 'button', label: $L('Appliquer et fermer'), icon: I.Check, size: 'large', action: () => closeMaster(true) },
    { type: 'button', label: $L('Enregistrer comme mon thème'), icon: I.Save, size: 'large', action: () => void keepTheme(masterTheme(cur.deck.pres)) },
    { type: 'button', label: $L('Fermer sans appliquer'), icon: I.X, size: 'large', action: () => closeMaster(false) },
  ] },
] });
tabs.push({ id: 'chart', label: $L('Graphique'), contextual: () => !!chartSel(), groups: [
  { label: $L('Données'), controls: [
    { type: 'button', label: $L('Modifier les données'), icon: I.Table2, size: 'large', action: () => { const c = chartSel(); if (c) editChart(c); } },
    { type: 'button', label: $L('Depuis un classeur'), icon: I.FileSpreadsheet, size: 'large', action: () => void chartFromFile(chartSel()) },
  ] },
  { label: 'Type', controls: [
    { type: 'menu', label: $L('Type de graphique'), icon: I.ChartColumn, size: 'large', items: CHART_KINDS.map((k) => ({ label: k.label, action: () => setChart({ kind: k.kind }, $L('Type de graphique')), isActive: () => chartSel()?.kind === k.kind })) },
    { type: 'button', label: $L('Empilé'), icon: I.ChartColumnStacked, showLabel: true, isEnabled: () => ['col', 'bar', 'area'].includes(chartSel()?.kind ?? ''), isActive: () => !!chartSel()?.stacked, action: () => setChart({ stacked: !chartSel()?.stacked || undefined }, $L('Empilé')) },
  ] },
  { label: $L('Présentation'), collapse: 2, controls: [
    { type: 'button', label: $L('Titre'), icon: I.Heading, size: 'large', action: () => void chartTitle() },
    { type: 'select', label: $L('Légende'), width: 150, options: [{ value: 'auto', label: $L('Légende automatique') }, { value: 'bottom', label: $L('Légende en bas') }, { value: 'right', label: $L('Légende à droite') }, { value: 'top', label: $L('Légende en haut') }, { value: 'none', label: $L('Sans légende') }],
      getValue: () => chartSel()?.legend ?? 'auto', onChange: (v) => setChart({ legend: v === 'auto' ? undefined : v as ChartEl['legend'] }, $L('Légende')) },
    { type: 'select', label: $L('Taille du texte'), width: 80, options: [10, 12, 14, 16, 18, 20, 24].map((n) => ({ value: String(n), label: `${n} pt` })), getValue: () => String(chartSel()?.size ?? 14), onChange: (v) => setChart({ size: Number(v) }, $L('Taille du texte')) },
    { type: 'button', label: $L('Afficher les valeurs'), icon: I.Tag, showLabel: true, isActive: () => { const c = chartSel(); return !!c && (c.labels ?? (c.kind === 'pie' || c.kind === 'doughnut')); },
      action: () => { const c = chartSel(); if (c) setChart({ labels: !(c.labels ?? (c.kind === 'pie' || c.kind === 'doughnut')) }, $L('Afficher les valeurs')); } },
  ] },
  { label: $L('Objet'), collapse: 3, controls: [
    { type: 'button', label: $L('Texte de remplacement'), icon: I.MessageSquareText, size: 'large', action: () => void chartAlt() },
    { type: 'button', label: $L('Taille et position'), icon: I.Scaling, showLabel: true, action: sizeDialog },
    { type: 'button', label: $L('Premier plan'), icon: I.BringToFront, showLabel: true, action: () => cur.deck.order('front') },
    { type: 'button', label: $L('Arrière-plan'), icon: I.SendToBack, showLabel: true, action: () => cur.deck.order('back') },
  ] },
] });
const ribbon = new Ribbon({ tabs, onFile: () => backstage() });
shell.ribbonSlot.append(ribbon.el);

function insertTextAt(text: string): void {
  const ed = editor.tiptap;
  if (ed) { ed.chain().focus().insertContent(text).run(); return; }
  const e: TextEl = { id: uid(), type: 'text', ...center(400, 50), w: 400, h: 50, html: `<p>${text}</p>`, size: 18 };
  cur.deck.addElement(e, $L('Insérer'));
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
async function openData(name: string, data: ArrayBuffer, handle?: unknown, libId?: string, rid?: string): Promise<void> {
  const already = docs.find((d) => (libId && d.libId === libId) || (rid && d.rid === rid));
  if (already) { activate(already); return; }
  const ext = name.toLowerCase().split('.').pop() ?? '';
  if (ext === 'ppt') {
    openDialog($L('Format non pris en charge'), h('p', {}, $L('« {0} » est une ancienne présentation PowerPoint (.ppt, avant 2007). Ouvrez-la dans PowerPoint ou LibreOffice et enregistrez-la en .pptx ou .odp.', name)));
    return;
  }
  const original = data, open = await files.unlock(name, data);
  if (!open) return;
  data = open.data;
  try {
    toast($L('Ouverture…'), 1200);
    const r = ext === 'odp' ? await readOdp(data) : await readPptx(data);
    const format: SaveFormat = ext === 'odp' ? 'odp' : 'pptx';
    // Un diaporama PowerPoint (.ppsx) s'ouvre et s'enregistre comme présentation .pptx.
    const rec = makeDoc(new Deck(r.pres), baseName(name), format, ext === 'ppsx' ? undefined : handle, libId);
    rec.password = open.password;
    rec.rid = rid || undefined;
    // Une présentation vierge non modifiée est remplacée par celle qu'on ouvre.
    const replace = docs.length === 1 && !dirty(cur) && cur.deck.pres.slides.length === 1 && cur.deck.version === 0 && !cur.handle && !cur.libId;
    if (replace) { const old = cur; old.off(); docs.splice(0, 1); }
    show(rec);
    if (rid !== '') void files.note({ name, handle, libId, rid }, original, 'open').then((x) => { rec.rid = x; });
    if (r.warnings.length) toast($L('Présentation ouverte : {0}.', r.warnings.join(' · ')), 6000);
  } catch (e) {
    console.error(e);
    openDialog($L('Impossible d’ouvrir le fichier'), h('p', {}, $L('« {0} » n’a pas pu être lu. Il est peut-être endommagé ou protégé par un mot de passe.', name)));
  }
}
async function save(saveAs = false, format: SaveFormat = cur.format): Promise<boolean> {
  if (cur.master) { toast($L('Fermez d’abord le masque : il s’enregistre avec la présentation.')); return false; }
  editor.stopEdit();
  const d = cur;
  d.deck.flush();
  let blob: Blob;
  try { blob = await files.lock(format === 'odp' ? await writeOdp(d.deck.pres) : await writePptx(d.deck.pres), d.password); }
  catch (e) { console.error(e); toast($L('L’enregistrement a échoué.')); return false; }
  const version = d.deck.version, notice = files.lockNotice(format, d.password);
  const track = (name: string, handle?: unknown) => void files.note({ name, handle, libId: d.libId, rid: d.rid }, blob, 'save').then((x) => { d.rid = x; });
  if (notice) toast(notice, 7000);
  if (!canSaveInPlace()) {
    const update = !saveAs && format === d.format && d.libId;
    try {
      d.libId = await files.putLibrary(update ? d.libId : undefined, `${d.name}.${format}`, format, blob);
      d.format = format;
      d.saved = version;
      scheduleDraft();
      updateUI();
    } catch (e) { console.error(e); }
    if (update) { track(`${d.name}.${format}`); toast(notice || $L('Enregistré sur cet appareil : {0}.{1}', d.name, format), notice ? 7000 : 3000); return true; }
  }
  const handle = !saveAs && format === d.format ? d.handle : undefined;
  const res = await saveFile(`${d.name}.${format}`, blob, TYPES[format], handle);
  if (!res) {
    if (d.libId && !dirty(d)) track(`${d.name}.${format}`);
    if (d.libId && !dirty(d)) toast($L('Gardé sur cet appareil (Fichier › Ouvrir). Aucune copie envoyée vers Fichiers.'), 5000);
    return !!(d.libId && !dirty(d));
  }
  if (saveAs && canSaveInPlace()) d.rid = undefined; // un autre fichier, donc un autre suivi
  d.handle = res.handle;
  d.format = format;
  d.name = baseName(res.name);
  shell.setTitle(d.name);
  d.saved = version;
  track(res.name, res.handle);
  scheduleDraft();
  updateUI();
  return true;
}
async function exportImages(format: 'png' | 'jpeg', all: boolean): Promise<void> {
  editor.stopEdit();
  toast($L('Préparation des images…'), 2500);
  try {
    const r = await slidesToImages(cur.deck.pres, format, all ? undefined : cur.deck.cur);
    const name = all ? cur.name : $L('{0} - diapositive {1}', cur.name, cur.deck.cur + 1);
    await saveFile(`${name}.${r.ext}`, r.blob, r.ext === 'zip' ? { description: $L('Archive ZIP'), mime: 'application/zip', extensions: ['.zip'] }
      : { description: format === 'png' ? $L('Image PNG') : $L('Image JPEG'), mime: format === 'png' ? 'image/png' : 'image/jpeg', extensions: [`.${r.ext}`] });
  } catch (e) { console.error(e); toast($L('L’export a échoué.')); }
}
function videoDialog(): void {
  const fmt = videoFormat(), deck = cur.deck;
  if (!fmt) { openDialog($L('Exporter en vidéo'), h('p', {}, $L('Cet appareil ne sait pas enregistrer de vidéo. Essayez depuis l’application Windows ou un navigateur récent.'))); return; }
  if (deck.pres.slides.every((s) => s.hidden)) { toast($L('Toutes les diapositives sont masquées.')); return; }
  const size = h('select', { class: 'ui-input' }, h('option', { value: '720' }, $L('Normale (720p)')), h('option', { value: '1080' }, $L('Haute (1080p)'))) as HTMLSelectElement;
  const each = h('input', { type: 'number', class: 'ui-input', min: '1', max: '120', value: '5' }) as HTMLInputElement;
  openDialog($L('Exporter en vidéo'), h('div', { class: 'fc-grid' }, h('label', { class: 'ui-field' }, $L('Qualité : '), size), h('label', { class: 'ui-field' }, $L('Secondes par diapositive : '), each),
    h('p', { class: 'muted' }, $L('Une diapositive dont le minutage est réglé garde le sien. La vidéo ({0}) est enregistrée en direct : gardez cette fenêtre affichée pendant ce temps.', fmt.ext.toUpperCase()))), [
    { label: $L('Annuler') },
    { label: $L('Créer la vidéo'), primary: true, action: () => void makeVideo(Number(size.value) as 720 | 1080, Math.min(120, Math.max(1, Number(each.value) || 5)) * 1000) }]);
}
async function makeVideo(height: 720 | 1080, each: number): Promise<void> {
  editor.stopEdit();
  cur.deck.flush();
  const name = cur.name, stop = new AbortController();
  const bar = h('progress', { max: '1', value: '0' }) as HTMLProgressElement, note = h('p', { role: 'status' }, $L('Préparation des diapositives…')), view = h('div', { class: 'video-box' });
  const close = openDialog($L('Création de la vidéo'), h('div', {}, view, bar, note), [{ label: $L('Annuler') }], () => stop.abort());
  try {
    const r = await recordVideo(structuredClone(cur.deck.pres), { height, each }, view, (p, step) => {
      bar.value = p;
      const t = step === 'prepare' ? $L('Préparation des diapositives…') : $L('Enregistrement : {0}', pct(Math.floor(p * 100)));
      if (note.textContent !== t) note.textContent = t;
    }, stop.signal);
    close();
    const type = { description: $L('Vidéo'), mime: r.blob.type, extensions: [`.${r.ext}`] };
    const go = () => void saveFile(`${name}.${r.ext}`, r.blob, type);
    // L'enregistrement a pris du temps : un nouveau clic est nécessaire pour ouvrir la fenêtre « Enregistrer sous ».
    openDialog($L('La vidéo est prête'), h('p', {}, $L('{0}, {1}', `${name}.${r.ext}`, mb(r.blob.size))), [{ label: $L('Abandonner') }, { label: $L('Enregistrer'), primary: true, action: go }]);
  } catch (e) {
    close();
    if ((e as DOMException).name === 'AbortError') return;
    console.error(e);
    toast($L('La vidéo n’a pas pu être créée.'));
  }
}
function printDialog(pdf = false): void {
  editor.stopEdit();
  const mode = h('select', { class: 'ui-input' }, h('option', { value: 'slides' }, $L('Diapositives en pleine page')), h('option', { value: 'notes' }, $L('Pages de notes')),
    h('option', { value: 'handout3' }, $L('Documents : 3 diapositives par page (avec lignes)')), h('option', { value: 'handout6' }, $L('Documents : 6 diapositives par page'))) as HTMLSelectElement;
  const hidden = h('input', { type: 'checkbox' }) as HTMLInputElement;
  openDialog(pdf ? $L('Exporter en PDF') : $L('Imprimer'), h('div', { class: 'fc-grid' },
    h('label', { class: 'ui-field' }, $L('Imprimer : '), mode), h('label', { class: 'ui-check' }, hidden, $L('Inclure les diapositives masquées')),
    h('p', { class: 'muted' }, $L('Pour un PDF, choisissez « Enregistrer au format PDF » (ou « Microsoft Print to PDF ») comme imprimante.'))), [
    { label: $L('Annuler') },
    { label: pdf ? $L('Créer le PDF') : $L('Imprimer'), primary: true, action: () => runPrint(mode.value as PrintMode, hidden.checked) },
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
  void saveFile($L('{0} - plan.txt', cur.name), new Blob([text], { type: 'text/plain;charset=utf-8' }), { description: $L('Texte'), mime: 'text/plain', extensions: ['.txt'] });
}

// ---------- Raccourcis clavier ----------
document.addEventListener('keydown', (e) => {
  if (showing || document.querySelector('.ui-overlay, .backstage')) return;
  const mod = e.ctrlKey || e.metaKey;
  const k = e.key.toLowerCase();
  const run = (fn: () => void) => { e.preventDefault(); fn(); };
  const inField = isField(document.activeElement) && !editor.tiptap;
  if (e.key === 'F7') return run(spelling);
  if (e.key === 'F5') return run(() => (e.altKey ? startShow(cur.deck.cur, true) : startShow(e.shiftKey ? cur.deck.cur : 0)));
  if (e.key === 'F12') return run(() => void save(true));
  if (e.altKey && k === 'q') return run(() => cmdSearch.focus());
  // Ctrl+Alt+G : grouper ; avec Maj : dissocier (Ctrl+G est déjà « Gras » dans la version française).
  if (mod && e.altKey && e.code === 'KeyG') return run(e.shiftKey ? objects.ungroupSel : objects.groupSel);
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
      case 'k': return run(objects.linkDialog);
      case 'a': if (!editor.tiptap) return run(selectAll); return;
      case 'b': case 'g': if (e.shiftKey) return run(objects.groupSel); return run(() => fmt($L('Gras'), (c) => c.toggleBold()));
      case 'i': return run(() => fmt($L('Italique'), (c) => c.toggleItalic()));
      case 'u': return run(() => fmt($L('Souligné'), (c) => c.toggleUnderline()));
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
async function writeDraft(): Promise<void> {
  clearTimeout(draftTimer);
  const todo = docs.filter((d) => dirty(d) && !d.master);
  const list = await Promise.all(todo.map((d) => files.sealDraft({ name: d.name, format: d.format, cur: d.deck.cur, pres: d.deck.pres }, d.name, d.password)));
  // Les sons et vidéos d'une présentation protégée ne sont pas gardés en clair : ils manqueront au brouillon.
  void saveDraftAv(todo.filter((d) => !d.password).map((d) => d.deck.pres)).catch((e) => console.error(e));
  return list.length ? store.set('diapo.drafts', list) : store.remove('diapo.drafts');
}
window.addEventListener('beforeunload', (e) => { if (!leaving && docs.some(dirty)) e.preventDefault(); });

// ---------- Backstage ----------
const files = createFileKit({
  app: 'diapo', icon: I.Presentation,
  browseHint: isIOS() ? $L('App Fichiers : iPad, iCloud Drive, clé USB, dossiers synchronisés') : 'PowerPoint (.pptx, .ppsx), OpenDocument (.odp)',
  emptyHint: $L('Les présentations que vous ouvrez ou enregistrez apparaîtront ici.'),
  browse: () => void open(),
  open: openData,
  current: () => ({ name: cur.name, rid: cur.rid, password: cur.password, dirty: dirty(cur) }),
  setPassword: (p) => { cur.password = p; cur.saved = -1; scheduleDraft(); updateUI(); },
  snapshot: async () => ({ format: cur.format, blob: cur.format === 'odp' ? await writeOdp(cur.deck.pres) : await writePptx(cur.deck.pres) }),
});
// ---------- Orthographe (F7) ----------
if (localStorage.getItem('diapo.spell')) editor.spell.engine.lang = localStorage.getItem('diapo.spell') as Lang;
editor.spell.enabled = localStorage.getItem('diapo.spell.off') !== '1';
/** Textes, tableaux et notes de toute la présentation, à partir de la diapositive affichée. */
function spelling(): void {
  editor.stopEdit();
  const deck = cur.deck, first = deck.cur, n = deck.pres.slides.length;
  const units = (): SpellUnit[] => Array.from({ length: n }, (_, k) => (first + k) % n).flatMap((i) => {
    const slide = deck.pres.slides[i], where = $L('Diapositive {0}', i + 1), go = () => { if (deck.cur !== i) deck.go(i); };
    const out: SpellUnit[] = [];
    for (const e of slide.elements) {
      const show = () => { go(); deck.sel = [e.id]; editor.drawSelection(); updateUI(); };
      if (e.type === 'text' || e.type === 'shape') for (const t of htmlTexts(e.html ?? '')) out.push({ text: t.text, where, show, replace: (a, b, by) => { show(); deck.update(e.id, { html: t.replace(a, b, by) }, $L('Orthographe')); } });
      if (e.type === 'table') e.rows.forEach((row, r) => row.forEach((text, c) => { if (text.trim()) out.push({ text, where: `${where} · ${$L('Tableau')}`, show, replace: (a, b, by) => { show(); const rows = e.rows.map((x) => [...x]); rows[r][c] = text.slice(0, a) + by + text.slice(b); deck.update(e.id, { rows }, $L('Orthographe')); } }); }));
    }
    if (slide.notes.trim()) out.push({ text: slide.notes, where: `${where} · ${$L('Notes')}`, show: go, replace: (a, b, by) => { go(); deck.begin('Notes'); slide.notes = slide.notes.slice(0, a) + by + slide.notes.slice(b); deck.version++; deck.flush(); notes.value = slide.notes; scheduleDraft(); docTabs.render(); } });
    return out;
  });
  void spellDialog(editor.spell.engine, units, (l) => localStorage.setItem('diapo.spell', l));
}

function backstage(): void {
  editor.stopEdit();
  const formatBtn = (label: string, desc: string, ic: IconNode, fn: () => void) =>
    h('button', { onclick: () => { close(); fn(); } }, icon(ic, 22), h('div', {}, label, h('small', {}, desc)));
  const items: BackstageItem[] = [
    { label: $L('Nouveau'), icon: I.FilePlus, panel: () => h('div', { class: 'bs-list' }, ...TEMPLATES.map((t, i) =>
      formatBtn(t.name, t.desc, I.Presentation, () => newDoc(t.make(), i === 0 ? $L('Présentation{0}', counter++) : t.name)))) },
    files.items.open,
    { label: $L('Enregistrer'), icon: I.Save, action: () => void save() },
    { label: $L('Enregistrer sous'), icon: I.SaveAll, panel: () => h('div', { class: 'bs-list' },
      formatBtn($L('Présentation PowerPoint (.pptx)'), $L('Recommandé : PowerPoint, LibreOffice, Keynote, Google Slides…'), I.FileDown, () => void save(true, 'pptx')),
      formatBtn($L('Présentation OpenDocument (.odp)'), $L('Format libre : LibreOffice Impress, Collabora, OnlyOffice…'), I.FileDown, () => void save(true, 'odp'))) },
    { label: $L('Exporter'), icon: I.FileOutput, panel: () => h('div', { class: 'bs-list' },
      formatBtn('PDF', $L('Choisissez « Enregistrer au format PDF » comme imprimante'), I.FileType, () => printDialog(true)),
      formatBtn($L('Vidéo'), $L('Le diaporama avec ses transitions, ses animations et ses sons'), I.Clapperboard, videoDialog),
      formatBtn($L('Images PNG (toutes les diapositives)'), $L('Une image par diapositive, dans une archive .zip'), I.Images, () => void exportImages('png', true)),
      formatBtn($L('Image PNG (diapositive actuelle)'), $L('Pour un réseau social, un courriel, un document'), I.Image, () => void exportImages('png', false)),
      formatBtn($L('Images JPEG (toutes les diapositives)'), $L('Plus légères, pour les photos'), I.Images, () => void exportImages('jpeg', true)),
      formatBtn($L('Plan en texte (.txt)'), $L('Le texte de chaque diapositive, sans mise en forme'), I.FileText, outlineText)) },
    files.items.protect,
    files.items.versions,
    { label: $L('Imprimer'), icon: I.Printer, action: () => printDialog() },
    { label: $L('Fermer'), icon: I.X, action: () => void closeDoc() },
    { label: $L('Quitter Diapo'), icon: I.Power, action: quit },
    { label: 'Options', icon: I.Settings, panel: () => h('div', { class: 'bs-list' },
      ...([['auto', $L('Automatique (comme le système)')], ['light', $L('Clair')], ['dark', $L('Sombre')]] as const).map(([v, l]) =>
        h('button', { class: getTheme() === v ? 'active' : '', 'aria-pressed': String(getTheme() === v), onclick: () => { applyTheme(v); close(); } }, icon(I.SunMoon, 22), h('div', {}, $L('Thème : {0}', l)))),
      ...langButtons(keepWork)) },
    { label: $L('Aide'), icon: I.Keyboard, panel: () => h('div', { class: 'bs-list' },
      formatBtn($L('Raccourcis clavier'), $L('Les mêmes que PowerPoint ; ⌘ à la place de Ctrl sur iPad'), I.Keyboard, shortcutsDialog),
      formatBtn($L('Rechercher une commande'), $L('Tapez ce que vous voulez faire dans le champ Rechercher (Alt+Q)'), I.Search, () => cmdSearch.focus())) },
    { label: $L('À propos'), icon: I.Info, panel: () => h('div', { class: 'bs-note' },
      h('p', {}, $L('Diapo 0.4 — fait partie de la suite libre Texte, Tableur et Diapo.')),
      h('p', {}, $L('Logiciel libre sous licence MPL-2.0. Fonctionne entièrement hors ligne : aucune donnée ne quitte votre appareil, aucune télémétrie, aucun compte.')),
      h('p', {}, $L('Ouvre et enregistre les présentations PowerPoint (.pptx) et OpenDocument (.odp). Exporte en PDF, en images et en vidéo.')),
      h('p', {}, $L('Composants libres : TipTap, JSZip, html-to-image, Lucide, Hunspell, dictionnaires Grammalecte, polices Carlito, Caladea, Arimo, Tinos et Cousine.'))) },
  ];
  const close = openBackstage('Diapo', items);
}
function shortcutsDialog(): void {
  const rows: [string, string][] = [
    ['F5', $L('Diaporama à partir du début')], [$L('Maj+F5'), $L('Diaporama à partir de la diapositive actuelle')], ['Alt+F5', $L('Mode présentateur')],
    ['Ctrl+M', $L('Nouvelle diapositive')], ['Ctrl+D', $L('Dupliquer')], ['Ctrl+K', $L('Insérer un lien')],
    ['Ctrl+Alt+G', $L('Grouper')], [$L('Ctrl+Maj+Alt+G'), $L('Dissocier')], [$L('Suppr'), $L('Supprimer l’objet ou la diapositive')],
    [$L('Entrée, F2'), $L('Modifier le texte de l’objet')], [$L('Échap'), $L('Quitter la saisie, désélectionner')], ['Tab', $L('Objet suivant')],
    [$L('Flèches'), $L('Déplacer l’objet (Maj : pas fin)')], [$L('Ctrl+G, I, U'), $L('Gras, italique, souligné')], ['Ctrl+L, E, R, J', $L('Aligner à gauche, centrer, à droite, justifier')],
    [$L('Ctrl+Maj+> / <'), $L('Agrandir, réduire le texte')], ['Ctrl+F, Ctrl+H', $L('Rechercher, remplacer')], ['Ctrl+Z, Ctrl+Y', $L('Annuler, rétablir')],
    [$L('Pendant le diaporama'), $L('Espace ou → : suivant ; ← : précédent ; B : écran noir ; W : écran blanc ; numéro + Entrée : aller à ; Ctrl+P : stylet ; Ctrl+L : laser ; E : effacer l’encre ; Échap : terminer')],
  ];
  openDialog($L('Raccourcis clavier'), h('table', { class: 'kbd-table' }, ...rows.map(([k, v]) => h('tr', {}, h('th', {}, k), h('td', {}, v)))));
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
  synonyms: lang === 'fr' ? {
    'nouvelle diapositive': ['page', 'ajouter', 'slide'], 'à partir du début': ['présenter', 'lancer', 'projeter', 'plein écran'],
    images: ['photo', 'illustration'], vidéo: ['film', 'mp4'], audio: ['son', 'musique', 'mp3'], formes: ['rectangle', 'cercle', 'flèche', 'dessin'], 'zone de texte': ['texte', 'écrire'],
    transitions: ['passage', 'effet'], animation: ['apparition', 'effet'], thèmes: ['modèle', 'couleurs', 'style'],
    'format de l’arrière-plan': ['fond', 'couleur de fond'], 'mode présentateur': ['notes', 'chronomètre'],
  } : {
    'new slide': ['page', 'add'], 'from beginning': ['present', 'start', 'project', 'full screen'],
    picture: ['photo', 'image', 'illustration'], video: ['movie', 'mp4'], audio: ['sound', 'music', 'mp3'], shapes: ['rectangle', 'circle', 'arrow', 'drawing'], 'text box': ['text', 'write'],
    transitions: ['effect'], animation: ['appear', 'effect'], themes: ['template', 'colors', 'colours', 'style'],
    background: ['fill', 'colour'], presenter: ['notes', 'timer'],
  },
});
shell.searchSlot.append(cmdSearch.el);

// ---------- Plateformes ----------
setGestureFallback((name, run) => new Promise((resolve) => {
  let done = false;
  openDialog($L('Présentation prête'), h('p', {}, $L('« {0} » est prête. Touchez le bouton, puis choisissez « Enregistrer dans Fichiers ».', name)), [
    { label: $L('Annuler') },
    { label: $L('Enregistrer dans Fichiers'), primary: true, action: () => { done = true; run().then(() => resolve(true), () => resolve(false)); } },
  ], () => { if (!done) resolve(false); });
}));
persistStorage();
offerInstall('Diapo');
/** Avant un rechargement : le travail en cours est gardé et retrouvé ensuite. */
async function keepWork(): Promise<void> { await writeDraft(); leaving = true; }
offerUpdates('Diapo', keepWork);
(window as unknown as { launchQueue?: { setConsumer(fn: (p: { files: FileSystemFileHandle[] }) => void): void } }).launchQueue?.setConsumer(async (p) => {
  for (const fh of p.files) { const file = await fh.getFile(); await openData(file.name, await file.arrayBuffer(), fh); }
});
// Android : présentation reçue par « Ouvrir avec » ou « Partager ».
async function receiveAndroidFile(): Promise<void> {
  const raw = android?.takeFile?.();
  if (!raw) return;
  const f = JSON.parse(raw) as { name?: string; mime?: string; data?: string; error?: string };
  if (f.error || !f.data) {
    openDialog($L('Impossible d’ouvrir le fichier'), h('p', {}, $L('La présentation reçue n’a pas pu être lue. Enregistrez-la d’abord dans Fichiers, puis ouvrez-la depuis Fichier › Ouvrir.')));
    return;
  }
  let name = f.name || $L('Présentation');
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
  const drafts = await files.openDrafts<Draft>((await store.get<Draft[]>('diapo.drafts')) ?? []);
  if (drafts.length) {
    await loadDraftAv(drafts.map((d) => d.pres)).catch((e) => console.error(e));
    const first = cur;
    for (const d of drafts) {
      const deck = new Deck(d.pres);
      deck.cur = Math.min(d.cur, d.pres.slides.length - 1);
      const rec = makeDoc(deck, d.name, d.format);
      rec.saved = -1;
      rec.password = d.password;
      show(rec);
    }
    first.off();
    docs.splice(docs.indexOf(first), 1);
    docTabs.render();
    toast(drafts.length > 1 ? $L('{0} présentations non enregistrées ont été récupérées.', drafts.length) : $L('Votre dernière présentation non enregistrée a été récupérée.'), 4000);
  } else activate(cur);
  await receiveAndroidFile();
  await receiveSystemFiles((f) => openData(f.name, f.data, f.handle), (name) => toast($L('« {0} » n’a pas pu être lu.', name)));
})();

// Pour les tests automatisés et le débogage.
Object.assign(window as object, { __diapo: { useChartFile, editor, panel, docs, get cur() { return cur; }, cloneSlide } });
