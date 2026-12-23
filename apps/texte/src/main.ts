// Texte — traitement de texte libre et hors ligne.
// SPDX-License-Identifier: MPL-2.0
import '@suite/ui';
import './fonts';
import './document.css';
import { accessibilityDialog, Shell, Ribbon, h, icon, openBackstage, openDialog, askText, toast, applyTheme as applyUiTheme, getTheme, APP_COLORS,
  createCommandSearch, offerInstall, offerUpdates, quitApp, type RibbonTab, type BackstageItem, type IconNode,
} from '@suite/ui';
import { receiveSystemFiles, openFile, saveFile, store, toDataUrl, canSaveInPlace, setGestureFallback, persistStorage, isIOS, type FileType } from '@suite/platform';
import { listLibrary, putLibrary, readLibrary, removeLibrary, formatDate, formatSize } from './library';
import * as I from 'lucide';
import { generateHTML, getText, type JSONContent } from '@tiptap/core';
import { EditorState, NodeSelection } from '@tiptap/pm/state';
import { DocTabs } from '@suite/ui';
import { createEditor, formatPainter, headings } from './editor';
import {
  applyTheme, defaultPage, DOC_THEMES, FONT_STACKS, MARGIN_PRESETS, normalizePage, PAPER, uniformMargins, MM_PX,
  type PageSettings, type PaperKey, type ThemeKey,
} from './page';
import { Paginator, type ViewMode } from './pagination';
import { drawState, SHAPES, setFootnoteHandler, type ShapeAttrs } from './objects';
import { toDocx } from './docx-export';
import { readDocx } from './docx-import';
import { checkDocument } from './a11y-check';
import { comments, finalDoc, hasReview } from './review';
import { ReviewPane } from './review-pane';
import { MailMerge, type MergeSource } from './merge-ui';
import { readOdt, toOdt } from './odt';
import { readRtf, toRtf } from './rtf';
import { pagesToImages } from './export-image';
import { baseName, htmlDocument, importToHtml } from './files';
import { findReplaceDialog, footnoteDialog, headerFooterDialog, signatureDialog, statsDialog } from './dialogs';
import { SpellChecker, type Lang } from './spell';
import { TEMPLATES } from './templates';
import { CASE_MODES, changeCase } from './textcase';
import { createMiniBar } from './minibar';
import { createPictureTools } from './picture-ui';
import { flattenDocImages } from './picture-io';
import { NavPane, SearchHighlight } from './navpane';
import { installShortcuts, shortcutsDialog } from './keyboard';
import { TabLayout, relayoutTabs } from './tabs';
import { Rulers } from './ruler';
import { paragraphDialog, tabsDialog, paperSizeDialog } from './paragraph-dialogs';

// ---------- Formats ----------
type SaveFormat = 'docx' | 'odt' | 'rtf' | 'html' | 'txt';
const TYPES: Record<SaveFormat, FileType> = {
  docx: { description: 'Document Word (.docx)', mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', extensions: ['.docx'] },
  odt: { description: 'Texte OpenDocument (.odt)', mime: 'application/vnd.oasis.opendocument.text', extensions: ['.odt'] },
  rtf: { description: 'Texte enrichi (.rtf)', mime: 'application/rtf', extensions: ['.rtf'] },
  html: { description: 'Page web (.html)', mime: 'text/html', extensions: ['.html', '.htm'] },
  txt: { description: 'Texte brut (.txt)', mime: 'text/plain', extensions: ['.txt'] },
};
const OPENABLE: FileType[] = [{ description: 'Documents', mime: 'application/octet-stream', extensions: ['.docx', '.odt', '.rtf', '.txt', '.html', '.htm'] }];

// ---------- État du document ----------
const phone = () => innerWidth <= 720;
const state = {
  name: 'Document1',
  handle: undefined as unknown,
  /** Copie conservée dans l'application (« Sur cet appareil »), quand l'enregistrement direct n'existe pas. */
  libId: undefined as string | undefined,
  format: 'docx' as SaveFormat,
  dirty: false,
  page: defaultPage(),
  zoom: 1,
  mode: (phone() ? 'mobile' : 'page') as ViewMode,
  lang: 'fr' as Lang,
  pages: 1,
  /** Suivi des modifications activé (enregistré dans le document, comme dans Word). */
  track: false,
  /** Liste du publipostage liée à ce document. */
  merge: undefined as MergeSource | undefined,
};

const shell = new Shell({
  appName: 'Texte', badge: 'T', accent: APP_COLORS.texte,
  quickActions: { save: () => save(), undo: () => editor.commands.undo(), redo: () => editor.commands.redo() },
  onRename: (n) => { state.name = n; shell.setTitle(n); paginator.schedule(0); docTabs.render(); scheduleDraft(); },
});

const pageEl = h('div', { class: 'page' });
const scroller = h('div', { class: 'page-scroller' }, pageEl);
shell.workspace.append(scroller);
const spell = new SpellChecker();
const authorName = () => localStorage.getItem('suite.author')?.trim() ?? '';
const editor = createEditor(pageEl, { tracking: () => state.track, author: () => authorName() || 'Auteur' }, [spell.extension, SearchHighlight, TabLayout.configure({ onLayout: () => paginator.schedule() })]);
const run = () => editor.chain().focus();
const paginator = new Paginator(editor, pageEl, {
  settings: () => state.page,
  title: () => state.name,
  mode: () => state.mode,
  zoom: () => state.zoom,
  onLayout: (pages) => {
    // Côte à côte : quand le document passe d'une à deux pages par rangée (ou l'inverse), on recadre,
    // pour que la rangée tienne en largeur et que l'on fasse défiler les pages de haut en bas seulement.
    const perRow = (n: number) => Math.min(2, n);
    const refit = state.mode === 'side' && perRow(pages) !== perRow(state.pages);
    state.pages = pages;
    if (refit) fit();
    updateStatus();
    rulers?.schedule();
  },
  editHeaderFooter: (which) => editHF(which),
  editFootnote: (pos) => editFootnote(pos),
});
setFootnoteHandler((pos) => editFootnote(pos));
spell.attach(editor);
const miniBar = createMiniBar(editor, shell.workspace);
const openParagraph = () => paragraphDialog(editor, () => tabsDialog(editor));
const openTabs = () => tabsDialog(editor);
// Règles (Affichage › Règle) : marges, retraits et taquets, comme dans Word.
// eslint-disable-next-line prefer-const
var rulers: Rulers | undefined = new Rulers({
  editor, workspace: shell.workspace, pageEl, root: shell.root,
  settings: () => state.page,
  geometry: () => paginator.geometry,
  active: () => state.mode !== 'mobile' && !phone(),
  setMargins: (m) => setPage({ margins: m }),
  openParagraph, openTabs,
});
// Volet Navigation (Ctrl+F), à gauche de la page comme dans Word.
const nav = new NavPane(editor, (open) => {
  shell.root.classList.toggle('nav-open', open);
  ribbon.update();
  requestAnimationFrame(() => fitIfNeeded());
});
shell.root.append(nav.el);
// ---------- Révision : commentaires et suivi des modifications ----------
/** Nom affiché sur les commentaires et les modifications ; demandé la première fois, gardé sur l'appareil. */
async function askAuthor(force = false): Promise<string | null> {
  if (authorName() && !force) return authorName();
  const name = (await askText('Votre nom', 'Il apparaîtra sur vos commentaires et vos modifications, et sera enregistré dans le document.', authorName()))?.trim();
  if (!name) return null;
  localStorage.setItem('suite.author', name);
  return name;
}
const review = new ReviewPane(editor, askAuthor, (open) => {
  shell.root.classList.toggle('review-open', open);
  ribbon.update();
  requestAnimationFrame(() => fitIfNeeded());
});
shell.root.append(review.el);
async function toggleTrack(): Promise<void> {
  if (!state.track && !(await askAuthor())) return;
  state.track = !state.track;
  // La prochaine frappe porte (ou ne porte plus) la marque d'ajout.
  editor.view.dispatch(editor.state.tr.setStoredMarks(null));
  markDirty();
  updateStatus();
  ribbon.update();
  toast(state.track ? 'Suivi des modifications activé.' : 'Suivi des modifications désactivé.');
}
type Markup = 'all' | 'final' | 'original';
let markup: Markup = 'all';
function setMarkup(m: Markup): void {
  markup = m;
  pageEl.classList.toggle('tc-final', m === 'final');
  pageEl.classList.toggle('tc-original', m === 'original');
  paginator.invalidate();
  paginator.run();
  ribbon.update();
}
// ---------- Publipostage ----------
const merge = new MailMerge({
  editor, get: () => state.merge, set: (s) => { state.merge = s; }, name: () => state.name,
  json: () => finalDoc(editor.state).toJSON() as JSONContent,
  openResult: (name, json) => { const page = state.page; targetTab(); load(name, json, page); markDirty(); },
  print: () => print(),
  toDocx: (json, name) => toDocx(json, state.page, headings(editor), name, false),
  relayout: () => { relayoutTabs(editor.view); paginator.invalidate(); paginator.run(); },
  update: () => ribbon.update(),
});
shell.regions({ document: () => editor.view.dom, focusDocument: () => editor.commands.focus(), panes: () => [nav.el, review.el] });

// ---------- Aides ----------
const FONTS = Object.keys(FONT_STACKS);
const SIZES = ['8', '9', '10', '10.5', '11', '12', '14', '16', '18', '20', '22', '24', '26', '28', '36', '48', '72'];
const ts = () => editor.getAttributes('textStyle');
const currentFont = () => {
  const f = ts().fontFamily as string | undefined;
  if (!f) return DOC_THEMES[state.page.theme].body;
  return FONTS.find((k) => FONT_STACKS[k] === f) ?? f.split(',')[0].replace(/"/g, '');
};
const currentSize = () => {
  const s = ts().fontSize as string | undefined;
  if (s) return String(parseFloat(s));
  const lvl = editor.getAttributes('heading').level as number | undefined;
  return lvl ? ({ 1: '16', 2: '13', 3: '12' } as Record<number, string>)[lvl] : '11';
};
const stepSize = (dir: 1 | -1) => {
  const cur = parseFloat(currentSize());
  const nums = SIZES.map(Number);
  const next = dir > 0 ? nums.find((n) => n > cur) ?? cur + 2 : [...nums].reverse().find((n) => n < cur) ?? Math.max(1, cur - 1);
  run().setFontSize(`${next}pt`).run();
};
const stepPoint = (dir: 1 | -1) => run().setFontSize(`${Math.max(1, parseFloat(currentSize()) + dir)}pt`).run();
const focusFontBox = () => {
  ribbon.select('home');
  const s = document.querySelector<HTMLSelectElement>('select[aria-label="Police"]');
  (s?.closest('.ribbon-group.collapsed')?.querySelector('.rb-collapsed') as HTMLElement | null)?.click();
  setTimeout(() => s?.focus(), 30);
};
const toggleRibbon = () => { shell.root.classList.toggle('ribbon-min'); ribbon.update(); };
const caseMenu = CASE_MODES.map((m) => ({ label: m.label, action: () => changeCase(editor, m.mode) }));
const spelling = () => {
  if (!spell.enabled) { spell.setEnabled(true); ribbon.update(); }
  if (!spell.nextError()) toast('Aucune faute d’orthographe détectée.');
};
const currentStyle = () =>
  editor.isActive('heading', { level: 1 }) ? 'h1' : editor.isActive('heading', { level: 2 }) ? 'h2'
    : editor.isActive('heading', { level: 3 }) ? 'h3' : editor.isActive('blockquote') ? 'quote' : 'normal';
const setStyle = (v: string) => {
  const c = run();
  if (editor.isActive('blockquote') && v !== 'quote') c.lift('blockquote');
  if (v === 'normal') c.setParagraph().run();
  else if (v === 'quote') c.setParagraph().setBlockquote().run();
  else c.setHeading({ level: Number(v[1]) as 1 | 2 | 3 }).run();
};
function setPage(patch: Partial<PageSettings>): void {
  state.page = { ...state.page, ...patch };
  applyTheme(pageEl, state.page);
  markDirty();
  paginator.run();
  ribbon.update();
  // Nouvelle largeur de texte : les tabulations et les règles se recalent.
  requestAnimationFrame(() => { relayoutTabs(editor.view); rulers?.schedule(); });
}
const inTable = () => editor.isActive('table');
const selectedShape = (): { pos: number; attrs: ShapeAttrs } | null => {
  const sel = editor.state.selection;
  return sel instanceof NodeSelection && sel.node.type.name === 'shape' ? { pos: sel.from, attrs: sel.node.attrs as ShapeAttrs } : null;
};
const updateShape = (patch: Partial<ShapeAttrs>) => {
  const s = selectedShape();
  if (!s) { toast('Sélectionnez d’abord une forme.'); return; }
  editor.view.dispatch(editor.state.tr.setNodeMarkup(s.pos, undefined, { ...s.attrs, ...patch }).setSelection(NodeSelection.create(editor.state.doc, s.pos)));
};
const shapeText = async () => {
  const s = selectedShape();
  if (!s) return;
  const t = await askText('Texte de la forme', 'Texte', s.attrs.text);
  if (t !== null) updateShape({ text: t });
};
const insertImage = async () => {
  const f = await openFile([{ description: 'Images', mime: 'image/*', extensions: ['.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp', '.svg'] }]);
  if (!f) return;
  const ext = f.name.split('.').pop()!.toLowerCase();
  const mime = ext === 'svg' ? 'image/svg+xml' : `image/${ext === 'jpg' ? 'jpeg' : ext}`;
  run().setImage({ src: await toDataUrl(f.data, mime), alt: f.name }).run();
};
const setLink = async () => {
  const url = await askText('Lien', 'Adresse (https://…)', editor.getAttributes('link').href ?? '');
  if (url === null) return;
  if (!url) run().extendMarkRange('link').unsetLink().run();
  else run().extendMarkRange('link').setLink({ href: url }).run();
};
function editHF(which: 'header' | 'footer'): void {
  headerFooterDialog(which, state.page[which], state.page.differentFirst, (hf, first) => setPage({ [which]: hf, differentFirst: first }));
}
function editFootnote(pos: number): void {
  const node = editor.state.doc.nodeAt(pos);
  if (node?.type.name !== 'footnote') return;
  footnoteDialog(node.attrs.text, (text) => {
    if (text === null) editor.chain().focus().deleteRange({ from: pos, to: pos + 1 }).run();
    else editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { text }));
  });
}
const insertFootnote = () => {
  footnoteDialog('', (text) => { if (text) run().insertFootnote(text).run(); });
};
const pageNumbers = (where: 'footer' | 'header', part: 'left' | 'center' | 'right', text = '{PAGE}') =>
  setPage({ [where]: { ...state.page[where], left: '', center: '', right: '', [part]: text } });
function customMargins(): void {
  const m = state.page.margins;
  const fields = (['top', 'bottom', 'left', 'right'] as const).map((k) => h('input', { class: 'ui-input', type: 'number', step: '0.1', min: '0', value: String(Math.round(m[k]) / 10) }));
  openDialog('Marges personnalisées', h('div', { class: 'hf-row margins-row' },
    ...['Haut', 'Bas', 'Gauche', 'Droite'].map((l, i) => h('label', { class: 'ui-field' }, `${l} (cm)`, fields[i]))), [
    { label: 'Annuler' },
    { label: 'OK', primary: true, action: () => {
      const [top, bottom, left, right] = fields.map((f) => Math.max(0, Number(f.value) || 0) * 10);
      setPage({ margins: { top, bottom, left, right } });
    } },
  ]);
}
const drawTool = (tool: typeof drawState.tool, color?: string) => () => {
  drawState.tool = tool;
  if (color) drawState.color = color;
  setDrawing(true);
};
function setDrawing(on: boolean): void {
  drawState.active = on;
  document.body.classList.toggle('drawing', on);
  if (on && !pageEl.querySelector('.ink-box')) {
    run().insertInk().run();
    toast('Zone de dessin insérée : dessinez au doigt, au stylet ou à la souris.');
  }
  ribbon.update();
}
const soonNotice = (what: string) => () => toast(`${what} : disponible dans une prochaine version.`);

// ---------- Ruban ----------
const tabs: RibbonTab[] = [
  { id: 'home', label: 'Accueil', groups: [
    { label: 'Presse-papiers', collapse: 3, controls: [
      { type: 'button', label: 'Coller', icon: I.ClipboardPaste, size: 'large', shortcut: 'Ctrl+V', action: async () => {
        try { run().insertContent(await navigator.clipboard.readText()).run(); }
        catch { toast('Utilisez Ctrl+V (ou un appui long) pour coller.'); }
      } },
      { type: 'button', label: 'Couper', icon: I.Scissors, shortcut: 'Ctrl+X', action: () => { editor.commands.focus(); document.execCommand('cut'); } },
      { type: 'break' },
      { type: 'button', label: 'Copier', icon: I.Copy, shortcut: 'Ctrl+C', action: () => { editor.commands.focus(); document.execCommand('copy'); } },
      { type: 'button', label: 'Reproduire la mise en forme', icon: I.Paintbrush, isActive: () => formatPainter.armed,
        action: () => { formatPainter.copy(editor); toast('Sélectionnez le texte auquel appliquer la mise en forme.'); ribbon.update(); } },
    ] },
    { label: 'Police', icon: I.Type, collapse: 6, controls: [
      { type: 'select', label: 'Police', width: 150, options: FONTS.map((f) => ({ value: f, label: f })),
        getValue: currentFont, onChange: (v) => run().setFontFamily(FONT_STACKS[v] ?? v).run() },
      { type: 'select', label: 'Taille de police', width: 62, options: SIZES.map((s) => ({ value: s, label: s })),
        getValue: currentSize, onChange: (v) => run().setFontSize(`${v}pt`).run() },
      { type: 'button', label: 'Augmenter la taille', icon: I.AArrowUp, shortcut: 'Ctrl+Maj+>', action: () => stepSize(1) },
      { type: 'button', label: 'Réduire la taille', icon: I.AArrowDown, shortcut: 'Ctrl+<', action: () => stepSize(-1) },
      { type: 'menu', label: 'Modifier la casse', icon: I.CaseSensitive, size: 'small', items: caseMenu },
      { type: 'break' },
      { type: 'button', label: 'Gras', icon: I.Bold, shortcut: 'Ctrl+G', action: () => run().toggleBold().run(), isActive: () => editor.isActive('bold') },
      { type: 'button', label: 'Italique', icon: I.Italic, shortcut: 'Ctrl+I', action: () => run().toggleItalic().run(), isActive: () => editor.isActive('italic') },
      { type: 'button', label: 'Souligné', icon: I.Underline, shortcut: 'Ctrl+U', action: () => run().toggleUnderline().run(), isActive: () => editor.isActive('underline') },
      { type: 'button', label: 'Barré', icon: I.Strikethrough, action: () => run().toggleStrike().run(), isActive: () => editor.isActive('strike') },
      { type: 'button', label: 'Indice', icon: I.Subscript, shortcut: 'Ctrl+=', action: () => run().toggleSubscript().run(), isActive: () => editor.isActive('subscript') },
      { type: 'button', label: 'Exposant', icon: I.Superscript, shortcut: 'Ctrl+Maj+=', action: () => run().toggleSuperscript().run(), isActive: () => editor.isActive('superscript') },
      { type: 'color', label: 'Couleur de police', icon: I.Baseline, getValue: () => ts().color ?? '#c00000', onChange: (c) => run().setColor(c).run() },
      { type: 'color', label: 'Couleur de surlignage', icon: I.Highlighter, getValue: () => editor.getAttributes('highlight').color ?? '#ffff00',
        onChange: (c) => run().setHighlight({ color: c }).run() },
      { type: 'button', label: 'Effacer la mise en forme', icon: I.RemoveFormatting, shortcut: 'Ctrl+Espace', action: () => run().unsetAllMarks().run() },
    ] },
    { label: 'Paragraphe', icon: I.Pilcrow, collapse: 5, controls: [
      { type: 'button', label: 'Puces', icon: I.List, shortcut: 'Ctrl+Maj+L', action: () => run().toggleBulletList().run(), isActive: () => editor.isActive('bulletList') },
      { type: 'button', label: 'Numérotation', icon: I.ListOrdered, action: () => run().toggleOrderedList().run(), isActive: () => editor.isActive('orderedList') },
      { type: 'button', label: 'Diminuer le retrait', icon: I.IndentDecrease, shortcut: 'Ctrl+Maj+M', action: () => run().changeIndent(-1).run() },
      { type: 'button', label: 'Augmenter le retrait', icon: I.IndentIncrease, shortcut: 'Ctrl+M', action: () => run().changeIndent(1).run() },
      { type: 'break' },
      { type: 'button', label: 'Aligner à gauche', icon: I.AlignLeft, shortcut: 'Ctrl+Maj+G', action: () => run().setTextAlign('left').run(), isActive: () => editor.isActive({ textAlign: 'left' }) },
      { type: 'button', label: 'Centrer', icon: I.AlignCenter, shortcut: 'Ctrl+E', action: () => run().setTextAlign('center').run(), isActive: () => editor.isActive({ textAlign: 'center' }) },
      { type: 'button', label: 'Aligner à droite', icon: I.AlignRight, shortcut: 'Ctrl+Maj+D', action: () => run().setTextAlign('right').run(), isActive: () => editor.isActive({ textAlign: 'right' }) },
      { type: 'button', label: 'Justifier', icon: I.AlignJustify, shortcut: 'Ctrl+J', action: () => run().setTextAlign('justify').run(), isActive: () => editor.isActive({ textAlign: 'justify' }) },
      { type: 'menu', label: 'Interligne', icon: I.ArrowDownUp, items: ['1.0', '1.15', '1.5', '2.0', '2.5', '3.0'].map((v) => ({
        label: v.replace('.', ','), action: () => run().setLineSpacing(v).run(),
        isActive: () => (editor.getAttributes('paragraph').lineSpacing ?? editor.getAttributes('heading').lineSpacing ?? '1.15') === v })) },
      { type: 'button', label: 'Paragraphe… (retraits et espacement)', icon: I.SlidersHorizontal, action: openParagraph },
      { type: 'button', label: 'Tabulations…', icon: I.ArrowRightToLine, action: openTabs },
    ] },
    { label: 'Styles', icon: I.Heading, collapse: 1, controls: [
      { type: 'gallery', label: 'Styles', getValue: currentStyle, onChange: setStyle, items: [
        { value: 'normal', label: 'Normal', className: 'sg-normal' }, { value: 'h1', label: 'Titre 1', className: 'sg-h1' },
        { value: 'h2', label: 'Titre 2', className: 'sg-h2' }, { value: 'h3', label: 'Titre 3', className: 'sg-h3' },
        { value: 'quote', label: 'Citation', className: 'sg-quote' }] },
    ] },
    { label: 'Modification', icon: I.Search, collapse: 2, controls: [
      { type: 'button', label: 'Rechercher', icon: I.Search, showLabel: true, shortcut: 'Ctrl+F', action: () => nav.open(), isActive: () => nav.isOpen },
      { type: 'break' },
      { type: 'button', label: 'Remplacer', icon: I.Replace, showLabel: true, shortcut: 'Ctrl+H', action: () => findReplaceDialog(editor, true) },
    ] },
  ] },
  { id: 'insert', label: 'Insertion', groups: [
    { label: 'Pages', controls: [
      { type: 'button', label: 'Saut de page', icon: I.SeparatorHorizontal, size: 'large', shortcut: 'Ctrl+Entrée', action: () => run().setPageBreak().run() },
    ] },
    { label: 'Tableaux', controls: [
      { type: 'menu', label: 'Tableau', icon: I.Table, size: 'large', items: [[2, 2], [3, 3], [4, 3], [5, 4], [6, 5]].map(([c, r]) => ({
        label: `${c} colonnes × ${r} lignes`, action: () => run().insertTable({ rows: r, cols: c, withHeaderRow: true }).run() })) },
      { type: 'button', label: 'Ligne au-dessus', icon: I.BetweenHorizontalStart, isEnabled: inTable, action: () => run().addRowBefore().run() },
      { type: 'button', label: 'Ligne en dessous', icon: I.BetweenHorizontalEnd, isEnabled: inTable, action: () => run().addRowAfter().run() },
      { type: 'button', label: 'Colonne à gauche', icon: I.BetweenVerticalStart, isEnabled: inTable, action: () => run().addColumnBefore().run() },
      { type: 'button', label: 'Colonne à droite', icon: I.BetweenVerticalEnd, isEnabled: inTable, action: () => run().addColumnAfter().run() },
      { type: 'break' },
      { type: 'button', label: 'Fusionner ou fractionner les cellules', icon: I.TableCellsMerge, isEnabled: inTable, action: () => run().mergeOrSplit().run() },
      { type: 'button', label: 'Supprimer la ligne', icon: I.Rows3, isEnabled: inTable, action: () => run().deleteRow().run() },
      { type: 'button', label: 'Supprimer la colonne', icon: I.Columns3, isEnabled: inTable, action: () => run().deleteColumn().run() },
      { type: 'button', label: 'Supprimer le tableau', icon: I.Trash2, isEnabled: inTable, action: () => run().deleteTable().run() },
    ] },
    { label: 'Illustrations', controls: [
      { type: 'button', label: 'Images', icon: I.Image, size: 'large', action: insertImage },
      { type: 'menu', label: 'Formes', icon: I.Shapes, size: 'large', items: SHAPES.map((s) => ({ label: s.label, action: () => run().insertShape(s.kind).run() })) },
      { type: 'button', label: 'Signature', icon: I.Signature, size: 'large', action: () => signatureDialog(editor) },
    ] },
    { label: 'Forme sélectionnée', controls: [
      { type: 'color', label: 'Remplissage', icon: I.PaintBucket, isEnabled: () => !!selectedShape(), getValue: () => selectedShape()?.attrs.fill ?? '#4361ee', onChange: (c) => updateShape({ fill: c }) },
      { type: 'color', label: 'Contour', icon: I.Square, isEnabled: () => !!selectedShape(), getValue: () => selectedShape()?.attrs.stroke ?? '#2f45b5', onChange: (c) => updateShape({ stroke: c }) },
      { type: 'color', label: 'Couleur du texte', icon: I.Baseline, isEnabled: () => !!selectedShape(), getValue: () => selectedShape()?.attrs.textColor ?? '#ffffff', onChange: (c) => updateShape({ textColor: c }) },
      { type: 'break' },
      { type: 'button', label: 'Texte dans la forme', icon: I.Type, isEnabled: () => !!selectedShape(), action: shapeText },
      { type: 'menu', label: 'Épaisseur', icon: I.Minus, items: [0, 1, 2, 4, 6].map((w) => ({ label: w ? `${w} pt` : 'Sans contour', action: () => updateShape({ strokeWidth: w }) })) },
    ] },
    { label: 'En-tête et pied de page', controls: [
      { type: 'button', label: 'En-tête', icon: I.PanelTop, size: 'large', action: () => editHF('header') },
      { type: 'button', label: 'Pied de page', icon: I.PanelBottom, size: 'large', action: () => editHF('footer') },
      { type: 'menu', label: 'Numéro de page', icon: I.Hash, size: 'large', items: [
        { label: 'Bas de page, centré', action: () => pageNumbers('footer', 'center') },
        { label: 'Bas de page, à droite', action: () => pageNumbers('footer', 'right') },
        { label: 'Bas de page : « Page 1 sur 3 »', action: () => pageNumbers('footer', 'center', 'Page {PAGE} sur {PAGES}') },
        { label: 'Haut de page, à droite', action: () => pageNumbers('header', 'right') },
        { label: 'Supprimer les numéros', action: () => setPage({ header: { ...state.page.header, left: '', center: '', right: '' }, footer: { left: '', center: '', right: '' } }) },
      ] },
    ] },
    { label: 'Liens', controls: [
      { type: 'button', label: 'Lien', icon: I.Link, size: 'large', shortcut: 'Ctrl+K', action: setLink, isActive: () => editor.isActive('link') },
    ] },
    { label: 'Texte', controls: [
      { type: 'button', label: 'Ligne horizontale', icon: I.Minus, size: 'large', action: () => run().setHorizontalRule().run() },
    ] },
  ] },
  { id: 'draw', label: 'Dessin', groups: [
    { label: 'Outils', controls: [
      { type: 'button', label: 'Dessiner au doigt', icon: I.Hand, size: 'large', isActive: () => drawState.active, action: () => setDrawing(!drawState.active) },
      { type: 'button', label: 'Stylo noir', icon: I.PenLine, isActive: () => drawState.active && drawState.tool === 'pen' && drawState.color === '#1a1a1a', action: drawTool('pen', '#1a1a1a') },
      { type: 'button', label: 'Stylo bleu', icon: I.PenLine, isActive: () => drawState.active && drawState.tool === 'pen' && drawState.color === '#1f4fd1', action: drawTool('pen', '#1f4fd1'), color: '#1f4fd1' },
      { type: 'button', label: 'Stylo rouge', icon: I.PenLine, isActive: () => drawState.active && drawState.tool === 'pen' && drawState.color === '#d12a2a', action: drawTool('pen', '#d12a2a'), color: '#d12a2a' },
      { type: 'button', label: 'Stylo vert', icon: I.PenLine, isActive: () => drawState.active && drawState.tool === 'pen' && drawState.color === '#178a3e', action: drawTool('pen', '#178a3e'), color: '#178a3e' },
      { type: 'break' },
      { type: 'button', label: 'Surligneur', icon: I.Highlighter, isActive: () => drawState.active && drawState.tool === 'highlighter', action: drawTool('highlighter'), color: '#e6b800' },
      { type: 'button', label: 'Gomme', icon: I.Eraser, isActive: () => drawState.active && drawState.tool === 'eraser', action: drawTool('eraser') },
      { type: 'menu', label: 'Épaisseur', icon: I.Brush, items: [1.5, 2.5, 4, 7].map((w) => ({ label: `${w} px`, action: () => { drawState.width = w; }, isActive: () => drawState.width === w })) },
    ] },
    { label: 'Insérer', controls: [
      { type: 'button', label: 'Zone de dessin', icon: I.SquarePen, size: 'large', action: () => { run().insertInk().run(); setDrawing(true); } },
    ] },
  ] },
  { id: 'layout', label: 'Mise en page', groups: [
    { label: 'Mise en page', controls: [
      { type: 'menu', label: 'Marges', icon: I.Frame, size: 'large', items: [
        ...MARGIN_PRESETS.map((p) => ({ label: p.label, action: () => setPage({ margins: uniformMargins(p.mm) }),
          isActive: () => Object.values(state.page.margins).every((v) => v === p.mm) })),
        { label: 'Marges personnalisées…', action: customMargins }] },
      { type: 'menu', label: 'Orientation', icon: I.RectangleVertical, size: 'large', items: [
        { label: 'Portrait', action: () => setPage({ landscape: false }), isActive: () => !state.page.landscape },
        { label: 'Paysage', action: () => setPage({ landscape: true }), isActive: () => state.page.landscape }] },
      { type: 'menu', label: 'Taille', icon: I.FileText, size: 'large', items: [
        ...(Object.keys(PAPER) as PaperKey[]).map((k) => ({
          label: PAPER[k].label, action: () => setPage({ paper: k, width: PAPER[k].w, height: PAPER[k].h }), isActive: () => state.page.paper === k })),
        { label: 'Autres tailles de papier…', isActive: () => state.page.paper === 'custom',
          action: () => paperSizeDialog(state.page.width, state.page.height, (w, hh) => setPage({ paper: 'custom', width: w, height: hh })) }] },
      { type: 'menu', label: 'Colonnes', icon: I.Columns2, size: 'large', items: ([1, 2, 3] as const).map((n) => ({
        label: n === 1 ? 'Une' : n === 2 ? 'Deux' : 'Trois', action: () => setPage({ columns: n }), isActive: () => state.page.columns === n })) },
      { type: 'button', label: 'Saut de page', icon: I.SeparatorHorizontal, size: 'large', action: () => run().setPageBreak().run() },
    ] },
    { label: 'Paragraphe', icon: I.SlidersHorizontal, controls: [
      { type: 'button', label: 'Retraits et espacement', icon: I.IndentIncrease, size: 'large', action: openParagraph },
      { type: 'button', label: 'Tabulations', icon: I.ArrowRightToLine, size: 'large', action: openTabs },
    ] },
    { label: 'Thème du document', controls: [
      { type: 'menu', label: 'Thèmes', icon: I.Palette, size: 'large', items: (Object.keys(DOC_THEMES) as ThemeKey[]).map((k) => ({
        label: DOC_THEMES[k].label, action: () => setPage({ theme: k }), isActive: () => state.page.theme === k })) },
    ] },
  ] },
  { id: 'refs', label: 'Références', groups: [
    { label: 'Table des matières', controls: [
      { type: 'button', label: 'Table des matières', icon: I.ListTree, size: 'large', action: () => {
        if (!headings(editor).length) toast('Astuce : appliquez les styles « Titre 1 », « Titre 2 »… à vos titres.');
        run().insertTableOfContents().run();
      } },
    ] },
    { label: 'Notes de bas de page', controls: [
      { type: 'button', label: 'Insérer une note de bas de page', icon: I.TextQuote, size: 'large', shortcut: 'Ctrl+Alt+F', action: insertFootnote },
    ] },
  ] },
  { id: 'mailings', label: 'Publipostage', groups: [
    { label: 'Destinataires', controls: [
      { type: 'button', label: 'Choisir la liste', icon: I.FileSpreadsheet, size: 'large', action: () => void merge.choose() },
      { type: 'button', label: 'Destinataires', icon: I.Users, size: 'large', isEnabled: () => !!merge.source, action: () => merge.recipients() },
    ] },
    { label: 'Champs', controls: [
      { type: 'menu', label: 'Insérer un champ', icon: I.TextCursorInput, size: 'large', get items() { return merge.fieldMenu(); } },
      { type: 'button', label: 'Faire correspondre', icon: I.ArrowLeftRight, size: 'large', isEnabled: () => !!merge.source, action: () => merge.match() },
    ] },
    { label: 'Aperçu', controls: [
      { type: 'button', label: 'Aperçu des résultats', icon: I.Eye, size: 'large', isEnabled: () => !!merge.source, isActive: () => merge.previewing, action: () => merge.togglePreview() },
      { type: 'button', label: 'Destinataire précédent', icon: I.ChevronLeft, isEnabled: () => !!merge.source, action: () => merge.step(-1) },
      { type: 'button', label: 'Destinataire suivant', icon: I.ChevronRight, isEnabled: () => !!merge.source, action: () => merge.step(1) },
    ] },
    { label: 'Terminer', controls: [
      { type: 'button', label: 'Terminer et fusionner', icon: I.Mails, size: 'large', isEnabled: () => !!merge.source, action: () => merge.finish() },
    ] },
  ] },
  { id: 'review', label: 'Révision', groups: [
    { label: 'Commentaires', controls: [
      { type: 'button', label: 'Nouveau commentaire', icon: I.MessageSquarePlus, size: 'large', shortcut: 'Ctrl+Alt+M', action: () => void review.newComment() },
      { type: 'menu', label: 'Supprimer', icon: I.MessageSquareX, items: [
        { label: 'Supprimer ce commentaire', action: () => review.deleteComment() }, { label: 'Supprimer tous les commentaires', action: () => review.deleteAllComments() }] },
      { type: 'button', label: 'Commentaire précédent', icon: I.ChevronLeft, action: () => review.stepComment(-1) },
      { type: 'button', label: 'Commentaire suivant', icon: I.ChevronRight, action: () => review.stepComment(1) },
      { type: 'button', label: 'Afficher les commentaires', icon: I.MessagesSquare, size: 'large', isActive: () => review.isOpen, action: () => review.toggle('comments') },
    ] },
    { label: 'Suivi', controls: [
      { type: 'button', label: 'Suivi des modifications', icon: I.FilePen, size: 'large', shortcut: 'Ctrl+Maj+E', isActive: () => state.track, action: () => void toggleTrack() },
      { type: 'select', label: 'Affichage des marques', width: 170, options: [{ value: 'all', label: 'Toutes les marques' }, { value: 'final', label: 'Sans marque (final)' }, { value: 'original', label: 'Original' }],
        getValue: () => markup, onChange: (v) => setMarkup(v as Markup) },
      { type: 'button', label: 'Liste des modifications', icon: I.ListTree, showLabel: true, action: () => review.toggle('changes') },
    ] },
    { label: 'Modifications', controls: [
      { type: 'button', label: 'Accepter', icon: I.Check, size: 'large', action: () => review.resolve(true) },
      { type: 'button', label: 'Refuser', icon: I.X, size: 'large', action: () => review.resolve(false) },
      { type: 'button', label: 'Modification précédente', icon: I.ChevronLeft, action: () => review.stepChange(-1) },
      { type: 'button', label: 'Modification suivante', icon: I.ChevronRight, action: () => review.stepChange(1) },
      { type: 'menu', label: 'Tout accepter ou refuser', icon: I.ListChecks, items: [
        { label: 'Accepter toutes les modifications', action: () => review.resolveAll(true) }, { label: 'Refuser toutes les modifications', action: () => review.resolveAll(false) }] },
    ] },
    { label: 'Vérification', controls: [
      { type: 'button', label: 'Faute suivante', icon: I.SpellCheck2, size: 'large', shortcut: 'F7', action: spelling },
      { type: 'button', label: 'Vérification automatique', icon: I.SpellCheck, size: 'large', isActive: () => spell.enabled,
        action: () => { spell.setEnabled(!spell.enabled); toast(spell.enabled ? 'Vérification orthographique activée.' : 'Vérification orthographique désactivée.'); ribbon.update(); } },
      { type: 'menu', label: 'Langue', icon: I.Languages, size: 'large', items: [
        { label: 'Français', action: () => setLang('fr'), isActive: () => state.lang === 'fr' },
        { label: 'Anglais', action: () => setLang('en'), isActive: () => state.lang === 'en' }] },
      { type: 'button', label: 'Statistiques', icon: I.ChartNoAxesColumn, size: 'large', action: () => statsDialog(editor) },
      { type: 'button', label: 'Vérifier l’accessibilité', icon: I.PersonStanding, size: 'large', action: () => accessibilityDialog(() => checkDocument(editor)) },
    ] },
  ] },
  { id: 'view', label: 'Affichage', groups: [
    { label: 'Affichages', controls: [
      { type: 'button', label: 'Page', icon: I.FileText, size: 'large', isActive: () => state.mode === 'page', action: () => setMode('page') },
      { type: 'button', label: 'Côte à côte', icon: I.BookOpen, size: 'large', isActive: () => state.mode === 'side', action: () => setMode('side') },
      { type: 'button', label: 'Mobile', icon: I.Smartphone, size: 'large', isActive: () => state.mode === 'mobile', action: () => setMode('mobile') },
    ] },
    { label: 'Afficher', controls: [
      { type: 'button', label: 'Règle', icon: I.Ruler, size: 'large', isActive: () => !!rulers?.visible, action: () => { rulers?.toggle(); ribbon.update(); } },
      { type: 'button', label: 'Volet de navigation', icon: I.PanelLeft, size: 'large', shortcut: 'Ctrl+F', isActive: () => nav.isOpen, action: () => nav.toggle() },
      { type: 'button', label: 'Réduire le ruban', icon: I.ChevronsUp, size: 'large', shortcut: 'Ctrl+F1', action: toggleRibbon },
    ] },
    { label: 'Zoom', controls: [
      { type: 'button', label: 'Zoom arrière', icon: I.ZoomOut, size: 'large', action: () => setZoom(state.zoom - 0.1) },
      { type: 'button', label: '100 %', icon: I.Search, size: 'large', action: () => setZoom(1) },
      { type: 'button', label: 'Zoom avant', icon: I.ZoomIn, size: 'large', action: () => setZoom(state.zoom + 0.1) },
      { type: 'button', label: 'Largeur de la page', icon: I.MoveHorizontal, size: 'large', action: () => fit() },
    ] },
    { label: 'Apparence', controls: [
      { type: 'menu', label: 'Thème', icon: I.SunMoon, size: 'large', items: ([['auto', 'Automatique (système)'], ['light', 'Clair'], ['dark', 'Sombre']] as const)
        .map(([v, l]) => ({ label: l, action: () => applyUiTheme(v), isActive: () => getTheme() === v })) },
    ] },
  ] },
];

const pictureTools = createPictureTools(editor);
tabs.push(pictureTools.tab);
const ribbon = new Ribbon({ tabs, onFile: () => backstage() });
shell.ribbonSlot.append(ribbon.el);

// ---------- Affichages, zoom, barre d'état ----------
const pageInfo = h('span', {});
const words = h('button', { title: 'Statistiques', onclick: () => statsDialog(editor) });
const langBtn = h('button', { title: 'Langue de vérification', onclick: () => setLang(state.lang === 'fr' ? 'en' : 'fr') });
const zoomLabel = h('button', { title: 'Revenir à 100 %', onclick: () => setZoom(1) });
const zoomRange = h('input', { type: 'range', min: '30', max: '300', step: '10', 'aria-label': 'Zoom',
  oninput: () => setZoom(Number(zoomRange.value) / 100) });
const viewBtn = (mode: ViewMode, ic: IconNode, label: string) => {
  const b = h('button', { class: 'view-btn', title: label, 'aria-label': label, onclick: () => setMode(mode) }, icon(ic, 15));
  b.dataset.mode = mode;
  return b;
};
const viewBtns = [viewBtn('mobile', I.Smartphone, 'Affichage mobile'), viewBtn('page', I.FileText, 'Page'), viewBtn('side', I.BookOpen, 'Côte à côte')];
const trackBtn = h('button', { class: 'st-track', title: 'Suivi des modifications (Ctrl+Maj+E)', onclick: () => void toggleTrack() });
shell.statusLeft.append(pageInfo, words, langBtn, trackBtn);
shell.statusRight.append(...viewBtns,
  h('button', { 'aria-label': 'Zoom arrière', onclick: () => setZoom(state.zoom - 0.1) }, '−'), zoomRange,
  h('button', { 'aria-label': 'Zoom avant', onclick: () => setZoom(state.zoom + 0.1) }, '+'), zoomLabel);

function setLang(l: Lang): void {
  state.lang = l;
  spell.setLang(l);
  (editor.view.dom as HTMLElement).lang = l;
  updateStatus();
  ribbon.update();
  markDirty();
}
function setZoom(z: number): void {
  state.zoom = Math.round(Math.min(3, Math.max(0.2, z)) * 100) / 100;
  pageEl.style.zoom = state.mode === 'mobile' ? '1' : String(state.zoom);
  zoomRange.value = String(Math.round(state.zoom * 100));
  zoomLabel.textContent = `${Math.round(state.zoom * 100)} %`;
  rulers?.schedule();
}
/** Ajuste le zoom à la largeur de la fenêtre : une page, ou deux pages en côte à côte. */
function fit(): void {
  const g = paginator.geometry;
  const pad = parseFloat(getComputedStyle(scroller).paddingLeft) * 2 + 4;
  const width = state.mode === 'side' ? Math.min(2, state.pages) * (g.pageW + g.gap) - g.gap : g.pageW;
  setZoom((scroller.clientWidth - pad) / width);
}
/** Recadre la page si elle ne tient plus en largeur (volet ouvert, fenêtre réduite), sans dépasser 100 %. */
function fitIfNeeded(): void {
  if (state.mode === 'side') { fit(); return; }
  // Un zoom choisi au-delà de 100 % est respecté.
  if (state.mode !== 'page' || state.zoom > 1) return;
  const g = paginator.geometry;
  const pad = parseFloat(getComputedStyle(scroller).paddingLeft) * 2 + 4;
  const best = Math.min(1, (scroller.clientWidth - pad) / g.pageW);
  if (Math.abs(best - state.zoom) > 0.01 && (state.zoom > best || state.zoom < 1)) setZoom(best);
}
function setMode(mode: ViewMode): void {
  if (mode === 'side' && state.page.columns > 1) toast('En côte à côte, les colonnes sont affichées sur une seule colonne.');
  state.mode = mode;
  scroller.classList.toggle('side', mode === 'side');
  paginator.run();
  if (mode === 'side' || (mode === 'page' && innerWidth < 900)) fit();
  else if (mode === 'page') setZoom(Math.min(state.zoom, 1) || 1);
  setZoom(state.zoom);
  ribbon.update();
  updateStatus();
}
function currentPage(): number {
  if (state.mode === 'mobile') return 1;
  const g = paginator.geometry;
  try {
    const c = editor.view.coordsAtPos(editor.state.selection.from);
    const r = pageEl.getBoundingClientRect();
    const z = state.zoom;
    const k = state.mode === 'side' ? (c.left - r.left) / z / (g.pageW + g.gap) : (c.top - r.top) / z / (g.pageH + g.gap);
    return Math.min(state.pages, Math.max(1, Math.floor(k) + 1));
  } catch { return 1; }
}
function updateStatus(): void {
  pageInfo.textContent = state.mode === 'mobile' ? 'Affichage mobile' : `Page ${currentPage()} sur ${state.pages}`;
  const n = editor.storage.characterCount.words();
  words.textContent = `${n.toLocaleString('fr-FR')} mot${n > 1 ? 's' : ''}`;
  langBtn.textContent = state.lang === 'fr' ? 'Français (France)' : 'Anglais';
  trackBtn.textContent = 'Suivi activé';
  trackBtn.hidden = !state.track;
  for (const b of viewBtns) b.classList.toggle('active', b.dataset.mode === state.mode);
}

// ---------- Ouverture, enregistrement, export ----------
function markDirty(): void {
  state.dirty = true;
  scheduleDraft();
  docTabs.render();
}
async function confirmDiscard(): Promise<boolean> {
  if (!state.dirty) return true;
  return new Promise((resolve) => openDialog('Texte', h('p', {}, `Voulez-vous enregistrer les modifications apportées à « ${state.name} » ?`), [
    { label: 'Annuler', action: () => resolve(false) },
    { label: 'Ne pas enregistrer', action: () => resolve(true) },
    { label: 'Enregistrer', primary: true, action: () => { save().then((ok) => resolve(ok)); } },
  ]));
}
function load(name: string, content: string | JSONContent, page: PageSettings = defaultPage(), handle?: unknown, format: SaveFormat = 'docx', libId?: string, track = false): void {
  state.track = track;
  state.merge = undefined;
  state.name = name;
  state.handle = handle;
  state.libId = libId;
  state.format = format;
  state.page = normalizePage(page);
  applyTheme(pageEl, state.page);
  editor.commands.setContent(typeof content === 'string' ? content : migrateIndents(content), { emitUpdate: false });
  // Nouvel historique : « Annuler » ne revient pas au document précédent.
  editor.view.updateState(EditorState.create({ doc: editor.state.doc, plugins: editor.state.plugins }));
  paginator.invalidate();
  editor.commands.focus('start');
  state.dirty = false;
  shell.setTitle(name);
  docTabs.render();
  paginator.run();
  spell.schedule(100);
  if (merge.previewing) merge.refresh();
  updateStatus();
  ribbon.update();
}
/** Brouillons d'avant les retraits précis : un niveau de retrait valait 1,25 cm. */
function migrateIndents(json: JSONContent): JSONContent {
  const walk = (n: JSONContent): JSONContent => {
    const a = n.attrs as Record<string, unknown> | undefined;
    if (a && typeof a.indent === 'number') { const { indent, ...rest } = a; n = { ...n, attrs: { ...rest, indentLeft: (indent as number) * 12.5 } }; }
    return n.content ? { ...n, content: n.content.map(walk) } : n;
  };
  return walk(json);
}
let docCounter = 1;

// ---------- Onglets : plusieurs documents ouverts ----------
// Le document affiché vit dans l'éditeur et dans `state` ; les autres gardent leur état complet
// (texte, historique d'annulation, sélection, mise en page), restauré tel quel au retour sur leur onglet.
interface DocRec { id: number; name: string; handle: unknown; libId?: string; format: SaveFormat; dirty: boolean; page: PageSettings; lang: Lang; track?: boolean; merge?: MergeSource; pm?: EditorState; scroll: number }
let nextDocId = 1;
const docs: DocRec[] = [];
let current: DocRec = { id: nextDocId++, name: state.name, handle: undefined, format: 'docx', dirty: false, page: state.page, lang: state.lang, scroll: 0 };
docs.push(current);
const docTabs = new DocTabs({
  tabs: () => docs.map((d) => d === current ? { id: d.id, name: state.name, dirty: state.dirty, active: true } : { id: d.id, name: d.name, dirty: d.dirty, active: false }),
  select: (id) => { const d = docs.find((x) => x.id === id); if (d) activate(d); },
  close: (id) => { const d = docs.find((x) => x.id === id); if (d) void closeDoc(d); },
  add: () => void newDoc(),
});
shell.tabsSlot.append(docTabs.el);
shell.root.classList.add('has-tabs');
function stash(): void {
  Object.assign(current, { name: state.name, handle: state.handle, libId: state.libId, format: state.format, dirty: state.dirty,
    page: state.page, lang: state.lang, track: state.track, merge: state.merge, pm: editor.state, scroll: scroller.scrollTop });
}
/** Affiche un autre document ouvert. */
function activate(d: DocRec, keepCurrent = true): void {
  if (d === current && keepCurrent) return;
  if (keepCurrent) stash();
  current = d;
  Object.assign(state, { name: d.name, handle: d.handle, libId: d.libId, format: d.format, dirty: d.dirty, page: d.page, track: !!d.track, merge: d.merge });
  if (d.lang !== state.lang) { state.lang = d.lang; spell.setLang(d.lang); (editor.view.dom as HTMLElement).lang = d.lang; }
  applyTheme(pageEl, state.page);
  if (d.pm) editor.view.updateState(d.pm);
  paginator.invalidate();
  shell.setTitle(d.name);
  paginator.run();
  relayoutTabs(editor.view);
  spell.schedule(50);
  updateStatus();
  ribbon.update();
  rulers?.schedule();
  if (merge.previewing) merge.refresh();
  scroller.scrollTop = d.scroll;
  docTabs.render();
}
/** Un document vierge, jamais modifié ni enregistré : on peut l'utiliser au lieu d'ouvrir un onglet de plus. */
const pristine = () => !state.dirty && !state.handle && !state.libId && editor.isEmpty;
/** Prépare l'onglet qui va recevoir un document : l'onglet actuel s'il est vierge, sinon un nouveau. */
function targetTab(): void {
  if (pristine()) return;
  stash();
  current = { id: nextDocId++, name: '', handle: undefined, format: 'docx', dirty: false, page: defaultPage(), lang: state.lang, scroll: 0 };
  docs.push(current);
  scroller.scrollTop = 0;
}
/** Fermer un document (demande d'abord s'il faut l'enregistrer). Le dernier fermé laisse place à un document vierge. */
async function closeDoc(d: DocRec = current): Promise<void> {
  activate(d);
  if (!(await confirmDiscard())) return;
  const i = docs.indexOf(d);
  docs.splice(i, 1);
  if (docs.length) activate(docs[Math.min(i, docs.length - 1)], false);
  else {
    current = { id: nextDocId++, name: '', handle: undefined, format: 'docx', dirty: false, page: defaultPage(), lang: state.lang, scroll: 0 };
    docs.push(current);
    load(`Document${++docCounter}`, '<p></p>');
  }
  scheduleDraft();
  docTabs.render();
}
function cycleDoc(step: number): void {
  if (docs.length < 2) return;
  activate(docs[(docs.indexOf(current) + step + docs.length) % docs.length]);
}

async function newDoc(html = '<p></p>'): Promise<void> {
  targetTab();
  load(`Document${++docCounter}`, html);
}
async function open(): Promise<void> {
  const f = await openFile(OPENABLE);
  if (f) await openData(f.name, f.data, f.handle);
}
async function openData(name: string, data: ArrayBuffer, handle?: unknown, libId?: string): Promise<void> {
  const ext = name.toLowerCase().split('.').pop();
  // Déjà ouvert dans un onglet : on y va.
  const already = libId && docs.find((d) => (d === current ? state.libId : d.libId) === libId);
  if (already) { activate(already); return; }
  try {
    let warnings: string[] = [];
    if (ext === 'docx' || ext === 'odt' || ext === 'rtf') {
      const r = ext === 'docx' ? await readDocx(data) : ext === 'odt' ? await readOdt(data) : readRtf(data);
      warnings = r.warnings;
      targetTab();
      load(baseName(name), r.doc, r.page, handle, ext, libId, 'track' in r && !!r.track);
      // Document relu à plusieurs : le volet s'ouvre sur ce qu'il y a à voir.
      if (hasReview(editor.state.doc) && !phone()) review.open(comments(editor.state.doc).length ? 'comments' : 'changes');
    } else {
      const r = await importToHtml(name, data);
      targetTab();
      load(baseName(name), r.html, defaultPage(), undefined, 'docx');
    }
    if (warnings.length) toast(`Document ouvert. ${warnings.join(' · ')}.`, 6000);
  } catch (e) {
    console.error(e);
    openDialog('Impossible d’ouvrir le fichier', h('p', {}, `« ${name} » n’a pas pu être lu. Il est peut-être endommagé ou protégé par un mot de passe.`));
  }
}
const docCss = () => `body{font-family:${FONT_STACKS[DOC_THEMES[state.page.theme].body]};max-width:800px;margin:2em auto;line-height:1.4}` +
  `h1,h2,h3{color:${DOC_THEMES[state.page.theme].color}}table{border-collapse:collapse}td,th{border:1px solid #999;padding:4px 8px}sup.fn-ref{color:#555}`;

/** Largeur du texte (px) d'après la page et les marges. */
const textWidthPx = () => ((state.page.landscape ? state.page.height : state.page.width) - state.page.margins.left - state.page.margins.right) * 96 / 25.4;

async function save(saveAs = false, format: SaveFormat = state.format): Promise<boolean> {
  // RTF, HTML et texte brut ne gardent pas la révision : ils reçoivent le texte final.
  const flat = format !== 'docx' && format !== 'odt' && hasReview(editor.state.doc);
  const doc = flat ? finalDoc(editor.state) : editor.state.doc;
  const json = doc.toJSON() as JSONContent;
  const toc = headings(editor);
  let blob: Blob;
  try {
    if (format === 'docx') blob = await toDocx(json, state.page, toc, state.name, state.track);
    else if (format === 'odt') blob = await toOdt(json, state.page, toc, state.name, state.track);
    else if (format === 'rtf') blob = await toRtf(await flattenDocImages(json, textWidthPx()), state.page, toc, state.name);
    else if (format === 'txt') blob = new Blob([getText(doc, { blockSeparator: '\n' })], { type: 'text/plain;charset=utf-8' });
    else blob = new Blob([htmlDocument(state.name, generateHTML(await flattenDocImages(json, textWidthPx()), editor.extensionManager.extensions), docCss())], { type: 'text/html;charset=utf-8' });
  } catch (e) {
    console.error(e);
    toast('L’enregistrement a échoué.');
    return false;
  }
  const native = format === 'docx' || format === 'odt' || format === 'rtf';
  // iPad, iPhone, Android : pas d'écriture directe dans un fichier. Le document est gardé dans l'application ;
  // Ctrl+S le met à jour sans rien demander, « Enregistrer sous » en envoie une copie vers Fichiers.
  if (native && !canSaveInPlace()) {
    const update = !saveAs && format === state.format && state.libId;
    try {
      state.libId = await putLibrary(update ? state.libId : undefined, `${state.name}.${format}`, format, blob);
      state.format = format;
      state.dirty = false;
      scheduleDraft();
      docTabs.render();
    } catch (e) { console.error(e); }
    if (update) { toast(`Enregistré sur cet appareil : ${state.name}.${format}`); return true; }
  }
  const handle = native && !saveAs && format === state.format ? state.handle : undefined;
  const res = await saveFile(`${state.name}.${format}`, blob, TYPES[format], handle);
  if (!res) {
    if (native && state.libId && !state.dirty) toast('Gardé sur cet appareil (Fichier › Ouvrir). Aucune copie envoyée vers Fichiers.', 5000);
    return !!(native && state.libId && !state.dirty);
  }
  if (native) {
    state.handle = res.handle;
    state.format = format;
    state.name = baseName(res.name);
    shell.setTitle(state.name);
    state.dirty = false;
    scheduleDraft();
    docTabs.render();
  }
  toast(flat ? `Enregistré : ${res.name}. Ce format ne garde ni les commentaires ni le suivi : le fichier contient le texte final.` : `Enregistré : ${res.name}`, flat ? 7000 : 3000);
  return true;
}
/** Pont vers l'application Android (MainActivity.kt) ; absent ailleurs. */
const android = (window as unknown as { TexteAndroid?: { takeFile(): string; print(title: string): void; quit?(): void } }).TexteAndroid;
function print(): void {
  toast('Pour un PDF, choisissez « Enregistrer au format PDF » comme imprimante.', 5000);
  if (!android) { setTimeout(() => window.print(), 300); return; }
  // La vue web d'Android n'a pas window.print() : on passe par son service d'impression,
  // en affichant les pages à taille réelle le temps de l'impression (comme pour l'export d'images).
  const prevMode = state.mode, prevZoom = state.zoom;
  state.mode = 'page';
  state.zoom = 1;
  paginator.run();
  setZoom(1);
  (window as unknown as { __textePrintDone?: () => void }).__textePrintDone = () => {
    state.mode = prevMode;
    state.zoom = prevZoom;
    paginator.run();
    setZoom(prevZoom);
  };
  setTimeout(() => android.print(state.name), 300);
}
async function exportImages(format: 'png' | 'jpeg'): Promise<void> {
  toast('Création des images…');
  const prevMode = state.mode, prevZoom = state.zoom;
  state.mode = 'page';
  state.zoom = 1;
  paginator.run();
  try {
    const g = paginator.geometry;
    const { blob, ext, multiple } = await pagesToImages(pageEl, g.pageW, g.pageH, g.gap, state.pages, format);
    await saveFile(`${state.name}${multiple ? ' - pages' : ''}.${ext}`, blob,
      { description: multiple ? 'Archive ZIP' : 'Image', mime: multiple ? 'application/zip' : `image/${format}`, extensions: [`.${ext}`] });
  } finally {
    state.mode = prevMode;
    state.zoom = prevZoom;
    paginator.run();
    setZoom(prevZoom);
  }
}

// ---------- Brouillon automatique (récupération après fermeture inattendue) ----------
let draftTimer: number | undefined;
function scheduleDraft(): void {
  clearTimeout(draftTimer);
  draftTimer = window.setTimeout(() => void writeDraft(), 1500);
}
/** Enregistre tout de suite les brouillons (avant une mise à jour de l'application). */
function writeDraft(): Promise<void> {
  clearTimeout(draftTimer);
  {
    const list = docs.filter((d) => (d === current ? state.dirty : d.dirty)).map((d) => d === current
      ? { name: state.name, json: editor.getJSON(), page: state.page, lang: state.lang, format: state.format, track: state.track }
      : { name: d.name, json: d.pm!.doc.toJSON() as JSONContent, page: d.page, lang: d.lang, format: d.format, track: d.track });
    return list.length ? store.set('texte.drafts', list) : store.remove('texte.drafts');
  }
}
/** L'application se ferme ou se met à jour : plus d'avertissement de fermeture. */
let leaving = false;

// ---------- Backstage (Fichier) ----------
/** Fichier › Ouvrir : parcourir les fichiers, ou reprendre un document gardé sur l'appareil. */
function openPanel(close: () => void): HTMLElement {
  const list = h('div', { class: 'bs-list lib-list' });
  const wrap = h('div', { class: 'bs-open' },
    h('div', { class: 'bs-list' }, h('button', { onclick: () => { close(); open(); } }, icon(I.FolderOpen, 22),
      h('div', {}, 'Parcourir…', h('small', {}, isIOS() ? 'App Fichiers : iPad, iCloud Drive, clé USB, dossiers synchronisés' : 'Word, OpenDocument, RTF, texte ou page web')))),
    list);
  const fill = async () => {
    const entries = await listLibrary();
    list.replaceChildren(h('h3', { class: 'bs-h' }, 'Sur cet appareil'),
      ...(entries.length ? entries.map((e) => h('div', { class: 'lib-row' },
        h('button', { class: 'lib-open', onclick: async () => {
          const data = await readLibrary(e.id);
          close();
          if (data) await openData(e.name, data, undefined, e.id); else toast('Ce document n’est plus disponible.');
        } }, icon(I.FileText, 22), h('div', {}, e.name, h('small', {}, `${formatDate(e.date)} · ${formatSize(e.size)}`))),
        h('button', { class: 'lib-del', title: `Retirer « ${e.name} » de cet appareil`, 'aria-label': `Retirer ${e.name}`,
          onclick: () => openDialog('Retirer de cet appareil', h('p', {}, `« ${e.name} » sera retiré de la liste et effacé de l’application. Les copies enregistrées dans Fichiers ne sont pas touchées.`), [
            { label: 'Annuler' },
            { label: 'Retirer', primary: true, action: () => { removeLibrary(e.id).then(fill); } },
          ]) }, icon(I.Trash2, 18))))
        : [h('p', { class: 'bs-empty' }, canSaveInPlace()
          ? 'Sur cet ordinateur, vos documents sont enregistrés directement dans vos dossiers.'
          : 'Les documents que vous enregistrez apparaîtront ici, pour les reprendre d’un geste.')]));
  };
  void fill();
  return wrap;
}
function backstage(): void {
  const formatBtn = (label: string, desc: string, ic: IconNode, fn: () => void) =>
    h('button', { onclick: () => { close(); fn(); } }, icon(ic, 22), h('div', {}, label, h('small', {}, desc)));
  const items: BackstageItem[] = [
    { label: 'Nouveau', icon: I.FilePlus, panel: () => h('div', { class: 'bs-tiles' }, ...TEMPLATES.map((t) =>
      h('button', { class: 'bs-tile', onclick: () => { close(); newDoc(t.html); } },
        Object.assign(h('div', { class: 'bs-tile-preview' }), { innerHTML: t.html }), t.name))) },
    { label: 'Ouvrir', icon: I.FolderOpen, panel: openPanel },
    { label: 'Enregistrer', icon: I.Save, action: () => save() },
    { label: 'Enregistrer sous', icon: I.SaveAll, panel: () => h('div', { class: 'bs-list' },
      formatBtn('Document Word (.docx)', 'Recommandé : Word, LibreOffice, Google Docs, Pages…', I.FileDown, () => save(true, 'docx')),
      formatBtn('Texte OpenDocument (.odt)', 'Format libre : LibreOffice, Collabora, OnlyOffice…', I.FileDown, () => save(true, 'odt')),
      formatBtn('Texte enrichi (.rtf)', 'Compris par presque tous les logiciels de texte', I.FileDown, () => save(true, 'rtf')),
      formatBtn('Page web (.html)', 'S’ouvre dans n’importe quel navigateur', I.Globe, () => save(true, 'html')),
      formatBtn('Texte brut (.txt)', 'Le texte seul, sans mise en forme', I.FileText, () => save(true, 'txt'))) },
    { label: 'Exporter', icon: I.FileOutput, panel: () => h('div', { class: 'bs-list' },
      formatBtn('PDF', 'Choisissez « Enregistrer au format PDF » comme imprimante', I.FileType, print),
      formatBtn('Images PNG', 'Une image par page (archive .zip s’il y a plusieurs pages)', I.Image, () => exportImages('png')),
      formatBtn('Images JPEG', 'Plus légères, idéales pour partager sur les réseaux', I.Image, () => exportImages('jpeg'))) },
    { label: 'Imprimer', icon: I.Printer, action: print },
    { label: 'Fermer', icon: I.X, action: () => void closeDoc() },
    { label: 'Quitter Texte', icon: I.Power, action: quit },
    { label: 'Options', icon: I.Settings, panel: () => h('div', { class: 'bs-list' },
      ...([['auto', 'Automatique (comme le système)'], ['light', 'Clair'], ['dark', 'Sombre']] as const).map(([v, l]) =>
        h('button', { class: getTheme() === v ? 'active' : '', onclick: () => { applyUiTheme(v); close(); } }, icon(I.SunMoon, 22), h('div', {}, `Thème : ${l}`))),
      formatBtn('Votre nom', authorName() ? `${authorName()} (commentaires et modifications suivies)` : 'Pour les commentaires et les modifications suivies', I.UserPen, () => void askAuthor(true))) },
    { label: 'Aide', icon: I.Keyboard, panel: () => h('div', { class: 'bs-list' },
      formatBtn('Raccourcis clavier', 'Les mêmes que Word (F1) ; ⌘ à la place de Ctrl sur iPad', I.Keyboard, shortcutsDialog),
      formatBtn('Rechercher une commande', 'Tapez ce que vous voulez faire dans le champ Rechercher (Alt+Q)', I.Search, () => cmdSearch.focus())) },
    { label: 'À propos', icon: I.Info, panel: () => h('div', { class: 'bs-note' },
      h('p', {}, 'Texte 0.2 — fait partie de la suite libre Texte, Tableur et Diapo.'),
      h('p', {}, 'Logiciel libre sous licence MPL-2.0. Fonctionne entièrement hors ligne : aucune donnée ne quitte votre appareil, aucune télémétrie, aucun compte.'),
      h('p', {}, 'Composants libres : Tiptap/ProseMirror, docx, JSZip, Hunspell, dictionnaires Grammalecte, polices Carlito, Caladea, Arimo, Tinos et Cousine.')) },
  ];
  const close = openBackstage('Texte', items);
}

// ---------- Événements ----------
editor.on('update', () => { markDirty(); paginator.schedule(); updateStatus(); });
editor.on('selectionUpdate', () => {
  if (formatPainter.armed && formatPainter.apply(editor)) markDirty();
  ribbon.update();
  updateStatus();
});
editor.on('transaction', () => ribbon.update());
(editor.view.dom as HTMLElement).addEventListener('dblclick', (e) => { if ((e.target as HTMLElement).closest('.shape')) shapeText(); });
let resizeTimer = 0;
window.addEventListener('resize', () => { clearTimeout(resizeTimer); resizeTimer = window.setTimeout(() => { fitIfNeeded(); updateStatus(); }, 150); });
window.addEventListener('beforeunload', (e) => { if (!leaving && (state.dirty || docs.some((d) => d !== current && d.dirty))) e.preventDefault(); });
// Safari (iPad, iPhone) : si la feuille de partage a été refusée faute de geste récent, un bouton la relance.
setGestureFallback((name, run) => new Promise((resolve) => {
  let done = false;
  openDialog('Document prêt', h('p', {}, `« ${name} » est prêt. Touchez le bouton, puis choisissez « Enregistrer dans Fichiers ».`), [
    { label: 'Annuler' },
    { label: 'Enregistrer dans Fichiers', primary: true, action: () => { done = true; run().then(() => resolve(true), () => resolve(false)); } },
  ], () => { if (!done) resolve(false); });
}));
persistStorage();
offerInstall('Texte');
offerUpdates('Texte', async () => { await writeDraft(); leaving = true; });
/** Fichier › Quitter Texte. */
function quit(): void {
  void quitApp({
    appName: 'Texte',
    unsaved: () => docs.filter((d) => (d === current ? state.dirty : d.dirty)).length,
    discard: async () => { leaving = true; clearTimeout(draftTimer); await store.remove('texte.drafts'); },
    nativeQuit: () => { if (!android?.quit) return false; android.quit(); return true; },
  });
}
// Clavier virtuel ouvert ou fermé : le curseur reste visible.
window.addEventListener('app-viewport', () => { if (editor.isFocused) requestAnimationFrame(() => editor.commands.scrollIntoView()); });
// Pincer à deux doigts zoome le document (et non toute l'interface), comme dans Word sur iPad.
{
  let start = 0, z0 = 1, frame = 0;
  const dist = (t: TouchList) => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
  scroller.addEventListener('touchstart', (e) => { if (e.touches.length === 2 && state.mode !== 'mobile') { start = dist(e.touches); z0 = state.zoom; } }, { passive: true });
  scroller.addEventListener('touchmove', (e) => {
    if (e.touches.length !== 2 || !start) return;
    e.preventDefault();
    const z = Math.min(3, Math.max(0.3, z0 * dist(e.touches) / start));
    cancelAnimationFrame(frame);
    frame = requestAnimationFrame(() => setZoom(z));
  }, { passive: false });
  scroller.addEventListener('touchend', (e) => { if (e.touches.length < 2 && start) { start = 0; if (state.mode === 'side') paginator.run(); } });
}
installShortcuts({
  editor, newDoc: () => newDoc(), open, save: () => save(), closeDoc: () => void closeDoc(), nextDoc: (step) => cycleDoc(step), saveAs: () => save(true), print,
  find: () => nav.open(), replace: () => findReplaceDialog(editor, true), link: setLink, footnote: insertFootnote,
  stepSize, stepPoint, spelling, toggleRibbon, commandSearch: () => cmdSearch.focus(), fontBox: focusFontBox, comment: () => void review.newComment(), toggleTrack: () => void toggleTrack(),
  closePanes: () => {
    if (document.querySelector('.ui-menu, .ribbon-popover, .ui-overlay')) return false;
    if (drawState.active) { setDrawing(false); return true; }
    if (nav.isOpen) { nav.close(); return true; }
    miniBar.hide();
    return false;
  },
});
// Champ « Rechercher » de la barre de titre : commandes du ruban et texte du document.
const cmdSearch = createCommandSearch({
  commands: () => ribbon.commands(),
  onFindText: (q) => nav.open(q),
  synonyms: {
    casse: ['majuscule', 'minuscule', 'capitale'], aligner: ['alignement'], centrer: ['alignement', 'milieu'], justifier: ['alignement'],
    gras: ['bold', 'epais'], 'numero de page': ['pagination'], 'note de bas de page': ['renvoi', 'reference'],
    'saut de page': ['nouvelle page'], rechercher: ['trouver', 'chercher'], remplacer: ['changer', 'chercher'],
    faute: ['orthographe', 'correcteur'], verification: ['orthographe', 'correcteur', 'fautes'], tableau: ['grille', 'cellule'],
    images: ['photo', 'illustration'], signature: ['signer'], 'en-tete': ['haut de page', 'entete'], 'pied de page': ['bas de page'],
    interligne: ['espacement'], surlignage: ['fluo', 'surligneur'], dessiner: ['crayon', 'stylo', 'main levee'],
    'volet de navigation': ['plan', 'titres', 'recherche'], marges: ['bord'], orientation: ['paysage', 'portrait'],
  },
});
shell.searchSlot.append(cmdSearch.el);
// Un clic sur un onglet ré-affiche un ruban réduit.
ribbon.el.addEventListener('click', (e) => { if ((e.target as HTMLElement).closest('.ribbon-tab')) shell.root.classList.remove('ribbon-min'); });
// Ouverture par double-clic sur un .docx (application installée, API « File Handling »).
(window as unknown as { launchQueue?: { setConsumer(fn: (p: { files: FileSystemFileHandle[] }) => void): void } }).launchQueue?.setConsumer(async (p) => {
  const fh = p.files[0];
  if (!fh) return;
  const file = await fh.getFile();
  await openData(file.name, await file.arrayBuffer(), fh);
});
// Application Android : document reçu de l'app Fichiers, d'une pièce jointe ou d'un partage.
const EXT_OF_MIME: Record<string, string> = {
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx',
  'application/vnd.oasis.opendocument.text': 'odt', 'application/rtf': 'rtf', 'text/rtf': 'rtf',
  'text/plain': 'txt', 'text/html': 'html',
};
async function receiveAndroidFile(): Promise<void> {
  if (!android) return;
  const raw = android.takeFile();
  if (!raw) return;
  const f = JSON.parse(raw) as { name?: string; mime?: string; data?: string; error?: string };
  if (f.error || !f.data) {
    openDialog('Impossible d’ouvrir le fichier', h('p', {}, 'Le document reçu n’a pas pu être lu. Enregistrez-le d’abord dans Fichiers, puis ouvrez-le depuis Fichier › Ouvrir.'));
    return;
  }
  let name = f.name || 'Document';
  const ext = EXT_OF_MIME[f.mime ?? ''];
  if (ext && !/\.(docx|odt|rtf|txt|html?|md)$/i.test(name)) name += `.${ext}`;
  const bin = atob(f.data);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  await openData(name, bytes.buffer);
}
Object.assign(window as object, { __texteIncoming: () => void receiveAndroidFile() });

// ---------- Démarrage ----------
(async () => {
  applyTheme(pageEl, state.page);
  type Draft = { name: string; json?: JSONContent; html?: string; page: PageSettings; lang?: Lang; format?: SaveFormat; track?: boolean };
  const legacy = await store.get<Draft>('texte.draft');
  const drafts = (await store.get<Draft[]>('texte.drafts')) ?? (legacy ? [legacy] : []);
  if (legacy) store.remove('texte.draft');
  if (drafts.length) {
    // Documents non enregistrés lors de la dernière fermeture : chacun revient dans son onglet.
    drafts.forEach((draft, i) => {
      if (i) targetTab();
      load(draft.name, draft.json ?? draft.html ?? '<p></p>', normalizePage(draft.page), undefined, draft.format ?? 'docx', undefined, !!draft.track);
      if (draft.lang && draft.lang !== state.lang) setLang(draft.lang);
      state.dirty = true;
    });
    docTabs.render();
    toast(drafts.length > 1 ? `${drafts.length} documents non enregistrés ont été récupérés.` : 'Votre dernier document non enregistré a été récupéré.', 4000);
  } else load(state.name, '<p></p>');
  if (state.mode === 'page' && innerWidth < 900) fit(); else setZoom(1);
  await document.fonts.ready;
  paginator.run();
  // Application Android lancée par « Ouvrir avec Texte » ou « Partager ».
  await receiveAndroidFile();
  await receiveSystemFiles((f) => openData(f.name, f.data, f.handle), (name) => toast(`« ${name} » n’a pas pu être lu.`));
})();

// Pour les tests automatisés et le débogage.
Object.assign(window as object, { __texte: { merge, editor, paginator, state, MM_PX, docs } });
