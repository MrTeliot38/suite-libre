// Texte — traitement de texte libre et hors ligne.
// SPDX-License-Identifier: MPL-2.0
import { $L, locale, dec, lang, many, pct } from '@suite/ui/i18n';
import '@suite/ui';
import './fonts';
import './document.css';
import { accessibilityDialog, Shell, Ribbon, h, icon, openBackstage, openDialog, askText, toast, applyTheme as applyUiTheme, getTheme, APP_COLORS,
  createCommandSearch, offerInstall, offerUpdates, quitApp, type RibbonTab, type BackstageItem, type IconNode, langButtons, createFileKit } from '@suite/ui';
import { receiveSystemFiles, openFile, saveFile, store, toDataUrl, canSaveInPlace, setGestureFallback, persistStorage, isIOS, openExternal, type FileType } from '@suite/platform';
import * as I from 'lucide';
import { generateHTML, generateJSON, getText, type JSONContent } from '@tiptap/core';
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
import { SpellChecker } from '@suite/spell/prose';
import type { Lang } from '@suite/spell';
import { TEMPLATES } from './templates';
import { CASE_MODES, changeCase } from './textcase';
import { createMiniBar } from './minibar';
import { createPictureTools } from './picture-ui';
import { flattenDocImages } from './picture-io';
import { NavPane, SearchHighlight } from './navpane';
import { installShortcuts, shortcutsDialog } from './keyboard';
import { TabLayout, relayoutTabs } from './tabs';
import { Rulers } from './ruler';
import { sectionPage } from './sections';
import { CAPTIONS, computeFields, flattenFields, setFieldsHost } from './fields';
import { editEquation, insertEquation, renderEquations, setEquationHandler } from './equation';
import { AutoCorrect, autocorrectDialog } from './autocorrect';
import { compareDocs } from './compare';
import { stampNow } from './review';
import { buildPrintPages, clearPrintPages } from './print-pages';
import { borderDialog, citationDialog, compareDialog, crossRefDialog, sourcesDialog, watermarkDialog, type Version } from './references';
import { paragraphDialog, tabsDialog, paperSizeDialog } from './paragraph-dialogs';

// Ctrl+clic (⌘+clic) sur un lien du document : il s'ouvre dans le navigateur de l'appareil, comme dans Word.
document.addEventListener('click', (e) => {
  const a = (e.target as HTMLElement).closest?.<HTMLAnchorElement>('.ProseMirror a[href]');
  if (!a) return;
  e.preventDefault();
  if (e.ctrlKey || e.metaKey) openExternal(a.getAttribute('href')!);
}, true);

// ---------- Formats ----------
type SaveFormat = 'docx' | 'odt' | 'rtf' | 'html' | 'txt';
const TYPES: Record<SaveFormat, FileType> = {
  docx: { description: $L('Document Word (.docx)'), mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', extensions: ['.docx'] },
  odt: { description: $L('Texte OpenDocument (.odt)'), mime: 'application/vnd.oasis.opendocument.text', extensions: ['.odt'] },
  rtf: { description: $L('Texte enrichi (.rtf)'), mime: 'application/rtf', extensions: ['.rtf'] },
  html: { description: $L('Page web (.html)'), mime: 'text/html', extensions: ['.html', '.htm'] },
  txt: { description: $L('Texte brut (.txt)'), mime: 'text/plain', extensions: ['.txt'] },
};
const OPENABLE: FileType[] = [{ description: 'Documents', mime: 'application/octet-stream', extensions: ['.docx', '.odt', '.rtf', '.txt', '.html', '.htm'] }];

// ---------- État du document ----------
const phone = () => innerWidth <= 720;
const state = {
  name: 'Document1',
  handle: undefined as unknown,
  /** Copie conservée dans l'application (« Sur cet appareil »), quand l'enregistrement direct n'existe pas. */
  libId: undefined as string | undefined,
  /** Suivi dans les récents et les versions précédentes. */
  rid: undefined as string | undefined,
  password: undefined as string | undefined,
  format: 'docx' as SaveFormat,
  dirty: false,
  page: defaultPage(),
  zoom: 1,
  mode: (phone() ? 'mobile' : 'page') as ViewMode,
  lang: lang as Lang,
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
const editor = createEditor(pageEl, { tracking: () => state.track, author: () => authorName() || $L('Auteur') }, [spell.extension, SearchHighlight, AutoCorrect.configure({ lang: () => state.lang }), TabLayout.configure({ onLayout: () => paginator.schedule() })]);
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
  onPrint: (boxes) => { if (boxes) buildPrintPages(pageEl, boxes); else clearPrintPages(); },
});
setFieldsHost({ page: () => state.page, editNote: (pos) => editFootnote(pos) });
setEquationHandler((pos) => editEquation(editor, pos));
/** Mise en page de la section où se trouve le curseur. */
const secPage = (): PageSettings => paginator.sectionAt(editor.state.selection.from).page;
setFootnoteHandler((pos) => editFootnote(pos));
spell.attach(editor);
const miniBar = createMiniBar(editor, shell.workspace);
const openParagraph = () => paragraphDialog(editor, () => tabsDialog(editor));
const openTabs = () => tabsDialog(editor);
// Règles (Affichage › Règle) : marges, retraits et taquets, comme dans Word.
// eslint-disable-next-line prefer-const
var rulers: Rulers | undefined = new Rulers({
  editor, workspace: shell.workspace, pageEl, root: shell.root,
  settings: () => secPage(),
  geometry: (k) => paginator.boxes[k]?.g ?? paginator.geometry,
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
  const name = (await askText($L('Votre nom'), $L('Il apparaîtra sur vos commentaires et vos modifications, et sera enregistré dans le document.'), authorName()))?.trim();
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
  toast(state.track ? $L('Suivi des modifications activé.') : $L('Suivi des modifications désactivé.'));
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
  if (!spell.nextError()) toast($L('Aucune faute d’orthographe détectée.'));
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
  // Format, orientation et marges valent pour la section du curseur ; le reste pour tout le document.
  const sec = paginator.sectionAt(editor.state.selection.from), own = ['paper', 'width', 'height', 'landscape', 'margins'] as const;
  if (sec.at >= 0 && own.some((k) => k in patch)) {
    const next = sectionPage({ ...sec.page, ...patch });
    patch = Object.fromEntries(Object.entries(patch).filter(([k]) => !(own as readonly string[]).includes(k)));
    editor.view.dispatch(editor.state.tr.setNodeAttribute(sec.at, 'page', next));
  }
  if (patch.columns && patch.columns > 1 && editor.state.doc.content.content.some((n) => n.type.name === 'sectionBreak')) { toast($L('Les colonnes ne sont pas possibles dans un document à plusieurs sections.'), 5000); delete patch.columns; }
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
  if (!s) { toast($L('Sélectionnez d’abord une forme.')); return; }
  editor.view.dispatch(editor.state.tr.setNodeMarkup(s.pos, undefined, { ...s.attrs, ...patch }).setSelection(NodeSelection.create(editor.state.doc, s.pos)));
};
const shapeText = async () => {
  const s = selectedShape();
  if (!s) return;
  const t = await askText($L('Texte de la forme'), 'Texte', s.attrs.text);
  if (t !== null) updateShape({ text: t });
};
const insertImage = async () => {
  const f = await openFile([{ description: $L('Images'), mime: 'image/*', extensions: ['.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp', '.svg'] }]);
  if (!f) return;
  const ext = f.name.split('.').pop()!.toLowerCase();
  const mime = ext === 'svg' ? 'image/svg+xml' : `image/${ext === 'jpg' ? 'jpeg' : ext}`;
  run().setImage({ src: await toDataUrl(f.data, mime), alt: f.name }).run();
};
const setLink = async () => {
  const url = await askText($L('Lien'), $L('Adresse (https://…)'), editor.getAttributes('link').href ?? '');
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
  footnoteDialog(node.attrs.text, !!node.attrs.end, (text) => {
    if (text === null) editor.chain().focus().deleteRange({ from: pos, to: pos + 1 }).run();
    else editor.view.dispatch(editor.state.tr.setNodeMarkup(pos, undefined, { ...node.attrs, text }, node.marks));
  });
}
const insertFootnote = (end = false) => {
  footnoteDialog('', end, (text) => { if (text) run().insertFootnote(text, end).run(); });
};
/** Nouvelle page dans une nouvelle section, avec une autre orientation si demandé. */
const sectionBreak = (landscape?: boolean) => {
  if (state.page.columns > 1) { toast($L('Repassez d’abord le document sur une seule colonne (Mise en page › Colonnes).'), 5000); return; }
  const p = sectionPage(secPage());
  run().setSectionBreak({ ...p, landscape: landscape ?? p.landscape }).run();
  requestAnimationFrame(() => fitIfNeeded());
};
// ---------- Comparer deux versions ----------
const asVersion = (d: DocRec): Version => ({ name: d === current ? state.name : d.name, load: async () => ({ json: finalDoc(d === current ? editor.state : d.pm!).toJSON() as JSONContent, page: d === current ? state.page : d.page }) });
async function pickVersion(): Promise<Version | null> {
  const f = await openFile(OPENABLE), open = f && await files.unlock(f.name, f.data);
  if (!f || !open) return null;
  try {
    const r = await readVersion(f.name, open.data);
    return { name: f.name, load: async () => r };
  } catch (e) { console.error(e); toast($L('« {0} » n’a pas pu être lu.', f.name)); return null; }
}
async function readAny(name: string, data: ArrayBuffer): Promise<{ doc: JSONContent; page: PageSettings }> {
  const ext = name.toLowerCase().split('.').pop();
  if (ext === 'docx') return readDocx(data);
  if (ext === 'odt') return readOdt(data);
  if (ext === 'rtf') return readRtf(data);
  return { doc: generateJSON((await importToHtml(name, data)).html, editor.extensionManager.extensions) as JSONContent, page: defaultPage() };
}
async function readVersion(name: string, data: ArrayBuffer): Promise<{ json: JSONContent; page: PageSettings }> {
  const r = await readAny(name, data);
  return { json: finalDoc({ doc: editor.schema.nodeFromJSON(r.doc), schema: editor.schema }).toJSON() as JSONContent, page: r.page };
}
/** Versions gardées du document en cours ; une version chiffrée demande son mot de passe au moment de la comparer. */
const keptVersions = async (): Promise<Version[]> => (await files.history(state.rid)).map((v) => ({
  name: $L('Version du {0}', v.label),
  load: async () => { const data = await v.load(), open = data && await files.unlock(v.name, data); if (!open) throw new Error('version'); return readVersion(v.name, open.data); },
}));
const compareVersions = async () => compareDialog([asVersion(current), ...docs.filter((d) => d !== current && d.pm).map(asVersion), ...await keptVersions()], pickVersion, async (before, after) => {
  let a: Awaited<ReturnType<Version['load']>>, b: typeof a;
  try { a = await before.load(); b = await after.load(); } catch (e) { console.error(e); toast($L('Une des deux versions n’a pas pu être lue.')); return; }
  const r = compareDocs(a.json, b.json, { author: $L('Comparaison'), date: stampNow() });
  if (!r.changes) { toast($L('Aucune différence de texte entre les deux versions.'), 5000); return; }
  targetTab();
  load($L('Comparaison - {0}', baseName(after.name)), r.doc, b.page);
  markDirty();
  if (!phone()) review.open('changes');
});
const pageNumbers = (where: 'footer' | 'header', part: 'left' | 'center' | 'right', text = '{PAGE}') =>
  setPage({ [where]: { ...state.page[where], left: '', center: '', right: '', [part]: text } });
function customMargins(): void {
  const m = secPage().margins;
  const fields = (['top', 'bottom', 'left', 'right'] as const).map((k) => h('input', { class: 'ui-input', type: 'number', step: '0.1', min: '0', value: String(Math.round(m[k]) / 10) }));
  openDialog($L('Marges personnalisées'), h('div', { class: 'hf-row margins-row' },
    ...[$L('Haut'), $L('Bas'), $L('Gauche'), $L('Droite')].map((l, i) => h('label', { class: 'ui-field' }, `${l} (cm)`, fields[i]))), [
    { label: $L('Annuler') },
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
    toast($L('Zone de dessin insérée : dessinez au doigt, au stylet ou à la souris.'));
  }
  ribbon.update();
}
const soonNotice = (what: string) => () => toast($L('{0} : disponible dans une prochaine version.', what));

// ---------- Ruban ----------
const tabs: RibbonTab[] = [
  { id: 'home', label: $L('Accueil'), groups: [
    { label: $L('Presse-papiers'), collapse: 3, controls: [
      { type: 'button', label: $L('Coller'), icon: I.ClipboardPaste, size: 'large', shortcut: 'Ctrl+V', action: async () => {
        try { run().insertContent(await navigator.clipboard.readText()).run(); }
        catch { toast($L('Utilisez Ctrl+V (ou un appui long) pour coller.')); }
      } },
      { type: 'button', label: $L('Couper'), icon: I.Scissors, shortcut: 'Ctrl+X', action: () => { editor.commands.focus(); document.execCommand('cut'); } },
      { type: 'break' },
      { type: 'button', label: $L('Copier'), icon: I.Copy, shortcut: 'Ctrl+C', action: () => { editor.commands.focus(); document.execCommand('copy'); } },
      { type: 'button', label: $L('Reproduire la mise en forme'), icon: I.Paintbrush, isActive: () => formatPainter.armed,
        action: () => { formatPainter.copy(editor); toast($L('Sélectionnez le texte auquel appliquer la mise en forme.')); ribbon.update(); } },
    ] },
    { label: $L('Police'), icon: I.Type, collapse: 6, controls: [
      { type: 'select', label: $L('Police'), width: 150, options: FONTS.map((f) => ({ value: f, label: f })),
        getValue: currentFont, onChange: (v) => run().setFontFamily(FONT_STACKS[v] ?? v).run() },
      { type: 'select', label: $L('Taille de police'), width: 62, options: SIZES.map((s) => ({ value: s, label: s })),
        getValue: currentSize, onChange: (v) => run().setFontSize(`${v}pt`).run() },
      { type: 'button', label: $L('Augmenter la taille'), icon: I.AArrowUp, shortcut: $L('Ctrl+Maj+>'), action: () => stepSize(1) },
      { type: 'button', label: $L('Réduire la taille'), icon: I.AArrowDown, shortcut: 'Ctrl+<', action: () => stepSize(-1) },
      { type: 'menu', label: $L('Modifier la casse'), icon: I.CaseSensitive, size: 'small', items: caseMenu },
      { type: 'break' },
      { type: 'button', label: $L('Gras'), icon: I.Bold, shortcut: $L('Ctrl+G'), action: () => run().toggleBold().run(), isActive: () => editor.isActive('bold') },
      { type: 'button', label: $L('Italique'), icon: I.Italic, shortcut: 'Ctrl+I', action: () => run().toggleItalic().run(), isActive: () => editor.isActive('italic') },
      { type: 'button', label: $L('Souligné'), icon: I.Underline, shortcut: 'Ctrl+U', action: () => run().toggleUnderline().run(), isActive: () => editor.isActive('underline') },
      { type: 'button', label: $L('Barré'), icon: I.Strikethrough, action: () => run().toggleStrike().run(), isActive: () => editor.isActive('strike') },
      { type: 'button', label: $L('Indice'), icon: I.Subscript, shortcut: 'Ctrl+=', action: () => run().toggleSubscript().run(), isActive: () => editor.isActive('subscript') },
      { type: 'button', label: $L('Exposant'), icon: I.Superscript, shortcut: $L('Ctrl+Maj+='), action: () => run().toggleSuperscript().run(), isActive: () => editor.isActive('superscript') },
      { type: 'color', label: $L('Couleur de police'), icon: I.Baseline, getValue: () => ts().color ?? '#c00000', onChange: (c) => run().setColor(c).run() },
      { type: 'color', label: $L('Couleur de surlignage'), icon: I.Highlighter, getValue: () => editor.getAttributes('highlight').color ?? '#ffff00',
        onChange: (c) => run().setHighlight({ color: c }).run() },
      { type: 'button', label: $L('Effacer la mise en forme'), icon: I.RemoveFormatting, shortcut: $L('Ctrl+Espace'), action: () => run().unsetAllMarks().run() },
    ] },
    { label: $L('Paragraphe'), icon: I.Pilcrow, collapse: 5, controls: [
      { type: 'button', label: $L('Puces'), icon: I.List, shortcut: $L('Ctrl+Maj+L'), action: () => run().toggleBulletList().run(), isActive: () => editor.isActive('bulletList') },
      { type: 'button', label: $L('Numérotation'), icon: I.ListOrdered, action: () => run().toggleOrderedList().run(), isActive: () => editor.isActive('orderedList') },
      { type: 'button', label: $L('Diminuer le retrait'), icon: I.IndentDecrease, shortcut: $L('Ctrl+Maj+M'), action: () => run().changeIndent(-1).run() },
      { type: 'button', label: $L('Augmenter le retrait'), icon: I.IndentIncrease, shortcut: 'Ctrl+M', action: () => run().changeIndent(1).run() },
      { type: 'break' },
      { type: 'button', label: $L('Aligner à gauche'), icon: I.AlignLeft, shortcut: $L('Ctrl+Maj+G'), action: () => run().setTextAlign('left').run(), isActive: () => editor.isActive({ textAlign: 'left' }) },
      { type: 'button', label: $L('Centrer'), icon: I.AlignCenter, shortcut: 'Ctrl+E', action: () => run().setTextAlign('center').run(), isActive: () => editor.isActive({ textAlign: 'center' }) },
      { type: 'button', label: $L('Aligner à droite'), icon: I.AlignRight, shortcut: $L('Ctrl+Maj+D'), action: () => run().setTextAlign('right').run(), isActive: () => editor.isActive({ textAlign: 'right' }) },
      { type: 'button', label: $L('Justifier'), icon: I.AlignJustify, shortcut: 'Ctrl+J', action: () => run().setTextAlign('justify').run(), isActive: () => editor.isActive({ textAlign: 'justify' }) },
      { type: 'menu', label: $L('Interligne'), icon: I.ArrowDownUp, items: ['1.0', '1.15', '1.5', '2.0', '2.5', '3.0'].map((v) => ({
        label: dec(v), action: () => run().setLineSpacing(v).run(),
        isActive: () => (editor.getAttributes('paragraph').lineSpacing ?? editor.getAttributes('heading').lineSpacing ?? '1.15') === v })) },
      { type: 'button', label: $L('Paragraphe… (retraits et espacement)'), icon: I.SlidersHorizontal, action: openParagraph },
      { type: 'button', label: $L('Tabulations…'), icon: I.ArrowRightToLine, action: openTabs },
    ] },
    { label: 'Styles', icon: I.Heading, collapse: 1, controls: [
      { type: 'gallery', label: 'Styles', getValue: currentStyle, onChange: setStyle, items: [
        { value: 'normal', label: 'Normal', className: 'sg-normal' }, { value: 'h1', label: $L('Titre 1'), className: 'sg-h1' },
        { value: 'h2', label: $L('Titre 2'), className: 'sg-h2' }, { value: 'h3', label: $L('Titre 3'), className: 'sg-h3' },
        { value: 'quote', label: $L('Citation'), className: 'sg-quote' }] },
    ] },
    { label: $L('Modification'), icon: I.Search, collapse: 2, controls: [
      { type: 'button', label: $L('Rechercher'), icon: I.Search, showLabel: true, shortcut: 'Ctrl+F', action: () => nav.open(), isActive: () => nav.isOpen },
      { type: 'break' },
      { type: 'button', label: $L('Remplacer'), icon: I.Replace, showLabel: true, shortcut: 'Ctrl+H', action: () => findReplaceDialog(editor, true) },
    ] },
  ] },
  { id: 'insert', label: $L('Insertion'), groups: [
    { label: 'Pages', controls: [
      { type: 'button', label: $L('Saut de page'), icon: I.SeparatorHorizontal, size: 'large', shortcut: $L('Ctrl+Entrée'), action: () => run().setPageBreak().run() },
    ] },
    { label: $L('Tableaux'), controls: [
      { type: 'menu', label: $L('Tableau'), icon: I.Table, size: 'large', items: [[2, 2], [3, 3], [4, 3], [5, 4], [6, 5]].map(([c, r]) => ({
        label: $L('{0} colonnes × {1} lignes', c, r), action: () => run().insertTable({ rows: r, cols: c, withHeaderRow: true }).run() })) },
      { type: 'button', label: $L('Ligne au-dessus'), icon: I.BetweenHorizontalStart, isEnabled: inTable, action: () => run().addRowBefore().run() },
      { type: 'button', label: $L('Ligne en dessous'), icon: I.BetweenHorizontalEnd, isEnabled: inTable, action: () => run().addRowAfter().run() },
      { type: 'button', label: $L('Colonne à gauche'), icon: I.BetweenVerticalStart, isEnabled: inTable, action: () => run().addColumnBefore().run() },
      { type: 'button', label: $L('Colonne à droite'), icon: I.BetweenVerticalEnd, isEnabled: inTable, action: () => run().addColumnAfter().run() },
      { type: 'break' },
      { type: 'button', label: $L('Fusionner ou fractionner les cellules'), icon: I.TableCellsMerge, isEnabled: inTable, action: () => run().mergeOrSplit().run() },
      { type: 'button', label: $L('Supprimer la ligne'), icon: I.Rows3, isEnabled: inTable, action: () => run().deleteRow().run() },
      { type: 'button', label: $L('Supprimer la colonne'), icon: I.Columns3, isEnabled: inTable, action: () => run().deleteColumn().run() },
      { type: 'button', label: $L('Supprimer le tableau'), icon: I.Trash2, isEnabled: inTable, action: () => run().deleteTable().run() },
    ] },
    { label: 'Illustrations', controls: [
      { type: 'button', label: $L('Images'), icon: I.Image, size: 'large', action: insertImage },
      { type: 'menu', label: $L('Formes'), icon: I.Shapes, size: 'large', items: SHAPES.map((s) => ({ label: s.label, action: () => run().insertShape(s.kind).run() })) },
      { type: 'button', label: 'Signature', icon: I.Signature, size: 'large', action: () => signatureDialog(editor) },
    ] },
    { label: $L('Forme sélectionnée'), controls: [
      { type: 'color', label: $L('Remplissage'), icon: I.PaintBucket, isEnabled: () => !!selectedShape(), getValue: () => selectedShape()?.attrs.fill ?? '#4361ee', onChange: (c) => updateShape({ fill: c }) },
      { type: 'color', label: $L('Contour'), icon: I.Square, isEnabled: () => !!selectedShape(), getValue: () => selectedShape()?.attrs.stroke ?? '#2f45b5', onChange: (c) => updateShape({ stroke: c }) },
      { type: 'color', label: $L('Couleur du texte'), icon: I.Baseline, isEnabled: () => !!selectedShape(), getValue: () => selectedShape()?.attrs.textColor ?? '#ffffff', onChange: (c) => updateShape({ textColor: c }) },
      { type: 'break' },
      { type: 'button', label: $L('Texte dans la forme'), icon: I.Type, isEnabled: () => !!selectedShape(), action: shapeText },
      { type: 'menu', label: $L('Épaisseur'), icon: I.Minus, items: [0, 1, 2, 4, 6].map((w) => ({ label: w ? `${w} pt` : $L('Sans contour'), action: () => updateShape({ strokeWidth: w }) })) },
    ] },
    { label: $L('En-tête et pied de page'), controls: [
      { type: 'button', label: $L('En-tête'), icon: I.PanelTop, size: 'large', action: () => editHF('header') },
      { type: 'button', label: $L('Pied de page'), icon: I.PanelBottom, size: 'large', action: () => editHF('footer') },
      { type: 'menu', label: $L('Numéro de page'), icon: I.Hash, size: 'large', items: [
        { label: $L('Bas de page, centré'), action: () => pageNumbers('footer', 'center') },
        { label: $L('Bas de page, à droite'), action: () => pageNumbers('footer', 'right') },
        { label: $L('Bas de page : « Page 1 sur 3 »'), action: () => pageNumbers('footer', 'center', $L('Page {PAGE} sur {PAGES}')) },
        { label: $L('Haut de page, à droite'), action: () => pageNumbers('header', 'right') },
        { label: $L('Supprimer les numéros'), action: () => setPage({ header: { ...state.page.header, left: '', center: '', right: '' }, footer: { left: '', center: '', right: '' } }) },
      ] },
    ] },
    { label: $L('Liens'), controls: [
      { type: 'button', label: $L('Lien'), icon: I.Link, size: 'large', shortcut: 'Ctrl+K', action: setLink, isActive: () => editor.isActive('link') },
    ] },
    { label: $L('Texte'), controls: [
      { type: 'button', label: $L('Équation'), icon: I.Sigma, size: 'large', shortcut: 'Alt+=', action: () => insertEquation(editor) },
      { type: 'menu', label: $L('Lettrine'), icon: I.TypeOutline, items: [0, 2, 3, 4].map((n) => ({ label: n ? $L('Sur {0} lignes', n) : $L('Aucune'),
        action: () => { if (!run().updateAttributes('paragraph', { dropCap: n || null }).run() || !editor.isActive('paragraph')) toast($L('Placez le curseur dans un paragraphe de texte.')); }, isActive: () => (editor.getAttributes('paragraph').dropCap ?? 0) === n })) },
      { type: 'button', label: $L('Ligne horizontale'), icon: I.Minus, size: 'large', action: () => run().setHorizontalRule().run() },
    ] },
  ] },
  { id: 'draw', label: $L('Dessin'), groups: [
    { label: $L('Outils'), controls: [
      { type: 'button', label: $L('Dessiner au doigt'), icon: I.Hand, size: 'large', isActive: () => drawState.active, action: () => setDrawing(!drawState.active) },
      { type: 'button', label: $L('Stylo noir'), icon: I.PenLine, isActive: () => drawState.active && drawState.tool === 'pen' && drawState.color === '#1a1a1a', action: drawTool('pen', '#1a1a1a') },
      { type: 'button', label: $L('Stylo bleu'), icon: I.PenLine, isActive: () => drawState.active && drawState.tool === 'pen' && drawState.color === '#1f4fd1', action: drawTool('pen', '#1f4fd1'), color: '#1f4fd1' },
      { type: 'button', label: $L('Stylo rouge'), icon: I.PenLine, isActive: () => drawState.active && drawState.tool === 'pen' && drawState.color === '#d12a2a', action: drawTool('pen', '#d12a2a'), color: '#d12a2a' },
      { type: 'button', label: $L('Stylo vert'), icon: I.PenLine, isActive: () => drawState.active && drawState.tool === 'pen' && drawState.color === '#178a3e', action: drawTool('pen', '#178a3e'), color: '#178a3e' },
      { type: 'break' },
      { type: 'button', label: $L('Surligneur'), icon: I.Highlighter, isActive: () => drawState.active && drawState.tool === 'highlighter', action: drawTool('highlighter'), color: '#e6b800' },
      { type: 'button', label: $L('Gomme'), icon: I.Eraser, isActive: () => drawState.active && drawState.tool === 'eraser', action: drawTool('eraser') },
      { type: 'menu', label: $L('Épaisseur'), icon: I.Brush, items: [1.5, 2.5, 4, 7].map((w) => ({ label: `${w} px`, action: () => { drawState.width = w; }, isActive: () => drawState.width === w })) },
    ] },
    { label: $L('Insérer'), controls: [
      { type: 'button', label: $L('Zone de dessin'), icon: I.SquarePen, size: 'large', action: () => { run().insertInk().run(); setDrawing(true); } },
    ] },
  ] },
  { id: 'layout', label: $L('Mise en page'), groups: [
    { label: $L('Mise en page'), controls: [
      { type: 'menu', label: $L('Marges'), icon: I.Frame, size: 'large', items: [
        ...MARGIN_PRESETS.map((p) => ({ label: p.label, action: () => setPage({ margins: uniformMargins(p.mm) }),
          isActive: () => Object.values(secPage().margins).every((v) => v === p.mm) })),
        { label: $L('Marges personnalisées…'), action: customMargins }] },
      { type: 'menu', label: 'Orientation', icon: I.RectangleVertical, size: 'large', items: [
        { label: 'Portrait', action: () => setPage({ landscape: false }), isActive: () => !secPage().landscape },
        { label: $L('Paysage'), action: () => setPage({ landscape: true }), isActive: () => secPage().landscape }] },
      { type: 'menu', label: $L('Taille'), icon: I.FileText, size: 'large', items: [
        ...(Object.keys(PAPER) as PaperKey[]).map((k) => ({
          label: PAPER[k].label, action: () => setPage({ paper: k, width: PAPER[k].w, height: PAPER[k].h }), isActive: () => secPage().paper === k })),
        { label: $L('Autres tailles de papier…'), isActive: () => secPage().paper === 'custom',
          action: () => paperSizeDialog(secPage().width, secPage().height, (w, hh) => setPage({ paper: 'custom', width: w, height: hh })) }] },
      { type: 'menu', label: $L('Colonnes'), icon: I.Columns2, size: 'large', items: ([1, 2, 3] as const).map((n) => ({
        label: n === 1 ? $L('Une') : n === 2 ? $L('Deux') : $L('Trois'), action: () => setPage({ columns: n }), isActive: () => state.page.columns === n })) },
      { type: 'menu', label: $L('Sauts'), icon: I.SeparatorHorizontal, size: 'large', items: [
        { label: $L('Saut de page (Ctrl+Entrée)'), action: () => run().setPageBreak().run() },
        { label: $L('Saut de section, même format'), action: () => sectionBreak() },
        { label: $L('Page suivante en paysage'), action: () => sectionBreak(true) },
        { label: $L('Page suivante en portrait'), action: () => sectionBreak(false) }] },
    ] },
    { label: $L('Fond de page'), icon: I.Stamp, controls: [
      { type: 'menu', label: $L('Filigrane'), icon: I.Stamp, size: 'large', items: [
        ...[$L('BROUILLON'), $L('CONFIDENTIEL'), $L('COPIE'), $L('NE PAS DIFFUSER')].map((t) => ({ label: t, action: () => setPage({ watermark: { text: t, color: '#c0c0c0', diagonal: true } }), isActive: () => state.page.watermark?.text === t })),
        { label: $L('Personnalisé…'), action: () => watermarkDialog(state.page.watermark, (watermark) => setPage({ watermark })) },
        { label: $L('Supprimer le filigrane'), action: () => setPage({ watermark: undefined }) }] },
      { type: 'button', label: $L('Bordure de page'), icon: I.SquareDashed, size: 'large', isActive: () => !!state.page.border, action: () => borderDialog(state.page.border, (border) => setPage({ border })) },
    ] },
    { label: $L('Paragraphe'), icon: I.SlidersHorizontal, controls: [
      { type: 'button', label: $L('Retraits et espacement'), icon: I.IndentIncrease, size: 'large', action: openParagraph },
      { type: 'button', label: $L('Tabulations'), icon: I.ArrowRightToLine, size: 'large', action: openTabs },
    ] },
    { label: $L('Thème du document'), controls: [
      { type: 'menu', label: $L('Thèmes'), icon: I.Palette, size: 'large', items: (Object.keys(DOC_THEMES) as ThemeKey[]).map((k) => ({
        label: DOC_THEMES[k].label, action: () => setPage({ theme: k }), isActive: () => state.page.theme === k })) },
    ] },
  ] },
  { id: 'refs', label: $L('Références'), groups: [
    { label: $L('Table des matières'), controls: [
      { type: 'button', label: $L('Table des matières'), icon: I.ListTree, size: 'large', action: () => {
        if (!headings(editor).length) toast($L('Astuce : appliquez les styles « Titre 1 », « Titre 2 »… à vos titres.'));
        run().insertTableOfContents().run();
      } },
    ] },
    { label: $L('Notes'), controls: [
      { type: 'button', label: $L('Insérer une note de bas de page'), icon: I.TextQuote, size: 'large', shortcut: 'Ctrl+Alt+F', action: () => insertFootnote() },
      { type: 'button', label: $L('Insérer une note de fin'), icon: I.ScrollText, size: 'large', shortcut: 'Ctrl+Alt+D', action: () => insertFootnote(true) },
    ] },
    { label: $L('Légendes et renvois'), icon: I.Captions, controls: [
      { type: 'menu', label: $L('Insérer une légende'), icon: I.Captions, size: 'large', items: CAPTIONS.map((c) => ({ label: c.label, action: () => run().insertCaption(c.label).run() })) },
      { type: 'button', label: $L('Renvoi'), icon: I.Milestone, size: 'large', action: () => crossRefDialog(editor, state.page) },
    ] },
    { label: $L('Citations et bibliographie'), icon: I.Quote, controls: [
      { type: 'button', label: $L('Insérer une citation'), icon: I.Quote, size: 'large', action: () => citationDialog(editor, () => state.page, setPage) },
      { type: 'button', label: $L('Gérer les sources'), icon: I.LibraryBig, size: 'large', action: () => sourcesDialog(() => state.page, setPage, () => computeFields(editor.state.doc, state.page).cited) },
      { type: 'button', label: $L('Bibliographie'), icon: I.BookMarked, size: 'large', action: () => { if (!state.page.sources?.length) toast($L('Ajoutez des sources avec « Insérer une citation » : la bibliographie se remplira toute seule.'), 5000); run().insertContent({ type: 'bibliography' }).run(); } },
    ] },
  ] },
  { id: 'mailings', label: $L('Publipostage'), groups: [
    { label: $L('Destinataires'), controls: [
      { type: 'button', label: $L('Choisir la liste'), icon: I.FileSpreadsheet, size: 'large', action: () => void merge.choose() },
      { type: 'button', label: $L('Destinataires'), icon: I.Users, size: 'large', isEnabled: () => !!merge.source, action: () => merge.recipients() },
    ] },
    { label: $L('Champs'), controls: [
      { type: 'menu', label: $L('Insérer un champ'), icon: I.TextCursorInput, size: 'large', get items() { return merge.fieldMenu(); } },
      { type: 'button', label: $L('Faire correspondre'), icon: I.ArrowLeftRight, size: 'large', isEnabled: () => !!merge.source, action: () => merge.match() },
    ] },
    { label: $L('Aperçu'), controls: [
      { type: 'button', label: $L('Aperçu des résultats'), icon: I.Eye, size: 'large', isEnabled: () => !!merge.source, isActive: () => merge.previewing, action: () => merge.togglePreview() },
      { type: 'button', label: $L('Destinataire précédent'), icon: I.ChevronLeft, isEnabled: () => !!merge.source, action: () => merge.step(-1) },
      { type: 'button', label: $L('Destinataire suivant'), icon: I.ChevronRight, isEnabled: () => !!merge.source, action: () => merge.step(1) },
    ] },
    { label: $L('Terminer'), controls: [
      { type: 'button', label: $L('Terminer et fusionner'), icon: I.Mails, size: 'large', isEnabled: () => !!merge.source, action: () => merge.finish() },
    ] },
  ] },
  { id: 'review', label: $L('Révision'), groups: [
    { label: $L('Commentaires'), controls: [
      { type: 'button', label: $L('Nouveau commentaire'), icon: I.MessageSquarePlus, size: 'large', shortcut: 'Ctrl+Alt+M', action: () => void review.newComment() },
      { type: 'menu', label: $L('Supprimer'), icon: I.MessageSquareX, items: [
        { label: $L('Supprimer ce commentaire'), action: () => review.deleteComment() }, { label: $L('Supprimer tous les commentaires'), action: () => review.deleteAllComments() }] },
      { type: 'button', label: $L('Commentaire précédent'), icon: I.ChevronLeft, action: () => review.stepComment(-1) },
      { type: 'button', label: $L('Commentaire suivant'), icon: I.ChevronRight, action: () => review.stepComment(1) },
      { type: 'button', label: $L('Afficher les commentaires'), icon: I.MessagesSquare, size: 'large', isActive: () => review.isOpen, action: () => review.toggle('comments') },
    ] },
    { label: $L('Suivi'), controls: [
      { type: 'button', label: $L('Suivi des modifications'), icon: I.FilePen, size: 'large', shortcut: $L('Ctrl+Maj+E'), isActive: () => state.track, action: () => void toggleTrack() },
      { type: 'select', label: $L('Affichage des marques'), width: 170, options: [{ value: 'all', label: $L('Toutes les marques') }, { value: 'final', label: $L('Sans marque (final)') }, { value: 'original', label: 'Original' }],
        getValue: () => markup, onChange: (v) => setMarkup(v as Markup) },
      { type: 'button', label: $L('Liste des modifications'), icon: I.ListTree, showLabel: true, action: () => review.toggle('changes') },
    ] },
    { label: $L('Modifications'), controls: [
      { type: 'button', label: $L('Accepter'), icon: I.Check, size: 'large', action: () => review.resolve(true) },
      { type: 'button', label: $L('Refuser'), icon: I.X, size: 'large', action: () => review.resolve(false) },
      { type: 'button', label: $L('Modification précédente'), icon: I.ChevronLeft, action: () => review.stepChange(-1) },
      { type: 'button', label: $L('Modification suivante'), icon: I.ChevronRight, action: () => review.stepChange(1) },
      { type: 'menu', label: $L('Tout accepter ou refuser'), icon: I.ListChecks, items: [
        { label: $L('Accepter toutes les modifications'), action: () => review.resolveAll(true) }, { label: $L('Refuser toutes les modifications'), action: () => review.resolveAll(false) }] },
    ] },
    { label: $L('Comparer'), controls: [
      { type: 'button', label: $L('Comparer deux versions'), icon: I.GitCompare, size: 'large', action: () => void compareVersions() },
    ] },
    { label: $L('Vérification'), controls: [
      { type: 'button', label: $L('Faute suivante'), icon: I.SpellCheck2, size: 'large', shortcut: 'F7', action: spelling },
      { type: 'button', label: $L('Vérification automatique'), icon: I.SpellCheck, size: 'large', isActive: () => spell.enabled,
        action: () => { spell.setEnabled(!spell.enabled); toast(spell.enabled ? $L('Vérification orthographique activée.') : $L('Vérification orthographique désactivée.')); ribbon.update(); } },
      { type: 'button', label: $L('Correction automatique'), icon: I.WandSparkles, size: 'large', action: autocorrectDialog },
      { type: 'menu', label: $L('Langue'), icon: I.Languages, size: 'large', items: [
        { label: $L('Français'), action: () => setLang('fr'), isActive: () => state.lang === 'fr' },
        { label: $L('Anglais'), action: () => setLang('en'), isActive: () => state.lang === 'en' }] },
      { type: 'button', label: $L('Statistiques'), icon: I.ChartNoAxesColumn, size: 'large', action: () => statsDialog(editor) },
      { type: 'button', label: $L('Vérifier l’accessibilité'), icon: I.PersonStanding, size: 'large', action: () => accessibilityDialog(() => checkDocument(editor)) },
    ] },
  ] },
  { id: 'view', label: $L('Affichage'), groups: [
    { label: $L('Affichages'), controls: [
      { type: 'button', label: 'Page', icon: I.FileText, size: 'large', isActive: () => state.mode === 'page', action: () => setMode('page') },
      { type: 'button', label: $L('Côte à côte'), icon: I.BookOpen, size: 'large', isActive: () => state.mode === 'side', action: () => setMode('side') },
      { type: 'button', label: 'Mobile', icon: I.Smartphone, size: 'large', isActive: () => state.mode === 'mobile', action: () => setMode('mobile') },
    ] },
    { label: $L('Afficher'), controls: [
      { type: 'button', label: $L('Règle'), icon: I.Ruler, size: 'large', isActive: () => !!rulers?.visible, action: () => { rulers?.toggle(); ribbon.update(); } },
      { type: 'button', label: $L('Volet de navigation'), icon: I.PanelLeft, size: 'large', shortcut: 'Ctrl+F', isActive: () => nav.isOpen, action: () => nav.toggle() },
      { type: 'button', label: $L('Réduire le ruban'), icon: I.ChevronsUp, size: 'large', shortcut: 'Ctrl+F1', action: toggleRibbon },
    ] },
    { label: 'Zoom', controls: [
      { type: 'button', label: $L('Zoom arrière'), icon: I.ZoomOut, size: 'large', action: () => setZoom(state.zoom - 0.1) },
      { type: 'button', label: pct(100), icon: I.Search, size: 'large', action: () => setZoom(1) },
      { type: 'button', label: $L('Zoom avant'), icon: I.ZoomIn, size: 'large', action: () => setZoom(state.zoom + 0.1) },
      { type: 'button', label: $L('Largeur de la page'), icon: I.MoveHorizontal, size: 'large', action: () => fit() },
    ] },
    { label: $L('Apparence'), controls: [
      { type: 'menu', label: $L('Thème'), icon: I.SunMoon, size: 'large', items: ([['auto', $L('Automatique (système)')], ['light', $L('Clair')], ['dark', $L('Sombre')]] as const)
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
const words = h('button', { title: $L('Statistiques'), onclick: () => statsDialog(editor) });
const langBtn = h('button', { title: $L('Langue de vérification'), onclick: () => setLang(state.lang === 'fr' ? 'en' : 'fr') });
const zoomLabel = h('button', { title: $L('Revenir à 100 %'), onclick: () => setZoom(1) });
const zoomRange = h('input', { type: 'range', min: '30', max: '300', step: '10', 'aria-label': 'Zoom',
  oninput: () => setZoom(Number(zoomRange.value) / 100) });
const viewBtn = (mode: ViewMode, ic: IconNode, label: string) => {
  const b = h('button', { class: 'view-btn', title: label, 'aria-label': label, onclick: () => setMode(mode) }, icon(ic, 15));
  b.dataset.mode = mode;
  return b;
};
const viewBtns = [viewBtn('mobile', I.Smartphone, $L('Affichage mobile')), viewBtn('page', I.FileText, 'Page'), viewBtn('side', I.BookOpen, $L('Côte à côte'))];
const trackBtn = h('button', { class: 'st-track', title: $L('Suivi des modifications (Ctrl+Maj+E)'), onclick: () => void toggleTrack() });
shell.statusLeft.append(pageInfo, words, langBtn, trackBtn);
shell.statusRight.append(...viewBtns,
  h('button', { 'aria-label': $L('Zoom arrière'), onclick: () => setZoom(state.zoom - 0.1) }, '−'), zoomRange,
  h('button', { 'aria-label': $L('Zoom avant'), onclick: () => setZoom(state.zoom + 0.1) }, '+'), zoomLabel);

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
  zoomLabel.textContent = pct(Math.round(state.zoom * 100));
  rulers?.schedule();
}
/** Ajuste le zoom à la largeur de la fenêtre : une page, ou deux pages en côte à côte. */
function fit(): void {
  const g = paginator.geometry;
  const pad = parseFloat(getComputedStyle(scroller).paddingLeft) * 2 + 4;
  const w = paginator.widest, width = state.mode === 'side' ? Math.min(2, state.pages) * (w + g.gap) - g.gap : w;
  setZoom((scroller.clientWidth - pad) / width);
}
/** Recadre la page si elle ne tient plus en largeur (volet ouvert, fenêtre réduite), sans dépasser 100 %. */
function fitIfNeeded(): void {
  if (state.mode === 'side') { fit(); return; }
  // Un zoom choisi au-delà de 100 % est respecté.
  if (state.mode !== 'page' || state.zoom > 1) return;
  const pad = parseFloat(getComputedStyle(scroller).paddingLeft) * 2 + 4;
  const best = Math.min(1, (scroller.clientWidth - pad) / paginator.widest);
  if (Math.abs(best - state.zoom) > 0.01 && (state.zoom > best || state.zoom < 1)) setZoom(best);
}
function setMode(mode: ViewMode): void {
  if (mode === 'side' && state.page.columns > 1) toast($L('En côte à côte, les colonnes sont affichées sur une seule colonne.'));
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
  try {
    const c = editor.view.coordsAtPos(editor.state.selection.from);
    const r = pageEl.getBoundingClientRect(), z = state.zoom, x = (c.left - r.left) / z, y = (c.top - r.top) / z;
    const k = paginator.boxes.findIndex((b) => y >= b.py - 2 && y <= b.py + b.g.pageH + 2 && x >= b.px - 2 && x <= b.px + b.g.pageW + 2);
    return k < 0 ? 1 : k + 1;
  } catch { return 1; }
}
function updateStatus(): void {
  pageInfo.textContent = state.mode === 'mobile' ? $L('Affichage mobile') : $L('Page {0} sur {1}', currentPage(), state.pages);
  const n = editor.storage.characterCount.words();
  words.textContent = $L('{0} mot{1}', n.toLocaleString(locale), many(n) ? 's' : '');
  langBtn.textContent = state.lang === 'fr' ? $L('Français (France)') : $L('Anglais');
  trackBtn.textContent = $L('Suivi activé');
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
  return new Promise((resolve) => openDialog('Texte', h('p', {}, $L('Voulez-vous enregistrer les modifications apportées à « {0} » ?', state.name)), [
    { label: $L('Annuler'), action: () => resolve(false) },
    { label: $L('Ne pas enregistrer'), action: () => resolve(true) },
    { label: $L('Enregistrer'), primary: true, action: () => { save().then((ok) => resolve(ok)); } },
  ]));
}
function load(name: string, content: string | JSONContent, page: PageSettings = defaultPage(), handle?: unknown, format: SaveFormat = 'docx', libId?: string, track = false, rid?: string, password?: string): void {
  state.track = track;
  state.rid = rid;
  state.password = password;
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
interface DocRec { id: number; name: string; handle: unknown; libId?: string; rid?: string; password?: string; format: SaveFormat; dirty: boolean; page: PageSettings; lang: Lang; track?: boolean; merge?: MergeSource; pm?: EditorState; scroll: number }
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
  Object.assign(current, { name: state.name, handle: state.handle, libId: state.libId, rid: state.rid, password: state.password, format: state.format, dirty: state.dirty,
    page: state.page, lang: state.lang, track: state.track, merge: state.merge, pm: editor.state, scroll: scroller.scrollTop });
}
/** Affiche un autre document ouvert. */
function activate(d: DocRec, keepCurrent = true): void {
  if (d === current && keepCurrent) return;
  if (keepCurrent) stash();
  current = d;
  Object.assign(state, { name: d.name, handle: d.handle, libId: d.libId, rid: d.rid, password: d.password, format: d.format, dirty: d.dirty, page: d.page, track: !!d.track, merge: d.merge });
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
async function openData(name: string, data: ArrayBuffer, handle?: unknown, libId?: string, rid?: string): Promise<void> {
  const ext = name.toLowerCase().split('.').pop();
  // Déjà ouvert dans un onglet : on y va.
  const already = docs.find((d) => { const x = d === current ? state : d; return (libId && x.libId === libId) || (rid && x.rid === rid); });
  if (already) { activate(already); return; }
  const original = data, open = await files.unlock(name, data);
  if (!open) return;
  data = open.data;
  try {
    let warnings: string[] = [];
    if (ext === 'docx' || ext === 'odt' || ext === 'rtf') {
      const r = ext === 'docx' ? await readDocx(data) : ext === 'odt' ? await readOdt(data) : readRtf(data);
      warnings = r.warnings;
      targetTab();
      load(baseName(name), r.doc, r.page, handle, ext, libId, 'track' in r && !!r.track, rid || undefined, open.password);
      // Document relu à plusieurs : le volet s'ouvre sur ce qu'il y a à voir.
      if (hasReview(editor.state.doc) && !phone()) review.open(comments(editor.state.doc).length ? 'comments' : 'changes');
    } else {
      const r = await importToHtml(name, data);
      targetTab();
      load(baseName(name), r.html, defaultPage(), undefined, 'docx');
    }
    if (warnings.length) toast($L('Document ouvert. {0}.', warnings.join(' · ')), 6000);
    if (rid !== '') { const rec = current; void files.note({ name, handle, libId, rid }, original, 'open').then((r) => setRid(rec, r)); }
  } catch (e) {
    console.error(e);
    openDialog($L('Impossible d’ouvrir le fichier'), h('p', {}, $L('« {0} » n’a pas pu être lu. Il est peut-être endommagé ou protégé par un mot de passe.', name)));
  }
}
const docCss = () => `body{font-family:${FONT_STACKS[DOC_THEMES[state.page.theme].body]};max-width:800px;margin:2em auto;line-height:1.4}` +
  `h1,h2,h3{color:${DOC_THEMES[state.page.theme].color}}table{border-collapse:collapse}td,th{border:1px solid #999;padding:4px 8px}sup.fn-ref{color:#555}`;

/** Largeur du texte (px) d'après la page et les marges. */
const textWidthPx = () => ((state.page.landscape ? state.page.height : state.page.width) - state.page.margins.left - state.page.margins.right) * 96 / 25.4;

/** Suivi d'un document dans les récents, qu'il soit affiché ou dans un autre onglet. */
function setRid(rec: DocRec, rid: string | undefined): void { if (rec === current) state.rid = rid; else rec.rid = rid; }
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
    else if (format === 'rtf') blob = await toRtf(await flattenDocImages(flattenFields(json, state.page), textWidthPx()), state.page, toc, state.name);
    else if (format === 'txt') blob = new Blob([getText(editor.schema.nodeFromJSON(flattenFields(json, state.page, { notes: true })), { blockSeparator: '\n' })], { type: 'text/plain;charset=utf-8' });
    else blob = new Blob([htmlDocument(state.name, renderEquations(generateHTML(await flattenDocImages(flattenFields(json, state.page, { notes: true, math: true }), textWidthPx()), editor.extensionManager.extensions)), docCss())], { type: 'text/html;charset=utf-8' });
    if (format === 'docx' || format === 'odt') blob = await files.lock(blob, state.password);
  } catch (e) {
    console.error(e);
    toast($L('L’enregistrement a échoué.'));
    return false;
  }
  const native = format === 'docx' || format === 'odt' || format === 'rtf', rec = current;
  const track = (name: string, handle?: unknown) => { if (native) void files.note({ name, handle, libId: state.libId, rid: state.rid }, blob, 'save').then((r) => setRid(rec, r)); };
  const notice = files.lockNotice(format, state.password) || (format === 'odt' && hasReview(editor.state.doc) ? $L('Word ne lit pas le suivi des modifications dans un fichier .odt (LibreOffice, si). Pour Word, choisissez .docx.') : '');
  // iPad, iPhone, Android : pas d'écriture directe dans un fichier. Le document est gardé dans l'application ;
  // Ctrl+S le met à jour sans rien demander, « Enregistrer sous » en envoie une copie vers Fichiers.
  if (native && !canSaveInPlace()) {
    const update = !saveAs && format === state.format && state.libId;
    try {
      state.libId = await files.putLibrary(update ? state.libId : undefined, `${state.name}.${format}`, format, blob);
      state.format = format;
      state.dirty = false;
      scheduleDraft();
      docTabs.render();
    } catch (e) { console.error(e); }
    if (update) { track(`${state.name}.${format}`); toast(notice || $L('Enregistré sur cet appareil : {0}.{1}', state.name, format), notice ? 7000 : 3000); return true; }
  }
  const handle = native && !saveAs && format === state.format ? state.handle : undefined;
  const res = await saveFile(`${state.name}.${format}`, blob, TYPES[format], handle);
  if (!res) {
    if (native && state.libId && !state.dirty) track(`${state.name}.${format}`);
    if (native && state.libId && !state.dirty) toast($L('Gardé sur cet appareil (Fichier › Ouvrir). Aucune copie envoyée vers Fichiers.'), 5000);
    return !!(native && state.libId && !state.dirty);
  }
  if (native) {
    // « Enregistrer sous » : un autre fichier, donc un autre suivi.
    if (saveAs && canSaveInPlace()) state.rid = undefined;
    state.handle = res.handle;
    state.format = format;
    state.name = baseName(res.name);
    shell.setTitle(state.name);
    state.dirty = false;
    track(res.name, res.handle);
    scheduleDraft();
    docTabs.render();
  }
  toast(notice ? $L('Enregistré : {0}. {1}', res.name, notice) : flat ? $L('Enregistré : {0}. Ce format ne garde ni les commentaires ni le suivi : le fichier contient le texte final.', res.name) : $L('Enregistré : {0}', res.name), flat || notice ? 7000 : 3000);
  return true;
}
/** Pont vers l'application Android (MainActivity.kt) ; absent ailleurs. */
const android = (window as unknown as { TexteAndroid?: { takeFile(): string; print(title: string): void; quit?(): void } }).TexteAndroid;
function print(): void {
  toast($L('Pour un PDF, choisissez « Enregistrer au format PDF » comme imprimante.'), 5000);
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
  toast($L('Création des images…'));
  const prevMode = state.mode, prevZoom = state.zoom;
  state.mode = 'page';
  state.zoom = 1;
  paginator.run();
  try {
    const { blob, ext, multiple } = await pagesToImages(pageEl, paginator.boxes, format);
    await saveFile(`${state.name}${multiple ? ' - pages' : ''}.${ext}`, blob,
      { description: multiple ? $L('Archive ZIP') : 'Image', mime: multiple ? 'application/zip' : `image/${format}`, extensions: [`.${ext}`] });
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
async function writeDraft(): Promise<void> {
  clearTimeout(draftTimer);
  {
    const list = await Promise.all(docs.filter((d) => (d === current ? state.dirty : d.dirty)).map((d) => d === current
      ? files.sealDraft({ name: state.name, json: editor.getJSON(), page: state.page, lang: state.lang, format: state.format, track: state.track }, state.name, state.password)
      : files.sealDraft({ name: d.name, json: d.pm!.doc.toJSON() as JSONContent, page: d.page, lang: d.lang, format: d.format, track: d.track }, d.name, d.password)));
    return list.length ? store.set('texte.drafts', list) : store.remove('texte.drafts');
  }
}
/** L'application se ferme ou se met à jour : plus d'avertissement de fermeture. */
let leaving = false;

// ---------- Backstage (Fichier) ----------
const files = createFileKit({
  app: 'texte', icon: I.FileText,
  browseHint: isIOS() ? $L('App Fichiers : iPad, iCloud Drive, clé USB, dossiers synchronisés') : $L('Word, OpenDocument, RTF, texte ou page web'),
  emptyHint: $L('Les documents que vous ouvrez ou enregistrez apparaîtront ici.'),
  browse: () => void open(),
  open: openData,
  current: () => ({ name: state.name, rid: state.rid, password: state.password, dirty: state.dirty }),
  setPassword: (p) => { state.password = p; markDirty(); },
  snapshot: async () => {
    const format = state.format === 'odt' ? 'odt' : 'docx', json = editor.getJSON();
    return { format, blob: await (format === 'odt' ? toOdt : toDocx)(json, state.page, headings(editor), state.name, state.track) };
  },
});
function backstage(): void {
  const formatBtn = (label: string, desc: string, ic: IconNode, fn: () => void) =>
    h('button', { onclick: () => { close(); fn(); } }, icon(ic, 22), h('div', {}, label, h('small', {}, desc)));
  const items: BackstageItem[] = [
    { label: $L('Nouveau'), icon: I.FilePlus, panel: () => h('div', { class: 'bs-tiles' }, ...TEMPLATES.map((t) =>
      h('button', { class: 'bs-tile', onclick: () => { close(); newDoc(t.html); } },
        Object.assign(h('div', { class: 'bs-tile-preview' }), { innerHTML: t.html }), t.name))) },
    files.items.open,
    { label: $L('Enregistrer'), icon: I.Save, action: () => save() },
    { label: $L('Enregistrer sous'), icon: I.SaveAll, panel: () => h('div', { class: 'bs-list' },
      formatBtn($L('Document Word (.docx)'), $L('Recommandé : Word, LibreOffice, Google Docs, Pages…'), I.FileDown, () => save(true, 'docx')),
      formatBtn($L('Texte OpenDocument (.odt)'), $L('Format libre : LibreOffice, Collabora, OnlyOffice…'), I.FileDown, () => save(true, 'odt')),
      formatBtn($L('Texte enrichi (.rtf)'), $L('Compris par presque tous les logiciels de texte'), I.FileDown, () => save(true, 'rtf')),
      formatBtn($L('Page web (.html)'), $L('S’ouvre dans n’importe quel navigateur'), I.Globe, () => save(true, 'html')),
      formatBtn($L('Texte brut (.txt)'), $L('Le texte seul, sans mise en forme'), I.FileText, () => save(true, 'txt'))) },
    { label: $L('Exporter'), icon: I.FileOutput, panel: () => h('div', { class: 'bs-list' },
      formatBtn('PDF', $L('Choisissez « Enregistrer au format PDF » comme imprimante'), I.FileType, print),
      formatBtn($L('Images PNG'), $L('Une image par page (archive .zip s’il y a plusieurs pages)'), I.Image, () => exportImages('png')),
      formatBtn($L('Images JPEG'), $L('Plus légères, idéales pour partager sur les réseaux'), I.Image, () => exportImages('jpeg'))) },
    files.items.protect,
    files.items.versions,
    { label: $L('Imprimer'), icon: I.Printer, action: print },
    { label: $L('Fermer'), icon: I.X, action: () => void closeDoc() },
    { label: $L('Quitter Texte'), icon: I.Power, action: quit },
    { label: 'Options', icon: I.Settings, panel: () => h('div', { class: 'bs-list' },
      ...([['auto', $L('Automatique (comme le système)')], ['light', $L('Clair')], ['dark', $L('Sombre')]] as const).map(([v, l]) =>
        h('button', { class: getTheme() === v ? 'active' : '', 'aria-pressed': String(getTheme() === v), onclick: () => { applyUiTheme(v); close(); } }, icon(I.SunMoon, 22), h('div', {}, $L('Thème : {0}', l)))),
      ...langButtons(keepWork),
      formatBtn($L('Correction automatique'), $L('Guillemets, espaces insécables, majuscules, vos remplacements'), I.WandSparkles, autocorrectDialog),
      formatBtn($L('Votre nom'), authorName() ? $L('{0} (commentaires et modifications suivies)', authorName()) : $L('Pour les commentaires et les modifications suivies'), I.UserPen, () => void askAuthor(true))) },
    { label: $L('Aide'), icon: I.Keyboard, panel: () => h('div', { class: 'bs-list' },
      formatBtn($L('Raccourcis clavier'), $L('Les mêmes que Word (F1) ; ⌘ à la place de Ctrl sur iPad'), I.Keyboard, shortcutsDialog),
      formatBtn($L('Rechercher une commande'), $L('Tapez ce que vous voulez faire dans le champ Rechercher (Alt+Q)'), I.Search, () => cmdSearch.focus())) },
    { label: $L('À propos'), icon: I.Info, panel: () => h('div', { class: 'bs-note' },
      h('p', {}, $L('Texte 0.4 — fait partie de la suite libre Texte, Tableur et Diapo.')),
      h('p', {}, $L('Logiciel libre sous licence MPL-2.0. Fonctionne entièrement hors ligne : aucune donnée ne quitte votre appareil, aucune télémétrie, aucun compte.')),
      h('p', {}, $L('Composants libres : Tiptap/ProseMirror, docx, JSZip, Hunspell, dictionnaires Grammalecte, polices Carlito, Caladea, Arimo, Tinos et Cousine.'))) },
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
  openDialog($L('Document prêt'), h('p', {}, $L('« {0} » est prêt. Touchez le bouton, puis choisissez « Enregistrer dans Fichiers ».', name)), [
    { label: $L('Annuler') },
    { label: $L('Enregistrer dans Fichiers'), primary: true, action: () => { done = true; run().then(() => resolve(true), () => resolve(false)); } },
  ], () => { if (!done) resolve(false); });
}));
persistStorage();
offerInstall('Texte');
/** Avant un rechargement : le travail en cours est gardé et retrouvé ensuite. */
async function keepWork(): Promise<void> { await writeDraft(); leaving = true; }
offerUpdates('Texte', keepWork);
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
  find: () => nav.open(), replace: () => findReplaceDialog(editor, true), link: setLink, footnote: () => insertFootnote(), endnote: () => insertFootnote(true), equation: () => insertEquation(editor),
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
  synonyms: lang === 'fr' ? {
    casse: ['majuscule', 'minuscule', 'capitale'], aligner: ['alignement'], centrer: ['alignement', 'milieu'], justifier: ['alignement'],
    gras: ['bold', 'epais'], 'numero de page': ['pagination'], 'note de bas de page': ['renvoi', 'reference'],
    'saut de page': ['nouvelle page'], rechercher: ['trouver', 'chercher'], remplacer: ['changer', 'chercher'],
    faute: ['orthographe', 'correcteur'], verification: ['orthographe', 'correcteur', 'fautes'], tableau: ['grille', 'cellule'],
    images: ['photo', 'illustration'], signature: ['signer'], 'en-tete': ['haut de page', 'entete'], 'pied de page': ['bas de page'],
    interligne: ['espacement'], surlignage: ['fluo', 'surligneur'], dessiner: ['crayon', 'stylo', 'main levee'],
    'volet de navigation': ['plan', 'titres', 'recherche'], marges: ['bord'], orientation: ['paysage', 'portrait'],
  } : {
    case: ['uppercase', 'lowercase', 'capitals'], align: ['alignment'], center: ['alignment', 'middle'], centre: ['alignment', 'middle'], justify: ['alignment'],
    bold: ['heavy', 'strong'], 'page number': ['numbering'], footnote: ['reference', 'note'], 'page break': ['new page'],
    find: ['search', 'look'], replace: ['change', 'search'], mistake: ['spelling', 'proofing', 'typo', 'error'], checking: ['spelling', 'proofing', 'typo', 'mistakes'], table: ['grid', 'cell'],
    picture: ['photo', 'image', 'illustration'], signature: ['sign'], header: ['top of page'], footer: ['bottom of page'],
    'line spacing': ['leading'], highlight: ['marker', 'fluorescent'], draw: ['pencil', 'pen', 'freehand', 'ink'],
    navigation: ['outline', 'headings', 'search'], margins: ['edge', 'border'], orientation: ['landscape', 'portrait'],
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
    openDialog($L('Impossible d’ouvrir le fichier'), h('p', {}, $L('Le document reçu n’a pas pu être lu. Enregistrez-le d’abord dans Fichiers, puis ouvrez-le depuis Fichier › Ouvrir.')));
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
  const drafts = await files.openDrafts<Draft>((await store.get<Draft[]>('texte.drafts')) ?? (legacy ? [legacy] : []));
  if (legacy) store.remove('texte.draft');
  if (drafts.length) {
    // Documents non enregistrés lors de la dernière fermeture : chacun revient dans son onglet.
    drafts.forEach((draft, i) => {
      if (i) targetTab();
      load(draft.name, draft.json ?? draft.html ?? '<p></p>', normalizePage(draft.page), undefined, draft.format ?? 'docx', undefined, !!draft.track, undefined, draft.password);
      if (draft.lang && draft.lang !== state.lang) setLang(draft.lang);
      state.dirty = true;
    });
    docTabs.render();
    toast(drafts.length > 1 ? $L('{0} documents non enregistrés ont été récupérés.', drafts.length) : $L('Votre dernier document non enregistré a été récupéré.'), 4000);
  } else load(state.name, '<p></p>');
  if (state.mode === 'page' && innerWidth < 900) fit(); else setZoom(1);
  await document.fonts.ready;
  paginator.run();
  // Application Android lancée par « Ouvrir avec Texte » ou « Partager ».
  await receiveAndroidFile();
  await receiveSystemFiles((f) => openData(f.name, f.data, f.handle), (name) => toast($L('« {0} » n’a pas pu être lu.', name)));
})();

// Pour les tests automatisés et le débogage.
Object.assign(window as object, { __texte: { merge, editor, paginator, state, MM_PX, docs } });
