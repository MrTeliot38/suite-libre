// Tableur : application principale (ruban, barre de formule, grille, onglets de feuilles et de classeurs, fichiers).
// SPDX-License-Identifier: MPL-2.0
import { $L, $LX, currency, dec, lang, many, pct } from '@suite/ui/i18n';
import '@suite/ui';
import './fonts';
import './tableur.css';
import { rove, accessibilityDialog, announce, Shell, Ribbon, h, icon, openBackstage, openDialog, askText, toast, applyTheme, getTheme, APP_COLORS, createCommandSearch,
  offerInstall, offerUpdates, quitApp, DocTabs, openMenu, displayPicture, pictureStyle, type RibbonTab, type BackstageItem, type IconNode, langButtons, createFileKit } from '@suite/ui';
import { receiveSystemFiles, openFile, saveFile, store, canSaveInPlace, setGestureFallback, persistStorage, isIOS, type FileType } from '@suite/platform';
import * as I from 'lucide';
import { SpellEngine, spellDialog, type SpellUnit } from '@suite/spell';
import { Sheet, Workbook, nameProblem, norm, colName, cellName, parseCellName, rangeName, type Range, type Style, type Cell } from './model';
import { SpreadDoc, type Selection } from './doc';
import { Grid, fontStack } from './grid';
import { ACCOUNTING, DATE_CODE, LONG_DATE_CODE, MONEY, formatValue, editValue, generalNumber, todaySerial, nowSerial, isDateFormat } from './numfmt';
import { localName, quoteSheet } from './formula';
import { readXlsx, writeXlsx, type ReadResult } from './xlsx';
import { readOds, writeOds } from './ods';
import { readCsv, writeCsv } from './csv';
import { checkWorkbook, describeSelection } from './a11y-check';
import { toData, fromData, type WorkbookData } from './persist';
import { TEMPLATES } from './templates';
import { FUNC_HELP } from './funchelp';
import { formatCellsDialog, findDialog, insertFunctionDialog, sortDialog, shortcutsDialog } from './dialogs';
import { createPictureTools } from './picture-tools';
import { toggleFilter, filterPopup, listPopup, validateInput, validationDialog, condMenuItems, condManager, chartDialog, insertImage, noteDialog } from './features';
import type { ChartKind } from './model';
import { pivotDialog } from './pivot-ui';
import { evalCond, type CondLook } from './cond';
import { chartData, renderChart } from './charts';
import { sparkSvg, sparkValues } from './sparks';
import { defineNameDialog, namesDialog, namesFromSelection, protectDialog, sparkDialog, splitDialog } from './sheet-tools';

type SaveFormat = 'xlsx' | 'ods' | 'csv';
const TYPES: Record<SaveFormat, FileType> = {
  xlsx: { description: $L('Classeur Excel'), mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', extensions: ['.xlsx'] },
  ods: { description: $L('Classeur OpenDocument'), mime: 'application/vnd.oasis.opendocument.spreadsheet', extensions: ['.ods'] },
  csv: { description: $L('CSV (séparateur point-virgule)'), mime: 'text/csv', extensions: ['.csv'] },
};
const OPENABLE: FileType[] = [{ description: $L('Classeurs'), mime: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  extensions: ['.xlsx', '.xlsm', '.ods', '.csv', '.tsv', '.txt'] }];
const baseName = (n: string) => n.replace(/\.[^.]+$/, '');

// ---------- Documents ouverts ----------
interface DocRec {
  id: number; name: string; handle?: unknown; libId?: string; rid?: string; password?: string; format: SaveFormat; dirty: boolean; doc: SpreadDoc;
  views: WeakMap<Sheet, { sel: Selection; top: number; left: number }>; zoom: number;
}
let nextId = 1, counter = 1;
const docs: DocRec[] = [];
let cur: DocRec;
let showFormulas = false;
/** Pont vers l'application Android (MainActivity.kt) ; absent ailleurs. */
const android = (window as unknown as { TableurAndroid?: { quit?(): void; takeFile?(): string; print?(title: string): void } }).TableurAndroid;

const shell = new Shell({
  appName: 'Tableur', badge: 'Ta', accent: APP_COLORS.tableur,
  quickActions: { save: () => void save(), undo: () => undo(), redo: () => redo() },
  onRename: (name) => { cur.name = name; shell.setTitle(name); markDirty(); },
});

// ---------- Barre de formule ----------
const nameBox = h('input', { class: 'name-box', 'aria-label': $L('Zone Nom : cellule active, ou adresse à atteindre'), spellcheck: 'false', autocomplete: 'off' }) as HTMLInputElement;
const formulaInput = h('textarea', { class: 'fbar-input', rows: '1', spellcheck: 'false', autocapitalize: 'off', autocomplete: 'off', 'aria-label': $L('Barre de formule') }) as HTMLTextAreaElement;
const fbarCancel = h('button', { class: 'fbar-btn', title: $L('Annuler (Échap)'), 'aria-label': $L('Annuler la saisie'), onmousedown: (e: Event) => e.preventDefault(), onclick: () => grid.cancelEdit() }, icon(I.X, 16));
const fbarOk = h('button', { class: 'fbar-btn', title: $L('Entrer (Entrée)'), 'aria-label': $L('Valider la saisie'), onmousedown: (e: Event) => e.preventDefault(), onclick: () => grid.commitEdit() }, icon(I.Check, 16));
const fbarFx = h('button', { class: 'fbar-btn fx', title: $L('Insérer une fonction'), 'aria-label': $L('Insérer une fonction'), onmousedown: (e: Event) => e.preventDefault(), onclick: () => insertFunction() }, h('i', {}, 'fx'));
const fbarExpand = h('button', { class: 'fbar-btn', title: $L('Agrandir la barre de formule'), 'aria-label': $L('Agrandir la barre de formule'),
  onclick: () => { fbar.classList.toggle('tall'); } }, icon(I.ChevronDown, 16));
const fbar = h('div', { class: 'fbar' }, nameBox, h('div', { class: 'fbar-btns' }, fbarCancel, fbarOk, fbarFx), formulaInput, fbarExpand);

// Premier classeur, vierge (remplacé par un brouillon ou un fichier ouvert au démarrage).
cur = makeDoc(new Workbook(), $L('Classeur{0}', counter++));
docs.push(cur);

const grid = new Grid({
  doc: () => cur.doc,
  onSelect: () => updateUI(),
  onContextMenu: (x, y, area) => contextMenu(x, y, area),
  onError: (m) => openDialog('Tableur', h('p', {}, m)),
  showFormulas: () => showFormulas,
  onFilterButton: (c, anchor) => { if (grid.edit && !grid.commitEdit()) return; filterPopup(cur.doc, c, anchor, currentRegion); },
  onListButton: (r, c, anchor) => listPopup(cur.doc, r, c, anchor, () => grid.el.focus()),
  validate: (r, c, text) => validateInput(cur.doc, r, c, text, () => { grid.cancelEdit(); grid.el.focus(); }, () => grid.focusEditor()),
  onLocked: () => lockedMessage(),
  onChartSelect: () => ribbon.update(),
  onChartEdit: (id) => { const ch = cur.doc.sheet.charts.find((x) => x.id === id); if (ch) chartDialog(cur.doc, currentRegion, ch); },
}, formulaInput);

// ---------- Onglets des feuilles ----------
const sheetList = h('div', { class: 'sheet-tabs', role: 'tablist', 'aria-label': $L('Feuilles du classeur') });
const sheetBar = h('div', { class: 'sheet-bar' },
  h('button', { class: 'sheet-add', title: $L('Nouvelle feuille (Maj+F11)'), 'aria-label': $L('Nouvelle feuille'), onclick: () => addSheet() }, icon(I.Plus, 16)),
  sheetList);
function renderSheets(): void {
  const d = cur.doc;
  const hadFocus = sheetList.contains(document.activeElement);
  sheetList.replaceChildren(...d.wb.sheets.map((s, i) => {
    let press = 0;
    const tab = h('button', {
      class: `sheet-tab${i === d.active ? ' active' : ''}`, role: 'tab', 'aria-selected': String(i === d.active), tabindex: i === d.active ? '0' : '-1',
      onclick: () => setSheet(i),
      ondblclick: () => renameSheet(i),
      oncontextmenu: (e: Event) => { e.preventDefault(); setSheet(i); sheetMenu(tab, i); },
      onpointerdown: (e: Event) => { if ((e as PointerEvent).pointerType === 'touch') press = window.setTimeout(() => { setSheet(i); sheetMenu(tab, i); }, 550); },
      onpointerup: () => clearTimeout(press), onpointercancel: () => clearTimeout(press), onpointerleave: () => clearTimeout(press),
    }, s.protect ? icon(I.Lock, 12) : null, s.name);
    if (s.protect) tab.title = $L('Feuille protégée');
    return tab;
  }));
  if (hadFocus) sheetList.querySelector<HTMLElement>('.sheet-tab.active')?.focus();
  sheetList.querySelector('.sheet-tab.active')?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
}
// Clavier : flèches d'une feuille à l'autre ; Maj+F10 ou la touche Menu ouvre le menu de la feuille.
rove(sheetList, { selector: '.sheet-tab' });
function sheetMenu(anchor: HTMLElement, i: number): void {
  const d = cur.doc;
  openMenu(anchor, [
    { label: $L('Insérer une feuille'), action: () => addSheet(i + 1) },
    { label: $L('Renommer'), action: () => renameSheet(i) },
    { label: $L('Dupliquer'), action: () => { saveView(); d.duplicateSheet(i); afterSheetChange(); } },
    ...(i > 0 ? [{ label: $L('Déplacer vers la gauche'), action: () => { saveView(); d.moveSheet(i, i - 1); afterSheetChange(); } }] : []),
    ...(i < d.wb.sheets.length - 1 ? [{ label: $L('Déplacer vers la droite'), action: () => { saveView(); d.moveSheet(i, i + 1); afterSheetChange(); } }] : []),
    ...(d.wb.sheets.length > 1 ? [{ label: $L('Supprimer'), action: () => deleteSheet(i) }] : []),
  ]);
}
function saveView(): void {
  const s = cur.doc.sheet;
  const sc = grid.el.querySelector('.grid-scroll') as HTMLElement;
  cur.views.set(s, { sel: structuredClone(cur.doc.sel), top: sc.scrollTop, left: sc.scrollLeft });
}
function restoreView(): void {
  const v = cur.views.get(cur.doc.sheet);
  const sc = grid.el.querySelector('.grid-scroll') as HTMLElement;
  cur.doc.sel = v ? structuredClone(v.sel) : { r: 0, c: 0, range: { r1: 0, c1: 0, r2: 0, c2: 0 } };
  grid.marquee = null;
  grid.refresh();
  sc.scrollTop = v?.top ?? 0;
  sc.scrollLeft = v?.left ?? 0;
}
function setSheet(i: number): void {
  const d = cur.doc;
  if (i === d.active || i < 0 || i >= d.wb.sheets.length) return;
  if (grid.edit && !grid.commitEdit()) return;
  saveView();
  grid.selectChart(null);
  d.active = i;
  restoreView();
  updateUI();
}
function afterSheetChange(): void { restoreView(); updateUI(); }
function addSheet(at?: number): void { if (grid.edit && !grid.commitEdit()) return; saveView(); cur.doc.addSheet(at); afterSheetChange(); }
async function renameSheet(i: number): Promise<void> {
  const name = await askText($L('Renommer la feuille'), $L('Nom de la feuille :'), cur.doc.wb.sheets[i].name);
  if (name === null) return;
  const err = cur.doc.renameSheet(i, name);
  if (err) openDialog($L('Renommer la feuille'), h('p', {}, err));
}
function deleteSheet(i: number): void {
  const s = cur.doc.wb.sheets[i];
  const go = () => { saveView(); cur.doc.deleteSheet(i); afterSheetChange(); };
  if (!s.cells.size) { go(); return; }
  openDialog($L('Supprimer la feuille'), h('p', {}, $L('La feuille « {0} » et son contenu seront supprimés. Vous pourrez revenir en arrière avec Annuler (Ctrl+Z).', s.name)), [
    { label: $L('Annuler') }, { label: $L('Supprimer'), primary: true, action: go },
  ]);
}

// ---------- Barre d'état ----------
const modeEl = h('span', { class: 'st-mode' }, $L('Prêt'));
const statsEl = h('span', { class: 'st-stats' });
const zoomLabel = h('button', { class: 'st-zoom', title: 'Zoom', onclick: () => zoomMenu(zoomLabel) }, pct(100));
shell.statusLeft.append(modeEl);
shell.statusRight.append(statsEl,
  h('button', { class: 'st-btn', title: $L('Zoom arrière'), 'aria-label': $L('Zoom arrière'), onclick: () => setZoom(grid.zoom - 0.1) }, icon(I.Minus, 14)),
  zoomLabel,
  h('button', { class: 'st-btn', title: $L('Zoom avant'), 'aria-label': $L('Zoom avant'), onclick: () => setZoom(grid.zoom + 0.1) }, icon(I.Plus, 14)));
function zoomMenu(anchor: HTMLElement): void {
  openMenu(anchor, [50, 75, 100, 125, 150, 200].map((z) => ({ label: pct(z), action: () => setZoom(z / 100), isActive: () => Math.round(grid.zoom * 100) === z })));
}
function setZoom(z: number): void { grid.setZoom(z); cur.zoom = grid.zoom; zoomLabel.textContent = pct(Math.round(grid.zoom * 100)); }
grid.el.addEventListener('zoom', () => { cur.zoom = grid.zoom; zoomLabel.textContent = pct(Math.round(grid.zoom * 100)); });

/** Somme, moyenne et nombre de la sélection (comme la barre d'état d'Excel). */
function selectionStats(): string {
  const g = norm(cur.doc.sel.range);
  if (g.r1 === g.r2 && g.c1 === g.c2) return '';
  const s = cur.doc.sheet;
  let n = 0, count = 0, sum = 0;
  let fmt: string | undefined;
  const visit = (cell: Cell) => {
    if (cell.v === null || cell.v === '') return;
    count++;
    if (typeof cell.v === 'number') { n++; sum += cell.v; fmt ??= cell.s?.fmt; }
  };
  if ((g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1) > 20000) {
    for (const [k, cell] of s.cells) { const r = Math.floor(k / 16384), c = k % 16384; if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) visit(cell); }
  } else for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) { const cell = s.get(r, c); if (cell) visit(cell); }
  if (!count) return '';
  const show = (v: number) => (fmt && !fmt.includes('%') ? formatValue(v, fmt).text : generalNumber(parseFloat(v.toPrecision(12))));
  return n ? $L('Moyenne : {0}   Nb : {1}   Somme : {2}', show(sum / n), count, show(sum)) : $L('Nb : {0}', count);
}

// ---------- Mise à jour de l'interface ----------
function updateUI(): void {
  const d = cur.doc;
  nameBox.value = document.activeElement === nameBox ? nameBox.value : grid.selectionName();
  if (!grid.edit) formulaInput.value = grid.cellEditText(d.sel.r, d.sel.c);
  fbar.classList.toggle('editing', !!grid.edit);
  modeEl.textContent = grid.edit ? (grid.edit.mode === 'enter' ? $L('Entrer') : $L('Modifier')) : $L('Prêt');
  statsEl.textContent = selectionStats();
  // La grille est dessinée : la cellule active est dite par une annonce.
  if (!grid.edit && document.activeElement === grid.el) announce(describeSelection(d));
  ribbon.update();
  renderSheets();
  docTabs.render();
}
const activeStyle = (): Style => cur.doc.sheet.get(cur.doc.sel.r, cur.doc.sel.c)?.s ?? {};
const setStyle = (patch: Partial<Style> | ((s: Style) => Partial<Style>), label?: string) => { if (grid.edit && !grid.commitEdit()) return; cur.doc.style(cur.doc.sel.range, patch, label); };
const toggle = (k: 'bold' | 'italic' | 'underline' | 'strike' | 'wrap') => { const on = !activeStyle()[k]; setStyle(() => ({ [k]: on || undefined })); };

// ---------- Documents ----------
function makeDoc(wb: Workbook, name: string, format: SaveFormat = 'xlsx', handle?: unknown, libId?: string): DocRec {
  const doc = new SpreadDoc(wb);
  const rec: DocRec = { id: nextId++, name, handle, libId, format, dirty: false, doc, views: new WeakMap(), zoom: 1 };
  doc.onProtected = () => { if (rec === cur) { grid.refresh(); lockedMessage(); } };
  doc.onChange = () => { if (rec === cur) { grid.refresh(); updateUI(); } rec.dirty = true; scheduleDraft(); docTabs.render(); };
  return rec;
}
let lockedAt = 0;
function lockedMessage(): void {
  if (Date.now() - lockedAt < 1500) return;
  lockedAt = Date.now();
  toast($L('Cette feuille est protégée : seules les cellules déverrouillées peuvent être modifiées (Révision › Ôter la protection).'), 4500);
}
function markDirty(): void { cur.dirty = true; scheduleDraft(); docTabs.render(); }
function activate(d: DocRec): void {
  if (cur === d) return;
  if (grid.edit && !grid.commitEdit()) return;
  if (cur) saveView();
  cur = d;
  shell.setTitle(d.name);
  grid.setZoom(d.zoom);
  zoomLabel.textContent = pct(Math.round(d.zoom * 100));
  restoreView();
  updateUI();
}
const pristine = () => cur && !cur.dirty && !cur.handle && !cur.libId && cur.doc.wb.sheets.length === 1 && !cur.doc.sheet.cells.size;
/** Ouvre un classeur dans un onglet (l'onglet actuel s'il est vierge). */
function show(rec: DocRec, active = 0): void {
  rec.doc.active = Math.min(active, rec.doc.wb.sheets.length - 1);
  if (pristine()) docs.splice(docs.indexOf(cur), 1, rec); else docs.push(rec);
  const old = cur;
  cur = undefined as unknown as DocRec;
  if (old && docs.includes(old)) { cur = old; saveView(); }
  cur = rec;
  shell.setTitle(rec.name);
  grid.setZoom(rec.zoom);
  zoomLabel.textContent = pct(Math.round(rec.zoom * 100));
  restoreView();
  updateUI();
}
function newDoc(wb = new Workbook(), name = $L('Classeur{0}', counter++)): void { if (grid.edit && !grid.commitEdit()) return; show(makeDoc(wb, name)); }
async function confirmDiscard(d: DocRec): Promise<boolean> {
  if (!d.dirty) return true;
  return new Promise((resolve) => openDialog('Tableur', h('p', {}, $L('Voulez-vous enregistrer les modifications apportées à « {0} » ?', d.name)), [
    { label: $L('Annuler'), action: () => resolve(false) },
    { label: $L('Ne pas enregistrer'), action: () => resolve(true) },
    { label: $L('Enregistrer'), primary: true, action: () => { save().then(resolve); } },
  ]));
}
async function closeDoc(d: DocRec = cur): Promise<void> {
  activate(d);
  if (!(await confirmDiscard(d))) return;
  const i = docs.indexOf(d);
  docs.splice(i, 1);
  if (docs.length) { cur = undefined as unknown as DocRec; activate(docs[Math.min(i, docs.length - 1)]); }
  else { cur = undefined as unknown as DocRec; show(makeDoc(new Workbook(), $L('Classeur{0}', counter++))); }
  scheduleDraft();
}
const docTabs = new DocTabs({
  tabs: () => docs.map((d) => ({ id: d.id, name: d.name, dirty: d.dirty, active: d === cur })),
  select: (id) => { const d = docs.find((x) => x.id === id); if (d) activate(d); },
  close: (id) => { const d = docs.find((x) => x.id === id); if (d) void closeDoc(d); },
  add: () => newDoc(),
});
shell.tabsSlot.append(docTabs.el);
shell.root.classList.add('has-tabs');

async function open(): Promise<void> {
  const f = await openFile(OPENABLE);
  if (f) await openData(f.name, f.data, f.handle);
}
async function openData(name: string, data: ArrayBuffer, handle?: unknown, libId?: string, rid?: string): Promise<void> {
  const already = docs.find((d) => (libId && d.libId === libId) || (rid && d.rid === rid));
  if (already) { activate(already); return; }
  const ext = name.toLowerCase().split('.').pop() ?? '';
  try {
    let r: ReadResult;
    let format: SaveFormat = 'xlsx';
    if (ext === 'xls') {
      openDialog($L('Format non pris en charge'), h('p', {}, $L('« {0} » est un ancien classeur Excel (.xls, avant 2007). Ouvrez-le dans Excel ou LibreOffice et enregistrez-le en .xlsx ou .ods.', name)));
      return;
    }
    const original = data, open = await files.unlock(name, data);
    if (!open) return;
    data = open.data;
    if (ext === 'ods') { r = await readOds(data); format = 'ods'; }
    else if (ext === 'csv' || ext === 'tsv' || ext === 'txt') { r = readCsv(data, baseName(name)); format = 'csv'; }
    else r = await readXlsx(data);
    const rec = makeDoc(r.wb, baseName(name), format, format === 'csv' ? undefined : handle, libId);
    if (format === 'csv') rec.handle = handle;
    rec.password = open.password;
    rec.rid = rid || undefined;
    show(rec, r.active);
    if (rid !== '') void files.note({ name, handle, libId, rid }, original, 'open').then((x) => { rec.rid = x; });
    const w = r.warnings.filter((x) => !x.startsWith($L('séparateur')));
    if (w.length) toast($L('Classeur ouvert : {0}.', w.join(' · ')), 6000);
  } catch (e) {
    console.error(e);
    openDialog($L('Impossible d’ouvrir le fichier'), h('p', {}, $L('« {0} » n’a pas pu être lu. Il est peut-être endommagé ou protégé par un mot de passe.', name)));
  }
}

async function save(saveAs = false, format: SaveFormat = cur.format): Promise<boolean> {
  if (grid.edit && !grid.commitEdit()) return false;
  const d = cur;
  let blob: Blob;
  try {
    if (format === 'xlsx') blob = await writeXlsx(d.doc.wb, d.doc.active);
    else if (format === 'ods') {
      blob = await writeOds(d.doc.wb);
      if (d.doc.wb.sheets.some((s) => s.protect?.odf)) toast($L('Excel n’ouvre pas les fichiers .ods dont une feuille a un mot de passe (LibreOffice, si). Pour Excel, choisissez .xlsx.'), 6000);
    }
    else {
      blob = writeCsv(d.doc.sheet, lang === 'fr' ? ';' : ',');
      if (d.doc.wb.sheets.length > 1) toast($L('Le format CSV ne garde que la feuille active, sans mise en forme ni formules.'), 5000);
    }
    if (format !== 'csv') blob = await files.lock(blob, d.password);
  } catch (e) { console.error(e); toast($L('L’enregistrement a échoué.')); return false; }
  const notice = files.lockNotice(format, d.password);
  const track = (name: string, handle?: unknown) => void files.note({ name, handle, libId: d.libId, rid: d.rid }, blob, 'save').then((x) => { d.rid = x; });
  if (notice) toast(notice, 7000);
  // iPad, iPhone, Android : le classeur est gardé dans l'application ; « Enregistrer sous » en envoie une copie vers Fichiers.
  if (!canSaveInPlace()) {
    const update = !saveAs && format === d.format && d.libId;
    try {
      d.libId = await files.putLibrary(update ? d.libId : undefined, `${d.name}.${format}`, format, blob);
      d.format = format;
      d.dirty = false;
      scheduleDraft();
      docTabs.render();
    } catch (e) { console.error(e); }
    if (update) { track(`${d.name}.${format}`); toast(notice || $L('Enregistré sur cet appareil : {0}.{1}', d.name, format), notice ? 7000 : 3000); return true; }
  }
  const handle = !saveAs && format === d.format ? d.handle : undefined;
  const res = await saveFile(`${d.name}.${format}`, blob, TYPES[format], handle);
  if (!res) {
    if (d.libId && !d.dirty) track(`${d.name}.${format}`);
    if (d.libId && !d.dirty) toast($L('Gardé sur cet appareil (Fichier › Ouvrir). Aucune copie envoyée vers Fichiers.'), 5000);
    return !!(d.libId && !d.dirty);
  }
  if (saveAs && canSaveInPlace()) d.rid = undefined; // un autre fichier, donc un autre suivi
  d.handle = res.handle;
  d.format = format;
  d.name = baseName(res.name);
  shell.setTitle(d.name);
  d.dirty = false;
  track(res.name, res.handle);
  scheduleDraft();
  docTabs.render();
  return true;
}

// ---------- Impression et PDF ----------
function printDialog(): void {
  const what = h('select', { class: 'ui-input' }, h('option', { value: 'sheet' }, $L('Feuille active')), h('option', { value: 'all' }, $L('Tout le classeur')), h('option', { value: 'sel' }, $L('Sélection'))) as HTMLSelectElement;
  const orient = h('select', { class: 'ui-input' }, h('option', { value: 'portrait' }, 'Portrait'), h('option', { value: 'landscape' }, $L('Paysage'))) as HTMLSelectElement;
  const fit = h('input', { type: 'checkbox', checked: true }) as HTMLInputElement;
  const lines = h('input', { type: 'checkbox' }) as HTMLInputElement;
  const u = cur.doc.sheet.used(), page = cur.doc.sheet.page, area = cur.doc.sheet.printArea;
  if (page.landscape ?? (!area.length && u.cols > 8)) orient.value = 'landscape';
  if (page.fit === 'none') fit.checked = false;
  if (page.lines) lines.checked = true;
  openDialog($L('Imprimer'), h('div', { class: 'fc-grid' },
    h('label', { class: 'ui-field' }, $L('Imprimer : '), what), h('label', { class: 'ui-field' }, $L('Orientation : '), orient),
    h('label', { class: 'ui-check' }, fit, $L('Ajuster à la largeur de la page')),
    h('label', { class: 'ui-check' }, lines, $L('Imprimer le quadrillage')),
    area.length ? h('p', {}, $L('Zone d’impression : {0}', area.map(rangeName).join(', '))) : null,
    h('p', { class: 'muted' }, $L('Pour un PDF, choisissez « Enregistrer au format PDF » comme imprimante.'))), [
    { label: $L('Annuler') },
    { label: $L('Imprimer'), primary: true, action: () => { print(what.value as 'sheet', orient.value as 'portrait', fit.checked, lines.checked); } },
  ]);
}
function print(what: 'sheet' | 'all' | 'sel' = 'sheet', orient: 'portrait' | 'landscape' = 'portrait', fit = true, lines = false): void {
  if (grid.edit && !grid.commitEdit()) return;
  const d = cur.doc;
  const root = h('div', { id: 'print-root' });
  const pageW = (orient === 'portrait' ? 210 - 20 : 297 - 20) * 96 / 25.4;
  const areas = (s: Sheet) => (s.printArea.length ? s.printArea.map((g) => ({ s, g: { ...g, r2: Math.min(g.r2, Math.max(g.r1, s.used().rows)), c2: Math.min(g.c2, Math.max(g.c1, s.used().cols, ...s.sparklines.map((x) => x.c))) } })) : [{ s, g: { r1: 0, c1: 0, r2: s.used().rows, c2: Math.max(s.used().cols, ...s.sparklines.map((x) => x.c)) } }]);
  const parts: { s: Sheet; g: Range }[] = what === 'all' ? d.wb.sheets.flatMap(areas) : what === 'sel' ? [{ s: d.sheet, g: clampToUsed(norm(d.sel.range)) }] : areas(d.sheet);
  for (const { s, g } of parts) {
    if (g.r2 < 0 || g.c2 < 0) continue;
    const table = sheetTable(s, g, lines, evalCond(s, d.engine), true);
    // Avec une zone d'impression, seuls les objets posés dedans sont imprimés.
    const inside = (o: { x: number; y: number }) => {
      if (!s.printArea.length) return true;
      let x = o.x, y = o.y, c = 0, r = 0;
      while (c <= g.c2 && x >= s.colWidth(c)) x -= s.colWidth(c++);
      while (r <= g.r2 && y >= s.rowHeight(r)) y -= s.rowHeight(r++);
      return r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2;
    };
    let w = 0;
    for (let c = g.c1; c <= g.c2; c++) w += s.colWidth(c);
    const wrap = h('div', { class: 'print-sheet' }, table);
    // Graphiques de la feuille, sous le tableau.
    if (what !== 'sel') for (const p of s.images.filter(inside)) {
      const img = h('img', { class: 'print-pic', src: p.src, alt: p.name ?? '', style: `width:${p.w}px;height:${p.h}px` }) as HTMLImageElement;
      if (p.fx) void displayPicture(p.src, p.fx).then((r) => { img.src = r.url; Object.assign(img.style, pictureStyle(p.fx, p.w, p.h)); });
      wrap.append(img);
    }
    if (what !== 'sel') for (const ch of s.charts.filter(inside)) {
      const box = h('div', { class: 'print-chart' });
      box.innerHTML = renderChart(ch, chartData(ch, s, d.engine));
      wrap.append(box);
    }
    if (fit && w > pageW) (wrap.style as CSSStyleDeclaration & { zoom: string }).zoom = String(Math.max(0.3, pageW / w));
    root.append(wrap);
  }
  if (!root.children.length) { toast($L('Rien à imprimer : la feuille est vide.')); return; }
  const pageStyle = h('style', {}, `@page { size: A4 ${orient}; margin: 10mm; }`);
  document.body.append(root, pageStyle);
  document.documentElement.classList.add('printing');
  const done = () => { root.remove(); pageStyle.remove(); document.documentElement.classList.remove('printing'); };
  // La vue web d'Android n'a pas window.print() : on passe par son service d'impression (qui propose aussi le PDF).
  if (android?.print) {
    (window as unknown as { __tableurPrintDone?: () => void }).__tableurPrintDone = done;
    setTimeout(() => android.print!(cur.name), 100);
    return;
  }
  window.addEventListener('afterprint', done, { once: true });
  setTimeout(() => { window.print(); setTimeout(() => { if (document.contains(root) && !matchMedia('print').matches) done(); }, 1000); }, 50);
}
function clampToUsed(g: Range): Range {
  const u = cur.doc.sheet.used();
  return { r1: g.r1, c1: g.c1, r2: Math.min(g.r2, Math.max(u.rows, g.r1)), c2: Math.min(g.c2, Math.max(u.cols, g.c1)) };
}
/** Feuille en tableau HTML (impression, copie vers d'autres applications). */
function sheetTable(s: Sheet, g: Range, lines: boolean, looks?: Map<number, CondLook>, titles = false): HTMLTableElement {
  const table = h('table', { class: `print-table${lines ? ' lines' : ''}` });
  const cg = h('colgroup');
  for (let c = g.c1; c <= g.c2; c++) cg.append(h('col', { style: `width:${s.colWidth(c)}px` }));
  table.append(cg);
  const covered = new Set<number>();
  for (const m of s.merges) for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) covered.add(Sheet.key(r, c));
  // Lignes de titre répétées en haut de chaque page.
  const tr0 = titles ? s.page.titleRows : undefined, head = tr0 ? h('thead') : null, body = h('tbody');
  const rowsOf: number[] = [];
  if (tr0) for (let r = tr0.r1; r <= Math.min(tr0.r2, tr0.r1 + 50); r++) rowsOf.push(r);
  for (let r = g.r1; r <= g.r2; r++) if (!tr0 || r < tr0.r1 || r > tr0.r2) rowsOf.push(r);
  const sparks = new Map(s.sparklines.map((x) => [Sheet.key(x.r, x.c), x]));
  if (head) table.append(head);
  table.append(body);
  for (const r of rowsOf) {
    if (s.rowHeight(r) === 0) continue;
    const tr = h('tr', { style: `height:${s.rowHeight(r)}px` });
    for (let c = g.c1; c <= g.c2; c++) {
      if (covered.has(Sheet.key(r, c)) || s.colWidth(c) === 0) continue;
      const cell = s.get(r, c);
      const m = s.merges.find((x) => x.r1 === r && x.c1 === c);
      const td = h('td', m ? { colspan: String(m.c2 - m.c1 + 1), rowspan: String(m.r2 - m.r1 + 1) } : {});
      if (cell) {
        const st = { ...(cell.s ?? {}), ...(looks?.get(Sheet.key(r, c))?.style ?? {}) };
        const f = formatValue(cell.v, st.fmt);
        td.textContent = f.text;
        const b = (x?: Style['bt']) => (x ? `${x.style === 'thick' ? 3 : x.style === 'medium' ? 2 : 1}px ${x.style === 'dashed' ? 'dashed' : x.style === 'dotted' ? 'dotted' : x.style === 'double' ? 'double' : 'solid'} ${x.color}` : '');
        Object.assign(td.style, {
          fontFamily: fontStack(st.font), fontSize: `${st.size ?? 11}pt`, fontWeight: st.bold ? '700' : '', fontStyle: st.italic ? 'italic' : '',
          textDecoration: [st.underline && 'underline', st.strike && 'line-through'].filter(Boolean).join(' '), color: f.color ?? st.color ?? '',
          background: st.fill ?? '', textAlign: st.h ?? (f.numeric ? 'right' : typeof cell.v === 'boolean' ? 'center' : 'left'),
          verticalAlign: st.v === 'middle' ? 'middle' : st.v === 'top' ? 'top' : 'bottom', whiteSpace: st.wrap ? 'pre-wrap' : 'pre',
          paddingLeft: st.indent ? `${3 + st.indent * 9}px` : '', borderTop: b(st.bt), borderBottom: b(st.bb), borderLeft: b(st.bl), borderRight: b(st.br),
        });
      }
      const sp = titles ? sparks.get(Sheet.key(r, c)) : undefined;
      if (sp) td.insertAdjacentHTML('afterbegin', sparkSvg(sp, sparkValues(sp, s, cur.doc.engine), s.colWidth(c) - 6, s.rowHeight(r) - 4));
      tr.append(td);
    }
    (tr0 && head && r >= tr0.r1 && r <= tr0.r2 ? head : body).append(tr);
  }
  return table;
}

// ---------- Presse-papiers ----------
interface Clip { cells: { dr: number; dc: number; cell?: Cell; srcR: number; srcC: number }[]; text: string; cut: boolean; range: Range; sheet: Sheet; rows: number; cols: number }
let clip: Clip | null = null;
function copySelection(cut = false): string {
  const d = cur.doc;
  const g = clampToUsed(norm(d.sel.range));
  const cells: Clip['cells'] = [];
  const rows: string[] = [];
  for (let r = g.r1; r <= g.r2; r++) {
    const line: string[] = [];
    for (let c = g.c1; c <= g.c2; c++) {
      const cell = d.sheet.get(r, c);
      cells.push({ dr: r - g.r1, dc: c - g.c1, cell: cell ? structuredClone(cell) : undefined, srcR: r, srcC: c });
      const t = cell ? formatValue(cell.v, cell.s?.fmt).text.replace(/[\u00a0\u202f]/g, ' ') : '';
      line.push(/[\t\n"]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t);
    }
    rows.push(line.join('\t'));
  }
  const text = rows.join('\n');
  clip = { cells, text, cut, range: g, sheet: d.sheet, rows: g.r2 - g.r1 + 1, cols: g.c2 - g.c1 + 1 };
  grid.marquee = g;
  grid.schedule();
  return text;
}
function pasteClip(mode: 'all' | 'values' | 'formats' = 'all'): void {
  if (!clip) return;
  const d = cur.doc, c = clip;
  const at = { r: d.sel.r, c: d.sel.c };
  const target = norm(d.sel.range);
  // Une seule cellule copiée et plusieurs sélectionnées : on la recopie partout (comme Excel).
  const repeatR = c.rows === 1 && c.cols === 1 ? target.r2 - target.r1 + 1 : 1, repeatC = c.rows === 1 && c.cols === 1 ? target.c2 - target.c1 + 1 : 1;
  const start = repeatR > 1 || repeatC > 1 ? { r: target.r1, c: target.c1 } : at;
  const cells: Clip['cells'] = [];
  for (let i = 0; i < repeatR; i++) for (let j = 0; j < repeatC; j++) for (const p of c.cells) {
    const dr = p.dr + i, dc = p.dc + j;
    // Couper-coller : les références ne bougent pas.
    cells.push({ ...p, dr, dc, srcR: c.cut ? start.r + dr : p.srcR, srcC: c.cut ? start.c + dc : p.srcC });
  }
  d.change(c.cut ? $L('Déplacer') : $L('Coller'), () => {
    if (c.cut) {
      const prev = d.active;
      const si = d.wb.sheets.indexOf(c.sheet);
      if (si >= 0) { d.active = si; d.clear(c.range, 'all'); d.active = prev; }
    }
    d.paste(cells, start, mode);
    d.sel = { r: start.r, c: start.c, range: { r1: start.r, c1: start.c, r2: start.r + c.rows * repeatR - 1, c2: start.c + c.cols * repeatC - 1 } };
  });
  if (c.cut) { clip = null; grid.marquee = null; }
  grid.refresh();
  updateUI();
}
function pasteText(text: string): void {
  const d = cur.doc;
  const rows = parseTsv(text.replace(/\r\n?/g, '\n').replace(/\n$/, ''));
  const at = { r: d.sel.r, c: d.sel.c };
  d.change($L('Coller'), () => {
    rows.forEach((line, i) => line.forEach((v, j) => { try { d.input(at.r + i, at.c + j, v); } catch { d.input(at.r + i, at.c + j, "'" + v); } }));
    d.sel = { ...at, range: { r1: at.r, c1: at.c, r2: at.r + rows.length - 1, c2: at.c + Math.max(...rows.map((r) => r.length)) - 1 } };
  });
  grid.marquee = null;
  grid.refresh();
  updateUI();
}
function parseTsv(t: string): string[][] {
  const out: string[][] = [[]];
  let f = '', q = false;
  for (let i = 0; i < t.length; i++) {
    const ch = t[i];
    if (q) { if (ch === '"') { if (t[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += ch; continue; }
    if (ch === '"' && f === '') q = true;
    else if (ch === '\t') { out[out.length - 1].push(f); f = ''; }
    else if (ch === '\n') { out[out.length - 1].push(f); f = ''; out.push([]); }
    else f += ch;
  }
  out[out.length - 1].push(f);
  return out;
}
const gridHasFocus = () => document.activeElement === grid.el;
document.addEventListener('copy', (e) => { if (!gridHasFocus()) return; e.preventDefault(); const t = copySelection(false); e.clipboardData?.setData('text/plain', t); e.clipboardData?.setData('text/html', sheetTable(cur.doc.sheet, clip!.range, false).outerHTML); });
document.addEventListener('cut', (e) => { if (!gridHasFocus()) return; e.preventDefault(); const t = copySelection(true); e.clipboardData?.setData('text/plain', t); });
document.addEventListener('paste', (e) => {
  if (!gridHasFocus()) return;
  e.preventDefault();
  // Image copiée depuis une autre application : elle est posée sur la feuille.
  const img = [...(e.clipboardData?.files ?? [])].find((f) => f.type.startsWith('image/'));
  if (img && !e.clipboardData?.getData('text/plain')) { void insertImage(cur.doc, img); return; }
  const t = e.clipboardData?.getData('text/plain') ?? '';
  if (clip && (t === clip.text || !t)) pasteClip(); else if (t) pasteText(t);
});
async function ribbonCopy(cut = false): Promise<void> {
  const t = copySelection(cut);
  try { await navigator.clipboard.writeText(t); } catch { /* le presse-papiers interne suffit */ }
  toast(cut ? $L('Coupé : choisissez où coller.') : $L('Copié.'), 1500);
}
async function ribbonPaste(mode: 'all' | 'values' | 'formats' = 'all'): Promise<void> {
  if (mode !== 'all') { if (clip) pasteClip(mode); else toast($L('Copiez d’abord des cellules dans le Tableur.')); return; }
  let t = '';
  try { t = await navigator.clipboard.readText(); } catch { /* autorisation refusée */ }
  if (clip && (t === clip.text || !t)) pasteClip(); else if (t) pasteText(t); else toast($L('Le presse-papiers est vide.'));
  grid.el.focus({ preventScroll: true });
}

// ---------- Reproduire la mise en forme ----------
let painter: Style | null = null;
grid.el.addEventListener('pointerup', () => {
  if (!painter) return;
  const st = painter;
  painter = null;
  grid.el.classList.remove('painting');
  const g = norm(cur.doc.sel.range);
  cur.doc.change($L('Reproduire la mise en forme'), () => {
    for (let r = g.r1; r <= Math.min(g.r2, g.r1 + 5000); r++) for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 500); c++) {
      const cell = cur.doc.sheet.get(r, c);
      cur.doc.write(cur.doc.sheet, r, c, { v: cell?.v ?? null, f: cell?.f, s: Object.keys(st).length ? { ...st } : undefined });
    }
  });
  ribbon.update();
});

// ---------- Commandes ----------
function undo(): void { if (grid.edit) { grid.cancelEdit(); return; } cur.doc.undo(); grid.refresh(); updateUI(); }
function redo(): void { if (grid.edit) return; cur.doc.redo(); grid.refresh(); updateUI(); }
function insertFunction(): void {
  insertFunctionDialog((en) => {
    const fr = localName(en);
    const g = norm(cur.doc.sel.range);
    // Une plage de nombres juste au-dessus est proposée comme argument (comme Excel).
    const arg = FUNC_HELP[en]?.args[0]?.match(/^n(ombre|umber)/) ? guessRange(cur.doc.sel.r, cur.doc.sel.c) : '';
    if (grid.edit && grid.formulaInput.value.startsWith('=')) {
      const t = grid.editor.value;
      grid.editor.value = t + fr + '(';
    } else grid.startEdit(`=${fr}(${arg}${arg ? ')' : ''}`, 'edit');
    void g;
    grid.editor.dispatchEvent(new Event('input'));
  });
}
/** Plage de nombres contiguë au-dessus (sinon à gauche) de la cellule, pour la somme automatique. */
function guessRange(r: number, c: number): string {
  const s = cur.doc.sheet;
  const num = (rr: number, cc: number) => typeof s.get(rr, cc)?.v === 'number';
  let r0 = r - 1;
  while (r0 >= 0 && !num(r0, c) && s.get(r0, c) === undefined && r0 > r - 2) r0--;
  if (r0 >= 0 && num(r0, c)) { let top = r0; while (top > 0 && num(top - 1, c)) top--; return rangeName({ r1: top, c1: c, r2: r0, c2: c }); }
  let c0 = c - 1;
  if (c0 >= 0 && num(r, c0)) { let left = c0; while (left > 0 && num(r, left - 1)) left--; return rangeName({ r1: r, c1: left, r2: r, c2: c0 }); }
  return '';
}
function autoSum(fn: 'SUM' | 'AVERAGE' | 'COUNT' | 'MAX' | 'MIN' = 'SUM'): void {
  if (grid.edit && !grid.commitEdit()) return;
  const d = cur.doc, g = norm(d.sel.range), fr = localName(fn);
  if (g.r1 === g.r2 && g.c1 === g.c2) {
    const arg = guessRange(g.r1, g.c1);
    grid.startEdit(`=${fr}(${arg})`, 'edit');
    grid.editor.setSelectionRange(fr.length + 2, fr.length + 2 + arg.length);
    grid.editor.dispatchEvent(new Event('input'));
    return;
  }
  // Plusieurs cellules : un total sous chaque colonne (ou à droite d'une seule ligne).
  d.change($L('Somme automatique'), () => {
    if (g.r1 === g.r2) d.input(g.r1, g.c2 + 1, `=${fr}(${rangeName(g)})`);
    else for (let c = g.c1; c <= g.c2; c++) d.input(g.r2 + 1, c, `=${fr}(${rangeName({ r1: g.r1, c1: c, r2: g.r2, c2: c })})`);
  });
}
function fillDir(dir: 'down' | 'right'): void {
  const d = cur.doc, g = norm(d.sel.range);
  if (dir === 'down') {
    if (g.r1 === g.r2) { if (g.r1 > 0) d.fill({ ...g, r1: g.r1 - 1, r2: g.r1 - 1 }, { ...g, r1: g.r1 - 1 }); }
    else d.fill({ ...g, r2: g.r1 }, g);
  } else {
    if (g.c1 === g.c2) { if (g.c1 > 0) d.fill({ ...g, c1: g.c1 - 1, c2: g.c1 - 1 }, { ...g, c1: g.c1 - 1 }); }
    else d.fill({ ...g, c2: g.c1 }, g);
  }
  d.sel.range = { ...g };
  grid.schedule();
}
const isFullRows = (g: Range) => g.c1 === 0 && g.c2 >= 16_383;
const isFullCols = (g: Range) => g.r1 === 0 && g.r2 >= 1_048_575;
function insertLines(axis: 'row' | 'col'): void {
  if (grid.edit && !grid.commitEdit()) return;
  const g = norm(cur.doc.sel.range);
  if (axis === 'row') cur.doc.insert('row', g.r1, isFullCols(g) ? 1 : g.r2 - g.r1 + 1);
  else cur.doc.insert('col', g.c1, isFullRows(g) ? 1 : g.c2 - g.c1 + 1);
}
function deleteLines(axis: 'row' | 'col'): void {
  if (grid.edit && !grid.commitEdit()) return;
  const g = norm(cur.doc.sel.range);
  if (axis === 'row') cur.doc.remove('row', g.r1, isFullCols(g) ? 1 : Math.min(g.r2, 1_048_575) - g.r1 + 1);
  else cur.doc.remove('col', g.c1, isFullRows(g) ? 1 : Math.min(g.c2, 16_383) - g.c1 + 1);
}
function insertSmart(): void { const g = norm(cur.doc.sel.range); if (isFullCols(g)) insertLines('col'); else if (isFullRows(g)) insertLines('row'); else insertLines('row'); }
function deleteSmart(): void { const g = norm(cur.doc.sel.range); if (isFullCols(g)) deleteLines('col'); else if (isFullRows(g)) deleteLines('row'); else deleteLines('row'); }
function stepDecimals(delta: number): void {
  const cell = cur.doc.sheet.get(cur.doc.sel.r, cur.doc.sel.c);
  let code = cell?.s?.fmt ?? 'General';
  if (isDateFormat(code)) return;
  if (code === 'General') {
    const v = typeof cell?.v === 'number' ? cell.v : 0;
    const dec = (String(v).split('.')[1] ?? '').length;
    code = dec ? '0.' + '0'.repeat(dec) : '0';
  }
  const next = code.split(';').map((sec) => sec.replace(/0(\.0*)?(?=[^0]*$|[%\s"E)_]|$)/, (m, d: string | undefined) => {
    const n = Math.max(0, (d ? d.length - 1 : 0) + delta);
    return n ? '0.' + '0'.repeat(n) : '0';
  })).join(';');
  setStyle({ fmt: next }, delta > 0 ? $L('Ajouter une décimale') : $L('Réduire les décimales'));
}
async function askSize(axis: 'row' | 'col'): Promise<void> {
  const g = norm(cur.doc.sel.range);
  const s = cur.doc.sheet;
  const lines: number[] = [];
  if (axis === 'col') for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 500); c++) lines.push(c); else for (let r = g.r1; r <= Math.min(g.r2, g.r1 + 5000); r++) lines.push(r);
  const curV = axis === 'col' ? ((s.colWidth(g.c1) - 5) / 7) : s.rowHeight(g.r1) * 0.75;
  const v = await askText(axis === 'col' ? $L('Largeur de colonne') : $L('Hauteur de ligne'), axis === 'col' ? $L('Largeur (en caractères, comme Excel) :') : $L('Hauteur (en points) :'), dec(curV.toFixed(2)));
  if (v === null) return;
  const n = parseFloat(v.replace(',', '.'));
  if (!Number.isFinite(n) || n < 0) return;
  if (axis === 'col') cur.doc.setColWidth(lines, n * 7 + 5); else cur.doc.setRowHeight(lines, n / 0.75);
}
function autofitSel(axis: 'row' | 'col'): void {
  const g = norm(cur.doc.sel.range);
  const lines: number[] = [];
  if (axis === 'col') { const u = cur.doc.sheet.used(); for (let c = g.c1; c <= Math.min(g.c2, Math.max(u.cols, g.c1)); c++) lines.push(c); }
  else { const u = cur.doc.sheet.used(); for (let r = g.r1; r <= Math.min(g.r2, Math.max(u.rows, g.r1)); r++) lines.push(r); }
  grid.autofit(axis, lines[0], lines);
}
function hideLines(axis: 'row' | 'col', hide: boolean): void {
  const g = norm(cur.doc.sel.range);
  const lines: number[] = [];
  if (axis === 'col') for (let c = g.c1; c <= Math.min(g.c2, g.c1 + 500); c++) lines.push(c); else for (let r = g.r1; r <= Math.min(g.r2, g.r1 + 5000); r++) lines.push(r);
  if (hide) { if (axis === 'col') cur.doc.setColWidth(lines, 0); else cur.doc.setRowHeight(lines, 0); return; }
  // Afficher : les lignes ou colonnes masquées de la sélection (ou voisines) reprennent leur taille par défaut.
  const s = cur.doc.sheet;
  const from = axis === 'col' ? Math.max(0, g.c1 - 1) : Math.max(0, g.r1 - 1), to = (axis === 'col' ? g.c2 : g.r2) + 1;
  const hidden: number[] = [];
  for (let i = from; i <= Math.min(to, from + 5000); i++) if ((axis === 'col' ? s.colW.get(i) : s.rowH.get(i)) === 0) hidden.push(i);
  if (axis === 'col') cur.doc.setColWidth(hidden, 72); else cur.doc.setRowHeight(hidden, 21);
}
function freezeAt(kind: 'cell' | 'row' | 'col' | 'none'): void {
  const s = cur.doc.sheet;
  if (kind === 'none' || (kind === 'cell' && (s.frozenRows || s.frozenCols))) cur.doc.freeze(0, 0);
  else if (kind === 'row') cur.doc.freeze(1, 0);
  else if (kind === 'col') cur.doc.freeze(0, 1);
  else cur.doc.freeze(cur.doc.sel.r, cur.doc.sel.c);
  grid.refresh();
}
function formatAsTable(): void {
  const d = cur.doc;
  const g = clampToUsed(norm(d.sel.range));
  if (g.r1 === g.r2) { toast($L('Sélectionnez d’abord le tableau, avec sa ligne de titres.')); return; }
  const line = { style: 'thin' as const, color: '#9BC2B5' };
  d.change($L('Mettre sous forme de tableau'), () => {
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
      const cell = d.sheet.get(r, c);
      const base: Style = { ...(cell?.s ?? {}), bt: line, bb: line, bl: line, br: line };
      if (r === g.r1) Object.assign(base, { bold: true, color: '#FFFFFF', fill: '#0F9D7A' });
      else base.fill = (r - g.r1) % 2 === 0 ? '#E2F3EE' : undefined;
      if (!base.fill) delete base.fill;
      d.write(d.sheet, r, c, { v: cell?.v ?? null, f: cell?.f, s: base });
    }
  });
}
function removeDuplicates(): void {
  const g = clampToUsed(norm(cur.doc.sel.range));
  if (g.r1 === g.r2) { toast($L('Sélectionnez d’abord les lignes à vérifier.')); return; }
  const header = typeof cur.doc.sheet.get(g.r1, g.c1)?.v === 'string' && !!cur.doc.sheet.get(g.r1, g.c1)?.s?.bold;
  const n = cur.doc.removeDuplicates(g, header);
  toast(n ? $L('{0} ligne{1} en double supprimée{2}.', n, many(n) ? 's' : '', many(n) ? 's' : '') : $L('Aucune ligne en double.'));
}
function quickSort(asc: boolean): void {
  const d = cur.doc;
  let g = norm(d.sel.range);
  // Une seule cellule : tout le bloc de données autour est trié.
  if (g.r1 === g.r2 && g.c1 === g.c2) g = currentRegion(g.r1, g.c1);
  g = clampToUsed(g);
  const first = d.sheet.get(g.r1, d.sel.c);
  const header = !!first?.s?.bold || (typeof first?.v === 'string' && typeof d.sheet.get(g.r1 + 1, d.sel.c)?.v === 'number');
  d.sort(g, d.sel.c, asc, header);
}
function currentRegion(r: number, c: number): Range {
  const s = cur.doc.sheet;
  const filled = (rr: number, cc: number) => { const x = s.get(rr, cc); return !!x && (x.v !== null || x.f !== undefined); };
  let g = { r1: r, c1: c, r2: r, c2: c };
  for (let grow = true; grow;) {
    grow = false;
    const row = (rr: number) => { for (let cc = Math.max(0, g.c1 - 1); cc <= g.c2 + 1; cc++) if (filled(rr, cc)) return true; return false; };
    const col = (cc: number) => { for (let rr = Math.max(0, g.r1 - 1); rr <= g.r2 + 1; rr++) if (filled(rr, cc)) return true; return false; };
    if (g.r1 > 0 && row(g.r1 - 1)) { g.r1--; grow = true; }
    if (row(g.r2 + 1)) { g.r2++; grow = true; }
    if (g.c1 > 0 && col(g.c1 - 1)) { g.c1--; grow = true; }
    if (col(g.c2 + 1)) { g.c2++; grow = true; }
    if (g.r2 - g.r1 > 100000) break;
  }
  return g;
}
// ---------- Plan, zone d'impression, noms ----------
function outlineLines(delta: 1 | -1): void {
  if (grid.edit && !grid.commitEdit()) return;
  const g = norm(cur.doc.sel.range);
  const run = (axis: 'row' | 'col') => { if (axis === 'row') cur.doc.group('row', g.r1, Math.min(g.r2, g.r1 + 20000), delta); else cur.doc.group('col', g.c1, g.c2, delta); };
  if (isFullRows(g) && !isFullCols(g)) return run('row');
  if (isFullCols(g) && !isFullRows(g)) return run('col');
  openDialog(delta > 0 ? $L('Grouper') : $L('Dissocier'), h('p', {}, delta > 0 ? $L('Que voulez-vous grouper ?') : $L('Que voulez-vous dissocier ?')), [{ label: $L('Annuler') },
    { label: $L('Colonnes'), action: () => run('col') }, { label: $L('Lignes'), primary: true, action: () => run('row') }]);
}
function foldAll(folded: boolean): void {
  const d = cur.doc, rows = d.sheet.rowLevel.size, cols = d.sheet.colLevel.size;
  if (!rows && !cols) { toast($L('Aucun groupe : sélectionnez des lignes ou des colonnes, puis choisissez Grouper.')); return; }
  if (rows) d.showLevel('row', folded ? 0 : 8);
  if (cols) d.showLevel('col', folded ? 0 : 8);
}
function goToName(n: { ref: string }): void {
  const a = cur.doc.engine.areaOf(n.ref, cur.doc.sheet);
  if (!a) { toast($L('Ce nom ne désigne pas une plage de cellules.')); return; }
  setSheet(cur.doc.wb.sheets.indexOf(a.sheet));
  grid.el.focus();
  grid.select(a.r1, a.c1);
  if (a.r1 !== a.r2 || a.c1 !== a.c2) grid.selectRange({ r1: a.r1, c1: a.c1, r2: a.r2, c2: a.c2 }, { r: a.r1, c: a.c1 });
}
function printArea(mode: 'set' | 'add' | 'clear'): void {
  const d = cur.doc, g = norm(d.sel.range);
  d.setPrintArea(mode === 'clear' ? [] : mode === 'add' ? [...d.sheet.printArea, g] : [g]);
  toast(mode === 'clear' ? $L('Toute la feuille sera imprimée.') : $L('Zone d’impression : {0}', d.sheet.printArea.map(rangeName).join(', ')));
}
function titleRows(): void {
  const g = norm(cur.doc.sel.range);
  cur.doc.setPageLayout({ titleRows: { r1: g.r1, r2: Math.min(g.r2, g.r1 + 20) } });
  toast($L('Ces lignes seront répétées en haut de chaque page imprimée.'));
}
function goTo(sheet: number, r: number, c: number): void { setSheet(sheet); grid.select(r, c); }
function find(replace = false): void { if (grid.edit && !grid.commitEdit()) return; findDialog(cur.doc, goTo, replace); }
function toggleFormulas(): void { showFormulas = !showFormulas; grid.schedule(); ribbon.update(); }
function insertNow(kind: 'date' | 'time'): void {
  if (grid.edit) {
    const t = kind === 'date' ? formatValue(todaySerial(), DATE_CODE).text : formatValue(nowSerial() % 1, 'hh:mm').text;
    grid.editor.setRangeText(t, grid.editor.selectionStart, grid.editor.selectionEnd, 'end');
    grid.editor.dispatchEvent(new Event('input'));
    return;
  }
  const d = cur.doc;
  d.input(d.sel.r, d.sel.c, kind === 'date' ? formatValue(todaySerial(), DATE_CODE).text : formatValue(nowSerial() % 1, 'hh:mm').text);
}
/** Nouveau tableau croisé, ou modification de celui qui contient la cellule active. */
function openPivot(): void {
  if (grid.edit && !grid.commitEdit()) return;
  const d = cur.doc, p = d.pivotAt(d.sel.r, d.sel.c);
  pivotDialog(d, currentRegion, p ? { pivot: p, sheet: d.sheet } : undefined, () => { renderSheets(); grid.layoutAxes(); grid.refresh(); updateUI(); grid.el.focus(); });
}
function refreshPivots(): void {
  if (grid.edit && !grid.commitEdit()) return;
  const n = cur.doc.refreshPivots();
  grid.layoutAxes(); grid.refresh(); updateUI();
  toast(n ? $L('{0} tableau{1} croisé{2} actualisé{3}.', n, many(n) ? 'x' : '', many(n) ? 's' : '', many(n) ? 's' : '') : $L('Aucun tableau croisé dans ce classeur.'));
}
/** Ouvre le commentaire de la cellule active (ou d'une cellule donnée). */
function editNote(r = cur.doc.sel.r, c = cur.doc.sel.c): void {
  if (grid.edit && !grid.commitEdit()) return;
  noteDialog(cur.doc, r, c, () => grid.el.focus());
}
/** Va au commentaire suivant ou précédent (ordre de lecture). */
function jumpNote(dir: 1 | -1): void {
  const d = cur.doc;
  const keys = [...d.sheet.cells].filter(([, c]) => c.n !== undefined).map(([k]) => k).sort((a, b) => a - b);
  if (!keys.length) { toast($L('Aucun commentaire dans cette feuille.')); return; }
  const here = Sheet.key(d.sel.r, d.sel.c);
  const k = dir > 0 ? keys.find((x) => x > here) ?? keys[0] : [...keys].reverse().find((x) => x < here) ?? keys[keys.length - 1];
  grid.select(Math.floor(k / 16384), k % 16384);
}
/** Insère un graphique à partir de la sélection (ou du tableau autour de la cellule). */
function insertChart(kind: ChartKind): void {
  if (grid.edit && !grid.commitEdit()) return;
  chartDialog(cur.doc, currentRegion, undefined, kind);
}
const toggleRibbon = () => { shell.root.classList.toggle('ribbon-min'); ribbon.update(); };

function contextMenu(x: number, y: number, area: 'cell' | 'col' | 'row' | 'chart'): void {
  const anchor = h('div', { style: `position:fixed;left:${x}px;top:${y}px;width:0;height:0` });
  document.body.append(anchor);
  if (area === 'chart') {
    const id = grid.chartSel;
    const ch = cur.doc.sheet.charts.find((c) => c.id === id);
    const pic = cur.doc.sheet.images.find((c) => c.id === id);
    if (pic) openMenu(anchor, pictureTools.menu());
    if (ch) openMenu(anchor, [
      { label: $L('Modifier le graphique…'), action: () => chartDialog(cur.doc, currentRegion, ch) },
      { label: $L('Supprimer le graphique'), action: () => { grid.selectChart(null); cur.doc.removeChart(ch.id); } },
    ]);
    setTimeout(() => anchor.remove(), 0);
    return;
  }
  const lines = area === 'col' ? $L('colonnes') : $L('lignes');
  openMenu(anchor, [
    { label: $L('Couper'), action: () => void ribbonCopy(true) },
    { label: $L('Copier'), action: () => void ribbonCopy(false) },
    { label: $L('Coller'), action: () => void ribbonPaste() },
    ...(clip ? [{ label: $L('Coller les valeurs'), action: () => pasteClip('values') }, { label: $L('Coller la mise en forme'), action: () => pasteClip('formats') }] : []),
    ...(area === 'cell' ? [
      { label: $L('Insérer des lignes'), action: () => insertLines('row') }, { label: $L('Insérer des colonnes'), action: () => insertLines('col') },
      { label: $L('Supprimer les lignes'), action: () => deleteLines('row') }, { label: $L('Supprimer les colonnes'), action: () => deleteLines('col') },
    ] : [
      { label: $L('Insérer des {0}', lines), action: () => insertLines(area) }, { label: $L('Supprimer les {0}', lines), action: () => deleteLines(area) },
      { label: area === 'col' ? $L('Largeur de colonne…') : $L('Hauteur de ligne…'), action: () => void askSize(area) },
      { label: $L('Masquer'), action: () => hideLines(area, true) }, { label: $L('Afficher'), action: () => hideLines(area, false) },
      { label: $L('Grouper'), action: () => outlineLines(1) }, { label: $L('Dissocier'), action: () => outlineLines(-1) },
    ]),
    ...(area === 'cell' && cur.doc.pivotAt(cur.doc.sel.r, cur.doc.sel.c) ? [
      { label: $L('Modifier le tableau croisé…'), action: () => openPivot() },
      { label: $L('Actualiser'), action: refreshPivots },
    ] : []),
    { label: $L('Effacer le contenu'), action: () => cur.doc.clear(cur.doc.sel.range) },
    ...(area === 'cell' ? [{ label: $L('Définir un nom…'), action: () => defineNameDialog(cur.doc) }] : []),
    ...(area === 'cell' ? [cur.doc.sheet.get(cur.doc.sel.r, cur.doc.sel.c)?.n !== undefined
      ? { label: $L('Modifier le commentaire…'), action: () => editNote() } : { label: $L('Nouveau commentaire…'), action: () => editNote() }] : []),
    ...(area === 'cell' && cur.doc.sheet.get(cur.doc.sel.r, cur.doc.sel.c)?.n !== undefined ? [{ label: $L('Supprimer le commentaire'), action: () => cur.doc.clearNotes(cur.doc.sel.range) }] : []),
    { label: $L('Trier de A à Z'), action: () => quickSort(true) },
    { label: cur.doc.sheet.autoFilter ? $L('Retirer le filtre') : $L('Filtrer'), action: () => toggleFilter(cur.doc, currentRegion) },
    ...(area === 'cell' && cur.doc.sheet.validationAt(cur.doc.sel.r, cur.doc.sel.c)?.kind === 'list'
      ? [{ label: $L('Choisir dans la liste…'), action: () => { const b = grid.el.querySelector<HTMLElement>('.grid-dd'); if (b && !b.hidden) b.click(); } }] : []),
    { label: $L('Format de cellule…'), action: () => formatCellsDialog(cur.doc) },
  ]);
  setTimeout(() => anchor.remove(), 0);
}

// ---------- Ruban ----------
const FONTS = ['Calibri', 'Arial', 'Cambria', 'Times New Roman', 'Courier New', 'Verdana'];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72];
const NUMBER_FORMATS: [string, string][] = [
  ['General', $LX('Standard', 'General')], ['#,##0.00', $L('Nombre')], [MONEY, $L('Monétaire')], [ACCOUNTING, $L('Comptabilité')],
  [DATE_CODE, $L('Date courte')], [LONG_DATE_CODE, $L('Date longue')], ['hh:mm:ss', $L('Heure')], ['0.00%', $L('Pourcentage')],
  ['# ?/?', 'Fraction'], ['0.00E+00', $L('Scientifique')], ['@', $L('Texte')],
];
const enabled = () => !grid.edit;
const funcMenu = (cat: string): { label: string; action: () => void }[] =>
  Object.entries(FUNC_HELP).filter(([, f]) => f.cat === cat).map(([en]) => ({ label: localName(en), action: () => pickFunction(en) }))
    .sort((a, b) => a.label.localeCompare(b.label));
function pickFunction(en: string): void {
  const fr = localName(en);
  if (grid.edit) { grid.editor.setRangeText(fr + '(', grid.editor.selectionStart, grid.editor.selectionEnd, 'end'); grid.editor.dispatchEvent(new Event('input')); return; }
  const arg = FUNC_HELP[en]?.args[0]?.match(/^n(ombre|umber)/) ? guessRange(cur.doc.sel.r, cur.doc.sel.c) : '';
  grid.startEdit(`=${fr}(${arg}`, 'edit');
  grid.editor.dispatchEvent(new Event('input'));
}

const tabs: RibbonTab[] = [
  { id: 'home', label: $L('Accueil'), groups: [
    { label: $L('Presse-papiers'), controls: [
      { type: 'button', label: $L('Coller'), icon: I.ClipboardPaste, size: 'large', shortcut: 'Ctrl+V', action: () => void ribbonPaste() },
      { type: 'button', label: $L('Couper'), icon: I.Scissors, shortcut: 'Ctrl+X', action: () => void ribbonCopy(true) },
      { type: 'button', label: $L('Copier'), icon: I.Copy, shortcut: 'Ctrl+C', action: () => void ribbonCopy(false) },
      { type: 'menu', label: $L('Collage spécial'), icon: I.ClipboardList, size: 'small', items: [
        { label: $L('Coller les valeurs'), action: () => void ribbonPaste('values') }, { label: $L('Coller la mise en forme'), action: () => void ribbonPaste('formats') }] },
      { type: 'button', label: $L('Reproduire la mise en forme'), icon: I.Paintbrush, isActive: () => !!painter,
        action: () => { painter = painter ? null : { ...activeStyle() }; grid.el.classList.toggle('painting', !!painter); ribbon.update(); grid.el.focus(); } },
    ] },
    { label: $L('Police'), controls: [
      { type: 'select', label: $L('Police'), width: 130, options: FONTS.map((f) => ({ value: f, label: f })), getValue: () => activeStyle().font ?? 'Calibri',
        onChange: (v) => setStyle({ font: v === 'Calibri' ? undefined : v }) },
      { type: 'select', label: $L('Taille'), width: 60, options: SIZES.map((s) => ({ value: String(s), label: String(s) })), getValue: () => String(activeStyle().size ?? 11),
        onChange: (v) => setStyle({ size: +v === 11 ? undefined : +v }) },
      { type: 'break' },
      { type: 'button', label: $L('Gras'), icon: I.Bold, shortcut: 'Ctrl+B', isActive: () => !!activeStyle().bold, action: () => toggle('bold') },
      { type: 'button', label: $L('Italique'), icon: I.Italic, shortcut: 'Ctrl+I', isActive: () => !!activeStyle().italic, action: () => toggle('italic') },
      { type: 'button', label: $L('Souligné'), icon: I.Underline, shortcut: 'Ctrl+U', isActive: () => !!activeStyle().underline, action: () => toggle('underline') },
      { type: 'button', label: $L('Barré'), icon: I.Strikethrough, isActive: () => !!activeStyle().strike, action: () => toggle('strike') },
      { type: 'menu', label: $L('Bordures'), icon: I.Grid2x2, size: 'small', items: [
        { label: $L('Bordure inférieure'), action: () => cur.doc.borders(cur.doc.sel.range, 'bottom') },
        { label: $L('Bordure supérieure'), action: () => cur.doc.borders(cur.doc.sel.range, 'top') },
        { label: $L('Bordure gauche'), action: () => cur.doc.borders(cur.doc.sel.range, 'left') },
        { label: $L('Bordure droite'), action: () => cur.doc.borders(cur.doc.sel.range, 'right') },
        { label: $L('Toutes les bordures'), action: () => cur.doc.borders(clampToUsed(norm(cur.doc.sel.range)), 'all') },
        { label: $L('Bordures extérieures'), action: () => cur.doc.borders(cur.doc.sel.range, 'outer') },
        { label: $L('Bordure épaisse en encadré'), action: () => cur.doc.borders(cur.doc.sel.range, 'thickOuter') },
        { label: $L('Aucune bordure'), action: () => cur.doc.borders(cur.doc.sel.range, 'none') },
      ] },
      { type: 'color', label: $L('Couleur de remplissage'), icon: I.PaintBucket, getValue: () => activeStyle().fill ?? '#FFFF00',
        onChange: (v) => setStyle({ fill: v && v !== 'transparent' ? v.toUpperCase() : undefined }) },
      { type: 'color', label: $L('Couleur de police'), icon: I.Baseline, getValue: () => activeStyle().color ?? '#C00000',
        onChange: (v) => setStyle({ color: v && v.toUpperCase() !== '#000000' ? v.toUpperCase() : undefined }) },
    ] },
    { label: $L('Alignement'), controls: [
      { type: 'button', label: $L('Aligner en haut'), icon: I.AlignVerticalJustifyStart, isActive: () => activeStyle().v === 'top', action: () => setStyle({ v: 'top' }) },
      { type: 'button', label: $L('Centrer verticalement'), icon: I.AlignVerticalJustifyCenter, isActive: () => activeStyle().v === 'middle', action: () => setStyle({ v: 'middle' }) },
      { type: 'button', label: $L('Aligner en bas'), icon: I.AlignVerticalJustifyEnd, isActive: () => !activeStyle().v || activeStyle().v === 'bottom', action: () => setStyle({ v: undefined }) },
      { type: 'button', label: $L('Renvoyer à la ligne automatiquement'), icon: I.WrapText, isActive: () => !!activeStyle().wrap, action: () => toggle('wrap') },
      { type: 'break' },
      { type: 'button', label: $L('Aligner à gauche'), icon: I.AlignLeft, isActive: () => activeStyle().h === 'left', action: () => setStyle((s) => ({ h: s.h === 'left' ? undefined : 'left' })) },
      { type: 'button', label: $L('Centrer'), icon: I.AlignCenter, isActive: () => activeStyle().h === 'center', action: () => setStyle((s) => ({ h: s.h === 'center' ? undefined : 'center' })) },
      { type: 'button', label: $L('Aligner à droite'), icon: I.AlignRight, isActive: () => activeStyle().h === 'right', action: () => setStyle((s) => ({ h: s.h === 'right' ? undefined : 'right' })) },
      { type: 'button', label: $L('Diminuer le retrait'), icon: I.IndentDecrease, action: () => setStyle((s) => ({ indent: Math.max(0, (s.indent ?? 0) - 1) || undefined })) },
      { type: 'button', label: $L('Augmenter le retrait'), icon: I.IndentIncrease, action: () => setStyle((s) => ({ indent: Math.min(15, (s.indent ?? 0) + 1) })) },
      { type: 'menu', label: $L('Fusionner'), icon: I.TableCellsMerge, size: 'small', items: [
        { label: $L('Fusionner et centrer'), action: () => cur.doc.merge(cur.doc.sel.range, true) },
        { label: $L('Fusionner'), action: () => cur.doc.merge(cur.doc.sel.range, false) },
        { label: $L('Annuler la fusion'), action: () => cur.doc.unmerge(cur.doc.sel.range) },
      ] },
    ] },
    { label: $L('Nombre'), controls: [
      { type: 'select', label: $L('Format de nombre'), width: 120, options: [...NUMBER_FORMATS.map(([v, l]) => ({ value: v, label: l })), { value: '*', label: $L('Autres formats…') }],
        getValue: () => { const f = activeStyle().fmt ?? 'General'; return NUMBER_FORMATS.some(([v]) => v === f) ? f : '*'; },
        onChange: (v) => { if (v === '*') formatCellsDialog(cur.doc); else setStyle({ fmt: v === 'General' ? undefined : v }, $L('Format de nombre')); } },
      { type: 'break' },
      { type: 'button', label: $L('Format monétaire ({0})', currency), icon: { '€': I.Euro, $: I.DollarSign, '£': I.PoundSterling }[currency] ?? I.Euro, shortcut: $L('Ctrl+Maj+$'), action: () => setStyle({ fmt: MONEY }, $L('Format monétaire')) },
      { type: 'button', label: $L('Pourcentage'), icon: I.Percent, shortcut: $L('Ctrl+Maj+%'), action: () => setStyle({ fmt: '0%' }, $L('Pourcentage')) },
      { type: 'button', label: $L('Séparateur de milliers'), icon: I.Hash, action: () => setStyle({ fmt: '#,##0.00' }, $L('Séparateur de milliers')) },
      { type: 'button', label: $L('Ajouter une décimale'), icon: I.ArrowRightToLine, action: () => stepDecimals(1) },
      { type: 'button', label: $L('Réduire les décimales'), icon: I.ArrowLeftToLine, action: () => stepDecimals(-1) },
    ] },
    { label: 'Styles', controls: [
      { type: 'menu', label: $L('Mise en forme conditionnelle'), icon: I.Highlighter, size: 'large', items: condMenuItems(() => cur.doc, () => norm(cur.doc.sel.range), () => condManager(cur.doc)) },
      { type: 'button', label: $L('Mettre sous forme de tableau'), icon: I.Table, size: 'large', action: formatAsTable },
    ] },
    { label: $L('Cellules'), controls: [
      { type: 'menu', label: $L('Insérer'), icon: I.Rows3, items: [
        { label: $L('Insérer des lignes'), action: () => insertLines('row') }, { label: $L('Insérer des colonnes'), action: () => insertLines('col') },
        { label: $L('Insérer une feuille'), action: () => addSheet(cur.doc.active + 1) }] },
      { type: 'menu', label: $L('Supprimer'), icon: I.Trash2, items: [
        { label: $L('Supprimer les lignes'), action: () => deleteLines('row') }, { label: $L('Supprimer les colonnes'), action: () => deleteLines('col') },
        { label: $L('Supprimer la feuille'), action: () => deleteSheet(cur.doc.active) }] },
      { type: 'menu', label: 'Format', icon: I.Columns3, items: [
        { label: $L('Hauteur de ligne…'), action: () => void askSize('row') }, { label: $L('Ajuster la hauteur de ligne'), action: () => autofitSel('row') },
        { label: $L('Largeur de colonne…'), action: () => void askSize('col') }, { label: $L('Ajuster la largeur de colonne'), action: () => autofitSel('col') },
        { label: $L('Masquer les lignes'), action: () => hideLines('row', true) }, { label: $L('Masquer les colonnes'), action: () => hideLines('col', true) },
        { label: $L('Afficher les lignes'), action: () => hideLines('row', false) }, { label: $L('Afficher les colonnes'), action: () => hideLines('col', false) },
        { label: $L('Renommer la feuille'), action: () => void renameSheet(cur.doc.active) },
        { label: $L('Format de cellule…'), action: () => formatCellsDialog(cur.doc) }] },
    ] },
    { label: $L('Édition'), controls: [
      { type: 'menu', label: $L('Somme'), icon: I.Sigma, items: [
        { label: $L('Somme'), action: () => autoSum('SUM') }, { label: $L('Moyenne'), action: () => autoSum('AVERAGE') }, { label: $L('Nb'), action: () => autoSum('COUNT') },
        { label: 'Max', action: () => autoSum('MAX') }, { label: 'Min', action: () => autoSum('MIN') }, { label: $L('Autres fonctions…'), action: insertFunction }] },
      { type: 'menu', label: $L('Recopier'), icon: I.ArrowDownToLine, items: [
        { label: $L('Vers le bas (Ctrl+D)'), action: () => fillDir('down') }, { label: $L('Vers la droite (Ctrl+R)'), action: () => fillDir('right') }] },
      { type: 'menu', label: $L('Effacer'), icon: I.Eraser, items: [
        { label: $L('Effacer tout'), action: () => cur.doc.clear(cur.doc.sel.range, 'all') }, { label: $L('Effacer les formats'), action: () => cur.doc.clear(cur.doc.sel.range, 'formats') },
        { label: $L('Effacer le contenu'), action: () => cur.doc.clear(cur.doc.sel.range, 'contents') }] },
      { type: 'menu', label: $L('Trier'), icon: I.ArrowDownAZ, items: [
        { label: $L('Trier de A à Z'), action: () => quickSort(true) }, { label: $L('Trier de Z à A'), action: () => quickSort(false) },
        { label: $L('Tri personnalisé…'), action: () => { const g = norm(cur.doc.sel.range); sortDialog(cur.doc, g.r1 === g.r2 && g.c1 === g.c2 ? currentRegion(g.r1, g.c1) : clampToUsed(g)); } }] },
      { type: 'menu', label: $L('Rechercher'), icon: I.Search, items: [
        { label: $L('Rechercher… (Ctrl+F)'), action: () => find(false) }, { label: $L('Remplacer… (Ctrl+H)'), action: () => find(true) },
        { label: $L('Atteindre…'), action: () => { nameBox.focus(); nameBox.select(); } }] },
    ] },
  ] },
  { id: 'insert', label: $L('Insertion'), groups: [
    { label: $L('Tableaux'), controls: [
      { type: 'button', label: $L('Tableau croisé dynamique'), icon: I.TableProperties, size: 'large', action: () => openPivot() },
      { type: 'button', label: $L('Mettre sous forme de tableau'), icon: I.Table, size: 'large', action: formatAsTable },
    ] },
    { label: 'Illustrations', controls: [
      { type: 'button', label: 'Image', icon: I.ImagePlus, size: 'large', action: () => { if (!grid.edit || grid.commitEdit()) void insertImage(cur.doc); } },
    ] },
    { label: $L('Graphiques'), controls: [
      { type: 'button', label: $L('Graphiques recommandés'), icon: I.ChartColumnBig, size: 'large', action: () => insertChart('col') },
      { type: 'menu', label: $L('Histogramme'), icon: I.ChartColumn, items: [
        { label: $L('Histogramme groupé'), action: () => insertChart('col') }, { label: $L('Barres groupées'), action: () => insertChart('bar') }] },
      { type: 'menu', label: $L('Courbes'), icon: I.ChartLine, items: [
        { label: $L('Courbes'), action: () => insertChart('line') }, { label: $L('Aires'), action: () => insertChart('area') }, { label: $L('Nuage de points'), action: () => insertChart('scatter') }] },
      { type: 'menu', label: $L('Secteurs'), icon: I.ChartPie, items: [
        { label: $L('Secteurs'), action: () => insertChart('pie') }, { label: $L('Anneau'), action: () => insertChart('doughnut') }] },
      { type: 'button', label: $L('Graphique combiné'), icon: I.ChartNoAxesCombined, action: () => { if (!grid.edit || grid.commitEdit()) chartDialog(cur.doc, currentRegion, undefined, 'col', true); } },
    ] },
    { label: $L('Graphiques sparkline'), controls: [
      { type: 'button', label: $L('Courbe'), icon: I.ChartSpline, action: () => sparkDialog(cur.doc, 'line', currentRegion) },
      { type: 'button', label: $L('Histogramme'), icon: I.ChartNoAxesColumn, action: () => sparkDialog(cur.doc, 'column', currentRegion) },
      { type: 'button', label: $L('Positif / négatif'), icon: I.ChartCandlestick, action: () => sparkDialog(cur.doc, 'winLoss', currentRegion) },
      { type: 'button', label: $L('Effacer les sparklines'), icon: I.Eraser, isEnabled: () => !grid.edit && cur.doc.sheet.sparklines.length > 0, action: () => cur.doc.setSparklines([], cur.doc.sel.range) },
    ] },
    { label: $L('Fonctions'), controls: [
      { type: 'button', label: $L('Insérer une fonction'), icon: I.SquareFunction, size: 'large', action: insertFunction },
      { type: 'button', label: $L('Somme automatique'), icon: I.Sigma, size: 'large', shortcut: 'Alt+=', action: () => autoSum('SUM') },
    ] },
    { label: $L('Commentaires'), controls: [
      { type: 'button', label: $L('Commentaire'), icon: I.MessageSquarePlus, size: 'large', shortcut: $L('Maj+F2'), action: () => editNote() },
    ] },
    { label: $L('Date et heure'), controls: [
      { type: 'button', label: $L('Date du jour'), icon: I.CalendarDays, shortcut: 'Ctrl+;', action: () => insertNow('date') },
      { type: 'button', label: $L('Heure actuelle'), icon: I.Clock, shortcut: 'Ctrl+:', action: () => insertNow('time') },
    ] },
    { label: $L('Feuilles'), controls: [
      { type: 'button', label: $L('Nouvelle feuille'), icon: I.FilePlus, size: 'large', shortcut: $L('Maj+F11'), action: () => addSheet(cur.doc.active + 1) },
    ] },
  ] },
  { id: 'layout', label: $L('Mise en page'), groups: [
    { label: $L('Mise en page'), controls: [
      { type: 'menu', label: 'Orientation', icon: I.RectangleVertical, size: 'large', items: [
        { label: 'Portrait', action: () => cur.doc.setPageLayout({ landscape: undefined }), isActive: () => !cur.doc.sheet.page.landscape },
        { label: $L('Paysage'), action: () => cur.doc.setPageLayout({ landscape: true }), isActive: () => !!cur.doc.sheet.page.landscape }] },
      { type: 'menu', label: $L('Zone d’impression'), icon: I.ScanLine, size: 'large', items: [
        { label: $L('Définir'), action: () => printArea('set') }, { label: $L('Ajouter à la zone'), action: () => printArea('add') }, { label: $L('Annuler la zone'), action: () => printArea('clear') }] },
      { type: 'menu', label: $L('Imprimer les titres'), icon: I.PanelTop, size: 'large', items: [
        { label: $L('Répéter les lignes sélectionnées en haut de chaque page'), action: titleRows }, { label: $L('Ne plus répéter'), action: () => cur.doc.setPageLayout({ titleRows: undefined }) }] },
      { type: 'menu', label: $L('Ajuster'), icon: I.Shrink, size: 'large', items: [
        { label: $L('À la largeur d’une page'), action: () => cur.doc.setPageLayout({ fit: 'width' }), isActive: () => cur.doc.sheet.page.fit === 'width' },
        { label: $L('Taille réelle'), action: () => cur.doc.setPageLayout({ fit: 'none' }), isActive: () => cur.doc.sheet.page.fit === 'none' }] },
    ] },
    { label: $L('Options de la feuille'), controls: [
      { type: 'button', label: $L('Imprimer le quadrillage'), icon: I.Grid3x3, size: 'large', isActive: () => !!cur.doc.sheet.page.lines, action: () => cur.doc.setPageLayout({ lines: cur.doc.sheet.page.lines ? undefined : true }) },
      { type: 'button', label: $L('Imprimer'), icon: I.Printer, size: 'large', shortcut: 'Ctrl+P', action: printDialog },
    ] },
  ] },
  { id: 'formulas', label: $L('Formules'), groups: [
    { label: $L('Bibliothèque de fonctions'), controls: [
      { type: 'button', label: $L('Insérer une fonction'), icon: I.SquareFunction, size: 'large', action: insertFunction },
      { type: 'menu', label: $L('Somme automatique'), icon: I.Sigma, size: 'large', items: [
        { label: $L('Somme'), action: () => autoSum('SUM') }, { label: $L('Moyenne'), action: () => autoSum('AVERAGE') }, { label: $L('Nb'), action: () => autoSum('COUNT') },
        { label: 'Max', action: () => autoSum('MAX') }, { label: 'Min', action: () => autoSum('MIN') }] },
      { type: 'menu', label: $L('Finances'), icon: I.Landmark, size: 'large', items: funcMenu($L('Finances')) },
      { type: 'menu', label: $L('Logique'), icon: I.GitBranch, size: 'large', items: funcMenu($L('Logique')) },
      { type: 'menu', label: $L('Texte'), icon: I.Type, size: 'large', items: funcMenu($L('Texte')) },
      { type: 'menu', label: $L('Date et heure'), icon: I.CalendarClock, size: 'large', items: funcMenu($L('Date et heure')) },
      { type: 'menu', label: $L('Recherche'), icon: I.TextSearch, size: 'large', items: funcMenu($L('Recherche')) },
      { type: 'menu', label: 'Maths', icon: I.Calculator, size: 'large', items: [...funcMenu($L('Mathématiques')), ...funcMenu($L('Statistiques'))] },
    ] },
    { label: $L('Noms'), controls: [
      { type: 'button', label: $L('Gestionnaire de noms'), icon: I.Tags, size: 'large', shortcut: 'Ctrl+F3', action: () => namesDialog(cur.doc, goToName) },
      { type: 'button', label: $L('Définir un nom'), icon: I.Tag, action: () => defineNameDialog(cur.doc) },
      { type: 'button', label: $L('Depuis la sélection'), icon: I.TableProperties, action: () => namesFromSelection(cur.doc) },
    ] },
    { label: $L('Vérification'), controls: [
      { type: 'button', label: $L('Orthographe'), icon: I.SpellCheck2, size: 'large', shortcut: 'F7', action: spelling },
      { type: 'button', label: $L('Afficher les formules'), icon: I.Code, size: 'large', shortcut: 'Ctrl+`', isActive: () => showFormulas, action: toggleFormulas },
      { type: 'button', label: $L('Calculer maintenant'), icon: I.RefreshCw, size: 'large', shortcut: 'F9', action: () => { cur.doc.engine.recalc(); grid.schedule(); updateUI(); } },
    ] },
  ] },
  { id: 'data', label: $L('Données'), groups: [
    { label: $L('Trier'), controls: [
      { type: 'button', label: $L('Trier de A à Z'), icon: I.ArrowDownAZ, size: 'large', action: () => quickSort(true) },
      { type: 'button', label: $L('Trier de Z à A'), icon: I.ArrowDownZA, size: 'large', action: () => quickSort(false) },
      { type: 'button', label: $L('Trier…'), icon: I.ListFilter, size: 'large', action: () => { const g = norm(cur.doc.sel.range); sortDialog(cur.doc, g.r1 === g.r2 && g.c1 === g.c2 ? currentRegion(g.r1, g.c1) : clampToUsed(g)); } },
    ] },
    { label: $L('Filtrer'), controls: [
      { type: 'button', label: $L('Filtrer'), icon: I.Funnel, size: 'large', shortcut: $L('Ctrl+Maj+L'), isActive: () => !!cur.doc.sheet.autoFilter, action: () => toggleFilter(cur.doc, currentRegion) },
      { type: 'button', label: $L('Effacer'), icon: I.FunnelX, action: () => cur.doc.clearFilters() },
      { type: 'button', label: $L('Réappliquer'), icon: I.RefreshCw, action: () => cur.doc.reapplyFilter() },
    ] },
    { label: $L('Tableaux croisés'), controls: [
      { type: 'button', label: $L('Tableau croisé dynamique'), icon: I.TableProperties, size: 'large', action: () => openPivot() },
      { type: 'button', label: $L('Actualiser tout'), icon: I.RefreshCw, size: 'large', action: refreshPivots },
    ] },
    { label: $L('Outils de données'), controls: [
      { type: 'button', label: $L('Validation des données'), icon: I.ListChecks, size: 'large', action: () => validationDialog(cur.doc, cur.doc.sel.range) },
      { type: 'button', label: $L('Convertir'), icon: I.TableColumnsSplit, size: 'large', action: () => splitDialog(cur.doc) },
      { type: 'button', label: $L('Supprimer les doublons'), icon: I.CopyMinus, size: 'large', action: removeDuplicates },
      { type: 'button', label: $L('Importer un CSV'), icon: I.FileInput, size: 'large', action: () => void open() },
    ] },
    { label: $L('Plan'), controls: [
      { type: 'button', label: $L('Grouper'), icon: I.ListTree, size: 'large', shortcut: $L('Alt+Maj+Droite'), action: () => outlineLines(1) },
      { type: 'button', label: $L('Dissocier'), icon: I.Ungroup, size: 'large', shortcut: $L('Alt+Maj+Gauche'), action: () => outlineLines(-1) },
      { type: 'button', label: $L('Tout replier'), icon: I.ListChevronsDownUp, action: () => foldAll(true) },
      { type: 'button', label: $L('Tout déplier'), icon: I.ListChevronsUpDown, action: () => foldAll(false) },
    ] },
  ] },
  { id: 'review', label: $L('Révision'), groups: [
    { label: $L('Commentaires'), controls: [
      { type: 'button', label: $L('Nouveau commentaire'), icon: I.MessageSquarePlus, size: 'large', shortcut: $L('Maj+F2'), action: () => editNote() },
      { type: 'button', label: $L('Supprimer'), icon: I.MessageSquareX, size: 'large', action: () => cur.doc.clearNotes(cur.doc.sel.range) },
      { type: 'button', label: $L('Précédent'), icon: I.ChevronLeft, action: () => jumpNote(-1) },
      { type: 'button', label: $L('Suivant'), icon: I.ChevronRight, action: () => jumpNote(1) },
    ] },
    { label: $L('Protection'), controls: [
      { type: 'button', label: $L('Protéger la feuille'), icon: I.Lock, size: 'large', isActive: () => !!cur.doc.sheet.protect, action: () => protectDialog(cur.doc) },
      { type: 'button', label: $L('Déverrouiller les cellules'), icon: I.LockOpen, size: 'large', isActive: () => !!activeStyle().unlocked,
        action: () => cur.doc.lockCells(clampToUsed(norm(cur.doc.sel.range)), !!activeStyle().unlocked) },
    ] },
    { label: $L('Vérification'), controls: [
      { type: 'button', label: $L('Rechercher'), icon: I.Search, size: 'large', shortcut: 'Ctrl+F', action: () => find(false) },
      { type: 'button', label: $L('Vérifier l’accessibilité'), icon: I.PersonStanding, size: 'large', action: () => accessibilityDialog(() => checkWorkbook(cur.doc, grid, setSheet)) },
    ] },
  ] },
  { id: 'view', label: $L('Affichage'), groups: [
    { label: $L('Fenêtre'), controls: [
      { type: 'menu', label: $L('Figer les volets'), icon: I.PanelTopDashed, size: 'large', items: [
        { label: $L('Figer les volets (au-dessus et à gauche de la cellule)'), action: () => freezeAt('cell') },
        { label: $L('Figer la ligne supérieure'), action: () => freezeAt('row') },
        { label: $L('Figer la première colonne'), action: () => freezeAt('col') },
        { label: $L('Libérer les volets'), action: () => freezeAt('none') }] },
    ] },
    { label: $L('Afficher'), controls: [
      { type: 'button', label: $L('Quadrillage'), icon: I.Grid3x3, size: 'large', isActive: () => cur.doc.sheet.gridlines, action: () => cur.doc.setGridlines(!cur.doc.sheet.gridlines) },
      { type: 'button', label: $L('Formules'), icon: I.Code, size: 'large', isActive: () => showFormulas, action: toggleFormulas },
      { type: 'button', label: $L('Réduire le ruban'), icon: I.ChevronsUp, size: 'large', shortcut: 'Ctrl+F1', action: toggleRibbon },
    ] },
    { label: 'Zoom', controls: [
      { type: 'button', label: $L('Zoom avant'), icon: I.ZoomIn, size: 'large', action: () => setZoom(grid.zoom + 0.1) },
      { type: 'button', label: $L('Zoom arrière'), icon: I.ZoomOut, size: 'large', action: () => setZoom(grid.zoom - 0.1) },
      { type: 'button', label: pct(100), icon: I.Scan, size: 'large', action: () => setZoom(1) },
    ] },
  ] },
];
for (const t of tabs) for (const g of t.groups) for (const c of g.controls) if (c.type === 'button' && !c.isEnabled) c.isEnabled = enabled;
const pictureTools = createPictureTools({
  pic: () => cur.doc.sheet.images.find((p) => p.id === grid.chartSel),
  update: (id, patch, label) => cur.doc.updateChart(id, patch, label),
  remove: (id) => { grid.selectChart(null); cur.doc.removeChart(id); },
  workbook: () => cur.doc.wb,
  replaceAll: (patches, label) => cur.doc.updatePictures(patches, label),
});
tabs.push(pictureTools.tab);
const ribbon = new Ribbon({ tabs, onFile: () => backstage() });
shell.ribbonSlot.append(ribbon.el);
shell.workspace.classList.add('ta-workspace');
shell.workspace.append(fbar, grid.el, sheetBar);
shell.regions({ document: () => grid.el, focusDocument: () => grid.el.focus(), panes: () => [fbar, sheetBar] });
grid.el.addEventListener('focus', () => { if (!grid.edit) announce(describeSelection(cur.doc)); });
ribbon.el.addEventListener('click', (e) => { if ((e.target as HTMLElement).closest('.ribbon-tab')) shell.root.classList.remove('ribbon-min'); });

// ---------- Zone Nom ----------
nameBox.addEventListener('focus', () => nameBox.select());
nameBox.addEventListener('keydown', (e) => {
  if (e.key === 'Escape') { nameBox.value = grid.selectionName(); grid.el.focus(); return; }
  if (e.key !== 'Enter') return;
  e.preventDefault();
  const t = nameBox.value.trim();
  const m = /^(?:'?(.+?)'?!)?([A-Za-z]{1,3}\d+)(?::([A-Za-z]{1,3}\d+))?$/.exec(t);
  if (m) {
    if (m[1]) { const i = cur.doc.wb.sheets.findIndex((s) => s.name.toLowerCase() === m[1].toLowerCase()); if (i >= 0) setSheet(i); }
    const a = parseCellName(m[2])!, b = m[3] ? parseCellName(m[3])! : a;
    grid.el.focus();
    grid.select(a.r, a.c);
    if (m[3]) grid.selectRange({ r1: a.r, c1: a.c, r2: b.r, c2: b.c }, a);
    return;
  }
  const si = cur.doc.wb.sheets.findIndex((s) => s.name.toLowerCase() === t.toLowerCase());
  if (si >= 0) { setSheet(si); grid.el.focus(); return; }
  const known = cur.doc.wb.name(t, cur.doc.sheet);
  if (known) { goToName(known); return; }
  // Un nom nouveau désigne la sélection.
  if (!nameProblem(t)) {
    cur.doc.setName({ name: t, ref: cur.doc.absolute(cur.doc.sel.range) });
    grid.el.focus();
    toast($L('« {0} » désigne maintenant {1}. Utilisez ce nom dans vos formules.', t, rangeName(norm(cur.doc.sel.range))), 4000);
    return;
  }
  toast($L('Référence non valide. Exemples : B12, A1:D20, Feuil2!C3.'));
});
nameBox.addEventListener('blur', () => { nameBox.value = grid.selectionName(); });

// ---------- Raccourcis clavier ----------
document.addEventListener('keydown', (e) => {
  if (document.querySelector('.ui-overlay, .backstage')) return;
  const mod = e.ctrlKey || e.metaKey;
  const k = e.key.toLowerCase();
  const inGrid = document.activeElement === grid.el;
  const editing = !!grid.edit;
  const run = (fn: () => void) => { e.preventDefault(); fn(); };
  if (e.key === 'F1' && !mod) return run(shortcutsDialog);
  if (e.key === 'F12') return run(() => void save(true));
  if (e.key === 'F11' && e.shiftKey) return run(() => addSheet(cur.doc.active + 1));
  if (e.key === 'F7') return run(spelling);
  if (e.key === 'F2' && e.shiftKey && !grid.edit) return run(() => editNote());
  if (e.key === 'F9') return run(() => { cur.doc.engine.recalc(); grid.schedule(); });
  if (e.altKey && (e.key === '=' || e.code === 'Equal') && !mod) return run(() => autoSum('SUM'));
  if (e.altKey && e.shiftKey && inGrid && !editing && (e.key === 'ArrowRight' || e.key === 'ArrowLeft')) return run(() => outlineLines(e.key === 'ArrowRight' ? 1 : -1));
  if (e.altKey && k === 'q') return run(() => cmdSearch.focus());
  if (!mod) return;
  if (e.key === 'F1') return run(toggleRibbon);
  if (e.key === 'F3') return run(() => namesDialog(cur.doc, goToName));
  if (e.shiftKey && k === 'l' && !editing) return run(() => toggleFilter(cur.doc, currentRegion));
  switch (k) {
    case 's': return run(() => void save());
    case 'o': return run(() => void open());
    case 'n': return run(() => newDoc());
    case 'p': return run(printDialog);
    case 'w': return run(() => void closeDoc());
    case 'f': return run(() => find(false));
    case 'h': return run(() => find(true));
    case 'pagedown': return run(() => setSheet(cur.doc.active + 1));
    case 'pageup': return run(() => setSheet(cur.doc.active - 1));
    case 'tab': return run(() => { const i = docs.indexOf(cur); activate(docs[(i + (e.shiftKey ? -1 : 1) + docs.length) % docs.length]); });
  }
  if (editing || (!inGrid && document.activeElement !== document.body)) return;
  switch (k) {
    case 'z': return run(e.shiftKey ? redo : undo);
    case 'y': return run(redo);
    case 'b': case 'g': return run(() => toggle('bold'));
    case 'i': return run(() => toggle('italic'));
    case 'u': return run(() => toggle('underline'));
    case '5': if (!e.shiftKey) return run(() => toggle('strike')); break;
    case '1': case '&': return run(() => formatCellsDialog(cur.doc));
    case 'd': return run(() => fillDir('down'));
    case 'r': return run(() => fillDir('right'));
    case ';': return run(() => insertNow('date'));
    case ':': case '.': return run(() => insertNow('time'));
    case '`': case '"': return run(toggleFormulas);
    case '+': case '=': return run(insertSmart);
    case '-': case '6': if (k === '-' || e.shiftKey) return run(deleteSmart); break;
    case '%': return run(() => setStyle({ fmt: '0%' }));
    case '$': case '4': if (e.shiftKey) return run(() => setStyle({ fmt: MONEY })); break;
  }
  if (e.shiftKey && e.code === 'Digit5') return run(() => setStyle({ fmt: '0%' }));
});

// ---------- Brouillons ----------
let draftTimer: number | undefined;
let leaving = false;
function scheduleDraft(): void { clearTimeout(draftTimer); draftTimer = window.setTimeout(() => void writeDraft(), 1500); }
async function writeDraft(): Promise<void> {
  clearTimeout(draftTimer);
  const list = await Promise.all(docs.filter((d) => d.dirty).map((d) => files.sealDraft({ name: d.name, format: d.format, active: d.doc.active, data: toData(d.doc.wb) }, d.name, d.password)));
  return list.length ? store.set('tableur.drafts', list) : store.remove('tableur.drafts');
}
window.addEventListener('beforeunload', (e) => { if (!leaving && docs.some((d) => d.dirty)) e.preventDefault(); });

// ---------- Backstage ----------
const files = createFileKit({
  app: 'tableur', icon: I.Sheet,
  browseHint: isIOS() ? $L('App Fichiers : iPad, iCloud Drive, clé USB, dossiers synchronisés') : 'Excel (.xlsx), OpenDocument (.ods), CSV',
  emptyHint: $L('Les classeurs que vous ouvrez ou enregistrez apparaîtront ici.'),
  browse: () => void open(),
  open: openData,
  current: () => ({ name: cur.name, rid: cur.rid, password: cur.password, dirty: cur.dirty }),
  setPassword: (p) => { cur.password = p; markDirty(); },
  snapshot: async () => (cur.format === 'ods' ? { format: 'ods', blob: await writeOds(cur.doc.wb) } : { format: 'xlsx', blob: await writeXlsx(cur.doc.wb, cur.doc.active) }),
});
// ---------- Orthographe (F7) ----------
const speller = new SpellEngine();
if (localStorage.getItem('tableur.spell')) speller.lang = localStorage.getItem('tableur.spell') as typeof speller.lang;
/** Textes saisis (pas les formules) de tout le classeur, à partir de la feuille affichée. */
function spelling(): void {
  if (grid.edit && !grid.commitEdit()) return;
  const doc = cur.doc, first = doc.active, n = doc.wb.sheets.length;
  const units = (): SpellUnit[] => Array.from({ length: n }, (_, k) => (first + k) % n).flatMap((i) => {
    const sheet = doc.wb.sheets[i];
    return [...sheet.cells].filter(([, c]) => typeof c.v === 'string' && !c.f && c.sp === undefined && (!sheet.protect || c.s?.unlocked)).sort((a, b) => a[0] - b[0]).map(([k, c]) => {
      const r = Math.floor(k / 16384), col = k % 16384, text = c.v as string;
      const show = () => { if (doc.active !== i) setSheet(i); grid.select(r, col); };
      return { text, where: `${sheet.name} · ${cellName(r, col)}`, show, replace: (from: number, to: number, by: string) => { show(); doc.input(r, col, text.slice(0, from) + by + text.slice(to)); } };
    });
  });
  void spellDialog(speller, units, (l) => localStorage.setItem('tableur.spell', l));
}

function backstage(): void {
  if (grid.edit && !grid.commitEdit()) return;
  const formatBtn = (label: string, desc: string, ic: IconNode, fn: () => void) =>
    h('button', { onclick: () => { close(); fn(); } }, icon(ic, 22), h('div', {}, label, h('small', {}, desc)));
  const items: BackstageItem[] = [
    { label: $L('Nouveau'), icon: I.FilePlus, panel: () => h('div', { class: 'bs-list' }, ...TEMPLATES.map((t) =>
      formatBtn(t.name, t.desc, I.Sheet, () => newDoc(t.make(), t.name === $L('Classeur vide') ? $L('Classeur{0}', counter++) : t.name)))) },
    files.items.open,
    { label: $L('Enregistrer'), icon: I.Save, action: () => void save() },
    { label: $L('Enregistrer sous'), icon: I.SaveAll, panel: () => h('div', { class: 'bs-list' },
      formatBtn($L('Classeur Excel (.xlsx)'), $L('Recommandé : Excel, LibreOffice, Google Sheets, Numbers…'), I.FileDown, () => void save(true, 'xlsx')),
      formatBtn($L('Classeur OpenDocument (.ods)'), $L('Format libre : LibreOffice, Collabora, OnlyOffice…'), I.FileDown, () => void save(true, 'ods')),
      formatBtn($L('CSV, séparateur point-virgule (.csv)'), $L('Feuille active seulement, valeurs sans mise en forme'), I.FileText, () => void save(true, 'csv'))) },
    { label: $L('Exporter'), icon: I.FileOutput, panel: () => h('div', { class: 'bs-list' },
      formatBtn('PDF', $L('Choisissez « Enregistrer au format PDF » comme imprimante'), I.FileType, printDialog)) },
    files.items.protect,
    files.items.versions,
    { label: $L('Imprimer'), icon: I.Printer, action: printDialog },
    { label: $L('Fermer'), icon: I.X, action: () => void closeDoc() },
    { label: $L('Quitter Tableur'), icon: I.Power, action: quit },
    { label: 'Options', icon: I.Settings, panel: () => h('div', { class: 'bs-list' },
      ...([['auto', $L('Automatique (comme le système)')], ['light', $L('Clair')], ['dark', $L('Sombre')]] as const).map(([v, l]) =>
        h('button', { class: getTheme() === v ? 'active' : '', 'aria-pressed': String(getTheme() === v), onclick: () => { applyTheme(v); close(); } }, icon(I.SunMoon, 22), h('div', {}, $L('Thème : {0}', l)))),
      ...langButtons(keepWork)) },
    { label: $L('Aide'), icon: I.Keyboard, panel: () => h('div', { class: 'bs-list' },
      formatBtn($L('Raccourcis clavier'), $L('Les mêmes qu’Excel (F1) ; ⌘ à la place de Ctrl sur iPad'), I.Keyboard, shortcutsDialog),
      formatBtn($L('Insérer une fonction'), $L('Toutes les fonctions, en français, avec leur explication'), I.SquareFunction, insertFunction),
      formatBtn($L('Rechercher une commande'), $L('Tapez ce que vous voulez faire dans le champ Rechercher (Alt+Q)'), I.Search, () => cmdSearch.focus())) },
    { label: $L('À propos'), icon: I.Info, panel: () => h('div', { class: 'bs-note' },
      h('p', {}, $L('Tableur 0.4 — fait partie de la suite libre Texte, Tableur et Diapo.')),
      h('p', {}, $L('Logiciel libre sous licence MPL-2.0. Fonctionne entièrement hors ligne : aucune donnée ne quitte votre appareil, aucune télémétrie, aucun compte.')),
      h('p', {}, $L('Formules en français, comme dans Excel (SOMME, SI, RECHERCHEV…), avec le point-virgule comme séparateur. Les fichiers gardent les noms anglais, compris par tous les tableurs.')),
      h('p', {}, $L('Composants libres : JSZip, Lucide, Hunspell, dictionnaires Grammalecte, polices Carlito, Caladea, Arimo, Tinos et Cousine.'))) },
  ];
  const close = openBackstage('Tableur', items);
}
function quit(): void {
  void quitApp({
    appName: 'Tableur',
    unsaved: () => docs.filter((d) => d.dirty).length,
    discard: async () => { leaving = true; clearTimeout(draftTimer); await store.remove('tableur.drafts'); },
    nativeQuit: () => { if (!android?.quit) return false; android.quit(); return true; },
  });
}

// ---------- Recherche de commandes ----------
const cmdSearch = createCommandSearch({
  commands: () => ribbon.commands(),
  onFindText: (q) => { find(false); setTimeout(() => { const i = document.querySelector<HTMLInputElement>('.find-dlg input'); if (i) { i.value = q; i.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter' })); } }, 30); },
  synonyms: lang === 'fr' ? {
    somme: ['total', 'additionner'], moyenne: ['moyen'], fusionner: ['regrouper', 'cellules'], bordures: ['cadre', 'trait'],
    'figer les volets': ['bloquer', 'fixer', 'entete', 'titres'], trier: ['ordre', 'classer', 'alphabetique'], doublons: ['double', 'unique'],
    pourcentage: ['%'], monetaire: ['euro', 'devise', 'argent'], quadrillage: ['grille', 'lignes'], 'renvoyer a la ligne': ['retour', 'texte long'],
    'largeur de colonne': ['taille'], 'hauteur de ligne': ['taille'], 'insérer une fonction': ['formule', 'calcul'], tableau: ['mise en forme'],
  } : {
    sum: ['total', 'add'], average: ['mean'], merge: ['combine', 'join', 'cells'], borders: ['frame', 'line'],
    freeze: ['lock', 'fix', 'header', 'titles'], sort: ['order', 'alphabetical'], duplicate: ['double', 'unique'],
    percent: ['%'], currency: ['euro', 'dollar', 'pound', 'money'], gridlines: ['grid', 'lines'], wrap: ['return', 'long text'],
    'column width': ['size'], 'row height': ['size'], function: ['formula', 'calculation'], table: ['format'],
  },
});
shell.searchSlot.append(cmdSearch.el);

// ---------- Plateformes ----------
setGestureFallback((name, run) => new Promise((resolve) => {
  let done = false;
  openDialog($L('Classeur prêt'), h('p', {}, $L('« {0} » est prêt. Touchez le bouton, puis choisissez « Enregistrer dans Fichiers ».', name)), [
    { label: $L('Annuler') },
    { label: $L('Enregistrer dans Fichiers'), primary: true, action: () => { done = true; run().then(() => resolve(true), () => resolve(false)); } },
  ], () => { if (!done) resolve(false); });
}));
persistStorage();
offerInstall('Tableur');
/** Avant un rechargement : le travail en cours est gardé et retrouvé ensuite. */
async function keepWork(): Promise<void> { await writeDraft(); leaving = true; }
offerUpdates('Tableur', keepWork);
(window as unknown as { launchQueue?: { setConsumer(fn: (p: { files: FileSystemFileHandle[] }) => void): void } }).launchQueue?.setConsumer(async (p) => {
  for (const fh of p.files) { const file = await fh.getFile(); await openData(file.name, await file.arrayBuffer(), fh); }
});
// Android : classeur reçu par « Ouvrir avec » ou « Partager ».
async function receiveAndroidFile(): Promise<void> {
  const raw = android?.takeFile?.();
  if (!raw) return;
  const f = JSON.parse(raw) as { name?: string; mime?: string; data?: string; error?: string };
  if (f.error || !f.data) {
    openDialog($L('Impossible d’ouvrir le fichier'), h('p', {}, $L('Le classeur reçu n’a pas pu être lu. Enregistrez-le d’abord dans Fichiers, puis ouvrez-le depuis Fichier › Ouvrir.')));
    return;
  }
  let name = f.name || $L('Classeur');
  const ext = ({ 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'xlsx', 'application/vnd.oasis.opendocument.spreadsheet': 'ods', 'text/csv': 'csv', 'text/comma-separated-values': 'csv' } as Record<string, string>)[f.mime ?? ''];
  if (ext && !/\.(xlsx|ods|csv)$/i.test(name)) name += `.${ext}`;
  const bin = atob(f.data);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  await openData(name, bytes.buffer);
}
Object.assign(window as object, { __tableurIncoming: () => void receiveAndroidFile() });
// Clavier virtuel : la cellule active reste visible.
window.addEventListener('app-viewport', () => requestAnimationFrame(() => { grid.refresh(); if (grid.edit) grid.scrollToCell(grid.edit.r, grid.edit.c); }));

// ---------- Démarrage ----------
(async () => {
  type Draft = { name: string; format: SaveFormat; active: number; data: WorkbookData };
  const drafts = await files.openDrafts<Draft>((await store.get<Draft[]>('tableur.drafts')) ?? []);
  if (drafts.length) {
    for (const d of drafts) {
      const rec = makeDoc(fromData(d.data), d.name, d.format);
      rec.dirty = true;
      rec.password = d.password;
      show(rec, d.active);
    }
    toast(drafts.length > 1 ? $L('{0} classeurs non enregistrés ont été récupérés.', drafts.length) : $L('Votre dernier classeur non enregistré a été récupéré.'), 4000);
  } else { shell.setTitle(cur.name); restoreView(); updateUI(); }
  grid.el.focus({ preventScroll: true });
  if (innerWidth < 600) setZoom(0.9);
  await receiveAndroidFile();
  await receiveSystemFiles((f) => openData(f.name, f.data, f.handle), (name) => toast($L('« {0} » n’a pas pu être lu.', name)));
})();

// Pour les tests automatisés et le débogage.
Object.assign(window as object, { __tableur: { grid, docs, get cur() { return cur; }, cellName, colName, quoteSheet, editValue } });
