// Publipostage : choix du fichier, destinataires, correspondance des champs, aperçu et fusion.
// SPDX-License-Identifier: MPL-2.0
import { $L, locale, many } from '@suite/ui/i18n';
import type { Editor, JSONContent } from '@tiptap/core';
import { askText, h, openDialog, toast } from '@suite/ui';
import { openFile, saveFile, type FileType } from '@suite/platform';
import { fieldKey, fieldNames, mergeAll, mergeOne, setMergePreview } from './merge';
import type { MergeSheet } from './merge-data';

const DATA: FileType[] = [{ description: $L('Classeur ou liste'), mime: 'application/octet-stream', extensions: ['.xlsx', '.xlsm', '.ods', '.csv', '.tsv', '.txt'] }];
const ZIP: FileType = { description: 'Archive (.zip)', mime: 'application/zip', extensions: ['.zip'] };

/** Liste liée à un document ouvert (gardée en mémoire seulement : elle contient des données personnelles). */
export interface MergeSource { file: string; sheet: MergeSheet; off: Set<number>; map: Map<string, string>; at: number }

export interface MergeHost {
  editor: Editor;
  get: () => MergeSource | undefined;
  set: (s: MergeSource | undefined) => void;
  /** Document à fusionner, sans marques de révision. */
  json: () => JSONContent;
  name: () => string;
  openResult: (name: string, json: JSONContent) => void;
  print: () => void;
  toDocx: (json: JSONContent, name: string) => Promise<Blob>;
  /** L'aperçu change la largeur des mots : la page est recalculée. */
  relayout: () => void;
  update: () => void;
}

const plural = (n: number, one: string, more = `${one}s`) => `${n.toLocaleString(locale)} ${many(n) ? more : one}`;

export class MailMerge {
  previewing = false;
  constructor(private host: MergeHost) {}

  get source(): MergeSource | undefined { return this.host.get(); }
  get columns(): string[] { return this.source?.sheet.columns ?? []; }
  private included(s: MergeSource): number[] { return s.sheet.rows.map((_, i) => i).filter((i) => !s.off.has(i)); }

  private column(s: MergeSource, field: string): number {
    const cols = s.sheet.columns, to = s.map.get(field);
    if (to !== undefined) return cols.indexOf(to);
    const i = cols.indexOf(field);
    return i >= 0 ? i : cols.findIndex((c) => fieldKey(c) === fieldKey(field));
  }
  private valueOf(s: MergeSource, row: number) { return (field: string): string => { const c = this.column(s, field); return c < 0 ? '' : s.sheet.rows[row][c]; }; }
  private unmatched(s: MergeSource): string[] { return fieldNames(this.host.editor.getJSON()).filter((f) => !s.map.has(f) && this.column(s, f) < 0); }

  // ---------- Source ----------
  async choose(): Promise<void> {
    const f = await openFile(DATA);
    if (f) await this.use(f.name, f.data);
  }
  async use(name: string, data: ArrayBuffer): Promise<void> {
    let sheets: MergeSheet[];
    try { sheets = await (await import('./merge-data')).readData(name, data); } catch (e) {
      console.error(e);
      openDialog($L('Impossible d’ouvrir la liste'), h('p', {}, $L('« {0} » n’a pas pu être lu. Choisissez un classeur .xlsx ou .ods, ou un fichier .csv.', name)));
      return;
    }
    if (!sheets.length) {
      openDialog($L('Aucun destinataire'), h('p', {}, $L('« {0} » ne contient pas de liste. La première ligne doit donner le titre des colonnes (Nom, Prénom, Adresse…), puis une ligne par personne.', name)));
      return;
    }
    const sheet = sheets.length > 1 ? await this.pickSheet(sheets) : sheets[0];
    if (!sheet) return;
    const s: MergeSource = { file: name, sheet, off: new Set(sheet.hidden), map: new Map(), at: 0 };
    s.at = this.included(s)[0] ?? 0;
    this.host.set(s);
    this.refresh();
    const n = this.included(s).length;
    toast($L('{0} dans « {1} »{2}.', plural(n, $L('destinataire')), name, sheet.hidden.length ? $L(' ({0} laissées de côté)', plural(sheet.hidden.length, $L('ligne filtrée'), $L('lignes filtrées'))) : ''), 4500);
    if (this.unmatched(s).length) this.match();
  }
  private pickSheet(sheets: MergeSheet[]): Promise<MergeSheet | null> {
    return new Promise((resolve) => {
      const sel = h('select', { class: 'ui-input' }, ...sheets.map((s, i) => h('option', { value: String(i) }, `${s.name} (${plural(s.rows.length, $L('ligne'))})`)));
      openDialog($L('Choisir la feuille'), h('label', { class: 'ui-field' }, $L('Feuille contenant les destinataires'), sel),
        [{ label: $L('Annuler') }, { label: 'OK', primary: true, action: () => resolve(sheets[Number(sel.value)]) }], () => resolve(null));
    });
  }
  private need(): MergeSource | null {
    const s = this.source;
    if (!s) toast($L('Choisissez d’abord la liste des destinataires (.xlsx, .ods ou .csv).'));
    return s ?? null;
  }

  recipients(): void {
    const s = this.need();
    if (!s) return;
    const { columns, rows } = s.sheet;
    const off = new Set(s.off), shown = columns.slice(0, 6), info = h('div', { class: 'dlg-info', 'aria-live': 'polite' });
    const boxes = rows.map((r, i) => h('input', { type: 'checkbox', checked: !off.has(i), 'aria-label': r.slice(0, 3).filter(Boolean).join(' '),
      onchange: (e: Event) => { if ((e.target as HTMLInputElement).checked) off.delete(i); else off.add(i); count(); } }));
    const all = h('input', { type: 'checkbox', 'aria-label': $L('Tout cocher ou décocher'), onchange: () => { boxes.forEach((b, i) => { b.checked = all.checked; if (all.checked) off.delete(i); else off.add(i); }); count(); } });
    const count = () => { const n = rows.length - off.size; info.textContent = $L('{0} sur {1}', plural(n, $L('destinataire')), rows.length); all.checked = n === rows.length; all.indeterminate = n > 0 && n < rows.length; };
    count();
    const table = h('table', { class: 'mm-table' }, h('thead', {}, h('tr', {}, h('th', {}, all), ...shown.map((c) => h('th', {}, c)))),
      h('tbody', {}, ...rows.map((r, i) => h('tr', {}, h('td', {}, boxes[i]), ...shown.map((_, c) => h('td', {}, r[c]))))));
    openDialog($L('Destinataires'), h('div', { class: 'mm-dlg' }, h('p', { class: 'mm-file' }, `${s.file} — ${s.sheet.name}`), h('div', { class: 'mm-scroll' }, table), info),
      [{ label: $L('Annuler') }, { label: 'OK', primary: true, action: () => { s.off = off; const inc = this.included(s); if (!inc.includes(s.at)) s.at = inc[0] ?? 0; this.refresh(); } }]);
  }

  /** Fait correspondre les champs du document aux colonnes de la liste. */
  match(): void {
    const s = this.need();
    if (!s) return;
    const fields = fieldNames(this.host.editor.getJSON());
    if (!fields.length) { toast($L('Le document ne contient pas encore de champ.')); return; }
    const sels = fields.map((f) => {
      const cur = this.column(s, f);
      return h('select', { class: 'ui-input' }, h('option', { value: '', selected: cur < 0 }, $L('(laisser vide)')), ...s.sheet.columns.map((c, i) => h('option', { value: c, selected: i === cur }, c)));
    });
    openDialog($L('Faire correspondre les champs'), h('div', { class: 'mm-dlg' }, h('p', {}, $L('Pour chaque champ du document, choisissez la colonne de la liste.')),
      ...fields.map((f, i) => h('label', { class: 'mm-match' }, h('span', {}, `«${f}»`), sels[i]))),
      [{ label: $L('Annuler') }, { label: 'OK', primary: true, action: () => { fields.forEach((f, i) => s.map.set(f, sels[i].value)); this.refresh(); } }]);
  }

  // ---------- Champs ----------
  insert(name: string): void { this.host.editor.chain().focus().insertMergeField(name).run(); }
  async insertOther(): Promise<void> {
    const n = (await askText($L('Insérer un champ'), $L('Nom de la colonne'), ''))?.trim();
    if (n) this.insert(n);
  }
  fieldMenu(): { label: string; action: () => void }[] {
    return [...this.columns.map((c) => ({ label: c, action: () => this.insert(c) })),
      ...(this.source ? [] : [{ label: $L('Choisir la liste des destinataires…'), action: () => void this.choose() }]),
      { label: $L('Autre champ…'), action: () => void this.insertOther() }];
  }

  // ---------- Aperçu ----------
  togglePreview(): void {
    if (!this.previewing && !this.need()) return;
    this.previewing = !this.previewing;
    this.refresh();
  }
  /** Remet l'affichage en accord avec le document affiché (changement d'onglet, de liste, de destinataire). */
  refresh(): void {
    const s = this.source;
    if (!s) this.previewing = false;
    setMergePreview(this.previewing && s?.sheet.rows[s.at] ? this.valueOf(s, s.at) : null);
    this.host.relayout();
    this.host.update();
  }
  step(d: number): void {
    const s = this.need();
    if (!s) return;
    const inc = this.included(s), i = inc.indexOf(s.at) + d;
    if (inc[i] === undefined) { toast(d > 0 ? $L('Dernier destinataire.') : $L('Premier destinataire.')); return; }
    s.at = inc[i];
    this.previewing = true;
    this.refresh();
    toast($L('{0} sur {1} : {2}', i + 1, inc.length, s.sheet.rows[s.at].slice(0, 3).filter(Boolean).join(' ')), 1800);
  }

  // ---------- Fusion ----------
  finish(): void {
    const s = this.need();
    if (!s) return;
    const doc = this.host.json();
    if (!fieldNames(doc).length) { toast($L('Insérez d’abord un champ dans le document : Nom, Prénom, Montant…'), 4000); return; }
    const inc = this.included(s);
    if (!inc.length) { toast($L('Aucun destinataire n’est coché.')); return; }
    const radio = (name: string, value: string, label: string, checked = false) => h('label', { class: 'dlg-check' }, h('input', { type: 'radio', name, value, checked }), ` ${label}`);
    const from = h('input', { class: 'ui-input mm-num', type: 'number', min: '1', max: String(inc.length), value: '1', 'aria-label': $L('Premier destinataire') });
    const to = h('input', { class: 'ui-input mm-num', type: 'number', min: '1', max: String(inc.length), value: String(inc.length), 'aria-label': $L('Dernier destinataire') });
    const names = h('select', { class: 'ui-input' }, ...s.sheet.columns.map((c, i) => h('option', { value: String(i), selected: fieldKey(c) === 'nom' }, c)));
    const missing = this.unmatched(s);
    const body = h('div', { class: 'mm-dlg' },
      missing.length ? h('p', { class: 'mm-warn' }, $L('Sans colonne correspondante, donc laissés vides : {0}.', missing.join(', '))) : null,
      h('fieldset', {}, h('legend', {}, $L('Résultat')),
        radio('mm-out', 'doc', $L('Un nouveau document, une page neuve par destinataire'), true),
        radio('mm-out', 'print', $L('Imprimer ou enregistrer en PDF')),
        radio('mm-out', 'zip', $L('Un fichier Word par destinataire, dans une archive .zip')),
        h('label', { class: 'mm-match mm-sub' }, h('span', {}, $L('Nommer les fichiers d’après')), names)),
      h('fieldset', {}, h('legend', {}, $L('Destinataires')),
        radio('mm-who', 'all', $L('Tous ({0})', inc.length), true),
        radio('mm-who', 'one', $L('Seulement celui de l’aperçu')),
        h('div', { class: 'mm-range' }, radio('mm-who', 'range', $L('Du numéro')), from, $L(' au '), to)));
    for (const i of [from, to]) i.addEventListener('input', () => { body.querySelector<HTMLInputElement>('input[value=range]')!.checked = true; });
    const picked = (n: string) => body.querySelector<HTMLInputElement>(`input[name=${n}]:checked`)!.value;
    openDialog($L('Terminer la fusion'), body, [{ label: $L('Annuler') }, { label: $L('Fusionner'), primary: true, action: () => {
      const a = Math.max(1, Number(from.value) || 1), b = Math.min(inc.length, Number(to.value) || inc.length);
      const list = picked('mm-who') === 'all' ? inc : picked('mm-who') === 'one' ? [s.at] : inc.slice(a - 1, b);
      if (!list.length) { toast($L('Aucun destinataire dans cet intervalle.')); return false; }
      if (picked('mm-out') === 'zip') void this.zip(doc, s, list, Number(names.value));
      else {
        this.host.openResult($L('{0} - fusion', this.host.name()), mergeAll(doc, list.map((r) => this.valueOf(s, r))));
        if (picked('mm-out') === 'print') this.host.print();
        else toast(`${plural(list.length, $L('exemplaire créé'), $L('exemplaires créés'))}.`);
      }
      return true;
    } }]);
  }

  private async zip(doc: JSONContent, s: MergeSource, list: number[], col: number): Promise<void> {
    try {
      const { default: JSZip } = await import('jszip');
      const zip = new JSZip(), used = new Set<string>();
      for (const [i, r] of list.entries()) {
        if (list.length > 20 && i % 10 === 0) { toast($L('Création des fichiers : {0} sur {1}…', i, list.length)); await new Promise((ok) => setTimeout(ok)); }
        const who = (s.sheet.rows[r][col] || String(i + 1)).replace(/[\\/:*?"<>|\u0000-\u001f]/g, ' ').trim().slice(0, 80);
        let name = `${this.host.name()} - ${who}`;
        for (let k = 2; used.has(name.toLowerCase()); k++) name = `${this.host.name()} - ${who} (${k})`;
        used.add(name.toLowerCase());
        zip.file(`${name}.docx`, await (await this.host.toDocx(mergeOne(doc, this.valueOf(s, r)), name)).arrayBuffer());
      }
      const blob = await zip.generateAsync({ type: 'blob', compression: 'DEFLATE' });
      if (await saveFile($L('{0} - fusion.zip', this.host.name()), blob, ZIP)) toast($L('{0} dans l’archive.', plural(list.length, $L('fichier enregistré'), $L('fichiers enregistrés'))));
    } catch (e) { console.error(e); toast($L('La création des fichiers a échoué.')); }
  }
}
