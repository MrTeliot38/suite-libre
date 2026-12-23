// Volet Révision : commentaires (avec réponses) et liste des modifications suivies.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import type { Editor } from '@tiptap/core';
import type { SelectionBookmark } from '@tiptap/pm/state';
import { TextSelection } from '@tiptap/pm/state';
import { h, icon, openDialog, toast } from '@suite/ui';
import * as I from 'lucide';
import { activateComment, addComment, authorColor, changes, commentAt, comments, formatStamp, initials, resolveChanges, stampNow, updateComment, type Change, type CommentItem } from './review';

export type ReviewTab = 'comments' | 'changes';
export class ReviewPane {
  readonly el: HTMLElement;
  private body: HTMLElement;
  private tabs: Record<ReviewTab, HTMLButtonElement>;
  private tab: ReviewTab = 'comments';
  private draft: SelectionBookmark | null = null;
  private replyTo: string | null = null;
  private editing: string | null = null;
  private sig = '';
  private queued = false;

  constructor(private editor: Editor, private author: () => Promise<string | null>, private onToggle: (open: boolean) => void) {
    const tab = (id: ReviewTab) => h('button', { class: 'nav-tab', role: 'tab', 'data-tab': id, onclick: () => { this.tab = id; this.render(true); } });
    this.tabs = { comments: tab('comments'), changes: tab('changes') };
    this.body = h('div', { class: 'rv-list', role: 'tabpanel' });
    this.el = h('aside', { class: 'review-pane', hidden: true, 'aria-label': $L('Révision') },
      h('div', { class: 'nav-head' }, h('b', {}, $L('Révision')),
        h('button', { class: 'nav-icon', title: $L('Fermer le volet'), 'aria-label': $L('Fermer le volet'), onclick: () => this.close() }, icon(I.X, 16))),
      h('div', { class: 'nav-tabs', role: 'tablist' }, this.tabs.comments, this.tabs.changes), this.body);
    editor.on('transaction', ({ transaction }) => {
      if (this.draft && transaction.docChanged) this.draft = this.draft.map(transaction.mapping);
      if (this.isOpen) this.schedule();
    });
    editor.on('selectionUpdate', () => { if (this.isOpen && !this.el.contains(document.activeElement)) activateComment(editor, commentAt(editor.state)); });
  }

  get isOpen(): boolean { return !this.el.hidden; }
  open(tab: ReviewTab = this.tab): void {
    this.tab = tab;
    const was = this.isOpen;
    this.el.hidden = false;
    this.render(true);
    if (!was) this.onToggle(true);
  }
  close(): void {
    this.el.hidden = true;
    this.draft = null;
    activateComment(this.editor, null);
    this.onToggle(false);
    this.editor.commands.focus();
  }
  toggle(tab: ReviewTab): void { if (this.isOpen && this.tab === tab) this.close(); else this.open(tab); }
  schedule(): void {
    if (this.queued) return;
    this.queued = true;
    requestAnimationFrame(() => { this.queued = false; this.render(); });
  }

  // ---------- Commentaires ----------
  /** Commente le texte sélectionné, ou le mot sous le curseur. */
  async newComment(): Promise<void> {
    const { state } = this.editor;
    let sel = state.selection;
    if (sel.empty && sel.$from.parent.isTextblock) {
      const text = sel.$from.parent.textBetween(0, sel.$from.parent.content.size, undefined, '\ufffc'), at = sel.$from.parentOffset;
      const a = at - (/[\p{L}\p{N}'’-]*$/u.exec(text.slice(0, at))![0].length), b = at + /^[\p{L}\p{N}'’-]*/u.exec(text.slice(at))![0].length;
      if (b > a) sel = TextSelection.create(state.doc, sel.$from.start() + a, sel.$from.start() + b);
    }
    if (sel.empty || !(sel instanceof TextSelection)) { toast($L('Sélectionnez le texte à commenter.')); return; }
    const mark = sel.getBookmark();
    if (!(await this.author())) return;
    this.draft = mark;
    this.open('comments');
    this.body.querySelector<HTMLTextAreaElement>('.rv-draft textarea')?.focus();
  }
  private composer(value: string, label: string, ok: string, done: (text: string) => void, cancel: () => void): HTMLElement {
    const area = h('textarea', { class: 'ui-input rv-area', rows: '3', 'aria-label': label, placeholder: label, spellcheck: 'true' }) as HTMLTextAreaElement;
    area.value = value;
    const send = () => { const t = area.value.trim(); if (t) done(t); else cancel(); };
    area.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); send(); }
      if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); cancel(); }
    });
    return h('div', { class: 'rv-compose' }, area, h('div', { class: 'rv-row' },
      h('button', { class: 'ui-button', onclick: cancel }, $L('Annuler')), h('button', { class: 'ui-button primary', title: $L('Ctrl+Entrée'), onclick: send }, ok)));
  }
  private head(s: { author: string; date: string }): HTMLElement {
    return h('div', { class: 'rv-head' }, h('span', { class: 'rv-avatar', style: `background:${authorColor(s.author)}`, 'aria-hidden': 'true' }, initials(s.author)),
      h('div', {}, h('b', {}, s.author || $L('Auteur inconnu')), h('small', {}, formatStamp(s.date))));
  }
  private commentCard(c: CommentItem, active: boolean): HTMLElement {
    const { editor } = this;
    const d = c.data;
    const refresh = () => this.render(true);
    const act = (ic: I.IconNode, label: string, fn: () => void) => h('button', { class: 'nav-icon', title: label, 'aria-label': label, onclick: (e: Event) => { e.stopPropagation(); fn(); } }, icon(ic, 15));
    const card = h('div', { class: `rv-card${d.done ? ' done' : ''}${active ? ' active' : ''}`, 'data-id': c.id, tabindex: '0', role: 'article', 'aria-label': $L('Commentaire de {0} : {1}', d.author, d.text),
      onclick: (e: Event) => { if (!(e.target as HTMLElement).closest('button, textarea')) this.reveal(c.from, c.to, c.id); },
      onkeydown: (e: Event) => { if ((e as KeyboardEvent).key === 'Enter' && e.target === card) this.reveal(c.from, c.to, c.id); } },
    h('div', { class: 'rv-top' }, this.head(d), h('div', { class: 'rv-tools' },
      act(d.done ? I.RotateCcw : I.Check, d.done ? $L('Rouvrir') : $L('Marquer comme résolu'), () => { updateComment(editor, c.id, { ...d, done: !d.done }); refresh(); }),
      act(I.Pencil, $L('Modifier'), () => { this.editing = c.id; refresh(); this.focusArea(c.id); }),
      act(I.Trash2, $L('Supprimer'), () => { updateComment(editor, c.id, null); refresh(); }))),
    h('div', { class: 'rv-quote' }, c.quote.length > 90 ? `${c.quote.slice(0, 89)}…` : c.quote),
    this.editing === c.id
      ? this.composer(d.text, $L('Commentaire'), $L('Enregistrer'), (text) => { this.editing = null; updateComment(editor, c.id, { ...d, text }); refresh(); }, () => { this.editing = null; refresh(); })
      : h('p', { class: 'rv-text' }, d.text),
    ...(d.replies ?? []).map((r, i) => h('div', { class: 'rv-reply' }, h('div', { class: 'rv-top' }, this.head(r),
      act(I.X, $L('Supprimer la réponse'), () => { updateComment(editor, c.id, { ...d, replies: d.replies!.filter((_, j) => j !== i) }); refresh(); })), h('p', { class: 'rv-text' }, r.text))),
    d.done ? h('span', { class: 'rv-badge' }, $L('Résolu'))
      : this.replyTo === c.id
        ? this.composer('', $L('Votre réponse'), $L('Répondre'), (text) => { this.replyTo = null; void this.author().then((author) => { if (author) updateComment(editor, c.id, { ...d, replies: [...(d.replies ?? []), { author, date: stampNow(), text }] }); refresh(); }); }, () => { this.replyTo = null; refresh(); })
        : h('button', { class: 'rv-link', onclick: () => { this.replyTo = c.id; refresh(); this.focusArea(c.id); } }, $L('Répondre')));
    return card;
  }
  private focusArea(id: string): void { this.body.querySelector<HTMLTextAreaElement>(`.rv-card[data-id="${id}"] textarea`)?.focus(); }
  private reveal(from: number, to: number, id: string | null): void {
    const { editor } = this;
    const max = editor.state.doc.content.size;
    editor.chain().focus().setTextSelection({ from: Math.min(from, max), to: Math.min(to, max) }).scrollIntoView().run();
    activateComment(editor, id);
    const at = editor.view.domAtPos(Math.min(from, max)).node;
    (at instanceof HTMLElement ? at : at.parentElement)?.scrollIntoView({ block: 'center' });
  }
  stepComment(dir: 1 | -1): void {
    const list = comments(this.editor.state.doc);
    if (!list.length) { toast($L('Aucun commentaire.')); return; }
    const at = this.editor.state.selection.from;
    const c = dir > 0 ? list.find((x) => x.from > at) ?? list[0] : [...list].reverse().find((x) => x.from < at) ?? list[list.length - 1];
    this.open('comments');
    this.reveal(c.from, c.to, c.id);
  }
  deleteComment(): void {
    const id = commentAt(this.editor.state);
    if (!id) { toast($L('Placez le curseur dans un texte commenté.')); return; }
    updateComment(this.editor, id, null);
  }
  deleteAllComments(): void {
    const { editor } = this;
    const n = comments(editor.state.doc).length;
    if (!n) { toast($L('Aucun commentaire.')); return; }
    openDialog($L('Supprimer les commentaires'), h('p', {}, n > 1 ? $L('Supprimer les {0} commentaires du document ? Annuler (Ctrl+Z) les rétablit.', n) : $L('Supprimer le commentaire du document ? Annuler (Ctrl+Z) le rétablit.')), [
      { label: $L('Annuler') }, { label: $L('Supprimer'), primary: true, action: () => { editor.view.dispatch(editor.state.tr.removeMark(0, editor.state.doc.content.size, editor.schema.marks.comment).setMeta('review:skip', true)); } }]);
  }

  // ---------- Modifications ----------
  private changeAt(): Change | undefined {
    const { from, to } = this.editor.state.selection;
    return changes(this.editor.state.doc).find((c) => c.from <= to && c.to >= from);
  }
  stepChange(dir: 1 | -1): void {
    const list = changes(this.editor.state.doc);
    if (!list.length) { toast($L('Le document ne contient aucune modification suivie.')); return; }
    const { from, to } = this.editor.state.selection;
    const c = dir > 0 ? list.find((x) => x.from >= to && !(x.from === from && x.to === to)) ?? list[0] : [...list].reverse().find((x) => x.to <= from) ?? list[list.length - 1];
    this.reveal(c.from, c.to, null);
  }
  /** Accepte ou refuse la modification sélectionnée (ou celles de la sélection), puis va à la suivante. */
  resolve(accept: boolean, change?: Change): void {
    const { editor } = this;
    const sel = editor.state.selection;
    const c = change ?? this.changeAt();
    if (!c) { this.stepChange(1); return; }
    const several = !change && !sel.empty && changes(editor.state.doc).filter((x) => x.from < sel.to && x.to > sel.from).length > 1;
    editor.view.dispatch(resolveChanges(editor.state.tr, accept, several ? { from: sel.from, to: sel.to } : c));
    if (changes(editor.state.doc).length) this.stepChange(1); else toast(accept ? $L('Toutes les modifications ont été traitées.') : $L('Toutes les modifications ont été traitées.'));
  }
  resolveAll(accept: boolean): void {
    const { editor } = this;
    const n = changes(editor.state.doc).length;
    if (!n) { toast($L('Le document ne contient aucune modification suivie.')); return; }
    editor.view.dispatch(resolveChanges(editor.state.tr, accept));
    toast(n > 1 ? (accept ? $L('{0} modifications acceptées.', n) : $L('{0} modifications refusées.', n)) : accept ? $L('1 modification acceptée.') : $L('1 modification refusée.'));
  }
  private changeCard(c: Change): HTMLElement {
    const text = c.text.replace(/¶/g, ' ¶ ').trim();
    const what = c.kind === 'insertion' ? $L('Ajout') : $L('Suppression');
    const card = h('div', { class: 'rv-card', tabindex: '0', role: 'article', 'aria-label': $L('{0} de {1} : {2}', what, c.author, text),
      onclick: (e: Event) => { if (!(e.target as HTMLElement).closest('button')) this.reveal(c.from, c.to, null); },
      onkeydown: (e: Event) => { if ((e as KeyboardEvent).key === 'Enter' && e.target === card) this.reveal(c.from, c.to, null); } },
    this.head(c),
    h('p', { class: 'rv-text' }, h('b', {}, `${what} : `), h('span', { class: c.kind === 'insertion' ? 'rv-ins' : 'rv-del', style: `--tc:${authorColor(c.author)}` }, text.length > 160 ? `${text.slice(0, 159)}…` : text === '¶' ? $L('saut de paragraphe') : text)),
    h('div', { class: 'rv-row' },
      h('button', { class: 'ui-button', onclick: () => this.resolve(true, c) }, icon(I.Check, 14), $L(' Accepter')),
      h('button', { class: 'ui-button', onclick: () => this.resolve(false, c) }, icon(I.X, 14), $L(' Refuser'))));
    return card;
  }

  // ---------- Affichage ----------
  render(force = false): void {
    const { state } = this.editor;
    const cs = comments(state.doc), ch = changes(state.doc);
    const active = commentAt(state);
    const sig = JSON.stringify([this.tab, this.tab === 'comments' ? cs : ch, active, !!this.draft, this.replyTo, this.editing]);
    if (!force && sig === this.sig) return;
    // Une réponse en cours de frappe n'est pas perdue quand le document change.
    const area = this.body.querySelector('textarea');
    if (!force && area && this.body.contains(document.activeElement)) return;
    this.sig = sig;
    for (const [id, b] of Object.entries(this.tabs)) {
      const n = id === 'comments' ? cs.length : ch.length;
      b.textContent = `${id === 'comments' ? $L('Commentaires') : $L('Modifications')}${n ? ` (${n})` : ''}`;
      b.setAttribute('aria-selected', String(id === this.tab));
    }
    const top = this.body.scrollTop;
    const nodes: HTMLElement[] = [];
    if (this.tab === 'comments') {
      if (this.draft) nodes.push(h('div', { class: 'rv-card rv-draft active' }, this.composer('', $L('Votre commentaire'), $L('Commenter'), (text) => {
        const s = this.draft!.resolve(this.editor.state.doc);
        this.draft = null;
        void this.author().then((author) => { if (author && !s.empty) addComment(this.editor, s.from, s.to, { author, date: stampNow(), text }); this.render(true); });
      }, () => { this.draft = null; this.render(true); this.editor.commands.focus(); })));
      nodes.push(...cs.map((c) => this.commentCard(c, c.id === active)));
      if (!nodes.length) nodes.push(h('p', { class: 'nav-info' }, $L('Aucun commentaire. Sélectionnez du texte, puis « Nouveau commentaire ».')));
    } else {
      nodes.push(...ch.slice(0, 300).map((c) => this.changeCard(c)));
      if (ch.length > 300) nodes.push(h('p', { class: 'nav-info' }, $L('{0} autres modifications non affichées ici.', ch.length - 300)));
      if (!nodes.length) nodes.push(h('p', { class: 'nav-info' }, $L('Aucune modification suivie. Activez « Suivi des modifications » pour que chaque ajout et chaque suppression reste visible.')));
    }
    this.body.replaceChildren(...nodes);
    this.body.scrollTop = top;
    if (!force) this.body.querySelector('.rv-card.active')?.scrollIntoView({ block: 'nearest' });
  }
}
