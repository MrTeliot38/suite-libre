// Commandes sur les objets : groupes, alignement, connecteurs, liens et diagrammes.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { h, openDialog, toast } from '@suite/ui';
import { openExternal } from '@suite/platform';
import type { Deck } from './doc';
import type { SlideEditor } from './editor';
import { themeOf } from './design';
import { bestSides, bounds, copyEls, group, groupable, isConnector, outer, reroute, ungroup, wholeGroup, type Box } from './groups';
import { DIAGRAMS, buildDiagram } from './diagrams';
import { cleanUrl, hrefOf, linkLabel, resolveLink, slideLabel, textLink } from './links';
import { SIZES, uid, type DiagramData, type DiagramKind, type El, type Link, type ShapeEl, type ShapeKind, type Slide } from './model';
import { renderSlide } from './render';

type How = 'left' | 'hcenter' | 'right' | 'top' | 'vcenter' | 'bottom';

export function createObjectTools(deck: () => Deck, editor: SlideEditor) {
  const sel = () => deck().selected;
  /** Unités de travail : un groupe entier compte pour un seul objet. */
  const units = (): { els: El[]; box: Box }[] => {
    const all = sel(), els = deck().slide.elements, done = new Set<string>(), out: El[][] = [];
    for (const e of all) {
      const g = outer(e), whole = g && els.filter((k) => outer(k) === g).every((k) => all.includes(k));
      if (!whole) out.push([e]);
      else if (!done.has(g)) { done.add(g); out.push(all.filter((k) => outer(k) === g)); }
    }
    return out.map((u) => ({ els: u, box: u.length === 1 ? u[0] : bounds(u) }));
  };
  const shift = (els: El[], dx: number, dy: number) => { for (const e of els) { e.x = Math.round(e.x + dx); e.y = Math.round(e.y + dy); } };
  /** Un connecteur accroché suit ses objets : l'aligner n'aurait pas de sens. */
  const movable = () => units().filter((u) => !(u.els.length === 1 && isConnector(u.els[0]) && (u.els[0].from || u.els[0].to)));

  function align(how: How): void {
    const us = movable();
    if (!us.length) return;
    const { w: W, h: H } = SIZES[deck().pres.size];
    // Un seul objet : par rapport à la diapositive ; plusieurs : par rapport à leur ensemble.
    const x1 = us.length === 1 ? 0 : Math.min(...us.map((u) => u.box.x)), y1 = us.length === 1 ? 0 : Math.min(...us.map((u) => u.box.y));
    const x2 = us.length === 1 ? W : Math.max(...us.map((u) => u.box.x + u.box.w)), y2 = us.length === 1 ? H : Math.max(...us.map((u) => u.box.y + u.box.h));
    deck().change($L('Aligner'), () => {
      for (const { els, box: b } of us) shift(els, how === 'left' ? x1 - b.x : how === 'right' ? x2 - b.w - b.x : how === 'hcenter' ? (x1 + x2 - b.w) / 2 - b.x : 0,
        how === 'top' ? y1 - b.y : how === 'bottom' ? y2 - b.h - b.y : how === 'vcenter' ? (y1 + y2 - b.h) / 2 - b.y : 0);
    });
  }
  function distribute(hz: boolean): void {
    const us = movable().sort((a, b) => (hz ? a.box.x - b.box.x : a.box.y - b.box.y));
    if (us.length < 3) { toast($L('Sélectionnez au moins trois objets.')); return; }
    const first = us[0].box, last = us.at(-1)!.box, start = hz ? first.x : first.y;
    const gap = ((hz ? last.x + last.w : last.y + last.h) - start - us.reduce((s, u) => s + (hz ? u.box.w : u.box.h), 0)) / (us.length - 1);
    deck().change($L('Distribuer'), () => {
      let pos = start;
      for (const { els, box: b } of us) { const size = hz ? b.w : b.h; shift(els, hz ? pos - b.x : 0, hz ? 0 : pos - b.y); pos += size + gap; }
    });
  }

  // ---------- Groupes ----------
  const canGroup = () => sel().filter(groupable).length > 1 && !wholeGroup(deck().slide.elements, deck().sel);
  const canUngroup = () => sel().some((e) => !!outer(e));
  function groupSel(): void {
    const els = sel();
    if (els.some((e) => !groupable(e))) toast($L('Les titres, les zones de contenu et les tableaux ne peuvent pas être groupés.'));
    if (els.filter(groupable).length < 2) { toast($L('Sélectionnez au moins deux objets (Maj+clic).')); return; }
    editor.stopEdit();
    const d = deck();
    d.change($L('Grouper'), () => { group(d.slide, d.sel); });
    d.pick(d.sel.filter((id) => outer(d.el(id)!)));
    d.emit(false);
  }
  function ungroupSel(): void {
    const d = deck();
    if (!canUngroup()) return;
    let ids: string[] = [];
    d.change($L('Dissocier'), () => { ids = ungroup(d.slide, d.sel); });
    d.sel = ids;
    d.emit(false);
  }

  // ---------- Connecteurs ----------
  function connect(shape: ShapeKind, elbow: boolean): void {
    const els = sel().filter((e) => !isConnector(e)), d = deck();
    if (els.length < 2) { toast($L('Sélectionnez d’abord les objets à relier (Maj+clic), dans l’ordre.')); return; }
    // L'ordre de sélection donne le sens des flèches.
    els.sort((a, b) => d.sel.indexOf(a.id) - d.sel.indexOf(b.id));
    const made = els.slice(1).map((b, i): ShapeEl => {
      const a = els[i], [s1, s2] = bestSides(a, b);
      return { id: uid(), type: 'shape', shape, x: 0, y: 0, w: 0, h: 0, html: '', line: { color: '#595959', width: 2 }, name: $L('Connecteur'), from: { id: a.id, side: s1 }, to: { id: b.id, side: s2 },
        ...(elbow ? { elbow: s1 === 1 || s1 === 3 ? 'h' as const : 'v' as const } : {}) };
    });
    d.change($L('Relier les objets'), () => { d.slide.elements.push(...made); });
    d.sel = made.map((e) => e.id);
    d.emit(false);
  }

  // ---------- Liens ----------
  const currentLink = (): Link | undefined => {
    const ed = editor.tiptap;
    if (ed) { const href = ed.getAttributes('link').href as string | undefined; return href ? textLink(href) ?? undefined : undefined; }
    return sel()[0]?.link;
  };
  function linkDialog(): void {
    const ed = editor.tiptap, d = deck(), p = d.pres, had = currentLink();
    if (!ed && !sel().length) { toast($L('Sélectionnez un texte ou un objet, puis choisissez Lien.')); return; }
    const kind = h('select', { class: 'ui-input' }, ...([['url', $L('Site web ou adresse électronique')], ['slide', $L('Diapositive de cette présentation')], ['next', $L('Diapositive suivante')], ['prev', $L('Diapositive précédente')],
      ['first', $L('Première diapositive')], ['last', $L('Dernière diapositive')]] as const).map(([value, l]) => h('option', { value }, l))) as HTMLSelectElement;
    kind.value = had?.slide ? 'slide' : had?.go ?? 'url';
    const url = h('input', { class: 'ui-input', type: 'text', inputmode: 'url', placeholder: 'https://', value: had?.url?.replace(/^mailto:/, '') ?? '' }) as HTMLInputElement;
    const slide = h('select', { class: 'ui-input' }, ...p.slides.map((s, i) => h('option', { value: s.id }, slideLabel(p, i)))) as HTMLSelectElement;
    if (had?.slide) slide.value = had.slide;
    const err = h('p', { class: 'ui-error', role: 'alert', hidden: true }, $L('Adresse non reconnue. Exemples : https://exemple.org, nom@exemple.org'));
    const f1 = h('label', { class: 'ui-field' }, $L('Adresse : '), url), f2 = h('label', { class: 'ui-field' }, $L('Diapositive : '), slide);
    const sync = () => { f1.hidden = kind.value !== 'url'; f2.hidden = kind.value !== 'slide'; err.hidden = true; };
    kind.addEventListener('change', sync);
    sync();
    const apply = (l: Link | null) => {
      if (ed && editor.tiptap === ed) {
        const c = ed.chain().focus();
        if (!l) c.extendMarkRange('link').unsetLink().run();
        else if (ed.state.selection.empty && !ed.isActive('link')) c.insertContent([{ type: 'text', text: linkLabel(l, p).replace(/^mailto:/, ''), marks: [{ type: 'link', attrs: { href: hrefOf(l) } }] }]).unsetMark('link').run();
        else c.extendMarkRange('link').setLink({ href: hrefOf(l) }).run();
        return;
      }
      d.change($L('Lien'), () => { for (const e of d.selected) { if (l) e.link = { ...l }; else delete e.link; } });
    };
    const ok = (): boolean => {
      const u = kind.value === 'url' ? cleanUrl(url.value) : null;
      if (kind.value === 'url' && !u) { err.hidden = false; url.focus(); return false; }
      apply(u ? { url: u } : kind.value === 'slide' ? { slide: slide.value } : { go: kind.value as Link['go'] });
      return true;
    };
    const close = openDialog($L('Lien'), h('div', { class: 'fc-grid' }, h('label', { class: 'ui-field' }, $L('Lier à : '), kind), f1, f2, err,
      h('p', { class: 'muted' }, $L('Le lien s’active pendant le diaporama. Un site s’ouvre dans le navigateur de l’appareil.'))), [
      ...(had ? [{ label: $L('Retirer le lien'), action: () => apply(null) }] : []),
      { label: $L('Annuler') }, { label: 'OK', primary: true, action: ok }]);
    url.addEventListener('keydown', (e) => { if (e.key === 'Enter') { e.preventDefault(); if (ok()) close(); } });
  }
  function openLink(l = currentLink()): void {
    const d = deck(), r = l && resolveLink(l, d.pres);
    if (!l || !r) { toast($L('La cible de ce lien n’existe plus.')); return; }
    if (r.url) openExternal(r.url);
    else d.go(r.slide ? d.pres.slides.indexOf(r.slide) : l.go === 'first' ? 0 : l.go === 'last' ? d.pres.slides.length - 1 : d.cur + (l.go === 'next' ? 1 : -1));
  }

  // ---------- Diagrammes ----------
  /** Diagramme auquel appartient la sélection. */
  const diagramSel = (): { id: string; data: DiagramData } | undefined => {
    const g = sel()[0] && outer(sel()[0]), data = g && sel().every((e) => outer(e) === g) ? deck().slide.diagrams?.[g] : undefined;
    return data ? { id: g!, data } : undefined;
  };
  function diagramDialog(kind: DiagramKind = 'org', edit = false): void {
    editor.stopEdit();
    const d = deck(), old = edit ? diagramSel() : undefined, { w: W, h: H } = SIZES[d.pres.size], t = themeOf(d.pres);
    let k = old?.data.kind ?? kind;
    const def = () => DIAGRAMS.find((x) => x.kind === k)!;
    // Sous le titre de la diapositive, ou à la place du diagramme modifié.
    const box: Box = old ? bounds(d.slide.elements.filter((e) => outer(e) === old.id)) : { x: W * 0.08, y: H * 0.28, w: W * 0.84, h: H * 0.6 };
    const text = h('textarea', { class: 'ui-input dg-text', rows: '9', spellcheck: 'true', 'aria-label': $L('Contenu du diagramme') }) as HTMLTextAreaElement;
    text.value = old?.data.text ?? def().sample;
    const hint = h('p', { class: 'muted' }), view = h('div', { class: 'dg-view', 'aria-hidden': 'true' });
    const draw = () => {
      hint.textContent = def().hint;
      const s: Slide = { id: 'apercu', layout: 'blank', elements: buildDiagram({ kind: k, text: text.value }, { x: W * 0.05, y: H * 0.06, w: W * 0.9, h: H * 0.88 }, t), notes: '' };
      const n = renderSlide(s, { ...d.pres, footer: undefined }, {}), z = Math.min(380, innerWidth - 90) / W;
      n.style.transform = `scale(${z})`; n.style.transformOrigin = '0 0';
      view.style.height = `${H * z}px`;
      view.style.width = `${W * z}px`;
      view.replaceChildren(n);
      for (const b of kinds.children) b.setAttribute('aria-pressed', String((b as HTMLElement).dataset.k === k));
    };
    const kinds = h('div', { class: 'dg-kinds', role: 'group', 'aria-label': $L('Type de diagramme') }, ...DIAGRAMS.map((x) => h('button', { type: 'button', class: 'ui-button', 'data-k': x.kind, onclick: () => {
      // L'exemple change avec le type tant qu'on n'a rien écrit.
      if (text.value === def().sample) text.value = x.sample;
      k = x.kind;
      draw();
    } }, x.label)));
    text.addEventListener('input', draw);
    text.addEventListener('keydown', (e) => {
      if (e.key !== 'Tab') return;
      // Tab décale les lignes choisies ; Échap puis Tab quitte le champ.
      e.preventDefault();
      const a = text.value.lastIndexOf('\n', text.selectionStart - 1) + 1, b = text.selectionEnd, part = text.value.slice(a, b);
      const next = e.shiftKey ? part.replace(/^\t/gm, '') : part.replace(/^/gm, '\t'), at = text.selectionStart;
      text.setRangeText(next, a, b, 'preserve');
      if (a === b || !part.includes('\n')) text.selectionStart = text.selectionEnd = Math.max(a, at + next.length - part.length);
      draw();
    });
    const indent = (out: boolean) => { text.focus(); text.dispatchEvent(new KeyboardEvent('keydown', { key: 'Tab', shiftKey: out })); };
    draw();
    openDialog(old ? $L('Modifier le diagramme') : $L('Insérer un diagramme'), h('div', { class: 'dg-dialog' }, kinds,
      h('div', { class: 'dg-cols' }, h('div', {}, text, h('div', { class: 'dg-kinds' }, h('button', { type: 'button', class: 'ui-button', onclick: () => indent(true) }, $L('Remonter d’un niveau')), h('button', { type: 'button', class: 'ui-button', onclick: () => indent(false) }, $L('Descendre d’un niveau'))), hint), view)), [
      { label: $L('Annuler') },
      { label: old ? $L('Mettre à jour') : $L('Insérer'), primary: true, action: () => {
        const data: DiagramData = { kind: k, text: text.value.replace(/\s+$/, '') }, els = buildDiagram(data, box, t);
        if (!els.length) { toast($L('Écrivez au moins une ligne.')); return false; }
        const g = old?.id ?? uid('g');
        if (els.length > 1) for (const e of els) e.group = [g];
        d.change(old ? $L('Modifier le diagramme') : $L('Insérer un diagramme'), () => {
          const s = d.slide, was = old ? s.elements.filter((e) => outer(e) === g) : [], at = was.length ? s.elements.indexOf(was[0]) : s.elements.length;
          // Les animations du diagramme sont gardées.
          for (const key of ['anim', 'exit', 'motion'] as const) { const c = was.map((e) => e[key]).find(Boolean); if (c) els.forEach((e, i) => Object.assign(e, { [key]: { ...structuredClone(c), order: c.order + i / 1000, trigger: i ? 'with' : c.trigger } })); }
          s.elements = s.elements.filter((e) => !was.includes(e));
          s.elements.splice(at, 0, ...els);
          if (els.length > 1) s.diagrams = { ...s.diagrams, [g]: data };
          reroute(s);
        });
        d.sel = els.map((e) => e.id);
        d.emit(false);
        return true;
      } },
    ]);
  }
  /** Copie les objets choisis, avec leurs diagrammes. */
  const take = () => { const d = deck(), c = copyEls(sel(), d.slide.diagrams); return { els: c.els, diagrams: c.diagrams }; };

  return { units, align, distribute, canGroup, canUngroup, groupSel, ungroupSel, connect, currentLink, linkDialog, openLink, diagramSel, diagramDialog, take };
}
