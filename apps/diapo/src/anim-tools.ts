// Onglet Animations : entrées, sorties, trajectoires, minutage et ordre. Un groupe entier s'anime d'un bloc.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { h, openDialog, toast, type IconNode, type MenuControl, type RibbonTab } from '@suite/ui';
import * as I from 'lucide';
import type { Deck } from './doc';
import type { SlideEditor } from './editor';
import { describeObject } from './a11y-check';
import { outer } from './groups';
import type { Anim, Cue, El, Motion } from './model';
import { animate, durOf, hiddenFirst, isLoop, presetPath, renumber, starts, timeline, type CueKind, type Item } from './timeline';

type Effect = Anim['effect'];
const ENTER: { v: Effect; label: string; ic: IconNode }[] = [
  { v: 'appear', label: $L('Apparaître'), ic: I.Sparkle }, { v: 'fade', label: $L('Fondu'), ic: I.Blend },
  { v: 'flyBottom', label: $L('Entrée par le bas'), ic: I.ArrowUp }, { v: 'flyLeft', label: $L('Entrée par la gauche'), ic: I.ArrowRight },
  { v: 'flyRight', label: $L('Entrée par la droite'), ic: I.ArrowLeft }, { v: 'flyTop', label: $L('Entrée par le haut'), ic: I.ArrowDown },
  { v: 'zoom', label: 'Zoom', ic: I.ZoomIn }, { v: 'wipe', label: $L('Balayage'), ic: I.PanelBottomOpen },
];
const EXIT: { v: Effect; label: string }[] = [
  { v: 'appear', label: $L('Disparaître') }, { v: 'fade', label: $L('Fondu') }, { v: 'flyBottom', label: $L('Sortie par le bas') }, { v: 'flyLeft', label: $L('Sortie par la gauche') },
  { v: 'flyRight', label: $L('Sortie par la droite') }, { v: 'flyTop', label: $L('Sortie par le haut') }, { v: 'zoom', label: 'Zoom' }, { v: 'wipe', label: $L('Balayage') },
];
const PATHS = [['right', $L('Vers la droite')], ['left', $L('Vers la gauche')], ['up', $L('Vers le haut')], ['down', $L('Vers le bas')], ['arc', $L('Arc')], ['circle', $L('Cercle')]] as const;
const KINDS: Record<CueKind, string> = { anim: $L('Entrée'), exit: $L('Sortie'), motion: $L('Trajectoire') };

export function createAnimTools(deck: () => Deck, editor: SlideEditor, units: () => { els: El[] }[], refresh: () => void) {
  /** Animation réglée par le minutage, quand l'objet en a plusieurs. */
  let active: CueKind = 'anim';
  const first = (): El | undefined => deck().selected[0];
  const kindOf = (e = first()): CueKind => (e?.[active] ? active : (['anim', 'exit', 'motion'] as const).find((k) => e?.[k]) ?? 'anim');
  const cueOf = (e = first()): Cue | undefined => e?.[kindOf(e)];
  /** Animations jouées d'un bloc : celles d'un groupe entier. */
  const blocks = (): Item[][] => {
    const s = deck().slide, out: Item[][] = [];
    for (const it of timeline(s)) {
      const p = out.at(-1)?.[0], g = outer(it.e);
      if (p && g && outer(p.e) === g && p.kind === it.kind && it.cue.trigger === 'with') out.at(-1)!.push(it); else out.push([it]);
    }
    return out;
  };
  const inSel = (b: Item[]) => b.some((it) => deck().sel.includes(it.e.id));

  function set(kind: CueKind, value: Effect | string | null): void {
    if (!deck().selected.length) { toast($L('Sélectionnez d’abord un objet de la diapositive.')); return; }
    editor.stopEdit();
    active = kind;
    deck().change('Animation', () => {
      const s = deck().slide;
      let max = timeline(s).length;
      for (const { els } of units()) {
        const had = els.map((e) => e[kind]).find(Boolean);
        els.forEach((e, i) => {
          if (value === null) { delete e[kind]; return; }
          const cue: Cue = { order: had ? had.order + i / 1000 : ++max, trigger: i ? 'with' : had?.trigger ?? 'click', dur: had?.dur ?? (kind === 'motion' ? 2000 : 500) };
          if (kind === 'motion') e.motion = { path: value, ...cue }; else e[kind] = { effect: value as Effect, ...cue };
        });
      }
      renumber(s);
    });
    if (value !== null) preview(deck().sel, kind);
  }
  function timing(patch: Partial<Cue>, label: string): void {
    const kind = kindOf();
    if (!cueOf()) return;
    deck().change(label, () => {
      for (const b of blocks()) if (b[0].kind === kind && inSel(b)) b.forEach((it, i) => { Object.assign(it.cue, patch); if (i) it.cue.trigger = 'with'; });
      renumber(deck().slide);
    });
  }
  function move(dir: -1 | 1): void {
    const list = blocks(), i = list.findIndex((b) => b[0].kind === kindOf() && inSel(b)), j = i + dir;
    if (i < 0 || j < 0 || j >= list.length) return;
    deck().change($L('Ordre des animations'), () => { [list[i], list[j]] = [list[j], list[i]]; let n = 0; for (const b of list) for (const it of b) it.cue.order = ++n; });
  }
  /** Joue les animations dans la zone d'édition, sans attendre les clics. */
  function preview(only?: string[], kind?: CueKind): void {
    const s = deck().slide, size = deck().pres.size, items = timeline(s).filter((it) => (!only || only.includes(it.e.id)) && (!kind || it.kind === kind));
    if (!items.length) { if (!only) toast($L('Cette diapositive n’a pas d’animation.')); return; }
    const node = (id: string) => editor.el.querySelector<HTMLElement>(`.stage-slide .el[data-id="${id}"]`);
    const ids = new Set(items.map((it) => it.e.id));
    for (const it of items) if (it.kind === 'anim' && hiddenFirst(it.e)) node(it.e.id)?.classList.add('anim-hidden');
    // Un clic attendu devient une courte pause.
    const at = starts(items.map((it) => ({ cue: (it.cue.trigger ?? 'click') === 'click' ? { ...it.cue, trigger: 'after' as const } : it.cue })));
    let end = 0;
    items.forEach((it, i) => { end = Math.max(end, at[i] + durOf(it.cue)); setTimeout(() => { const n = node(it.e.id); if (n) animate(n, it, s, size); }, at[i]); });
    setTimeout(() => { for (const id of ids) { const n = node(id); if (n) { n.classList.remove('anim-hidden'); n.style.translate = ''; } } }, end + 500);
  }
  function listDialog(): void {
    const list = blocks();
    if (!list.length) { toast($L('Cette diapositive n’a pas d’animation.')); return; }
    const what = (it: Item) => it.kind === 'motion' ? KINDS.motion : `${KINDS[it.kind]} · ${(it.kind === 'anim' ? ENTER : EXIT).find((x) => x.v === (it.cue as Anim).effect)?.label}`;
    const when = { click: $L('Au clic'), with: $L('Avec la précédente'), after: $L('Après la précédente') };
    const close = openDialog($L('Animations de la diapositive'), h('ol', { class: 'anim-list' }, ...list.map((b) => h('li', {}, h('button', { type: 'button', class: 'ui-button', onclick: () => {
      close();
      active = b[0].kind;
      deck().pick([b[0].e.id]);
      editor.drawSelection();
      refresh();
    } }, h('strong', {}, b.length > 1 ? $L('Groupe de {0} objets', b.length) : describeObject(b[0].e)), h('small', {}, `${what(b[0])} — ${when[b[0].cue.trigger ?? 'click']}`))))));
  }
  const has = (k: CueKind) => !!first()?.[k];
  const pathMenu: MenuControl['items'] = [
    ...PATHS.map(([k, label]) => ({ label, action: () => set('motion', presetPath(k, deck().pres.size)) })),
    { label: $L('Inverser le sens'), action: () => { const m = first()?.motion as Motion | undefined; if (m && !isLoop(m.path, deck().pres.size)) set('motion', flip(m.path)); } },
    { label: $L('Aucune trajectoire'), action: () => set('motion', null) },
  ];
  /** Même tracé, dans l'autre direction. */
  const flip = (p: string) => p.replace(/-?\d*\.?\d+(?:e-?\d+)?/gi, (v) => String(-Number(v) || 0));

  const tab: RibbonTab = { id: 'animations', label: 'Animations', groups: [
    { label: $L('Aperçu'), controls: [{ type: 'button', label: $L('Aperçu'), icon: I.Play, size: 'large', action: () => preview() }] },
    { label: $L('Entrée'), controls: [
      { type: 'button', label: $L('Aucune'), icon: I.Ban, size: 'large', isActive: () => !!first() && !has('anim'), action: () => set('anim', null) },
      ...ENTER.filter((a) => !a.v.startsWith('fly')).map((a) => ({ type: 'button' as const, label: a.label, icon: a.ic, size: 'large' as const, isActive: () => first()?.anim?.effect === a.v, action: () => set('anim', a.v) })),
      { type: 'menu', label: $L('Arrivée'), icon: I.LogIn, size: 'large', items: ENTER.filter((a) => a.v.startsWith('fly')).map((a) => ({ label: a.label, isActive: () => first()?.anim?.effect === a.v, action: () => set('anim', a.v) })) }] },
    { label: $L('Sortie et trajectoire'), controls: [
      { type: 'menu', label: $L('Sortie'), icon: I.LogOut, size: 'large', items: [...EXIT.map((a) => ({ label: a.label, isActive: () => first()?.exit?.effect === a.v, action: () => set('exit', a.v) })), { label: $L('Aucune sortie'), action: () => set('exit', null) }] },
      { type: 'menu', label: $L('Trajectoire'), icon: I.Route, size: 'large', items: pathMenu },
    ] },
    { label: $L('Minutage'), collapse: 1, controls: [
      { type: 'select', label: $L('Animation réglée'), width: 130, options: (Object.keys(KINDS) as CueKind[]).map((value) => ({ value, label: KINDS[value] })), getValue: () => kindOf(), onChange: (v) => { active = v as CueKind; if (!has(active)) toast($L('Cet objet n’a pas d’animation de ce type.')); refresh(); } },
      { type: 'select', label: $L('Démarrer'), width: 170, options: [['click', $L('Au clic')], ['with', $L('Avec la précédente')], ['after', $L('Après la précédente')]].map(([value, label]) => ({ value, label })),
        getValue: () => cueOf()?.trigger ?? 'click', onChange: (v) => timing({ trigger: v as Cue['trigger'] }, $L('Démarrage de l’animation')) },
      { type: 'select', label: $L('Durée'), width: 150, options: [['300', $L('Rapide (0,3 s)')], ['500', $L('Moyenne (0,5 s)')], ['1000', $L('Lente (1 s)')], ['2000', $L('Très lente (2 s)')], ['5000', $L('5 secondes')]].map(([value, label]) => ({ value, label })),
        getValue: () => String(cueOf()?.dur ?? 500), onChange: (v) => timing({ dur: Number(v) }, $L('Durée de l’animation')) },
      { type: 'button', label: $L('Déplacer avant'), icon: I.ArrowUp, showLabel: true, action: () => move(-1) },
      { type: 'button', label: $L('Déplacer après'), icon: I.ArrowDown, showLabel: true, action: () => move(1) },
      { type: 'button', label: $L('Liste des animations'), icon: I.ListVideo, showLabel: true, action: listDialog },
    ] },
  ] };
  return { tab, preview };
}
