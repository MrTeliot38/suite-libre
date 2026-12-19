// Tabulations alignées sur les taquets, comme dans Word.
// Le navigateur ne sait faire que des tabulations régulières ; chaque caractère de tabulation est donc
// entouré d'une case dont on calcule la largeur après la mise en page : jusqu'au taquet suivant (gauche),
// ou de façon à centrer, aligner à droite ou sur la virgule le texte qui suit.
// SPDX-License-Identifier: MPL-2.0
import { Extension } from '@tiptap/core';
import { Plugin, PluginKey } from '@tiptap/pm/state';
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view';
import type { Node as PMNode } from '@tiptap/pm/model';
import { DEFAULT_TAB_MM, parseTabs, type TabLeader, type TabStop } from './editor';
import { MM_PX } from './page';

interface TabWidth { pos: number; w: number; leader: TabLeader }
const key = new PluginKey<{ deco: DecorationSet; widths: Map<number, TabWidth> }>('tabLayout');

function build(doc: PMNode, widths: Map<number, TabWidth>): DecorationSet {
  const decos: Decoration[] = [];
  doc.descendants((node, pos) => {
    if (!node.isText || !node.text!.includes('\t')) return;
    const t = node.text!;
    for (let i = t.indexOf('\t'); i >= 0; i = t.indexOf('\t', i + 1)) {
      const w = widths.get(pos + i);
      decos.push(Decoration.inline(pos + i, pos + i + 1, {
        class: `tab-ch${w && w.leader !== 'none' ? ` leader-${w.leader}` : ''}`,
        ...(w ? { style: `width:${w.w.toFixed(1)}px` } : {}),
      }));
    }
  });
  return DecorationSet.create(doc, decos);
}

/** Largeur (en px non zoomés) du texte qui suit une tabulation, jusqu'à la suivante, la fin du paragraphe ou la virgule. */
function following(span: HTMLElement, block: HTMLElement, upToDecimal: boolean, scale: number): number {
  const range = document.createRange();
  range.setStartAfter(span);
  const walker = document.createTreeWalker(block, NodeFilter.SHOW_ALL);
  walker.currentNode = span;
  let endSet = false;
  let n: Node | null;
  while ((n = walker.nextNode())) {
    if (span.contains(n)) continue;
    if (n instanceof HTMLElement && n.classList.contains('tab-ch')) { range.setEndBefore(n); endSet = true; break; }
    if (upToDecimal && n.nodeType === Node.TEXT_NODE) {
      const m = /\d([.,])\d/.exec(n.textContent ?? '') ?? /[.,]/.exec(n.textContent ?? '');
      if (m) { range.setEnd(n, m.index + (m[0].length === 3 ? 1 : 0)); endSet = true; break; }
    }
  }
  if (!endSet) range.setEnd(block, block.childNodes.length);
  const rects = [...range.getClientRects()];
  if (!rects.length) return 0;
  // Seule la partie sur la même ligne compte.
  const top = rects[0].top;
  const same = rects.filter((r) => Math.abs(r.top - top) < 2);
  return (Math.max(...same.map((r) => r.right)) - Math.min(...same.map((r) => r.left))) / scale;
}

/** Calcule les largeurs de toutes les tabulations visibles et les applique. */
function measure(view: EditorView): TabWidth[] {
  const out: TabWidth[] = [];
  const spans = [...view.dom.querySelectorAll<HTMLElement>('span.tab-ch')];
  if (!spans.length) return out;
  const obs = (view as unknown as { domObserver: { stop(): void; start(): void } }).domObserver;
  obs.stop();
  try {
    let block: HTMLElement | null = null, origin = 0, scale = 1, stops: TabStop[] = [], left = 0, first = 0, right = 0;
    for (const span of spans) {
      const b = span.closest<HTMLElement>('p, h1, h2, h3, h4, h5, h6');
      if (!b) continue;
      if (b !== block) {
        block = b;
        const r = b.getBoundingClientRect();
        scale = b.offsetWidth ? r.width / b.offsetWidth : 1;
        const cs = getComputedStyle(b);
        const ml = parseFloat(cs.marginLeft) || 0;
        origin = r.left - ml * scale;
        right = (r.right - origin) / scale;
        stops = parseTabs(b.getAttribute('data-tabs')).map((t) => ({ ...t, pos: t.pos * MM_PX }));
        left = ml;
        first = parseFloat(cs.textIndent) || 0;
      }
      const x = (span.getBoundingClientRect().left - origin) / scale;
      // Taquets possibles : ceux du paragraphe, le retrait suspendu (Word l'utilise comme taquet), puis les taquets par défaut.
      const lastCustom = stops.length ? stops[stops.length - 1].pos : 0;
      const cands: TabStop[] = [...stops];
      if (first < 0) cands.push({ pos: left, align: 'left' });
      const def = DEFAULT_TAB_MM * MM_PX;
      for (let p = Math.max(def, Math.floor(lastCustom / def + 1) * def); p < right + def; p += def) cands.push({ pos: p, align: 'left' });
      cands.sort((a, b2) => a.pos - b2.pos);
      let w = 0, leader: TabLeader = 'none';
      for (const c of cands) {
        if (c.pos <= x + 0.5) continue;
        let width = c.pos - x;
        if (c.align !== 'left') {
          const seg = following(span, b, c.align === 'decimal', scale);
          width -= c.align === 'center' ? seg / 2 : seg;
          if (width < 0) continue;
        }
        w = width;
        leader = c.leader ?? 'none';
        break;
      }
      // Au-delà de la marge de droite : la suite du texte passe à la ligne, comme dans Word.
      if (!w) w = Math.max(0, Math.min(def, right - x - 1));
      span.style.width = `${w.toFixed(1)}px`;
      const pos = view.posAtDOM(span.firstChild ?? span, 0);
      out.push({ pos, w, leader });
    }
  } finally {
    obs.start();
  }
  return out;
}

export const TabLayout = Extension.create<{ onLayout: () => void }>({
  name: 'tabLayout',
  addOptions: () => ({ onLayout: () => {} }),
  addProseMirrorPlugins() {
    const options = this.options;
    return [new Plugin({
      key,
      state: {
        init: (_, state) => ({ deco: build(state.doc, new Map()), widths: new Map() }),
        apply: (tr, value, _old, state) => {
          const meta = tr.getMeta(key) as TabWidth[] | undefined;
          if (meta) {
            const widths = new Map(meta.map((m) => [m.pos, m]));
            return { deco: build(state.doc, widths), widths };
          }
          if (!tr.docChanged) return value;
          const widths = new Map<number, TabWidth>();
          for (const [p, w] of value.widths) {
            const np = tr.mapping.mapResult(p);
            if (!np.deleted) widths.set(np.pos, { ...w, pos: np.pos });
          }
          return { deco: build(state.doc, widths), widths };
        },
      },
      props: { decorations: (state) => key.getState(state)!.deco },
      view: (view) => {
        let frame = 0;
        const run = () => {
          cancelAnimationFrame(frame);
          frame = requestAnimationFrame(() => {
            if (!view.dom.isConnected) return;
            const res = measure(view);
            const old = key.getState(view.state)!.widths;
            const changed = res.length !== old.size || res.some((r) => {
              const o = old.get(r.pos);
              return !o || Math.abs(o.w - r.w) > 0.5 || o.leader !== r.leader;
            });
            if (changed) {
              view.dispatch(view.state.tr.setMeta(key, res).setMeta('addToHistory', false));
              options.onLayout();
            }
          });
        };
        // Les polices chargées plus tard changent la largeur du texte.
        void document.fonts?.ready.then(run);
        window.addEventListener('resize', run);
        run();
        return {
          update: (v, prev) => { if (!v.state.doc.eq(prev.doc)) run(); },
          destroy: () => { cancelAnimationFrame(frame); window.removeEventListener('resize', run); },
        };
      },
    })];
  },
});

/** Relance le calcul (après un changement de retrait, de taquets, de marges ou de zoom). */
export function relayoutTabs(view: EditorView): void {
  view.dispatch(view.state.tr.setMeta(key, [...key.getState(view.state)!.widths.values()]).setMeta('addToHistory', false));
  const res = measure(view);
  view.dispatch(view.state.tr.setMeta(key, res).setMeta('addToHistory', false));
}
