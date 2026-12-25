// Présentation témoin : liens, groupes, connecteurs, diagrammes, sorties, trajectoires et masque.
// SPDX-License-Identifier: MPL-2.0
import { newSlide, themeOf } from '../apps/diapo/src/design';
import { buildDiagram } from '../apps/diapo/src/diagrams';
import { reroute } from '../apps/diapo/src/groups';
import { applyTheme, masterDeck, masterTheme } from '../apps/diapo/src/masters';
import type { El, Presentation, ShapeEl, TextEl } from '../apps/diapo/src/model';

const box = (id: string, x: number, y: number, more: Partial<ShapeEl> = {}): ShapeEl => ({ id, type: 'shape', shape: 'roundRect', x, y, w: 200, h: 100, html: `<p>${id}</p>`, size: 18, name: id, ...more });
const title = (p: { elements: El[] }, t: string) => { (p.elements.find((e) => e.type === 'text') as TextEl).html = `<p>${t}</p>`; };

export function sample(): Presentation {
  const p: Presentation = { size: '16:9', theme: 'office', slides: ['title', 'titleOnly', 'titleOnly', 'titleOnly', 'titleOnly'].map((l) => newSlide(l as 'title', '16:9')) };
  const [a, b, c, d, f] = p.slides;
  title(a, 'Présentation témoin');
  (a.elements[1] as TextEl).html = `<p>Voir <a href="https://exemple.org/page?a=1&amp;b=2">le site</a> ou <a href="#diapo:${c.id}">la page 3</a></p>`;
  title(b, 'Liens et connecteurs');
  b.elements.push(box('A', 100, 250, { link: { url: 'https://exemple.org' } }), box('B', 600, 250, { link: { slide: d.id } }), box('C', 600, 520, { shape: 'ellipse', link: { go: 'next' } }),
    { id: 'ab', type: 'shape', shape: 'arrow', x: 0, y: 0, w: 0, h: 0, html: '', line: { color: '#404040', width: 2 }, name: 'ab', from: { id: 'A', side: 3 }, to: { id: 'B', side: 1 } },
    { id: 'ac', type: 'shape', shape: 'arrow', x: 0, y: 0, w: 0, h: 0, html: '', line: { color: '#404040', width: 2 }, name: 'ac', elbow: 'v', from: { id: 'A', side: 2 }, to: { id: 'C', side: 0 } },
    { id: 'ba', type: 'shape', shape: 'line', x: 0, y: 0, w: 0, h: 0, html: '', line: { color: '#C00000', width: 2 }, name: 'ba', elbow: 'h', from: { id: 'C', side: 1 }, to: { id: 'A', side: 3 } });
  reroute(b);
  title(c, 'Groupes');
  c.elements.push(box('g1', 100, 250, { group: ['ext', 'int'] }), box('g2', 350, 250, { group: ['ext', 'int'], rot: 30 }), box('g3', 100, 450, { group: ['ext'] }), box('seul', 800, 300),
    box('libre', 900, 500, { free: { w: 100, h: 50, d: 'M20 0L80 0C100 0 100 50 80 50L0 50Z' } }));
  title(d, 'Animations');
  const el = [box('entre', 100, 250), box('sort', 400, 250), box('bouge', 700, 250), box('x1', 100, 500, { group: ['duo'] }), box('x2', 350, 500, { group: ['duo'] })];
  el[0].anim = { effect: 'flyLeft', order: 1, trigger: 'click', dur: 500 };
  el[1].exit = { effect: 'fade', order: 2, trigger: 'click', dur: 1000 };
  el[2].motion = { path: 'M 0 0 C 0.05 -0.2 0.2 -0.2 0.25 0', order: 3, trigger: 'after', dur: 2000 };
  el[2].anim = { effect: 'zoom', order: 4, trigger: 'with', dur: 500 };
  el[2].exit = { effect: 'flyBottom', order: 5, trigger: 'click', dur: 500 };
  el[3].anim = { effect: 'wipe', order: 6, trigger: 'click', dur: 500 };
  el[4].anim = { effect: 'wipe', order: 7, trigger: 'with', dur: 500 };
  d.elements.push(...el);
  title(f, 'Organigramme');
  const data = { kind: 'org' as const, text: 'Secrétariat\n\tTrésorerie\n\tFormation\n\t\tStages' };
  const els = buildDiagram(data, { x: 100, y: 200, w: 1080, h: 450 }, themeOf(p));
  for (const e of els) e.group = ['dg'];
  f.elements.push(...els);
  f.diagrams = { dg: data };
  return p;
}

/** La même, avec un masque modifié : bandeau commun, titre déplacé, fond propre à la disposition de titre. */
export function withMaster(): Presentation {
  const p = sample(), m = masterDeck(p);
  Object.assign(m.customTheme!, { name: 'Notre section', title: '#7A1020', accents: ['#7A1020', '#F08C00', '#2E7D32', '#1565C0', '#6A1B9A', '#455A64'], heading: 'Georgia' });
  m.slides[0].elements.push(box('bandeau', 0, 690, { shape: 'rect', w: 1280, h: 30, html: '', line: null, fill: '#7A1020' }));
  m.slides[1].bg = { type: 'color', color: '#FFF3E0' };
  m.slides[1].plain = true;
  const only = m.slides.find((s) => s.layout === 'titleOnly')!;
  Object.assign(only.elements.find((e) => e.type === 'text')!, { x: 60, y: 20, w: 900, h: 100, size: 32, color: '#1565C0', align: 'right' });
  only.elements.unshift(box('logo', 1100, 20, { shape: 'ellipse', w: 100, h: 100, html: '', line: null, fill: '#F08C00' }));
  applyTheme(p, masterTheme(m));
  return p;
}
