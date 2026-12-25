// SPDX-License-Identifier: MPL-2.0
import { describe, expect, it } from 'vitest';
import { TEMPLATES } from '../apps/diapo/src/templates';
import { readPptx, writePptx } from '../apps/diapo/src/pptx';
import { readOdp, writeOdp } from '../apps/diapo/src/odp';
import { isTextual, plainText, type Presentation } from '../apps/diapo/src/model';
import { LAYOUTS } from '../apps/diapo/src/design';
import { copyEls } from '../apps/diapo/src/groups';
import { cleanUrl } from '../apps/diapo/src/links';
import type { ShapeEl, TextEl } from '../apps/diapo/src/model';
import { isLoop, presetPath, reshape, samplePath } from '../apps/diapo/src/timeline';
import { schedule } from '../apps/diapo/src/video';
import { sample, withMaster } from './diapo-temoin';
import { bytes, wellFormed } from './util';

const texts = (p: Presentation) => p.slides.map((s) => s.elements.filter(isTextual).map((e) => plainText(e.html ?? '').trim()).filter(Boolean).sort());

describe('Fichiers de Diapo', () => {
  for (const tpl of TEMPLATES) for (const [name, write, read] of [['.pptx', writePptx, readPptx], ['.odp', writeOdp, readOdp]] as const) {
    it(`${tpl.name} ${name} : aller-retour`, async () => {
      const pres = tpl.make();
      const blob = await write(pres);
      expect(await wellFormed(blob)).toEqual([]);
      const back = (await read(await bytes(blob))).pres;
      expect(back.slides).toHaveLength(pres.slides.length);
      expect(texts(back)).toEqual(texts(pres));
    });
  }
});

const by = (p: Presentation, i: number, name: string) => p.slides[i].elements.find((e) => e.name === name)!;

describe('Diapo : fonctions avancées', () => {
  for (const [name, write, read] of [['.pptx', writePptx, readPptx], ['.odp', writeOdp, readOdp]] as const) {
    describe(name, () => {
      const load = async (p: Presentation) => { const blob = await write(p); expect(await wellFormed(blob)).toEqual([]); return read(await bytes(blob)); };

      it('liens d’objets et de texte', async () => {
        const { pres: p } = await load(sample());
        expect(by(p, 1, 'A').link).toEqual({ url: 'https://exemple.org' });
        expect(by(p, 1, 'B').link).toEqual({ slide: p.slides[3].id });
        expect(by(p, 1, 'C').link).toEqual({ go: 'next' });
        const t = p.slides[0].elements.filter(isTextual).map((e) => e.html).join('');
        expect(t).toContain('href="https://exemple.org/page?a=1&amp;b=2"');
        expect(t).toContain(`href="#diapo:${p.slides[2].id}"`);
      });

      it('connecteurs accrochés, droits et en angle', async () => {
        const src = sample(), { pres: p } = await load(src);
        for (const n of ['ab', 'ac', 'ba']) {
          const a = by(src, 1, n) as ShapeEl, b = by(p, 1, n) as ShapeEl;
          expect([n, b.shape, b.elbow, !!b.flipH, !!b.flipV]).toEqual([n, a.shape, a.elbow, !!a.flipH, !!a.flipV]);
          for (const k of ['x', 'y', 'w', 'h'] as const) expect(Math.abs(b[k] - a[k])).toBeLessThanOrEqual(1);
          expect(p.slides[1].elements.find((e) => e.id === b.from?.id)?.name).toBe(a.from!.id);
          expect(p.slides[1].elements.find((e) => e.id === b.to?.id)?.name).toBe(a.to!.id);
          expect([b.from?.side, b.to?.side]).toEqual([a.from!.side, a.to!.side]);
        }
      });

      it('groupes imbriqués et formes libres', async () => {
        const { pres: p, warnings } = await load(sample());
        const [g1, g2, g3, seul] = ['g1', 'g2', 'g3', 'seul'].map((n) => by(p, 2, n));
        expect(g1.group).toHaveLength(2);
        expect(g2.group).toEqual(g1.group);
        expect(g3.group).toEqual([g1.group![0]]);
        expect(seul.group).toBeUndefined();
        expect([g2.x, g2.y, g2.w, g2.h, g2.rot]).toEqual([350, 250, 200, 100, 30]);
        expect((by(p, 2, 'libre') as ShapeEl).free).toBeTruthy();
        expect(warnings).toEqual([]);
      });

      it('entrées, sorties, trajectoires, groupe animé', async () => {
        const { pres: p } = await load(sample());
        expect(by(p, 3, 'entre').anim).toMatchObject({ effect: 'flyLeft', order: 1, trigger: 'click', dur: 500 });
        expect(by(p, 3, 'sort').exit).toMatchObject({ effect: 'fade', order: 2, trigger: 'click', dur: 1000 });
        expect(by(p, 3, 'sort').anim).toBeUndefined();
        expect(by(p, 3, 'bouge').motion).toMatchObject({ order: 3, trigger: 'after', dur: 2000, path: 'M 0 0 C 0.05 -0.2 0.2 -0.2 0.25 0' });
        expect(by(p, 3, 'bouge').anim).toMatchObject({ effect: 'zoom', order: 4, trigger: 'with' });
        expect(by(p, 3, 'bouge').exit).toMatchObject({ effect: 'flyBottom', order: 5, trigger: 'click' });
        expect(by(p, 3, 'x1').anim).toMatchObject({ effect: 'wipe', order: 6, trigger: 'click' });
        expect(by(p, 3, 'x2').anim).toMatchObject({ effect: 'wipe', order: 7, trigger: 'with' });
      });

      it('diagramme modifiable', async () => {
        const { pres: p } = await load(sample());
        const g = p.slides[4].elements.find((e) => e.group)!.group![0];
        expect(p.slides[4].diagrams?.[g]).toEqual({ kind: 'org', text: 'Secrétariat\n\tTrésorerie\n\tFormation\n\t\tStages' });
      });

      it('masque : objets communs, dispositions, couleurs', async () => {
        const src = withMaster(), { pres: p } = await load(src), t = p.customTheme!, m = t.master!;
        expect(p.theme).toBe('custom');
        expect([t.name, t.heading, t.title]).toEqual(['Notre section', 'Georgia', '#7A1020']);
        expect(t.accents.map((c) => c.toUpperCase())).toEqual(src.customTheme!.accents);
        expect(m.all.map((e) => [e.name, e.x, e.y, e.w, e.h])).toEqual([['bandeau', 0, 690, 1280, 30]]);
        expect(m.layouts.title).toMatchObject({ plain: true, bg: { type: 'color', color: '#FFF3E0' } });
        expect(m.layouts.titleContent?.plain).toBeUndefined();
        expect(m.layouts.titleContent?.bg).toBeUndefined();
        expect(m.layouts.titleOnly!.under.map((e) => e.name)).toEqual(['logo']);
        // Les styles du masque ne se mélangent pas à ceux des diapositives.
        expect([...m.all, ...m.layouts.titleOnly!.under].map((e) => (e as ShapeEl).fill?.toUpperCase())).toEqual(['#7A1020', '#F08C00']);
        for (const l of LAYOUTS) {
          const a = src.customTheme!.master!.layouts[l.key]!.frames, b = m.layouts[l.key]!.frames;
          expect([l.key, b.map((f) => [f.ph, f.x, f.y, f.w, f.h, f.size, !!f.list, f.align ?? 'left', f.color])]).toEqual([l.key, a.map((f) => [f.ph, f.x, f.y, f.w, f.h, f.size, !!f.list, f.align ?? 'left', f.color])]);
        }
        const h = p.slides[1].elements[0] as TextEl;
        expect([h.x, h.y, h.size, h.color]).toEqual([60, 20, 32, undefined]);
        expect(p.slides.every((s) => !s.under)).toBe(true);
      });
    });
  }

  it('trajectoires : échantillons, retournement, boucle', () => {
    expect(samplePath('M 0 0 L 0.25 0 E', '16:9').at(-1)).toEqual([320, 0]);
    expect(isLoop(presetPath('circle', '16:9'), '16:9')).toBe(true);
    const [x, y] = samplePath(reshape(presetPath('arc', '16:9'), '16:9', [0, 200]), '16:9').at(-1)!;
    expect([Math.round(x), Math.round(y)]).toEqual([0, 200]);
  });

  it('vidéo : départ des animations et durée', () => {
    const s = schedule(sample().slides[3], 5000);
    expect(s.when.get('entre|anim')).toBe(1200);
    expect(s.when.get('sort|exit')).toBe(1200 + 500 + 1200);
    expect(s.when.get('bouge|motion')).toBe(3900);
    expect(s.when.get('bouge|exit')).toBe(3900 + 2000 + 1200);
    expect(s.dur).toBeGreaterThan(9000);
  });

  it('copie : identifiants, groupes et connecteurs raccordés', () => {
    const c = copyEls(sample().slides[1].elements), ids = new Set(c.els.map((e) => e.id));
    for (const e of c.els) if (e.type === 'shape') for (const k of ['from', 'to'] as const) if (e[k]) expect(ids.has(e[k]!.id)).toBe(true);
  });

  it('liens refusés', () => {
    for (const u of ['javascript:alert(1)', 'file:///c:/x', 'data:text/html,x', 'bonjour', '']) expect(cleanUrl(u)).toBeNull();
    expect(cleanUrl('exemple.org/a')).toBe('https://exemple.org/a');
    expect(cleanUrl('nom@exemple.org')).toBe('mailto:nom@exemple.org');
  });
});
