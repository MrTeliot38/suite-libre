// SPDX-License-Identifier: MPL-2.0
import { describe, expect, it } from 'vitest';
import { TEMPLATES } from '../apps/diapo/src/templates';
import { readPptx, writePptx } from '../apps/diapo/src/pptx';
import { readOdp, writeOdp } from '../apps/diapo/src/odp';
import { isTextual, plainText, type Presentation } from '../apps/diapo/src/model';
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
