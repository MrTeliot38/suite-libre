// SPDX-License-Identifier: MPL-2.0
import { describe, expect, it } from 'vitest';
import type { JSONContent } from '@tiptap/core';
import { defaultPage } from '../apps/texte/src/page';
import { toDocx } from '../apps/texte/src/docx-export';
import { readDocx } from '../apps/texte/src/docx-import';
import { readOdt, toOdt } from '../apps/texte/src/odt';
import { readRtf, toRtf } from '../apps/texte/src/rtf';
import { bytes, wellFormed } from './util';

const p = (...content: JSONContent[]): JSONContent => ({ type: 'paragraph', content });
const t = (text: string, ...marks: JSONContent[]): JSONContent => ({ type: 'text', text, ...(marks.length ? { marks: marks as never } : {}) });
export const text = (n: JSONContent): string => (n.type === 'text' ? n.text ?? '' : (n.content ?? []).map(text).join(''));
const sample: JSONContent = { type: 'doc', content: [
  { type: 'heading', attrs: { level: 1 }, content: [t('Compte rendu')] },
  p(t('Un mot en '), t('gras', { type: 'bold' }), t(' et en '), t('italique', { type: 'italic' }), t('.')),
  { type: 'bulletList', content: [{ type: 'listItem', content: [p(t('Premier point'))] }, { type: 'listItem', content: [p(t('Second point'))] }] },
  { type: 'table', content: [{ type: 'tableRow', content: [{ type: 'tableHeader', content: [p(t('A'))] }, { type: 'tableHeader', content: [p(t('B'))] }] }, { type: 'tableRow', content: [{ type: 'tableCell', content: [p(t('1'))] }, { type: 'tableCell', content: [p(t('2'))] }] }] },
  p(t('Fin — « été »')),
] };

const formats = {
  '.docx': [(d: JSONContent) => toDocx(d, defaultPage(), [], 'Essai'), readDocx],
  '.odt': [(d: JSONContent) => toOdt(d, defaultPage(), [], 'Essai'), readOdt],
  '.rtf': [(d: JSONContent) => toRtf(d, defaultPage(), [], 'Essai'), async (b: ArrayBuffer) => readRtf(b)],
} as const;

describe('Fichiers de Texte', () => {
  for (const [name, [write, read]] of Object.entries(formats)) {
    it(`${name} : aller-retour`, async () => {
      const blob = await write(sample);
      if (name !== '.rtf') expect(await wellFormed(blob)).toEqual([]);
      const { doc } = await read(await bytes(blob));
      const types = (doc.content ?? []).map((n) => n.type);
      expect(types[0]).toBe('heading');
      expect(types).toContain('bulletList');
      expect(types).toContain('table');
      expect(text(doc)).toContain('Un mot en gras et en italique.');
      expect(text(doc)).toContain('Fin — « été »');
      const para = doc.content!.find((n) => n.type === 'paragraph' && text(n).startsWith('Un mot'))!;
      expect(para.content!.find((n) => n.text === 'gras')?.marks?.some((m) => m.type === 'bold')).toBe(true);
    });
  }
});
