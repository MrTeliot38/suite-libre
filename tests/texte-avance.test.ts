// Nouveautés de Texte 0.4 : sections, notes de fin, renvois, sources, équations, filigrane, lettrine, corrections, comparaison.
// SPDX-License-Identifier: MPL-2.0
import { describe, expect, it } from 'vitest';
import type { JSONContent } from '@tiptap/core';
import { type PageSettings } from '../apps/texte/src/page';
import { toDocx } from '../apps/texte/src/docx-export';
import { readDocx } from '../apps/texte/src/docx-import';
import { readOdt, toOdt } from '../apps/texte/src/odt';
import { readRtf, toRtf } from '../apps/texte/src/rtf';
import { fromMathML, fromOmml, parseTex, toLinear, toMathML, toOmml, toTex } from '../apps/texte/src/math';
import { computeFields, flattenFields } from '../apps/texte/src/fields';
import { autocorrect, type AutoOptions } from '../apps/texte/src/autocorrect';
import { compareDocs } from '../apps/texte/src/compare';
import { all, p, richDoc, richPage, small, t, TEX, text, wide } from './texte-temoin';
import { bytes, wellFormed } from './util';

describe('Équations', () => {
  for (const tex of TEX) it(tex, () => {
    const m = parseTex(tex), again = (x: ReturnType<typeof parseTex>) => toMathML(x).replace(/<annotation.*<\/annotation>/, '');
    expect(toMathML(parseTex(toTex(m)))).toBe(toMathML(m));
    const xml = (s: string) => new DOMParser().parseFromString(s, 'application/xml').documentElement;
    const om = xml(`<x xmlns:m="m" xmlns:w="w">${toOmml(m)}</x>`);
    expect(om.getElementsByTagName('parsererror')).toHaveLength(0);
    expect(again(fromOmml(om.firstElementChild!))).toBe(again(m));
    // MathML sans l'écriture d'origine (fichier fait par un autre logiciel).
    expect(again(fromMathML(xml(toMathML(m).replace(/<annotation.*<\/annotation>/, ''))))).toBe(again(m));
  });
  it('texte simple', () => expect(toLinear(parseTex('\\frac{a+b}{2}'))).toBe('(a + b)/2'));
});

describe('Champs', () => {
  it('numéros, renvois et citations', () => {
    const info = computeFields(richDoc(), richPage(), () => 2);
    expect(info.values.map((v) => v.text)).toEqual(['1', 'i', 'Tableau 1', '2', 'Contexte', '(Dupont & Martin, 2024, p. 12)', '(INSEE, 2023)', '1', 'ii', '']);
    const flat = flattenFields(richDoc(), richPage(), { notes: true });
    expect(text(flat)).toContain('Première note de fin');
    expect(text(flat)).toContain('Dupont, J. & Martin, A. (2024). Le droit syndical');
  });
});

const checks = (doc: JSONContent, page: PageSettings) => {
  const breaks = doc.content!.filter((n) => n.type === 'sectionBreak');
  expect(breaks).toHaveLength(2);
  expect(breaks[0].attrs!.page).toMatchObject({ landscape: true, width: 210, height: 297, margins: wide.margins });
  expect(breaks[1].attrs!.page).toMatchObject({ landscape: false, width: 148, height: 210, margins: small.margins });
  expect(page).toMatchObject({ landscape: false, width: 210, margins: { top: 25, left: 25 } });
  expect(all(doc, 'footnote').map((n) => [n.attrs!.text, !!n.attrs!.end])).toEqual([['Note du bas', false], ['Première note de fin', true], ['Seconde note de fin', true]]);
};
const full = (doc: JSONContent, page: PageSettings) => {
  checks(doc, page);
  const info = computeFields(doc, page, () => 2);
  expect(info.values.map((v) => v.text)).toEqual(['1', 'i', 'Tableau 1', '2', 'Contexte', '(Dupont & Martin, 2024, p. 12)', '(INSEE, 2023)', '1', 'ii', '']);
  expect(all(doc, 'equation').map((n) => [toTex(parseTex(n.attrs!.tex)), n.attrs!.display])).toEqual([[toTex(parseTex(TEX[0])), true], ['a^{2}+b^{2}=c^{2}', false]]);
  expect(doc.content!.find((n) => n.attrs?.dropCap)?.attrs!.dropCap).toBe(3);
  expect(text(doc)).toContain('Le syndicat présente');
  expect(all(doc, 'bibliography')).toHaveLength(1);
  expect(page.watermark).toEqual({ text: 'BROUILLON', color: '#C0C0C0', diagonal: true });
  expect(page.border).toMatchObject({ style: 'double', width: 1.5, color: '#2F4AA8' });
  expect(Math.abs(page.border!.inset - 8)).toBeLessThan(0.3);
  expect(page.sources).toMatchObject(richPage().sources!);
  expect(page.header.center).toBe('Rapport');
  expect(doc.content!.filter((n) => n.type === 'paragraph' && !n.content)).toEqual([]);
};
describe('Fichiers', () => {
  it('.docx', async () => { const b = await toDocx(richDoc(), richPage(), [], 'Essai'); expect(await wellFormed(b)).toEqual([]); const r = await readDocx(await bytes(b)); full(r.doc, r.page); });
  it('.odt', async () => { const b = await toOdt(richDoc(), richPage(), [], 'Essai'); expect(await wellFormed(b)).toEqual([]); const r = await readOdt(await bytes(b)); full(r.doc, r.page); });
  it('.rtf', async () => { const r = readRtf(await bytes(await toRtf(flattenFields(richDoc(), richPage()), richPage(), [], 'Essai'))); checks(r.doc, r.page); expect(text(r.doc)).toContain('Tableau 1'); });
});

describe('Correction automatique', () => {
  const o: AutoOptions = { on: true, quotes: true, spaces: true, sentence: true, twoCaps: true, replace: true, pairs: [['snc', 'secrétaire nationale']] };
  const type = (s: string, lang: 'fr' | 'en' = 'fr'): string => { let out = ''; for (const c of s) { const f = autocorrect(out, c, lang, o); out = f ? out.slice(0, out.length - f.del) + f.ins : out + c; } return out; };
  it('ponctuation française', () => {
    expect(type('Il dit "oui" !')).toBe('Il dit «\u00a0oui\u00a0»\u202f!');
    expect(type('Pourquoi? Voici :')).toBe('Pourquoi\u202f? Voici\u00a0:');
    expect(type("L'accord est à 14:30 sur https://a.fr?x=1")).toBe('L’accord est à 14:30 sur https://a.fr?x=1');
  });
  it('majuscules et remplacements', () => {
    expect(type('bonjour à tous. merci ')).toBe('Bonjour à tous. Merci ');
    expect(type('Voir p. 12, etc. et la suite ')).toBe('Voir p. 12, etc. et la suite ');
    expect(type('LEs élus (c) 2026... La snc est tres contente.')).toBe('Les élus © 2026… La secrétaire nationale est très contente.');
    expect(type('La CFDT et les USA ')).toBe('La CFDT et les USA ');
  });
  it('anglais', () => expect(type('he said "teh cat" and i left ', 'en')).toBe('He said “the cat” and I left '));
});

describe('Comparaison', () => {
  const d = (...content: JSONContent[]): JSONContent => ({ type: 'doc', content });
  const kinds = (n: JSONContent, k: string) => all(n, 'text').filter((x) => x.marks?.some((m) => m.type === k)).map((x) => x.text);
  it('mots, paragraphes, tableaux', () => {
    const a = d(p({}, t('Le conseil se réunit lundi à Marseille.')), p({}, t('Paragraphe retiré entièrement.')), p({}, t('Texte inchangé.')));
    const b = d(p({}, t('Le conseil se réunit mardi à Marseille.')), p({}, t('Texte inchangé.')), p({}, t('Nouveau point : budget.')));
    const r = compareDocs(a, b, { author: 'Comparaison', date: '2026-01-01T00:00:00Z' });
    expect(kinds(r.doc, 'deletion')).toEqual(['lundi', 'Paragraphe retiré entièrement.']);
    expect(kinds(r.doc, 'insertion')).toEqual(['mardi', 'Nouveau point : budget.']);
    expect(r.doc.content!.map((n) => (n.attrs!.pmark as { kind: string } | undefined)?.kind)).toEqual([undefined, 'del', undefined, 'ins']);
    expect(compareDocs(a, a, { author: '', date: '' }).changes).toBe(0);
  });
});
