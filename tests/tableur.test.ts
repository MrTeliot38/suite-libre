// SPDX-License-Identifier: MPL-2.0
import { describe, expect, it } from 'vitest';
import { Sheet, Workbook, CellError } from '../apps/tableur/src/model';
import { Engine } from '../apps/tableur/src/calc';
import { SpreadDoc } from '../apps/tableur/src/doc';
import { readXlsx, writeXlsx } from '../apps/tableur/src/xlsx';
import { readOds, writeOds } from '../apps/tableur/src/ods';
import { fromData, toData } from '../apps/tableur/src/persist';
import { chartData, renderChart } from '../apps/tableur/src/charts';
import { legacyHash, protectWith, checkPassword } from '../apps/tableur/src/sheet-password';
import { splitter, asName } from '../apps/tableur/src/sheet-tools';
import { bytes, wellFormed } from './util';

const book = () => {
  const d = new SpreadDoc(new Workbook());
  const rows = [['Nom', 'Cotisation', 'Payé'], ['Alice', '120', 'Oui'], ['Bruno', '80,5', 'Non'], ['Chloé', '100', 'Oui']];
  rows.forEach((row, r) => row.forEach((v, c) => d.input(r, c, v)));
  d.input(4, 1, '=SOMME(B2:B4)');
  d.input(5, 1, '=NB.SI(C2:C4;"Oui")');
  return d;
};
const val = (d: { sheets: Sheet[] }, r: number, c: number, s = 0) => d.sheets[s].get(r, c)?.v;

describe('Formules', () => {
  it('calcule les fonctions usuelles', () => {
    const d = book();
    expect(val(d.wb, 4, 1)).toBe(300.5);
    expect(val(d.wb, 5, 1)).toBe(2);
  });
  const cases: [string, unknown][] = [
    ['=SI(1>2;"a";"b")', 'b'], ['=ARRONDI(2,345;2)', 2.35], ['=RECHERCHEV("Bruno";A1:C4;2;FAUX)', 80.5], ['=GAUCHE("Bonjour";3)', 'Bon'],
    ['=SIERREUR(1/0;"x")', 'x'], ['=MOYENNE(B2:B4)', 300.5 / 3], ['=SOMMEPROD(B2:B4;B2:B4)', 120 ** 2 + 80.5 ** 2 + 100 ** 2], ['=2^3+10%', 8.1],
  ];
  it.each(cases)('%s', (f, expected) => {
    const d = book();
    d.input(8, 0, f);
    const v = val(d.wb, 8, 0);
    if (typeof expected === 'number') expect(v).toBeCloseTo(expected, 9); else expect(v).toBe(expected);
  });
  it('signale les erreurs', () => { const d = book(); d.input(8, 0, '=1/0'); expect((val(d.wb, 8, 0) as CellError).code).toBe('#DIV/0!'); });
});

describe('Fichiers du Tableur', () => {
  for (const [name, write, read] of [['.xlsx', (w: Workbook) => writeXlsx(w), readXlsx], ['.ods', writeOds, readOds]] as const) {
    it(`${name} : aller-retour`, async () => {
      const d = book();
      const s = d.sheet;
      s.get(0, 0)!.s = { bold: true, fill: '#FFEE00', color: '#112233' };
      s.get(1, 1)!.n = 'À vérifier';
      s.merges.push({ r1: 7, c1: 0, r2: 7, c2: 2 });
      s.colW.set(0, 150);
      s.frozenRows = 1;
      s.validations.push({ range: { r1: 1, c1: 2, r2: 3, c2: 2 }, kind: 'list', items: ['Oui', 'Non'], strict: true, blank: true });
      s.cond.push({ range: { r1: 1, c1: 1, r2: 3, c2: 1 }, kind: 'cell', op: 'gt', a: '100', style: { fill: '#FFC7CE' } });
      s.charts.push({ id: 'c1', kind: 'col', data: `${s.name}!$A$1:$B$4`, title: 'Cotisations', x: 300, y: 20, w: 400, h: 250 });
      const blob = await write(d.wb);
      expect(await wellFormed(blob)).toEqual([]);
      const { wb } = await read(await bytes(blob));
      new Engine(wb).recalc();
      const t = wb.sheets[0];
      expect(val(wb, 1, 0)).toBe('Alice');
      expect(val(wb, 2, 1)).toBe(80.5);
      expect(t.get(4, 1)!.f).toBe('SUM(B2:B4)');
      expect(val(wb, 4, 1)).toBe(300.5);
      expect(t.get(0, 0)!.s).toMatchObject({ bold: true, fill: '#FFEE00', color: '#112233' });
      expect(t.get(1, 1)!.n).toBe('À vérifier');
      expect(t.merges).toHaveLength(1);
      expect(Math.abs(t.colWidth(0) - 150)).toBeLessThan(3);
      expect(t.frozenRows).toBe(1);
      expect(t.validations[0]).toMatchObject({ kind: 'list', items: ['Oui', 'Non'] });
      expect(t.cond[0]).toMatchObject({ kind: 'cell', op: 'gt', a: '100' });
      expect(t.charts[0]).toMatchObject({ kind: 'col', title: 'Cotisations' });
    });
  }
  it('brouillon : aller-retour', () => {
    const d = book();
    const wb = fromData(structuredClone(toData(d.wb)));
    expect(val(wb, 1, 0)).toBe('Alice');
    expect(wb.sheets[0].get(4, 1)!.f).toBe('SUM(B2:B4)');
  });
  it('annule et rétablit', () => {
    const d = book();
    d.input(1, 0, 'Zoé'); d.undo(); expect(val(d.wb, 1, 0)).toBe('Alice'); d.redo(); expect(val(d.wb, 1, 0)).toBe('Zoé');
  });
});

describe('Formules étalées, LET et noms', () => {
  const at = (d: SpreadDoc, r: number, c: number) => d.sheet.get(r, c)?.v ?? null;
  it('FILTRE, UNIQUE, TRIER et SEQUENCE', () => {
    const d = book();
    d.input(0, 5, '=FILTRE(A2:B4;C2:C4="Oui")');
    expect([at(d, 0, 5), at(d, 0, 6), at(d, 1, 5), at(d, 1, 6), at(d, 2, 5)]).toEqual(['Alice', 120, 'Chloé', 100, null]);
    d.input(10, 5, '=UNIQUE(C2:C4)');
    expect([at(d, 10, 5), at(d, 11, 5), at(d, 12, 5)]).toEqual(['Oui', 'Non', null]);
    d.input(20, 5, '=TRIER(A2:B4;2;-1)');
    expect([at(d, 20, 6), at(d, 21, 6), at(d, 22, 6)]).toEqual([120, 100, 80.5]);
    d.input(30, 5, '=SOMME(SEQUENCE(4))');
    expect(at(d, 30, 5)).toBe(10);
    // La source change : la plage étalée suit.
    d.input(3, 2, 'Non');
    expect([at(d, 0, 5), at(d, 1, 5)]).toEqual(['Alice', null]);
    expect(d.sheet.cells.get(Sheet.key(1, 5))).toBeUndefined();
  });
  it('signale une plage occupée puis se rétablit', () => {
    const d = book();
    d.input(1, 5, 'pris');
    d.input(0, 5, '=UNIQUE(C2:C4)');
    expect((at(d, 0, 5) as CellError).code).toBe('#SPILL!');
    d.clear({ r1: 1, c1: 5, r2: 1, c2: 5 });
    expect(at(d, 1, 5)).toBe('Non');
    d.input(8, 8, '=NBVAL(F1#)');
    expect(at(d, 8, 8)).toBe(2);
  });
  it('LET', () => { const d = book(); d.input(8, 0, '=LET(total;SOMME(B2:B4);part;0,5;total*part)'); expect(at(d, 8, 0)).toBe(150.25); });
  it('noms : calcul, insertion de lignes, renommage', () => {
    const d = book();
    d.setName({ name: 'Cotisations', ref: d.absolute({ r1: 1, c1: 1, r2: 3, c2: 1 }) });
    d.input(8, 0, '=SOMME(Cotisations)*2');
    expect(at(d, 8, 0)).toBe(601);
    d.insert('row', 2, 1);
    expect(d.wb.names[0].ref).toBe('Feuil1!$B$2:$B$5');
    expect(at(d, 9, 0)).toBe(601);
    d.setName({ name: 'Versements', ref: d.wb.names[0].ref }, d.wb.names[0]);
    expect(d.sheet.get(9, 0)!.f).toBe('SUM(Versements)*2');
    expect(at(d, 9, 0)).toBe(601);
    d.undo(); d.undo();
    expect(d.wb.names[0]).toEqual({ name: 'Cotisations', ref: 'Feuil1!$B$2:$B$4' });
  });
});

describe('Protection et plan', () => {
  it('refuse la saisie dans une cellule verrouillée, sans rien abîmer', () => {
    const d = book();
    let refused = 0;
    d.onProtected = () => { refused++; };
    d.lockCells({ r1: 1, c1: 1, r2: 3, c2: 1 }, false);
    d.setProtection({ allow: [] });
    d.input(1, 1, '130');
    expect(val(d.wb, 1, 1)).toBe(130);
    d.input(1, 0, 'Zoé');
    d.clear({ r1: 1, c1: 0, r2: 1, c2: 2 });
    d.insert('row', 1, 1);
    d.setColWidth([0], 200);
    expect(refused).toBe(4);
    expect(val(d.wb, 1, 0)).toBe('Alice');
    expect(val(d.wb, 1, 1)).toBe(130);
    expect(d.sheet.colWidth(0)).toBe(72);
    d.setProtection(undefined);
    d.input(1, 0, 'Zoé');
    expect(val(d.wb, 1, 0)).toBe('Zoé');
  });
  it('groupe et replie des lignes', () => {
    const d = book();
    d.group('row', 1, 3, 1);
    expect(d.outline('row')).toEqual([{ from: 1, to: 3, level: 1, folded: false }]);
    d.fold('row', { from: 1, to: 3 }, true);
    expect(d.sheet.rowHeight(2)).toBe(0);
    d.fold('row', { from: 1, to: 3 }, false);
    expect(d.sheet.rowHeight(2)).toBe(21);
  });
});

describe('Nouveautés dans les fichiers', () => {
  for (const [name, write, read] of [['.xlsx', (w: Workbook) => writeXlsx(w), readXlsx], ['.ods', writeOds, readOds], ['brouillon', async (w: Workbook) => new Blob([JSON.stringify(toData(w))]), async (b: ArrayBuffer) => ({ wb: fromData(JSON.parse(new TextDecoder().decode(b))) })]] as const) {
    it(name, async () => {
      const d = book(), s = d.sheet;
      d.setName({ name: 'Cotisation', ref: d.absolute({ r1: 1, c1: 1, r2: 1, c2: 1 }) });
      d.input(8, 0, '=LET(x;Cotisation;x*2)');
      d.input(0, 5, '=FILTRE(A2:B4;C2:C4="Oui")');
      d.input(5, 5, '=TRIER(UNIQUE(C2:C4))');
      d.lockCells({ r1: 1, c1: 1, r2: 1, c2: 1 }, false);
      d.setPrintArea([{ r1: 0, c1: 0, r2: 5, c2: 2 }]);
      if (name !== '.ods') d.setPageLayout({ landscape: true, fit: 'width' });
      d.setSparklines([{ r: 4, c: 3, data: `${s.name}!B2:B4`, kind: 'column', color: '#112233' }]);
      d.group('row', 1, 3, 1); d.group('row', 2, 2, 1); d.fold('row', { from: 1, to: 3 }, true);
      d.group('col', 1, 2, 1);
      [['', 'A', 'B'], ['x', '1', '20'], ['y', '3', '10'], ['z', '4', '30']].forEach((row, r) => row.forEach((v, c) => { if (v) d.input(r, 8 + c, v); }));
      d.addChart({ id: 'c', kind: 'col', data: `${s.name}!$I$1:$K$4`, lines: [1], secondary: [1], trends: { 0: 'linear' }, x: 300, y: 20, w: 400, h: 250 });
      d.setProtection({ allow: ['sort', 'autoFilter'], hash: { alg: 'SHA-512', hash: 'AAAA', salt: 'BBBB', spin: 100 }, odf: 'CCCC' });
      const blob = await write(d.wb);
      if (name !== 'brouillon') expect(await wellFormed(blob)).toEqual([]);
      const { wb } = await read(await bytes(blob));
      new Engine(wb).recalc();
      const t = wb.sheets[0];
      expect(wb.names).toEqual([{ name: 'Cotisation', ref: 'Feuil1!$B$2' }]);
      expect(t.get(8, 0)).toMatchObject({ f: 'LET(x,Cotisation,x*2)', v: 240 });
      expect(t.get(0, 5)!.f).toBe('FILTER(A2:B4,C2:C4="Oui")');
      expect([val(wb, 0, 5), val(wb, 1, 6), val(wb, 5, 5), val(wb, 6, 5)]).toEqual(['Alice', 100, 'Non', 'Oui']);
      expect(t.get(1, 1)!.s!.unlocked).toBe(true);
      expect(t.printArea).toEqual([{ r1: 0, c1: 0, r2: 5, c2: 2 }]);
      if (name !== '.ods') expect(t.page).toMatchObject({ landscape: true, fit: 'width' });
      expect(t.sparklines[0]).toMatchObject({ r: 4, c: 3, kind: 'column', color: '#112233', data: 'Feuil1!B2:B4' });
      expect([...t.rowLevel]).toEqual([[1, 1], [2, 2], [3, 1]]);
      expect([...t.foldedRows].sort()).toEqual([1, 2, 3]);
      expect([...t.colLevel]).toEqual([[1, 1], [2, 1]]);
      expect(t.charts[0]).toMatchObject({ kind: 'col', lines: [1], secondary: [1], trends: { 0: 'linear' } });
      // Une ligne repliée n'est pas représentée : on déplie avant de dessiner.
      t.foldedRows.clear();
      expect(renderChart(t.charts[0], chartData(t.charts[0], t, new Engine(wb)))).toMatch(/<rect.*<polyline.*<polyline/s);
      expect(t.protect!.allow.sort()).toEqual(['autoFilter', 'sort']);
      if (name === '.xlsx') expect(t.protect!.hash).toEqual({ alg: 'SHA-512', hash: 'AAAA', salt: 'BBBB', spin: 100 });
      if (name === '.ods') expect(t.protect!.odf).toBe('CCCC');
    });
  }
});

describe('Mot de passe d’une feuille', () => {
  it('connaît l’ancienne empreinte d’Excel et vérifie la nouvelle', () => {
    expect(legacyHash('password')).toBe('83AF');
    expect(legacyHash('test')).toBe('CBEB');
    const p = { allow: [], ...protectWith('Trésorerie 2026') };
    expect(checkPassword(p, 'Trésorerie 2026')).toBe(true);
    expect(checkPassword({ allow: [], odf: p.odf }, 'Trésorerie 2026')).toBe(true);
    expect(checkPassword(p, 'tresorerie 2026')).toBe(false);
    expect(checkPassword({ allow: [], hash: { alg: 'legacy', hash: '83AF' } }, 'password')).toBe(true);
  });
});
describe('Convertir', () => {
  it('coupe selon un séparateur, des guillemets ou des positions', () => {
    expect(splitter('semi', '', false)('Martin;"12; rue A";Aix')).toEqual(['Martin', '12; rue A', 'Aix']);
    expect(splitter('space', '', true)('Marie   Durand')).toEqual(['Marie', 'Durand']);
    expect(splitter('width', '2 5', false)('13100Aix')).toEqual(['13', '100', 'Aix']);
  });
  it('propose un nom valable', () => { expect(asName('Adhésions 2025')).toBe('Adhésions_2025'); expect(asName('A1')).toBe('_A1'); });
});
