// Fichiers témoins, à ouvrir dans Excel, Word et PowerPoint : SAMPLES=dossier npx vitest run tests/samples.test.ts
// SPDX-License-Identifier: MPL-2.0
import { writeFileSync } from 'node:fs';
import { describe, it } from 'vitest';
import { bytes } from './util';
import { SpreadDoc } from '../apps/tableur/src/doc';
import { Workbook } from '../apps/tableur/src/model';
import { writeXlsx } from '../apps/tableur/src/xlsx';
import { writeOds } from '../apps/tableur/src/ods';
import { protectWith } from '../apps/tableur/src/sheet-password';
import { toDocx } from '../apps/texte/src/docx-export';
import { toOdt } from '../apps/texte/src/odt';
import { toRtf } from '../apps/texte/src/rtf';
import { flattenFields } from '../apps/texte/src/fields';
import { richDoc, richPage } from './texte-temoin';
import { writePptx } from '../apps/diapo/src/pptx';
import { writeOdp } from '../apps/diapo/src/odp';
import { sample, withMaster } from './diapo-temoin';

const dir = process.env.SAMPLES;
export const put = async (name: string, blob: Blob) => writeFileSync(`${dir}/${name}`, new Uint8Array(await bytes(blob)));

/** Classeur qui utilise toutes les nouveautés du Tableur. */
export function richBook(): SpreadDoc {
  const d = new SpreadDoc(new Workbook());
  const rows = [['Adhérent', 'Janv', 'Févr', 'Mars', 'Total', 'Payé'], ['Alice', '20', '25', '30', '=SOMME(B2:D2)', 'Oui'], ['Bruno', '30', '10', '15', '=SOMME(B3:D3)', 'Non'],
    ['Chloé', '12', '18', '40', '=SOMME(B4:D4)', 'Oui'], ['David', '22', '8', '-5', '=SOMME(B5:D5)', 'Oui'], ['Total', '=SOMME(B2:B5)', '=SOMME(C2:C5)', '=SOMME(D2:D5)', '=SOMME(E2:E5)', '']];
  rows.forEach((r, i) => r.forEach((v, j) => { if (v) d.input(i, j, v); }));
  d.setName({ name: 'Totaux', ref: d.absolute({ r1: 1, c1: 4, r2: 4, c2: 4 }) });
  d.input(8, 0, '=FILTRE(A2:E5;F2:F5="Oui")');
  d.input(8, 7, '=SOMME(Totaux)');
  d.input(9, 7, '=LET(t;SOMME(Totaux);part;0,5;t*part)');
  d.input(10, 7, '=NBVAL(A9#)');
  d.input(14, 0, '=TRIER(UNIQUE(F2:F5))');
  d.input(14, 2, '=TRIERPAR(A2:A5;E2:E5;-1)');
  d.input(14, 4, '=SEQUENCE(3;2;10;5)');
  d.setSparklines([1, 2, 3, 4].map((r) => ({ r, c: 6, data: `Feuil1!B${r + 1}:D${r + 1}`, kind: r === 1 ? 'line' as const : r === 2 ? 'winLoss' as const : 'column' as const, markers: true })));
  d.group('row', 1, 4, 1); d.group('row', 1, 2, 1); d.group('col', 1, 3, 1);
  d.addChart({ id: 'c1', kind: 'col', data: 'Feuil1!$A$1:$E$5', lines: [3], secondary: [3], trends: { 0: 'linear' }, title: 'Combiné', x: 560, y: 60, w: 480, h: 300 });
  d.addChart({ id: 'c2', kind: 'line', data: 'Feuil1!$A$1:$C$5', trends: { 0: 'poly', 1: 'avg' }, x: 560, y: 400, w: 480, h: 300 });
  d.setPrintArea([{ r1: 0, c1: 0, r2: 20, c2: 7 }]);
  d.setPageLayout({ landscape: true, fit: 'width', lines: true, titleRows: { r1: 0, r2: 0 } });
  d.lockCells({ r1: 1, c1: 1, r2: 4, c2: 3 }, false);
  d.setProtection({ allow: ['sort', 'autoFilter', 'formatColumns'], ...protectWith('essai') });
  return d;
}

describe.runIf(dir)('fichiers témoins', () => {
  it('Texte', async () => { await put('texte.docx', await toDocx(richDoc(), richPage(), [], 'Essai')); await put('texte.odt', await toOdt(richDoc(), richPage(), [], 'Essai')); await put('texte.rtf', await toRtf(flattenFields(richDoc(), richPage()), richPage(), [], 'Essai')); });
  it('Tableur', async () => { const d = richBook(); await put('tableur.xlsx', await writeXlsx(d.wb)); delete d.sheet.protect!.odf; await put('tableur.ods', await writeOds(d.wb)); });
  it('Diapo', async () => { await put('diapo.pptx', await writePptx(sample())); await put('diapo.odp', await writeOdp(sample())); await put('masque.pptx', await writePptx(withMaster())); await put('masque.odp', await writeOdp(withMaster())); });
});
