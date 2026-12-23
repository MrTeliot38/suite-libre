// Modèles de classeurs (Fichier › Nouveau) : budget, trésorerie de section, cotisations, présences, notes.
// SPDX-License-Identifier: MPL-2.0
import { Sheet, Workbook, type Style, type Border } from './model';
import { parseInput } from './numfmt';
import { fromLocal } from './formula';

const EURO = '#,##0.00 "€"';
const thin: Border = { style: 'thin', color: '#BFBFBF' };
const box: Style = { bt: thin, bb: thin, bl: thin, br: thin };
const head = (fill: string): Style => ({ ...box, bold: true, color: '#FFFFFF', fill, v: 'middle' });
const title: Style = { size: 16, bold: true, color: '#0F6E56' };

class Builder {
  sheet: Sheet;
  constructor(name: string) { this.sheet = new Sheet(name); }
  /** Écrit une valeur ou une formule (en français, avec « = »). */
  put(r: number, c: number, text: string | number | null, s?: Style): this {
    const st = s ? { ...s } : undefined;
    if (text === null) { if (st) this.sheet.cells.set(Sheet.key(r, c), { v: null, s: st }); return this; }
    if (typeof text === 'number') { this.sheet.cells.set(Sheet.key(r, c), { v: text, s: st }); return this; }
    if (text.startsWith('=')) { this.sheet.cells.set(Sheet.key(r, c), { v: null, f: fromLocal(text.slice(1)), s: st }); return this; }
    const p = parseInput(text);
    this.sheet.cells.set(Sheet.key(r, c), { v: p.v, s: p.fmt && !st?.fmt ? { ...st, fmt: p.fmt } : st });
    return this;
  }
  row(r: number, c: number, values: (string | number | null)[], s?: Style): this { values.forEach((v, i) => this.put(r, c + i, v, s)); return this; }
  widths(...w: number[]): this { w.forEach((px, c) => { if (px) this.sheet.colW.set(c, px); }); return this; }
  merge(r1: number, c1: number, r2: number, c2: number): this { this.sheet.merges.push({ r1, c1, r2, c2 }); return this; }
  freeze(rows: number, cols = 0): this { this.sheet.frozenRows = rows; this.sheet.frozenCols = cols; return this; }
}

function budget(): Workbook {
  const b = new Builder('Budget');
  b.widths(220, 110, 110, 110).put(0, 0, 'Budget mensuel', title).put(1, 0, 'Mois :', { italic: true }).put(1, 1, 'janvier 2027', { italic: true });
  b.row(3, 0, ['Revenus', 'Prévu', 'Réel', 'Écart'], head('#0F9D7A'));
  ['Salaire', 'Allocations', 'Autres revenus'].forEach((l, i) => b.row(4 + i, 0, [l, null, null, `=C${5 + i}-B${5 + i}`], { ...box, fmt: EURO }).put(4 + i, 0, l, box));
  b.row(7, 0, ['Total revenus', '=SOMME(B5:B7)', '=SOMME(C5:C7)', '=C8-B8'], { ...box, bold: true, fmt: EURO, fill: '#E2F3EE' }).put(7, 0, 'Total revenus', { ...box, bold: true, fill: '#E2F3EE' });
  b.row(9, 0, ['Dépenses', 'Prévu', 'Réel', 'Écart'], head('#C0504D'));
  const dep = ['Loyer ou crédit', 'Énergie (électricité, gaz)', 'Eau', 'Assurances', 'Téléphone et internet', 'Courses', 'Transports', 'Santé', 'Enfants, école', 'Loisirs', 'Épargne', 'Divers'];
  dep.forEach((l, i) => b.row(10 + i, 0, [l, null, null, `=B${11 + i}-C${11 + i}`], { ...box, fmt: EURO }).put(10 + i, 0, l, box));
  const end = 10 + dep.length;
  b.row(end, 0, ['Total dépenses', `=SOMME(B11:B${end})`, `=SOMME(C11:C${end})`, `=B${end + 1}-C${end + 1}`], { ...box, bold: true, fmt: EURO, fill: '#F6E0DF' }).put(end, 0, 'Total dépenses', { ...box, bold: true, fill: '#F6E0DF' });
  b.row(end + 2, 0, ['Reste à vivre', `=B8-B${end + 1}`, `=C8-C${end + 1}`], { bold: true, size: 13, fmt: EURO + ';[Red]-' + EURO }).put(end + 2, 0, 'Reste à vivre', { bold: true, size: 13 });
  const wb = new Workbook(false); wb.sheets.push(b.sheet); return wb;
}

function tresorerie(): Workbook {
  const b = new Builder('Journal');
  b.widths(90, 260, 140, 100, 100, 110, 90).freeze(3);
  b.put(0, 0, 'Trésorerie de la section', title).put(1, 0, 'Solde au 1er janvier :').put(1, 2, 0, { fmt: EURO, bold: true });
  b.row(2, 0, ['Date', 'Libellé', 'Catégorie', 'Recette', 'Dépense', 'Solde', 'Pièce n°'], head('#0F9D7A'));
  const lignes: [string, string, string, number | null, number | null, string][] = [
    ['05/01/2027', 'Reversement des cotisations', 'Cotisations', 1250, null, 'R-001'],
    ['12/01/2027', 'Location de salle (assemblée générale)', 'Réunions', null, 180, 'F-001'],
    ['20/01/2027', 'Impression de tracts', 'Communication', null, 96.5, 'F-002'],
  ];
  lignes.forEach(([d, l, cat, rec, dep, p], i) => {
    const r = 3 + i;
    b.put(r, 0, d, { ...box, fmt: 'dd/mm/yyyy' }).put(r, 1, l, box).put(r, 2, cat, box).put(r, 3, rec, { ...box, fmt: EURO }).put(r, 4, dep, { ...box, fmt: EURO })
      .put(r, 5, i ? `=F${r}+D${r + 1}-E${r + 1}` : `=$C$2+D${r + 1}-E${r + 1}`, { ...box, fmt: EURO }).put(r, 6, p, box);
  });
  for (let r = 6; r < 40; r++) {
    b.row(r, 0, [null, null, null], box).put(r, 0, null, { ...box, fmt: 'dd/mm/yyyy' }).put(r, 3, null, { ...box, fmt: EURO }).put(r, 4, null, { ...box, fmt: EURO })
      .put(r, 5, `=SI(ET(D${r + 1}="";E${r + 1}="");"";F${r}+D${r + 1}-E${r + 1})`, { ...box, fmt: EURO }).put(r, 6, null, box);
  }
  const s = new Builder('Synthèse');
  s.widths(200, 120, 120, 120).put(0, 0, 'Synthèse par catégorie', title);
  s.row(2, 0, ['Catégorie', 'Recettes', 'Dépenses', 'Solde'], head('#0F9D7A'));
  ['Cotisations', 'Subventions', 'Dons', 'Réunions', 'Communication', 'Déplacements', 'Formation', 'Fournitures', 'Divers'].forEach((cat, i) => {
    const r = 3 + i;
    s.put(r, 0, cat, box).put(r, 1, `=SOMME.SI(Journal!$C:$C;A${r + 1};Journal!$D:$D)`, { ...box, fmt: EURO })
      .put(r, 2, `=SOMME.SI(Journal!$C:$C;A${r + 1};Journal!$E:$E)`, { ...box, fmt: EURO }).put(r, 3, `=B${r + 1}-C${r + 1}`, { ...box, fmt: EURO });
  });
  s.row(12, 0, ['Total', '=SOMME(B4:B12)', '=SOMME(C4:C12)', '=SOMME(D4:D12)'], { ...box, bold: true, fill: '#E2F3EE', fmt: EURO }).put(12, 0, 'Total', { ...box, bold: true, fill: '#E2F3EE' });
  s.put(14, 0, 'Solde actuel', { bold: true }).put(14, 1, '=Journal!$C$2+B13-C13', { bold: true, fmt: EURO, size: 13 });
  const wb = new Workbook(false); wb.sheets.push(b.sheet, s.sheet); return wb;
}

function cotisations(): Workbook {
  const b = new Builder('Cotisations');
  const mois = ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.'];
  b.widths(160, 130, 90, ...mois.map(() => 62), 100, 100).freeze(3, 2);
  b.put(0, 0, 'Suivi des cotisations 2027', title);
  b.row(2, 0, ['Nom', 'Prénom', 'Mensuelle', ...mois, 'Payé', 'Reste dû'], head('#0F9D7A'));
  const gens = [['Martin', 'Claire', 12], ['Bernard', 'Karim', 15], ['Petit', 'Sophie', 9.5]] as const;
  for (let i = 0; i < 25; i++) {
    const r = 3 + i, g = gens[i];
    b.put(r, 0, g ? g[0] : null, box).put(r, 1, g ? g[1] : null, box).put(r, 2, g ? g[2] : null, { ...box, fmt: EURO });
    mois.forEach((_, m) => b.put(r, 3 + m, g && m < 2 ? g[2] : null, { ...box, fmt: '#,##0.00' }));
    b.put(r, 15, `=SOMME(D${r + 1}:O${r + 1})`, { ...box, fmt: EURO, bold: true })
      .put(r, 16, `=SI(C${r + 1}="";"";C${r + 1}*12-P${r + 1})`, { ...box, fmt: EURO + ';[Red]-' + EURO });
  }
  b.row(28, 0, ['Total', null, null], { ...box, bold: true, fill: '#E2F3EE' });
  for (let c = 3; c <= 16; c++) { const L = String.fromCharCode(65 + c); b.put(28, c, `=SOMME(${L}4:${L}28)`, { ...box, bold: true, fill: '#E2F3EE', fmt: EURO }); }
  const wb = new Workbook(false); wb.sheets.push(b.sheet); return wb;
}

function presences(): Workbook {
  const b = new Builder('Présences');
  b.widths(200, 110, 110, 110, 110, 110, 90).freeze(3, 1);
  b.put(0, 0, 'Feuille de présence', title);
  b.row(2, 0, ['Nom', '06/01/2027', '13/01/2027', '20/01/2027', '27/01/2027', '03/02/2027', 'Présences'], head('#0F9D7A'));
  for (let c = 1; c <= 5; c++) b.put(2, c, b.sheet.get(2, c)!.v as number, { ...head('#0F9D7A'), fmt: 'dd/mm', h: 'center' });
  for (let i = 0; i < 30; i++) {
    const r = 3 + i;
    b.put(r, 0, null, box);
    for (let c = 1; c <= 5; c++) b.put(r, c, null, { ...box, h: 'center' });
    b.put(r, 6, `=SI(A${r + 1}="";"";NB.SI(B${r + 1}:F${r + 1};"x"))`, { ...box, h: 'center', bold: true });
  }
  b.put(34, 0, 'Indiquez « x » pour une présence.', { italic: true, color: '#666666' });
  const wb = new Workbook(false); wb.sheets.push(b.sheet); return wb;
}

function notes(): Workbook {
  const b = new Builder('Notes');
  b.widths(180, 80, 80, 80, 80, 90, 90).freeze(4, 1);
  b.put(0, 0, 'Relevé de notes', title).put(1, 0, 'Classe :').put(1, 1, '3e B');
  b.row(2, 0, ['Coefficient', 1, 1, 2, 1], { ...box, italic: true, h: 'center' }).put(2, 0, 'Coefficient', { ...box, italic: true });
  b.row(3, 0, ['Élève', 'Devoir 1', 'Devoir 2', 'Contrôle', 'Oral', 'Moyenne', 'Rang'], head('#0F9D7A'));
  for (let i = 0; i < 30; i++) {
    const r = 4 + i;
    b.put(r, 0, null, box);
    for (let c = 1; c <= 4; c++) b.put(r, c, null, { ...box, fmt: '0.0', h: 'center' });
    b.put(r, 5, `=SIERREUR(SOMMEPROD(B${r + 1}:E${r + 1};$B$3:$E$3)/SOMMEPROD((B${r + 1}:E${r + 1}<>"")*$B$3:$E$3);"")`, { ...box, fmt: '0.00', bold: true, h: 'center' })
      .put(r, 6, `=SI(F${r + 1}="";"";RANG(F${r + 1};$F$5:$F$34))`, { ...box, h: 'center' });
  }
  b.row(34, 0, ['Moyenne de la classe', '=SIERREUR(MOYENNE(B5:B34);"")', '=SIERREUR(MOYENNE(C5:C34);"")', '=SIERREUR(MOYENNE(D5:D34);"")', '=SIERREUR(MOYENNE(E5:E34);"")', '=SIERREUR(MOYENNE(F5:F34);"")'],
    { ...box, bold: true, fill: '#E2F3EE', fmt: '0.00', h: 'center' }).put(34, 0, 'Moyenne de la classe', { ...box, bold: true, fill: '#E2F3EE' });
  const wb = new Workbook(false); wb.sheets.push(b.sheet); return wb;
}

function adherents(): Workbook {
  const b = new Builder('Adhérents');
  b.widths(80, 110, 120, 200, 90, 130, 200, 110, 100).freeze(1, 0);
  b.row(0, 0, ['Civilité', 'Prénom', 'Nom', 'Adresse', 'Code postal', 'Ville', 'E-mail', 'Date de versement', 'Montant'], head('#0F9D7A'));
  const gens = [['Mme', 'Claire', 'Martin', '12 rue des Lilas', 13001, 'Marseille', '', '15/01/2027', 144], ['M.', 'Karim', 'Bernard', '3 place du Marché', 1000, 'Bourg-en-Bresse', '', '18/01/2027', 180],
    ['Mme', 'Sophie', 'Petit', '8 avenue Jean Jaurès', 38000, 'Grenoble', '', '02/02/2027', 114]];
  for (let i = 0; i < 40; i++) for (let c = 0; c < 9; c++) b.put(1 + i, c, gens[i]?.[c] || null, { ...box, ...(c === 4 ? { fmt: '00000' } : c === 7 ? { fmt: 'dd/mm/yyyy' } : c === 8 ? { fmt: EURO } : {}) });
  const wb = new Workbook(false); wb.sheets.push(b.sheet); return wb;
}

export interface Template { name: string; desc: string; make: () => Workbook }
export const TEMPLATES: Template[] = [
  { name: 'Classeur vide', desc: 'Une feuille vierge', make: () => new Workbook() },
  { name: 'Budget mensuel', desc: 'Revenus, dépenses et reste à vivre', make: budget },
  { name: 'Trésorerie de section', desc: 'Journal des recettes et dépenses, solde, synthèse par catégorie', make: tresorerie },
  { name: 'Suivi des cotisations', desc: 'Une ligne par adhérent, un mois par colonne', make: cotisations },
  { name: 'Fichier des adhérents', desc: 'Adresses et versements, prêt pour le publipostage de Texte', make: adherents },
  { name: 'Feuille de présence', desc: 'Réunions, formations, cours', make: presences },
  { name: 'Relevé de notes', desc: 'Moyenne pondérée et rang', make: notes },
];
