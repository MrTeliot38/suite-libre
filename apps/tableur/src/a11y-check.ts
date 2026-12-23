// Vérificateur d'accessibilité de Tableur et description des cellules pour les lecteurs d'écran.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { askText, contrast, type A11yIssue } from '@suite/ui';
import type { SpreadDoc } from './doc';
import type { Grid } from './grid';
import { formatValue } from './numfmt';
import { cellName, norm } from './model';

/** Ce que le lecteur d'écran annonce : « B3, 1 250,00 €, formule, commentaire ». */
export function describeSelection(doc: SpreadDoc): string {
  const { r, c } = doc.sel, g = norm(doc.sel.range);
  const cell = doc.sheet.get(r, c);
  const parts = [cellName(r, c), cell && cell.v !== null ? formatValue(cell.v, cell.s?.fmt).text : $L('vide')];
  if (cell?.f) parts.push('formule');
  if (cell?.n) parts.push('commentaire');
  const m = doc.sheet.merges.find((x) => x.r1 === r && x.c1 === c);
  if (m) parts.push($L('cellules fusionnées'));
  if (!m && (g.r1 !== g.r2 || g.c1 !== g.c2)) parts.push($L('sélection de {0} à {1}', cellName(g.r1, g.c1), cellName(g.r2, g.c2)));
  return parts.join(', ');
}

export function checkWorkbook(doc: SpreadDoc, grid: Grid, setSheet: (i: number) => void): A11yIssue[] {
  const out: A11yIssue[] = [];
  doc.wb.sheets.forEach((s, i) => {
    const goto = (r: number, c: number) => () => { setSheet(i); grid.el.focus(); grid.select(r, c); };
    const object = (id: string) => () => { setSheet(i); grid.selectChart(id); };
    if (doc.wb.sheets.length > 1 && s.cells.size && /^(feuil|feuille|sheet)\s*\d+$/i.test(s.name)) out.push({ level: 'tip', title: $L('Feuille au nom par défaut'), where: s.name,
      why: $L('Un nom parlant aide à se repérer entre les feuilles.'), go: () => setSheet(i) });
    for (const p of s.images) if (!p.name?.trim()) out.push({ level: 'error', title: $L('Image sans description'), where: s.name, go: object(p.id),
      why: $L('Un lecteur d’écran ne peut pas dire ce que montre l’image.'),
      fix: { label: $L('Décrire…'), run: () => { void askText($L('Texte de remplacement'), $L('Décrivez l’image pour les personnes qui utilisent un lecteur d’écran'), '').then((t) => {
        if (t?.trim()) { setSheet(i); doc.updateChart(p.id, { name: t.trim() }, $L('Texte de remplacement')); }
      }); } } });
    for (const ch of s.charts) if (!ch.title?.trim()) out.push({ level: 'error', title: $L('Graphique sans titre'), where: s.name, go: object(ch.id),
      why: $L('Le titre est lu à la place du graphique : dites ce qu’il montre.'),
      fix: { label: $L('Donner un titre…'), run: () => { void askText($L('Titre du graphique'), $L('Titre'), '').then((t) => { if (t?.trim()) { setSheet(i); doc.updateChart(ch.id, { title: t.trim() }, $L('Titre du graphique')); } }); } } });
    if (s.merges.length) out.push({ level: 'tip', title: $L('Cellules fusionnées'), where: `${s.name}, ${cellName(s.merges[0].r1, s.merges[0].c1)}`, go: goto(s.merges[0].r1, s.merges[0].c1),
      why: $L('Elles compliquent la lecture ligne par ligne, le tri et les filtres. Évitez-les dans un tableau de données.') });
    let n = 0;
    for (const [key, cell] of s.cells) {
      if (cell.v === null || !cell.s?.color || contrast(cell.s.color, cell.s.fill ?? '#ffffff') >= 4.5) continue;
      if (n++ >= 3) break;
      const r = Math.floor(key / 16384), c = key % 16384;
      out.push({ level: 'error', title: $L('Texte trop peu contrasté'), where: `${s.name}, ${cellName(r, c)}`, go: goto(r, c), why: $L('Choisissez une couleur plus foncée, ou un fond plus clair.') });
    }
  });
  return out;
}
