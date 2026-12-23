// Publipostage : lecture de la liste des destinataires (.xlsx, .ods, .csv), avec les lecteurs de Tableur.
// SPDX-License-Identifier: MPL-2.0
import { fieldKey } from './merge';

export interface MergeSheet {
  name: string;
  columns: string[];
  rows: string[][];
  /** Lignes masquées par un filtre dans le classeur : décochées au départ. */
  hidden: number[];
}

export async function readData(name: string, data: ArrayBuffer): Promise<MergeSheet[]> {
  const ext = name.toLowerCase().split('.').pop();
  const [{ Engine }, { formatValue }] = await Promise.all([import('../../tableur/src/calc'), import('../../tableur/src/numfmt')]);
  const { wb } = ext === 'ods' ? await (await import('../../tableur/src/ods')).readOds(data)
    : ext === 'xlsx' || ext === 'xlsm' ? await (await import('../../tableur/src/xlsx')).readXlsx(data)
    : (await import('../../tableur/src/csv')).readCsv(data, name.replace(/\.[^.]+$/, ''));
  const engine = new Engine(wb);
  const out: MergeSheet[] = [];
  for (const s of wb.sheets) {
    const grid = new Map<number, Map<number, string>>();
    for (const [k, cell] of s.cells) {
      const r = Math.floor(k / 16384), c = k % 16384;
      const t = formatValue(engine.value(s, r, c), cell.s?.fmt).text.trim();
      if (!t) continue;
      if (!grid.has(r)) grid.set(r, new Map());
      grid.get(r)!.set(c, t);
    }
    const lines = [...grid.keys()].sort((a, b) => a - b);
    if (!lines.length) continue;
    // Ligne des titres : la première qui remplit au moins la moitié des colonnes de la ligne la plus remplie
    // (les lignes de titre ou de date au-dessus du tableau n'ont en général qu'une ou deux cellules).
    const widest = Math.max(...lines.map((r) => grid.get(r)!.size));
    const head = lines.find((r) => grid.get(r)!.size >= Math.max(1, Math.ceil(widest / 2)))!;
    const cols = [...grid.get(head)!.keys()].sort((a, b) => a - b);
    const columns: string[] = [];
    for (const c of cols) { const base = grid.get(head)!.get(c)!.replace(/\s+/g, ' '); let n = base; for (let i = 2; columns.includes(n); i++) n = `${base} ${i}`; columns.push(n); }
    const rows: string[][] = [], hidden: number[] = [];
    for (const r of lines) {
      if (r <= head) continue;
      const row = cols.map((c) => grid.get(r)!.get(c) ?? '');
      // Lignes de total en bas du tableau, ou vides dans les colonnes titrées.
      if (!row.some(Boolean) || /^(sous-)?tota(l|ux)\b/i.test(row.find(Boolean)!)) continue;
      if (s.filtered.has(r)) hidden.push(rows.length);
      rows.push(row);
    }
    // Un code postal saisi comme un nombre perd son zéro de tête : « 1000 » redevient « 01000 ».
    columns.forEach((n, i) => {
      if (!/^(codepostal|cp)$/.test(fieldKey(n)) || !rows.some((r) => /^\d{5}$/.test(r[i]))) return;
      for (const r of rows) if (/^\d{4}$/.test(r[i])) r[i] = `0${r[i]}`;
    });
    if (rows.length) out.push({ name: s.name, columns, rows, hidden });
  }
  return out;
}
