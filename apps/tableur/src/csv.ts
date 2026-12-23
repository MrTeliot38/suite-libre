// Fichiers CSV : lecture (séparateur et encodage détectés) et écriture à la française (« ; », UTF-8 avec BOM pour Excel).
// SPDX-License-Identifier: MPL-2.0
import { $L, lang } from '@suite/ui/i18n';
import { Sheet, Workbook, CellError } from './model';
import { parseInput, formatValue, generalNumber } from './numfmt';

export function decodeText(data: ArrayBuffer): string {
  const bytes = new Uint8Array(data);
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(bytes).replace(/^\ufeff/, ''); }
  catch { return new TextDecoder('windows-1252').decode(bytes); }
}

/** Séparateur le plus probable : celui qui donne le même nombre de colonnes sur les premières lignes. */
function detect(text: string): string {
  const lines = text.split(/\r?\n/).filter((l) => l.trim()).slice(0, 20);
  let best = ';', score = -1;
  for (const sep of [';', ',', '\t', '|']) {
    const counts = lines.map((l) => splitLine(l, sep).length);
    if (!counts.length || counts[0] < 2) continue;
    const same = counts.filter((c) => c === counts[0]).length;
    const s = same * 100 + counts[0];
    if (s > score) { score = s; best = sep; }
  }
  return best;
}
function splitLine(line: string, sep: string): string[] {
  const out = [''];
  let q = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') { if (q && line[i + 1] === '"') { out[out.length - 1] += '"'; i++; } else q = !q; }
    else if (ch === sep && !q) out.push('');
    else out[out.length - 1] += ch;
  }
  return out;
}

export function readCsv(data: ArrayBuffer, name = $L('Feuil1')): { wb: Workbook; warnings: string[]; active: number } {
  const text = decodeText(data);
  const sep = detect(text);
  // Un fichier séparé par des points-virgules vient d'un poste où la virgule est décimale.
  const frenchNumbers = sep === ';';
  const wb = new Workbook(false);
  const s = new Sheet(name.slice(0, 31) || $L('Feuil1'));
  wb.sheets.push(s);
  // Lecture caractère par caractère : les champs entre guillemets peuvent contenir des retours à la ligne.
  let r = 0, c = 0, field = '', q = false, quoted = false;
  const put = () => {
    const raw = field;
    if (raw !== '' || quoted) {
      const p = quoted ? { v: raw as string | number, fmt: undefined as string | undefined } : parseInput(raw, frenchNumbers ? 'fr' : lang);
      // Un champ entre guillemets qui ressemble à un nombre est tout de même lu comme un nombre (habitude d'Excel).
      const v = quoted ? (parseInput(raw, frenchNumbers ? 'fr' : lang).v ?? raw) : p.v;
      const fmt = quoted ? parseInput(raw, frenchNumbers ? 'fr' : lang).fmt : p.fmt;
      if (v !== null && v !== '') s.cells.set(Sheet.key(r, c), { v: v as never, s: fmt ? { fmt } : undefined });
    }
    field = ''; quoted = false;
  };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else q = false; }
      else field += ch;
      continue;
    }
    if (ch === '"' && field === '') { q = true; quoted = true; }
    else if (ch === sep) { put(); c++; }
    else if (ch === '\n' || ch === '\r') { put(); if (ch === '\r' && text[i + 1] === '\n') i++; r++; c = 0; if (r >= 1_048_576) break; }
    else field += ch;
  }
  if (field !== '' || quoted) put();
  const warnings = [$L('séparateur détecté : {0}', sep === ';' ? $L('point-virgule') : sep === ',' ? $L('virgule') : sep === '\t' ? $L('tabulation') : $L('barre verticale'))];
  return { wb, warnings, active: 0 };
}

/** Feuille en CSV, telle qu'affichée (comme Excel en français). */
export function writeCsv(s: Sheet, sep = ';'): Blob {
  const u = s.used();
  const lines: string[] = [];
  for (let r = 0; r <= u.rows; r++) {
    const row: string[] = [];
    for (let c = 0; c <= u.cols; c++) {
      const cell = s.get(r, c);
      let t = '';
      if (cell && cell.v !== null) {
        if (typeof cell.v === 'number' && (!cell.s?.fmt || cell.s.fmt === 'General')) t = generalNumber(cell.v);
        else if (cell.v instanceof CellError) t = formatValue(cell.v).text;
        else t = formatValue(cell.v, cell.s?.fmt).text.replace(/[\u00a0\u202f]/g, ' ');
      }
      row.push(/["\n\r]/.test(t) || t.includes(sep) ? `"${t.replace(/"/g, '""')}"` : t);
    }
    lines.push(row.join(sep));
  }
  return new Blob(['\ufeff' + lines.join('\r\n') + '\r\n'], { type: 'text/csv;charset=utf-8' });
}
