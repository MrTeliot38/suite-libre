// Formules : lecture (en français ou en anglais), écriture, décalage des références.
// En interne et dans les fichiers, les formules sont en anglais (« SUM(A1:B2,3.5) ») ;
// à l'écran, elles sont en français (« SOMME(A1:B2;3,5) »), comme dans Excel en français.
// SPDX-License-Identifier: MPL-2.0
import { $L, lang } from '@suite/ui/i18n';
import { colIndex, colName } from './model';
import { ERROR_EN, ERROR_FR } from './numfmt';

export type Node =
  | { k: 'num'; v: number }
  | { k: 'str'; v: string }
  | { k: 'bool'; v: boolean }
  | { k: 'err'; v: string }
  | { k: 'ref'; sheet?: string; r: number; c: number; ar: boolean; ac: boolean }
  | { k: 'range'; sheet?: string; r1: number; c1: number; r2: number; c2: number; ar1: boolean; ac1: boolean; ar2: boolean; ac2: boolean; whole?: 'col' | 'row' }
  | { k: 'fn'; name: string; args: Node[] }
  | { k: 'un'; op: '-' | '+'; a: Node }
  | { k: 'pct'; a: Node }
  | { k: 'bin'; op: string; a: Node; b: Node }
  | { k: 'arr'; rows: Node[][] }
  | { k: 'name'; v: string }
  | { k: 'paren'; a: Node }
  | { k: 'missing' };

export type Locale = 'fr' | 'en';
export const MAX_ROW = 1_048_575;
export const MAX_COL = 16_383;

// ---------- Noms des fonctions ----------
/** Nom anglais → nom français (Excel en français). Les fonctions absentes gardent le même nom. */
export const FR_NAMES: Record<string, string> = {
  SUM: 'SOMME', AVERAGE: 'MOYENNE', COUNT: 'NB', COUNTA: 'NBVAL', COUNTBLANK: 'NB.VIDE', COUNTIF: 'NB.SI', COUNTIFS: 'NB.SI.ENS',
  SUMIF: 'SOMME.SI', SUMIFS: 'SOMME.SI.ENS', AVERAGEIF: 'MOYENNE.SI', AVERAGEIFS: 'MOYENNE.SI.ENS', MAXIFS: 'MAX.SI.ENS', MINIFS: 'MIN.SI.ENS',
  IF: 'SI', IFS: 'SI.CONDITIONS', IFERROR: 'SIERREUR', IFNA: 'SI.NON.DISP', AND: 'ET', OR: 'OU', NOT: 'NON', XOR: 'OUX', TRUE: 'VRAI', FALSE: 'FAUX',
  SWITCH: 'SI.MULTIPLE', ROUND: 'ARRONDI', ROUNDUP: 'ARRONDI.SUP', ROUNDDOWN: 'ARRONDI.INF', MROUND: 'ARRONDI.AU.MULTIPLE', INT: 'ENT', TRUNC: 'TRONQUE',
  POWER: 'PUISSANCE', SQRT: 'RACINE', PRODUCT: 'PRODUIT', SUMPRODUCT: 'SOMMEPROD', MEDIAN: 'MEDIANE', LARGE: 'GRANDE.VALEUR', SMALL: 'PETITE.VALEUR',
  RANK: 'RANG', 'RANK.EQ': 'EQUATION.RANG', STDEV: 'ECARTYPE', 'STDEV.S': 'ECARTYPE.STANDARD', 'STDEV.P': 'ECARTYPE.PEARSON', MODE: 'MODE',
  RAND: 'ALEA', RANDBETWEEN: 'ALEA.ENTRE.BORNES', CEILING: 'PLAFOND', FLOOR: 'PLANCHER', SIGN: 'SIGNE', EVEN: 'PAIR', ODD: 'IMPAIR',
  GCD: 'PGCD', LCM: 'PPCM', SUBTOTAL: 'SOUS.TOTAL', TODAY: 'AUJOURDHUI', NOW: 'MAINTENANT', YEAR: 'ANNEE', MONTH: 'MOIS', DAY: 'JOUR',
  WEEKDAY: 'JOURSEM', HOUR: 'HEURE', SECOND: 'SECONDE', TIME: 'TEMPS', EDATE: 'MOIS.DECALER', EOMONTH: 'FIN.MOIS', NETWORKDAYS: 'NB.JOURS.OUVRES',
  WORKDAY: 'SERIE.JOUR.OUVRE', DAYS: 'JOURS', WEEKNUM: 'NO.SEMAINE', ISOWEEKNUM: 'NO.SEMAINE.ISO', DATEVALUE: 'DATEVAL', YEARFRAC: 'FRACTION.ANNEE',
  CONCATENATE: 'CONCATENER', TEXTJOIN: 'JOINDRE.TEXTE', LEFT: 'GAUCHE', RIGHT: 'DROITE', MID: 'STXT', LEN: 'NBCAR', UPPER: 'MAJUSCULE',
  LOWER: 'MINUSCULE', PROPER: 'NOMPROPRE', TRIM: 'SUPPRESPACE', SUBSTITUTE: 'SUBSTITUE', REPLACE: 'REMPLACER', FIND: 'TROUVE', SEARCH: 'CHERCHE',
  TEXT: 'TEXTE', VALUE: 'CNUM', CHAR: 'CAR', FIXED: 'CTXT', CLEAN: 'EPURAGE', VLOOKUP: 'RECHERCHEV', HLOOKUP: 'RECHERCHEH', XLOOKUP: 'RECHERCHEX',
  LOOKUP: 'RECHERCHE', MATCH: 'EQUIV', CHOOSE: 'CHOISIR', ROW: 'LIGNE', COLUMN: 'COLONNE', ROWS: 'LIGNES', COLUMNS: 'COLONNES', OFFSET: 'DECALER',
  INDIRECT: 'INDIRECT', ADDRESS: 'ADRESSE', TRANSPOSE: 'TRANSPOSE', ISBLANK: 'ESTVIDE', ISNUMBER: 'ESTNUM', ISTEXT: 'ESTTEXTE', ISERROR: 'ESTERREUR',
  ISNA: 'ESTNA', ISERR: 'ESTERR', ISLOGICAL: 'ESTLOGIQUE', ISEVEN: 'EST.PAIR', ISODD: 'EST.IMPAIR', ISNONTEXT: 'ESTNONTEXTE', ISFORMULA: 'ESTFORMULE',
  PMT: 'VPM', FV: 'VC', PV: 'VA', NPER: 'NPM', RATE: 'TAUX', NPV: 'VAN', IPMT: 'INTPER', PPMT: 'PRINCPER', DATEDIF: 'DATEDIF', QUOTIENT: 'QUOTIENT',
  'PERCENTILE': 'CENTILE', 'QUARTILE': 'QUARTILE', COUNTUNIQUE: 'NB.UNIQUE', UNIQUE: 'UNIQUE', SORT: 'TRIER', SORTBY: 'TRIERPAR', FILTER: 'FILTRE', LET: 'LET', SEQUENCE: 'SEQUENCE',
  MAX: 'MAX', MIN: 'MIN', ABS: 'ABS', MOD: 'MOD', PI: 'PI', EXP: 'EXP', LN: 'LN', LOG: 'LOG', LOG10: 'LOG10', DATE: 'DATE', MINUTE: 'MINUTE',
  CONCAT: 'CONCAT', REPT: 'REPT', EXACT: 'EXACT', INDEX: 'INDEX', N: 'N', NA: 'NA', CODE: 'CODE', FACT: 'FACT', VAR: 'VAR', TYPE: 'TYPE',
};
const EN_OF_FR: Record<string, string> = Object.fromEntries(Object.entries(FR_NAMES).map(([en, fr]) => [fr, en]));
/** Nom anglais d'une fonction tapée en français ou en anglais. */
export const toEnName = (n: string) => { const u = n.toUpperCase().replace(/^_XLFN\./, ''); return u === 'TRI' ? 'SORT' : EN_OF_FR[u] ?? u; };
export const toFrName = (en: string) => FR_NAMES[en] ?? en;
/** Nom affiché d'une fonction, dans la langue de l'interface. */
export const localName = (en: string) => (lang === 'fr' ? toFrName(en) : en);
/** Séparateur des arguments. */
export const ARG_SEP = lang === 'fr' ? ';' : ',';

// ---------- Lecture ----------
interface Tok { t: 'num' | 'str' | 'err' | 'id' | 'op' | 'lp' | 'rp' | 'sep' | 'lb' | 'rb' | 'rowsep' | 'colon' | 'pct' | 'sheet'; v: string; n?: number }

export class FormulaError extends Error {}

function tokenize(src: string, loc: Locale): Tok[] {
  const toks: Tok[] = [];
  const sep = loc === 'fr' ? ';' : ',';
  const dec = loc === 'fr' ? ',' : '.';
  let i = 0;
  let inArr = 0;
  while (i < src.length) {
    const ch = src[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === '"') {
      let s = '';
      i++;
      while (i < src.length) {
        if (src[i] === '"') { if (src[i + 1] === '"') { s += '"'; i += 2; continue; } break; }
        s += src[i++];
      }
      if (src[i] !== '"') throw new FormulaError($L('Guillemet fermant manquant'));
      i++;
      toks.push({ t: 'str', v: s });
      continue;
    }
    if (ch === "'") {
      let s = '';
      i++;
      while (i < src.length) {
        if (src[i] === "'") { if (src[i + 1] === "'") { s += "'"; i += 2; continue; } break; }
        s += src[i++];
      }
      i++;
      if (src[i] !== '!') throw new FormulaError($L('Nom de feuille incorrect'));
      i++;
      toks.push({ t: 'sheet', v: s });
      continue;
    }
    if (ch === '#') {
      // « A1# » : toute la plage étalée par la formule de A1.
      const last = toks[toks.length - 1];
      if (last?.t === 'id' && CELL_RE.test(last.v) && !/\s/.test(src[i - 1])) { toks.push({ t: 'op', v: '#' }); i++; continue; }
      const all = { ...ERROR_FR, ...ERROR_EN };
      const hit = Object.keys(all).concat(Object.values(ERROR_FR)).sort((a, b) => b.length - a.length)
        .find((e) => src.substr(i, e.length).toUpperCase() === e.toUpperCase());
      if (!hit) throw new FormulaError($L('Erreur inconnue'));
      toks.push({ t: 'err', v: ERROR_EN[hit.toUpperCase()] ?? hit.toUpperCase() });
      i += hit.length;
      continue;
    }
    const numRe = loc === 'fr' ? /^(\d+(,\d*)?|,\d+)(e[+-]?\d+)?/i : /^(\d+(\.\d*)?|\.\d+)(e[+-]?\d+)?/i;
    const nm = numRe.exec(src.slice(i));
    // Un nombre suivi de lettres (ex. « 1A ») n'en est pas un ; « 1:3 » (lignes) reste un nombre suivi de « : ».
    if (nm && !/[A-Za-z_$]/.test(src[i + nm[0].length] ?? '')) {
      toks.push({ t: 'num', v: nm[0], n: Number(nm[0].replace(dec, '.')) });
      i += nm[0].length;
      continue;
    }
    const id = /^[A-Za-z_\\$\u00c0-\u017f][\w.$\u00c0-\u017f]*/.exec(src.slice(i));
    if (id) {
      // Nom de feuille sans apostrophes : « Feuil1!A1 ».
      if (src[i + id[0].length] === '!') { toks.push({ t: 'sheet', v: id[0] }); i += id[0].length + 1; continue; }
      toks.push({ t: 'id', v: id[0] });
      i += id[0].length;
      continue;
    }
    if (/^\d+[A-Za-z]/.test(src.slice(i))) {
      // Ligne entière avec feuille ou référence mal formée.
      const m = /^\d+/.exec(src.slice(i))!;
      toks.push({ t: 'num', v: m[0], n: +m[0] });
      i += m[0].length;
      continue;
    }
    const two = src.substr(i, 2);
    if (two === '<>' || two === '<=' || two === '>=') { toks.push({ t: 'op', v: two }); i += 2; continue; }
    if ('+-*/^&=<>'.includes(ch)) { toks.push({ t: 'op', v: ch }); i++; continue; }
    if (ch === '(') { toks.push({ t: 'lp', v: ch }); i++; continue; }
    if (ch === ')') { toks.push({ t: 'rp', v: ch }); i++; continue; }
    if (ch === '{') { inArr++; toks.push({ t: 'lb', v: ch }); i++; continue; }
    if (ch === '}') { inArr--; toks.push({ t: 'rb', v: ch }); i++; continue; }
    if (ch === ':') { toks.push({ t: 'colon', v: ch }); i++; continue; }
    if (ch === '%') { toks.push({ t: 'pct', v: ch }); i++; continue; }
    if (inArr && loc === 'fr' && ch === '.') { toks.push({ t: 'sep', v: ch }); i++; continue; }
    if (inArr && ch === ';' && loc === 'en') { toks.push({ t: 'rowsep', v: ch }); i++; continue; }
    if (ch === sep) { toks.push({ t: inArr && loc === 'fr' ? 'rowsep' : 'sep', v: ch }); i++; continue; }
    // Tolérance : virgule en anglais saisie par erreur dans une formule française, et inversement.
    if (loc === 'fr' && ch === ',' && !inArr) { toks.push({ t: 'sep', v: ch }); i++; continue; }
    if (loc === 'en' && ch === ';') { toks.push({ t: 'sep', v: ch }); i++; continue; }
    throw new FormulaError($L('Caractère inattendu : {0}', ch));
  }
  return toks;
}

const CELL_RE = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/;
const COL_RE = /^\$?([A-Za-z]{1,3})$/;

/** Lit une formule (sans le « = » initial). */
export function parse(src: string, loc: Locale = 'en'): Node {
  const toks = tokenize(src, loc);
  let p = 0;
  const peek = () => toks[p];
  const eat = (t: Tok['t'], v?: string) => {
    const tk = toks[p];
    if (!tk || tk.t !== t || (v !== undefined && tk.v !== v)) throw new FormulaError($L('Formule incomplète ou mal formée'));
    p++;
    return tk;
  };

  const COMPARE = ['=', '<>', '<', '>', '<=', '>='];
  function expr(): Node { return comparison(); }
  function comparison(): Node {
    let a = concat();
    while (peek()?.t === 'op' && COMPARE.includes(peek().v)) { const op = toks[p++].v; a = { k: 'bin', op, a, b: concat() }; }
    return a;
  }
  function concat(): Node {
    let a = additive();
    while (peek()?.t === 'op' && peek().v === '&') { p++; a = { k: 'bin', op: '&', a, b: additive() }; }
    return a;
  }
  function additive(): Node {
    let a = multiplicative();
    while (peek()?.t === 'op' && (peek().v === '+' || peek().v === '-')) { const op = toks[p++].v; a = { k: 'bin', op, a, b: multiplicative() }; }
    return a;
  }
  function multiplicative(): Node {
    let a = power();
    while (peek()?.t === 'op' && (peek().v === '*' || peek().v === '/')) { const op = toks[p++].v; a = { k: 'bin', op, a, b: power() }; }
    return a;
  }
  function power(): Node {
    let a = percent();
    while (peek()?.t === 'op' && peek().v === '^') { p++; a = { k: 'bin', op: '^', a, b: percent() }; }
    return a;
  }
  function percent(): Node {
    let a = unary();
    while (peek()?.t === 'pct') { p++; a = { k: 'pct', a }; }
    return a;
  }
  function unary(): Node {
    const t = peek();
    if (t?.t === 'op' && (t.v === '-' || t.v === '+')) { p++; return { k: 'un', op: t.v, a: unary() }; }
    return primary();
  }
  function primary(): Node {
    const t = peek();
    if (!t) throw new FormulaError($L('Formule incomplète'));
    if (t.t === 'num') {
      p++;
      // Lignes entières : « 1:3 ».
      if (peek()?.t === 'colon' && toks[p + 1]?.t === 'num' && Number.isInteger(t.n)) {
        p++;
        const b = toks[p++];
        return wholeRows(undefined, t.v, b.v);
      }
      return { k: 'num', v: t.n! };
    }
    if (t.t === 'str') { p++; return { k: 'str', v: t.v }; }
    if (t.t === 'err') { p++; return { k: 'err', v: t.v }; }
    if (t.t === 'lp') { p++; const a = expr(); eat('rp'); return { k: 'paren', a }; }
    if (t.t === 'lb') {
      p++;
      const rows: Node[][] = [[]];
      for (;;) {
        rows[rows.length - 1].push(unary());
        const n = peek();
        if (n?.t === 'sep') { p++; continue; }
        if (n?.t === 'rowsep') { p++; rows.push([]); continue; }
        eat('rb');
        break;
      }
      return { k: 'arr', rows };
    }
    if (t.t === 'sheet') {
      p++;
      const a = toks[p++];
      if (!a) throw new FormulaError($L('Référence incomplète'));
      return refOrRange(t.v, a);
    }
    if (t.t === 'id') {
      p++;
      if (peek()?.t === 'lp') {
        p++;
        const args: Node[] = [];
        if (peek()?.t !== 'rp') {
          for (;;) {
            if (peek()?.t === 'sep' || peek()?.t === 'rp') args.push({ k: 'missing' });
            else args.push(expr());
            if (peek()?.t === 'sep') { p++; if (peek()?.t === 'rp') args.push({ k: 'missing' }); continue; }
            break;
          }
        }
        eat('rp');
        return { k: 'fn', name: toEnName(t.v), args };
      }
      const up = t.v.toUpperCase();
      if (up === 'VRAI' || up === 'TRUE') return { k: 'bool', v: true };
      if (up === 'FAUX' || up === 'FALSE') return { k: 'bool', v: false };
      return refOrRange(undefined, t);
    }
    throw new FormulaError($L('Formule mal formée'));
  }
  function refOrRange(sheet: string | undefined, a: Tok): Node {
    if (a.t === 'num' && peek()?.t === 'colon') { p++; const b = toks[p++]; return wholeRows(sheet, a.v, b?.v ?? ''); }
    const m = CELL_RE.exec(a.v);
    if (m) {
      const r1 = ref(a.v);
      if (peek()?.t === 'colon') {
        p++;
        let b = toks[p++];
        if (b?.t === 'sheet') b = toks[p++];
        if (!b || !CELL_RE.test(b.v)) throw new FormulaError($L('Plage incorrecte'));
        const r2 = ref(b.v);
        return { k: 'range', sheet, r1: r1.r, c1: r1.c, r2: r2.r, c2: r2.c, ar1: r1.ar, ac1: r1.ac, ar2: r2.ar, ac2: r2.ac };
      }
      if (peek()?.t === 'op' && peek().v === '#') { p++; return { k: 'fn', name: 'ANCHORARRAY', args: [{ k: 'ref', sheet, ...r1 }] }; }
      return { k: 'ref', sheet, ...r1 };
    }
    if (COL_RE.test(a.v) && peek()?.t === 'colon' && COL_RE.test(toks[p + 1]?.v ?? '')) {
      p++;
      const b = toks[p++];
      return { k: 'range', sheet, r1: 0, r2: MAX_ROW, c1: colIndex(a.v.replace('$', '')), c2: colIndex(b.v.replace('$', '')),
        ar1: true, ar2: true, ac1: a.v.startsWith('$'), ac2: b.v.startsWith('$'), whole: 'col' };
    }
    if (sheet !== undefined) throw new FormulaError($L('Référence incorrecte'));
    return { k: 'name', v: a.v };
  }
  function wholeRows(sheet: string | undefined, a: string, b: string): Node {
    const ra = parseInt(a.replace('$', ''), 10) - 1, rb = parseInt(b.replace('$', ''), 10) - 1;
    if (!(ra >= 0) || !(rb >= 0)) throw new FormulaError($L('Plage incorrecte'));
    return { k: 'range', sheet, r1: ra, r2: rb, c1: 0, c2: MAX_COL, ar1: a.startsWith('$'), ar2: b.startsWith('$'), ac1: true, ac2: true, whole: 'row' };
  }
  function ref(s: string): { r: number; c: number; ar: boolean; ac: boolean } {
    const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(s)!;
    const c = colIndex(m[2]), r = parseInt(m[4], 10) - 1;
    if (c > MAX_COL || r > MAX_ROW || r < 0) throw new FormulaError($L('Référence hors de la feuille'));
    return { r, c, ac: !!m[1], ar: !!m[3] };
  }

  const node = expr();
  if (p < toks.length) throw new FormulaError($L('Formule mal formée'));
  return node;
}

// ---------- Écriture ----------
export function quoteSheet(name: string): string {
  return /^[A-Za-z_\u00c0-\u017f][\w.\u00c0-\u017f]*$/.test(name) && !CELL_RE.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}
const cellText = (r: number, c: number, ar: boolean, ac: boolean) => `${ac ? '$' : ''}${colName(c)}${ar ? '$' : ''}${r + 1}`;

export function print(n: Node, loc: Locale = 'en'): string {
  const sep = loc === 'fr' ? ';' : ',';
  const num = (v: number) => {
    let s = Number.isInteger(v) || Math.abs(v) >= 1e-6 ? String(parseFloat(v.toPrecision(15))) : String(v);
    if (s.includes('e')) s = s.toUpperCase();
    return loc === 'fr' ? s.replace('.', ',') : s;
  };
  const sh = (s?: string) => (s === undefined ? '' : quoteSheet(s) + '!');
  const go = (n: Node): string => {
    switch (n.k) {
      case 'num': return num(n.v);
      case 'str': return `"${n.v.replace(/"/g, '""')}"`;
      case 'bool': return loc === 'fr' ? (n.v ? 'VRAI' : 'FAUX') : (n.v ? 'TRUE' : 'FALSE');
      case 'err': return loc === 'fr' ? ERROR_FR[n.v] ?? n.v : n.v;
      case 'ref': return sh(n.sheet) + cellText(n.r, n.c, n.ar, n.ac);
      case 'range':
        if (n.whole === 'col') return `${sh(n.sheet)}${n.ac1 ? '$' : ''}${colName(n.c1)}:${n.ac2 ? '$' : ''}${colName(n.c2)}`;
        if (n.whole === 'row') return `${sh(n.sheet)}${n.ar1 ? '$' : ''}${n.r1 + 1}:${n.ar2 ? '$' : ''}${n.r2 + 1}`;
        return `${sh(n.sheet)}${cellText(n.r1, n.c1, n.ar1, n.ac1)}:${cellText(n.r2, n.c2, n.ar2, n.ac2)}`;
      case 'fn':
        if (n.name === 'ANCHORARRAY' && n.args[0]?.k === 'ref') return go(n.args[0]) + '#';
        return `${loc === 'fr' ? toFrName(n.name) : n.name}(${n.args.map(go).join(sep)})`;
      case 'un': return n.op + go(n.a);
      case 'pct': return go(n.a) + '%';
      case 'bin': return go(n.a) + n.op + go(n.b);
      case 'paren': return `(${go(n.a)})`;
      case 'arr': return `{${n.rows.map((r) => r.map(go).join(loc === 'fr' ? '.' : ',')).join(';')}}`;
      case 'name': return n.v;
      case 'missing': return '';
    }
  };
  return go(n);
}

/** Traduit une formule stockée (anglais) pour l'affichage ; laisse le texte tel quel s'il est illisible. */
export function toLocal(f: string, loc: Locale = lang): string {
  try { return print(parse(f, 'en'), loc); } catch { return f; }
}
/** Traduit une formule saisie (français) en anglais pour le stockage. Lève FormulaError si elle est mal formée. */
export function fromLocal(f: string, loc: Locale = lang): string {
  return print(parse(f, loc), 'en');
}

// ---------- Décalage des références ----------
/** Recopie d'une formule de (dr, dc) cellules : les références relatives suivent. */
export function shiftFormula(f: string, dr: number, dc: number): string {
  let node: Node;
  try { node = parse(f, 'en'); } catch { return f; }
  return print(mapRefs(node, (n) => {
    if (n.k === 'ref') {
      const r = n.ar ? n.r : n.r + dr, c = n.ac ? n.c : n.c + dc;
      return r < 0 || c < 0 || r > MAX_ROW || c > MAX_COL ? { k: 'err', v: '#REF!' } : { ...n, r, c };
    }
    if (n.k === 'range') {
      const m = { ...n };
      if (n.whole !== 'col') { if (!n.ar1) m.r1 += dr; if (!n.ar2) m.r2 += dr; }
      if (n.whole !== 'row') { if (!n.ac1) m.c1 += dc; if (!n.ac2) m.c2 += dc; }
      return m.r1 < 0 || m.c1 < 0 || m.r2 < 0 || m.c2 < 0 || m.r1 > MAX_ROW || m.r2 > MAX_ROW || m.c1 > MAX_COL || m.c2 > MAX_COL ? { k: 'err', v: '#REF!' } : m;
    }
    return n;
  }), 'en');
}

/**
 * Insertion (count > 0) ou suppression (count < 0) de lignes ou de colonnes dans la feuille `target`, à partir de `at`.
 * `here` est la feuille de la formule (pour les références sans nom de feuille).
 */
export function adjustFormula(f: string, here: string, target: string, axis: 'row' | 'col', at: number, count: number): string {
  let node: Node;
  try { node = parse(f, 'en'); } catch { return f; }
  const tl = target.toLowerCase();
  let changed = false;
  const res = mapRefs(node, (n) => {
    if (n.k !== 'ref' && n.k !== 'range') return n;
    if ((n.sheet ?? here).toLowerCase() !== tl) return n;
    const move = (x: number): number | null => {
      if (x < at) return x;
      if (count > 0) return x + count;
      return x < at - count ? null : x + count;
    };
    if (n.k === 'ref') {
      const x = axis === 'row' ? n.r : n.c;
      const y = move(x);
      if (y === x) return n;
      changed = true;
      if (y === null) return { k: 'err', v: '#REF!' };
      return axis === 'row' ? { ...n, r: y } : { ...n, c: y };
    }
    if ((axis === 'row' && n.whole === 'col') || (axis === 'col' && n.whole === 'row')) return n;
    let a = axis === 'row' ? n.r1 : n.c1, b = axis === 'row' ? n.r2 : n.c2;
    const a0 = a, b0 = b;
    if (count > 0) { if (a >= at) a += count; if (b >= at) b += count; }
    else {
      const end = at - count; // première ligne gardée après la suppression
      if (a >= at && b < end) { changed = true; return { k: 'err', v: '#REF!' }; }
      a = a < at ? a : a < end ? at : a + count;
      b = b < at ? b : b < end ? at - 1 : b + count;
    }
    if (a === a0 && b === b0) return n;
    changed = true;
    return axis === 'row' ? { ...n, r1: a, r2: b } : { ...n, c1: a, c2: b };
  });
  return changed ? print(res, 'en') : f;
}

/** Renomme une feuille dans les références. */
export function renameSheetInFormula(f: string, from: string, to: string): string {
  let node: Node;
  try { node = parse(f, 'en'); } catch { return f; }
  let changed = false;
  const res = mapRefs(node, (n) => {
    if ((n.k === 'ref' || n.k === 'range') && n.sheet?.toLowerCase() === from.toLowerCase()) { changed = true; return { ...n, sheet: to }; }
    return n;
  });
  return changed ? print(res, 'en') : f;
}

/** La formule peut-elle étaler son résultat (FILTRE, UNIQUE, TRIER…) ? */
const SPILLING = new Set(['FILTER', 'UNIQUE', 'SORT', 'SORTBY', 'SEQUENCE', 'TRANSPOSE', 'ANCHORARRAY']);
export function canSpill(n: Node): boolean {
  switch (n.k) {
    case 'fn': return SPILLING.has(n.name) || n.args.some(canSpill);
    case 'un': case 'pct': case 'paren': return canSpill(n.a);
    case 'bin': return canSpill(n.a) || canSpill(n.b);
    default: return false;
  }
}
/** Noms employés dans une formule (hors variables de LET). */
export function namesIn(n: Node, out = new Set<string>(), local: string[] = []): Set<string> {
  switch (n.k) {
    case 'name': if (!local.includes(n.v.toLowerCase())) out.add(n.v); break;
    case 'fn': {
      const own = n.name === 'LET' ? [...local, ...n.args.filter((a, i) => i % 2 === 0 && i < n.args.length - 1 && a.k === 'name').map((a) => (a as { v: string }).v.toLowerCase())] : local;
      for (const a of n.args) namesIn(a, out, own);
      break;
    }
    case 'un': case 'pct': case 'paren': namesIn(n.a, out, local); break;
    case 'bin': namesIn(n.a, out, local); namesIn(n.b, out, local); break;
    case 'arr': for (const r of n.rows) for (const x of r) namesIn(x, out, local); break;
  }
  return out;
}
/** Remplace un nom par un autre dans une formule. */
export function renameName(f: string, from: string, to: string): string {
  let node: Node;
  try { node = parse(f, 'en'); } catch { return f; }
  let hit = false;
  const res = mapNodes(node, (n) => { if (n.k === 'name' && n.v.toLowerCase() === from.toLowerCase()) { hit = true; return { ...n, v: to }; } return n; });
  return hit ? print(res, 'en') : f;
}
/** Transforme chaque élément de la formule (des feuilles vers la racine). */
export function mapNodes(n: Node, fn: (n: Node) => Node): Node {
  switch (n.k) {
    case 'fn': return fn({ ...n, args: n.args.map((a) => mapNodes(a, fn)) });
    case 'un': case 'pct': case 'paren': return fn({ ...n, a: mapNodes(n.a, fn) });
    case 'bin': return fn({ ...n, a: mapNodes(n.a, fn), b: mapNodes(n.b, fn) });
    case 'arr': return fn({ ...n, rows: n.rows.map((r) => r.map((x) => mapNodes(x, fn))) });
    default: return fn(n);
  }
}

function mapRefs(n: Node, fn: (n: Node) => Node): Node {
  switch (n.k) {
    case 'ref': case 'range': return fn(n);
    case 'fn': return { ...n, args: n.args.map((a) => mapRefs(a, fn)) };
    case 'un': case 'pct': case 'paren': return { ...n, a: mapRefs(n.a, fn) };
    case 'bin': return { ...n, a: mapRefs(n.a, fn), b: mapRefs(n.b, fn) };
    case 'arr': return { ...n, rows: n.rows.map((r) => r.map((x) => mapRefs(x, fn))) };
    default: return n;
  }
}

/** Références d'une formule (pour les colorier pendant la saisie). */
export function refsOf(src: string, loc: Locale = lang): { sheet?: string; r1: number; c1: number; r2: number; c2: number }[] {
  let node: Node;
  // Formule en cours de saisie : on ferme les parenthèses et guillemets laissés ouverts.
  const quotes = (src.match(/"/g) ?? []).length % 2 ? '"' : '';
  const open = (src.match(/\(/g) ?? []).length - (src.match(/\)/g) ?? []).length;
  const closed = src.replace(/[;,+\-*/^&<>=(:]\s*$/, '') + quotes + ')'.repeat(Math.max(0, open));
  try { node = parse(src, loc); } catch { try { node = parse(closed, loc); } catch { return []; } }
  const out: { sheet?: string; r1: number; c1: number; r2: number; c2: number }[] = [];
  mapRefs(node, (n) => {
    if (n.k === 'ref') out.push({ sheet: n.sheet, r1: n.r, c1: n.c, r2: n.r, c2: n.c });
    else if (n.k === 'range' && !n.whole) out.push({ sheet: n.sheet, r1: n.r1, c1: n.c1, r2: n.r2, c2: n.c2 });
    return n;
  });
  return out;
}
