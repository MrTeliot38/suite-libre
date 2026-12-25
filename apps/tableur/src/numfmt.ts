// Formats de nombres : lecture de la saisie et affichage selon les codes de format d'Excel.
// Les codes sont stockés comme dans les fichiers (point décimal, virgule des milliers) et affichés selon la langue.
// SPDX-License-Identifier: MPL-2.0
import { currency, decimalMark, lang, monthFirst, type UiLang } from '@suite/ui/i18n';
import { CellError, type Scalar } from './model';

export const DEC = decimalMark;
/** Séparateur des milliers : espace insécable en français, virgule en anglais. */
export const THOUSANDS = lang === 'fr' ? '\u00a0' : ',';

/** Codes de format qui dépendent du pays : date courte, date et heure, montants. */
export const DATE_CODE = monthFirst ? 'mm/dd/yyyy' : 'dd/mm/yyyy';
export const DATE_TIME_CODE = DATE_CODE + ' hh:mm';
export const LONG_DATE_CODE = monthFirst ? 'dddd, mmmm d, yyyy' : 'dddd d mmmm yyyy';
export const moneyCode = (decimals = 2, symbol = currency): string => {
  const n = '#,##0' + (decimals ? '.' + '0'.repeat(decimals) : '');
  return lang === 'fr' ? `${n} "${symbol}"` : `"${symbol}"${n}`;
};
export const MONEY = moneyCode();
export const ACCOUNTING = lang === 'fr' ? `${MONEY};-${MONEY};"- ${currency}"` : `${MONEY};-${MONEY};"${currency}"\\ "-"`;

export const ERROR_FR: Record<string, string> = {
  '#DIV/0!': '#DIV/0!', '#VALUE!': '#VALEUR!', '#REF!': '#REF!', '#NAME?': '#NOM?', '#N/A': '#N/A', '#NUM!': '#NOMBRE!', '#NULL!': '#NUL!', '#CIRC!': '#CIRC!',
  '#SPILL!': '#PROPAGATION!', '#CALC!': '#CALCUL!',
};
/** Texte d'une erreur, dans la langue de l'interface. */
export const errorText = (code: string): string => (lang === 'fr' ? ERROR_FR[code] ?? code : code);
export const boolText = (v: boolean): string => (lang === 'fr' ? (v ? 'VRAI' : 'FAUX') : v ? 'TRUE' : 'FALSE');
export const ERROR_EN: Record<string, string> = Object.fromEntries(Object.entries(ERROR_FR).map(([en, fr]) => [fr, en]));

// ---------- Dates (système 1900 d'Excel) ----------
const EPOCH = Date.UTC(1899, 11, 30);
const DAY = 86_400_000;
export const dateToSerial = (y: number, m: number, d: number) => (Date.UTC(y, m - 1, d) - EPOCH) / DAY;
export function serialToParts(serial: number): { y: number; m: number; d: number; wd: number; H: number; M: number; S: number } {
  const days = Math.floor(serial);
  let secs = Math.round((serial - days) * 86400);
  const dt = new Date(EPOCH + days * DAY);
  const H = Math.floor(secs / 3600); secs -= H * 3600;
  const M = Math.floor(secs / 60);
  return { y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate(), wd: dt.getUTCDay(), H, M, S: secs - M * 60 };
}
export const todaySerial = () => { const n = new Date(); return dateToSerial(n.getFullYear(), n.getMonth() + 1, n.getDate()); };
export const nowSerial = () => { const n = new Date(); return todaySerial() + (n.getHours() * 3600 + n.getMinutes() * 60 + n.getSeconds()) / 86400; };

const FR = lang === 'fr';
export const MONTHS = FR ? ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre']
  : ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const MONTHS_S = !FR ? MONTHS.map((m) => m.slice(0, 3)) : ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.'];
const DAYS = FR ? ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'] : ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const DAYS_S = !FR ? DAYS.map((d) => d.slice(0, 3)) : ['dim.', 'lun.', 'mar.', 'mer.', 'jeu.', 'ven.', 'sam.'];

// ---------- Nombres « généraux » ----------
export function generalNumber(n: number): string {
  if (!isFinite(n)) return errorText('#NUM!');
  if (n === 0) return '0';
  const a = Math.abs(n);
  let s: string;
  if (a >= 1e11 || a < 1e-9) s = n.toExponential(5).replace(/\.?0+e/, 'e').replace('e', 'E').replace(/E\+?(-?)(\d)$/, 'E+$10$2').replace('E+-', 'E-');
  else if (Number.isInteger(n)) s = String(n);
  else s = String(parseFloat(n.toPrecision(10)));
  return s.replace('.', DEC);
}

// ---------- Codes de format ----------
interface Section { tokens: Tok[]; color?: string; cond?: { op: string; v: number }; date: boolean; percent: boolean; text: boolean; scale: number }
type Tok = { t: 'lit'; s: string } | { t: 'digit'; ch: '0' | '#' | '?' } | { t: 'dot' } | { t: 'comma' } | { t: 'pct' }
  | { t: 'exp'; sign: string } | { t: 'date'; s: string } | { t: 'ampm'; s: string } | { t: 'text' } | { t: 'elapsed'; s: string };

const COLORS: Record<string, string> = {
  red: '#d00000', rouge: '#d00000', blue: '#0050d0', bleu: '#0050d0', green: '#008000', vert: '#008000', black: '#000000', noir: '#000000',
  white: '#ffffff', blanc: '#ffffff', yellow: '#c0a000', jaune: '#c0a000', magenta: '#c000c0', cyan: '#0090a0',
};

const cache = new Map<string, Section[]>();
function parseFormat(code: string): Section[] {
  let hit = cache.get(code);
  if (hit) return hit;
  const sections: string[] = [];
  let cur = '', q = false, br = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '"' && !br) q = !q;
    else if (ch === '[' && !q) br = true;
    else if (ch === ']' && !q) br = false;
    if (ch === '\\' && !q) { cur += ch + (code[++i] ?? ''); continue; }
    if (ch === ';' && !q && !br) { sections.push(cur); cur = ''; continue; }
    cur += ch;
  }
  sections.push(cur);
  hit = sections.map(parseSection);
  cache.set(code, hit);
  return hit;
}

function parseSection(src: string): Section {
  const sec: Section = { tokens: [], date: false, percent: false, text: false, scale: 1 };
  const toks = sec.tokens;
  const lit = (s: string) => { const last = toks[toks.length - 1]; if (last?.t === 'lit') last.s += s; else toks.push({ t: 'lit', s }); };
  let i = 0;
  const low = src.toLowerCase();
  while (i < src.length) {
    const ch = src[i];
    if (ch === '"') { const j = src.indexOf('"', i + 1); lit(src.slice(i + 1, j < 0 ? undefined : j)); i = j < 0 ? src.length : j + 1; continue; }
    if (ch === '\\') { lit(src[i + 1] ?? ''); i += 2; continue; }
    if (ch === '_') { lit(' '); i += 2; continue; }
    if (ch === '*') { i += 2; continue; }
    if (ch === '[') {
      const j = src.indexOf(']', i);
      const inner = src.slice(i + 1, j < 0 ? undefined : j);
      i = j < 0 ? src.length : j + 1;
      const il = inner.toLowerCase();
      if (COLORS[il]) sec.color = COLORS[il];
      else if (/^color\d+$/i.test(inner)) sec.color = undefined;
      else if (inner.startsWith('$')) lit(inner.slice(1).split('-')[0]);
      else if (/^[<>=]/.test(inner)) { const m = /^([<>=]+)(-?[\d.]+)$/.exec(inner); if (m) sec.cond = { op: m[1], v: parseFloat(m[2]) }; }
      else if (/^(h+|m+|s+)$/i.test(inner)) { toks.push({ t: 'elapsed', s: il }); sec.date = true; }
      continue;
    }
    if (low.startsWith('am/pm', i)) { toks.push({ t: 'ampm', s: 'AM/PM' }); sec.date = true; i += 5; continue; }
    if (low.startsWith('a/p', i)) { toks.push({ t: 'ampm', s: 'A/P' }); sec.date = true; i += 3; continue; }
    const lc = low[i];
    if ('ymdhs'.includes(lc) || (lc === 'e' && /^e+$/.test(low.slice(i).match(/^e+/)?.[0] ?? '') && !/[0#?]/.test(src.slice(0, i)))) {
      let j = i;
      while (j < src.length && low[j] === lc) j++;
      // « E+ » après des chiffres : notation scientifique.
      if (lc === 'e' && (src[j] === '+' || src[j] === '-')) { toks.push({ t: 'exp', sign: src[j] }); i = j + 1; continue; }
      toks.push({ t: 'date', s: low.slice(i, j) });
      sec.date = true;
      i = j;
      continue;
    }
    if ((ch === 'E' || ch === 'e') && (src[i + 1] === '+' || src[i + 1] === '-')) { toks.push({ t: 'exp', sign: src[i + 1] }); i += 2; continue; }
    if (ch === '0' || ch === '#' || ch === '?') { toks.push({ t: 'digit', ch }); i++; continue; }
    if (ch === '.') { toks.push({ t: 'dot' }); i++; continue; }
    if (ch === ',') { toks.push({ t: 'comma' }); i++; continue; }
    if (ch === '%') { toks.push({ t: 'pct' }); sec.percent = true; i++; continue; }
    if (ch === '@') { toks.push({ t: 'text' }); sec.text = true; i++; continue; }
    lit(ch);
    i++;
  }
  // Minutes : « m » juste après des heures ou juste avant des secondes.
  for (let k = 0; k < toks.length; k++) {
    const t = toks[k];
    if (t.t !== 'date' || t.s[0] !== 'm' || t.s.length > 2) continue;
    const prev = toks.slice(0, k).reverse().find((x) => x.t === 'date' || x.t === 'elapsed') as { s: string } | undefined;
    const next = toks.slice(k + 1).find((x) => x.t === 'date' || x.t === 'elapsed') as { s: string } | undefined;
    if (prev?.s[0] === 'h' || next?.s[0] === 's') t.s = t.s === 'm' ? 'n' : 'nn';
  }
  // Virgules finales (après le dernier chiffre) : division par 1000.
  const lastDigit = toks.map((t) => t.t).lastIndexOf('digit');
  for (let k = lastDigit + 1; k < toks.length && toks[k].t === 'comma'; k++) { sec.scale *= 1000; toks.splice(k--, 1); }
  return sec;
}

export interface Formatted { text: string; color?: string; /** Le texte est aligné à droite par défaut (nombre). */ numeric: boolean }

export function formatValue(v: Scalar, code?: string): Formatted {
  if (v === null || v === undefined) return { text: '', numeric: false };
  if (v instanceof CellError) return { text: errorText(v.code), numeric: false };
  if (typeof v === 'boolean') return { text: boolText(v), numeric: false };
  if (typeof v === 'string') {
    if (code && code.includes('@')) {
      const secs = parseFormat(code);
      const sec = secs.find((s) => s.text) ?? (secs.length >= 4 ? secs[3] : undefined);
      if (sec) return { text: sec.tokens.map((t) => (t.t === 'text' ? v : t.t === 'lit' ? t.s : '')).join(''), color: sec.color, numeric: false };
    }
    return { text: v, numeric: false };
  }
  if (!code || /^general$/i.test(code) || code === 'Standard') return { text: generalNumber(v), numeric: true };
  if (code === '@') return { text: generalNumber(v), numeric: false };
  const secs = parseFormat(code);
  let sec = secs[0];
  let n = v;
  if (secs.some((s) => s.cond)) {
    sec = secs.find((s) => s.cond && test(n, s.cond)) ?? secs.find((s) => !s.cond && !s.text) ?? secs[0];
    if (sec.cond && n < 0 && sec.cond.op.includes('<')) n = Math.abs(n);
  } else if (secs.length >= 2 && !secs[1].text) {
    if (n < 0) { sec = secs[1]; n = -n; } else if (n === 0 && secs.length >= 3 && !secs[2].text) sec = secs[2];
  }
  return { text: sec.date ? formatDate(n, sec) : formatNumber(n, sec), color: sec.color, numeric: true };
}

function test(n: number, c: { op: string; v: number }): boolean {
  switch (c.op) {
    case '<': return n < c.v; case '<=': return n <= c.v; case '>': return n > c.v; case '>=': return n >= c.v;
    case '=': return n === c.v; case '<>': return n !== c.v; default: return false;
  }
}

function formatNumber(n: number, sec: Section): string {
  const toks = sec.tokens;
  if (sec.percent) n *= 100;
  n /= sec.scale;
  const firstD = toks.findIndex((t) => t.t === 'digit');
  if (firstD < 0) return toks.map((t) => (t.t === 'lit' ? t.s : t.t === 'pct' ? '%' : '')).join('') || generalNumber(n);
  let lastD = toks.length - 1;
  while (toks[lastD].t !== 'digit') lastD--;
  const body = toks.slice(firstD, lastD + 1);
  const pre = toks.slice(0, firstD), post = toks.slice(lastD + 1);
  const expAt = body.findIndex((t) => t.t === 'exp');
  const dotAt = body.findIndex((t) => t.t === 'dot');
  const intEnd = [dotAt, expAt].filter((x) => x >= 0).reduce((a, b) => Math.min(a, b), body.length);
  const intToks = body.slice(0, intEnd);
  const fracToks = dotAt >= 0 ? body.slice(dotAt + 1, expAt >= 0 ? expAt : body.length).filter((t) => t.t === 'digit' || t.t === 'lit') : [];
  const decimals = fracToks.filter((t) => t.t === 'digit').length;
  const grouping = intToks.some((t) => t.t === 'comma');
  let neg = n < 0;
  let a = Math.abs(n);
  let expStr = '';
  if (expAt >= 0) {
    const intDigits = Math.max(1, intToks.filter((t) => t.t === 'digit').length);
    let e = a === 0 ? 0 : Math.floor(Math.log10(a)) - (intDigits - 1);
    let m = a / 10 ** e;
    if (Number(m.toFixed(decimals)) >= 10 ** intDigits) { e++; m /= 10; }
    a = m;
    const expDigits = body.slice(expAt + 1).filter((t) => t.t === 'digit').length || 1;
    expStr = `E${e < 0 ? '-' : body[expAt].t === 'exp' && (body[expAt] as { sign: string }).sign === '+' ? '+' : ''}${String(Math.abs(e)).padStart(expDigits, '0')}`;
  }
  let fixed = a.toFixed(decimals);
  if (Number(fixed) === 0) neg = false;
  let [ip, fp = ''] = fixed.split('.');
  // Partie décimale : les « # » finaux disparaissent s'ils valent zéro.
  let fracOut = '';
  if (decimals) {
    const digits = fracToks.filter((t) => t.t === 'digit') as { ch: string }[];
    let keep = digits.length;
    while (keep > 0 && digits[keep - 1].ch !== '0' && fp[keep - 1] === '0') keep--;
    let di = 0;
    for (const t of fracToks) {
      if (t.t === 'digit') { if (di < keep) fracOut += fp[di]; else if (t.ch === '?') fracOut += ' '; di++; }
      else if (t.t === 'lit' && di < keep) fracOut += t.s;
    }
  }
  // Partie entière : chiffres placés de droite à gauche dans les emplacements, avec le texte intercalé.
  const intDigitToks = intToks.filter((t) => t.t === 'digit') as { ch: string }[];
  const minDigits = intDigitToks.length - intDigitToks.findIndex((t) => t.ch === '0');
  if (ip === '0' && !intDigitToks.some((t) => t.ch === '0')) ip = '';
  if (ip.length < minDigits && intDigitToks.some((t) => t.ch === '0')) ip = ip.padStart(minDigits, '0');
  let intOut: string;
  if (grouping) intOut = ip.replace(/\B(?=(\d{3})+(?!\d))/g, THOUSANDS);
  else {
    const slots = intToks.filter((t) => t.t === 'digit' || t.t === 'lit');
    let di = ip.length - 1;
    const out: string[] = [];
    for (let k = slots.length - 1; k >= 0; k--) {
      const t = slots[k];
      if (t.t === 'digit') { out.unshift(di >= 0 ? ip[di--] : t.ch === '?' ? ' ' : ''); }
      else if (t.t === 'lit') { if (di >= 0 || slots.slice(0, k).every((x) => x.t !== 'digit' || false)) out.unshift(t.s); }
    }
    intOut = (di >= 0 ? ip.slice(0, di + 1) : '') + out.join('');
  }
  const num = intOut + (fracOut || dotAt >= 0 && decimals && fracOut !== '' ? DEC + fracOut : '') + expStr;
  const outer = (ts: Tok[]) => ts.map((t) => (t.t === 'lit' ? t.s : t.t === 'pct' ? '%' : '')).join('');
  return (neg ? '-' : '') + outer(pre) + num + outer(post);
}

function formatDate(n: number, sec: Section): string {
  if (n < 0) return '#'.repeat(8);
  const p = serialToParts(n);
  const ampm = sec.tokens.some((t) => t.t === 'ampm');
  let out = '';
  for (const t of sec.tokens) {
    if (t.t === 'lit') out += t.s;
    else if (t.t === 'ampm') out += p.H < 12 ? (t.s === 'A/P' ? 'A' : 'AM') : (t.s === 'A/P' ? 'P' : 'PM');
    else if (t.t === 'elapsed') {
      const total = n * 24;
      if (t.s[0] === 'h') out += String(Math.floor(total)).padStart(t.s.length, '0');
      else if (t.s[0] === 'm') out += String(Math.floor(total * 60)).padStart(t.s.length, '0');
      else out += String(Math.round(total * 3600)).padStart(t.s.length, '0');
    } else if (t.t === 'date') {
      const s = t.s;
      const two = (x: number) => String(x).padStart(2, '0');
      switch (s[0]) {
        case 'y': out += s.length <= 2 ? two(p.y % 100) : String(p.y); break;
        case 'm': out += s.length === 1 ? p.m : s.length === 2 ? two(p.m) : s.length === 3 ? MONTHS_S[p.m - 1] : s.length === 5 ? MONTHS[p.m - 1][0] : MONTHS[p.m - 1]; break;
        case 'd': out += s.length === 1 ? p.d : s.length === 2 ? two(p.d) : s.length === 3 ? DAYS_S[p.wd] : DAYS[p.wd]; break;
        case 'h': { const H = ampm ? (p.H % 12 || 12) : p.H; out += s.length === 1 ? H : two(H); break; }
        case 'n': out += s.length === 1 ? p.M : two(p.M); break;
        case 's': out += s.length === 1 ? p.S : two(p.S); break;
        case 'e': out += String(p.y); break;
        default: out += s;
      }
    } else if (t.t === 'digit') out += t.ch === '0' ? '0' : '';
    else if (t.t === 'dot') out += DEC;
  }
  return out;
}

export const isDateFormat = (code?: string) => !!code && parseFormat(code).some((s) => s.date);
export const isPercentFormat = (code?: string) => !!code && parseFormat(code)[0].percent;

// ---------- Saisie ----------
/** Nombre écrit selon la langue (« 1 234,5 » ou « 1,234.5 », « -3,2E4 »). Renvoie null si ce n'est pas un nombre. */
export function parseNumber(s: string, l: UiLang = lang): number | null {
  let t = s.replace(/[\s\u00a0\u202f]/g, '');
  if (l === 'en' && /^[+-]?\d{1,3}(,\d{3})+(\.\d*)?(e[+-]?\d+)?$/i.test(t)) t = t.replace(/,/g, '');
  if (!/^[+-]?(\d+([.,]\d*)?|[.,]\d+)(e[+-]?\d+)?$/i.test(t)) return null;
  // Un seul séparateur : virgule ou point décimal.
  if ((t.match(/[.,]/g) ?? []).length > 1) return null;
  const n = Number(t.replace(',', '.'));
  return Number.isFinite(n) ? n : null;
}

export interface Parsed { v: Scalar; fmt?: string }

/** Interprète le texte saisi dans une cellule (hors formules). */
export function parseInput(raw: string, l: UiLang = lang): Parsed {
  const s = raw.trim();
  if (s === '') return { v: null };
  if (raw.startsWith("'")) return { v: raw.slice(1) };
  const up = s.toUpperCase();
  if (up === 'VRAI' || up === 'TRUE') return { v: true };
  if (up === 'FAUX' || up === 'FALSE') return { v: false };
  const n = parseNumber(s, l);
  if (n !== null) return { v: n, fmt: (l === 'en' ? /\d[,\s\u00a0\u202f]\d{3}/ : /\d[\s\u00a0\u202f]\d{3}/).test(s) ? '#,##0' + decimalsOf(s, l) : undefined };
  // Pourcentage : « 15 % », « 12,5% ».
  let m = /^([+-]?[\d\s\u00a0\u202f.,]+)\s*%$/.exec(s);
  if (m) { const x = parseNumber(m[1], l); if (x !== null) return { v: x / 100, fmt: '0' + decimalsOf(m[1], l) + '%' }; }
  // Montant : « 12,50 € », « €12 », « 12 EUR », « $12.50 », « £8 ».
  m = /^(-?)\s*([€$£])?\s*([\d\s\u00a0\u202f.,]+)\s*([€$£]|eur)?$/i.exec(s);
  if (m && (m[2] || m[4])) {
    const x = parseNumber(m[3], l), sym = m[2] ?? m[4];
    if (x !== null) return { v: m[1] ? -x : x, fmt: moneyCode(2, /eur/i.test(sym) ? '€' : sym) };
  }
  // Date (mois d'abord aux États-Unis) : jj/mm/aaaa, jj/mm/aa, jj/mm, jj-mm-aaaa, aaaa-mm-jj, éventuellement suivie d'une heure.
  m = /^(\d{1,2})[/.-](\d{1,2})(?:[/.-](\d{2,4}))?(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(s)
    ?? null;
  if (m && !(s.includes('.') && !m[3])) {
    const us = monthFirst && l === 'en';
    const d = us ? +m[2] : +m[1], mo = us ? +m[1] : +m[2];
    let y = m[3] ? +m[3] : new Date().getFullYear();
    if (m[3] && m[3].length <= 2) y += y < 30 ? 2000 : 1900;
    if (validDate(y, mo, d)) {
      const time = m[4] ? (+m[4] * 3600 + +m[5] * 60 + (m[6] ? +m[6] : 0)) / 86400 : 0;
      return { v: dateToSerial(y, mo, d) + time, fmt: m[4] ? DATE_TIME_CODE : DATE_CODE };
    }
  }
  m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(s);
  if (m && validDate(+m[1], +m[2], +m[3])) return { v: dateToSerial(+m[1], +m[2], +m[3]), fmt: DATE_CODE };
  // Heure : 8:30, 14:05:10, 8h30, 8:30 PM.
  m = /^(\d{1,2})(?::(\d{2}))?\s*([ap])\.?m\.?$/i.exec(s);
  if (m && +m[1] >= 1 && +m[1] <= 12 && +(m[2] ?? 0) < 60) return { v: ((+m[1] % 12 + (/p/i.test(m[3]) ? 12 : 0)) * 60 + +(m[2] ?? 0)) / 1440, fmt: 'h:mm AM/PM' };
  m = /^(\d{1,3})[:h](\d{2})(?::(\d{2}))?$/i.exec(s);
  if (m && +m[2] < 60 && (!m[3] || +m[3] < 60)) {
    return { v: (+m[1] * 3600 + +m[2] * 60 + (m[3] ? +m[3] : 0)) / 86400, fmt: m[3] ? 'hh:mm:ss' : (+m[1] >= 24 ? '[h]:mm' : 'hh:mm') };
  }
  return { v: raw };
}

function decimalsOf(s: string, l: UiLang): string {
  let t = s.replace(/[\s\u00a0\u202f]/g, '');
  if (l === 'en') t = t.replace(/,(?=\d{3}(?!\d))/g, '');
  const m = /[.,](\d+)/.exec(t);
  return m ? '.' + '0'.repeat(m[1].length) : '';
}
function validDate(y: number, m: number, d: number): boolean {
  if (m < 1 || m > 12 || d < 1 || y < 1900 || y > 9999) return false;
  return d <= new Date(Date.UTC(y, m, 0)).getUTCDate();
}

/** Texte proposé à la modification d'une valeur (sans formule). */
export function editValue(v: Scalar, code?: string): string {
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return boolText(v);
  if (v instanceof CellError) return errorText(v.code);
  if (typeof v === 'string') return v;
  if (isDateFormat(code)) {
    const p = serialToParts(v);
    const two = (x: number) => String(x).padStart(2, '0');
    const date = monthFirst ? `${two(p.m)}/${two(p.d)}/${p.y}` : `${two(p.d)}/${two(p.m)}/${p.y}`;
    const time = `${two(p.H)}:${two(p.M)}${p.S ? ':' + two(p.S) : ''}`;
    if (v < 1) return time;
    return Number.isInteger(v) ? date : `${date} ${time}`;
  }
  if (isPercentFormat(code)) return generalNumber(parseFloat((v * 100).toPrecision(12))) + '%';
  return generalNumber(v).replace(/E\+0?/, 'E');
}
