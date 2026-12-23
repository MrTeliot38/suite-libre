// Mise en forme conditionnelle, critères de filtre et validation des saisies.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import { Sheet, CellError, type CondOp, type CondRule, type FilterCrit, type Range, type Scalar, type Style, type Validation } from './model';
import { DATE_CODE, formatValue, parseNumber, todaySerial, dateToSerial, serialToParts } from './numfmt';
import { shiftFormula } from './formula';
import type { Engine } from './calc';

/** Résultat de la mise en forme conditionnelle pour une cellule. */
export interface CondLook { style?: Style; bar?: { ratio: number; color: string } }

const lower = (s: string) => s.toLocaleLowerCase('fr');
const asNumber = (v: Scalar | string | undefined): number | null => {
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return null;
  if (typeof v === 'string') return parseNumber(v.trim());
  return null;
};

/** Comparaison d'une valeur à un ou deux seuils (nombres si possible, sinon textes sans tenir compte de la casse). */
export function compare(op: CondOp, v: Scalar, text: string, a?: Scalar | string, b?: Scalar | string): boolean {
  const s = lower(typeof v === 'string' ? v : text);
  const ta = lower(String(a ?? '')), tb = lower(String(b ?? ''));
  switch (op) {
    case 'contains': return s.includes(ta);
    case 'notContains': return !s.includes(ta);
    case 'begins': return s.startsWith(ta);
    case 'ends': return s.endsWith(ta);
  }
  const nv = typeof v === 'number' ? v : null, na = asNumber(a), nb = asNumber(b);
  const cmp = (x: number | null, tx: string): number | null => {
    if (nv !== null && x !== null) return nv - x;
    if (v === null || v === '') return null;
    return s.localeCompare(tx, 'fr', { sensitivity: 'base' });
  };
  const c = cmp(na, ta);
  switch (op) {
    case 'eq': return nv !== null && na !== null ? nv === na : s === ta;
    case 'ne': return nv !== null && na !== null ? nv !== na : s !== ta;
    case 'gt': return c !== null && c > 0;
    case 'ge': return c !== null && c >= 0;
    case 'lt': return c !== null && c < 0;
    case 'le': return c !== null && c <= 0;
    case 'between': case 'notBetween': {
      if (nv === null || na === null || nb === null) return op === 'notBetween';
      const inside = nv >= Math.min(na, nb) && nv <= Math.max(na, nb);
      return op === 'between' ? inside : !inside;
    }
  }
  return false;
}

/** Une ligne passe-t-elle le critère d'une colonne du filtre ? */
export const normSpace = (t: string) => t.replace(/[\s\u00a0\u202f]+/g, ' ').trim().toLocaleLowerCase('fr');
const critSets = new WeakMap<string[], Set<string>>();
export function matchCrit(k: FilterCrit, v: Scalar, text: string): boolean {
  if (k.values) {
    // Comparaison sans tenir compte des espaces insécables ni de la casse (fichiers venus d'Excel).
    let set = critSets.get(k.values);
    if (!set) { set = new Set(k.values.map(normSpace)); critSets.set(k.values, set); }
    if (!set.has(normSpace(text))) return false;
  }
  if (k.op && !compare(k.op, v, text, k.a, k.b)) return false;
  return true;
}

/** Valeur d'un seuil : nombre, texte, ou formule (« =… ») calculée à partir de la cellule en haut à gauche. */
function threshold(src: string | undefined, engine: Engine, sheet: Sheet, range: Range, r: number, c: number): Scalar | string | undefined {
  if (src === undefined) return undefined;
  if (src.startsWith('=')) {
    const f = shiftFormula(src.slice(1), r - range.r1, c - range.c1);
    return engine.evaluate(f, sheet, r, c);
  }
  return src;
}

function inPeriod(serial: number, period: string): boolean {
  const t = todaySerial();
  const d = Math.floor(serial);
  const wd = (x: number) => (serialToParts(x).wd + 6) % 7; // lundi = 0
  const monday = t - wd(t);
  const p = serialToParts(t);
  const monthStart = (dm: number) => { const y = p.y + Math.floor((p.m - 1 + dm) / 12), m = ((p.m - 1 + dm) % 12 + 12) % 12 + 1; return dateToSerial(y, m, 1); };
  switch (period) {
    case 'yesterday': return d === t - 1;
    case 'today': return d === t;
    case 'tomorrow': return d === t + 1;
    case 'last7': return d > t - 7 && d <= t;
    case 'lastWeek': return d >= monday - 7 && d < monday;
    case 'thisWeek': return d >= monday && d < monday + 7;
    case 'nextWeek': return d >= monday + 7 && d < monday + 14;
    case 'lastMonth': return d >= monthStart(-1) && d < monthStart(0);
    case 'thisMonth': return d >= monthStart(0) && d < monthStart(1);
    case 'nextMonth': return d >= monthStart(1) && d < monthStart(2);
  }
  return false;
}

/** Mélange de deux couleurs #rrggbb. */
function mix(a: string, b: string, t: number): string {
  const p = (h: string) => [1, 3, 5].map((i) => parseInt(h.slice(i, i + 2), 16));
  const x = p(a), y = p(b);
  return '#' + x.map((v, i) => Math.round(v + (y[i] - v) * t).toString(16).padStart(2, '0')).join('');
}

/**
 * Calcule l'aspect conditionnel de toutes les cellules visées par les règles de la feuille.
 * Les plages sont limitées à la zone utilisée, pour rester rapide même sur des colonnes entières.
 */
export function evalCond(sheet: Sheet, engine: Engine): Map<number, CondLook> {
  const out = new Map<number, CondLook>();
  if (!sheet.cond.length) return out;
  const used = sheet.used();
  const stopped = new Set<number>();
  for (const rule of sheet.cond) {
    const g = { r1: rule.range.r1, c1: rule.range.c1, r2: Math.min(rule.range.r2, used.rows), c2: Math.min(rule.range.c2, used.cols) };
    if (g.r2 < g.r1 || g.c2 < g.c1) continue;
    const cells: { key: number; r: number; c: number; v: Scalar; text: string }[] = [];
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
      const cell = sheet.get(r, c);
      const v = cell?.v ?? null;
      cells.push({ key: Sheet.key(r, c), r, c, v, text: cell ? formatValue(v, cell.s?.fmt).text : '' });
    }
    const nums = cells.map((x) => x.v).filter((v): v is number => typeof v === 'number');
    let test: (x: (typeof cells)[number]) => boolean = () => false;
    switch (rule.kind) {
      case 'cell': test = (x) => x.v !== null && x.v !== '' && compare(rule.op ?? 'gt', x.v, x.text, threshold(rule.a, engine, sheet, g, x.r, x.c), threshold(rule.b, engine, sheet, g, x.r, x.c)); break;
      case 'text': test = (x) => x.v !== null && x.v !== '' && compare(rule.op ?? 'contains', x.v, x.text, rule.a ?? ''); break;
      case 'blank': test = (x) => x.v === null || x.v === ''; break;
      case 'notBlank': test = (x) => !(x.v === null || x.v === ''); break;
      case 'dup': case 'unique': {
        const count = new Map<string, number>();
        for (const x of cells) if (x.text !== '') count.set(lower(x.text), (count.get(lower(x.text)) ?? 0) + 1);
        test = (x) => x.text !== '' && (rule.kind === 'dup' ? count.get(lower(x.text))! > 1 : count.get(lower(x.text)) === 1);
        break;
      }
      case 'top': case 'bottom': {
        if (!nums.length) break;
        const sorted = [...nums].sort((a, b) => (rule.kind === 'top' ? b - a : a - b));
        const n = Math.max(1, rule.percent ? Math.floor((sorted.length * (rule.n ?? 10)) / 100) : rule.n ?? 10);
        const limit = sorted[Math.min(n, sorted.length) - 1];
        test = (x) => typeof x.v === 'number' && (rule.kind === 'top' ? x.v >= limit : x.v <= limit);
        break;
      }
      case 'aboveAvg': case 'belowAvg': {
        if (!nums.length) break;
        const avg = nums.reduce((a, b) => a + b, 0) / nums.length;
        test = (x) => typeof x.v === 'number' && (rule.kind === 'aboveAvg' ? x.v > avg : x.v < avg);
        break;
      }
      case 'date': test = (x) => typeof x.v === 'number' && inPeriod(x.v, rule.period ?? 'today'); break;
      case 'formula': test = (x) => {
        const v = threshold('=' + (rule.a ?? 'FALSE').replace(/^=/, ''), engine, sheet, g, x.r, x.c);
        return v === true || (typeof v === 'number' && v !== 0);
      }; break;
      case 'scale': case 'bar': {
        if (!nums.length) break;
        const min = Math.min(...nums), max = Math.max(...nums);
        const colors = rule.colors ?? (rule.kind === 'bar' ? ['#638EC6'] : ['#F8696B', '#FFEB84', '#63BE7B']);
        for (const x of cells) {
          if (typeof x.v !== 'number' || stopped.has(x.key)) continue;
          const t = max === min ? 1 : (x.v - min) / (max - min);
          const look = out.get(x.key) ?? {};
          if (rule.kind === 'bar') { if (!look.bar) look.bar = { ratio: Math.max(0.04, t), color: colors[0] }; }
          else if (!look.style?.fill) {
            const fill = colors.length >= 3 ? (t < 0.5 ? mix(colors[0], colors[1], t * 2) : mix(colors[1], colors[2], (t - 0.5) * 2)) : mix(colors[0], colors[1] ?? colors[0], t);
            look.style = { ...look.style, fill };
          }
          out.set(x.key, look);
        }
        continue;
      }
    }
    for (const x of cells) {
      if (stopped.has(x.key) || !test(x)) continue;
      const look = out.get(x.key) ?? {};
      // La règle la plus prioritaire l'emporte ; les suivantes complètent ce qu'elle ne définit pas.
      look.style = { ...(rule.style ?? {}), ...(look.style ?? {}) };
      out.set(x.key, look);
      if (rule.stop) stopped.add(x.key);
    }
  }
  return out;
}

/** Éléments proposés par une liste déroulante. */
export function listItems(v: Validation, sheet: Sheet, engine: Engine): string[] {
  if (v.items) return v.items;
  if (!v.source) return [];
  const res = engine.evaluateArea(v.source, sheet);
  if (!res) return [];
  const out: string[] = [];
  for (const row of res) for (const x of row) {
    if (x === null || x === '' || x instanceof CellError) continue;
    const t = typeof x === 'number' ? formatValue(x).text : String(x);
    if (!out.includes(t)) out.push(t);
  }
  return out;
}

/** Vérifie une saisie : renvoie null si elle est acceptée, sinon le message à afficher. */
export function checkInput(v: Validation, value: Scalar, text: string, sheet: Sheet, engine: Engine): string | null {
  if (v.kind === 'any') return null;
  if (value === null || value === '') return v.blank === false ? (v.error || $L('Cette cellule ne peut pas rester vide.')) : null;
  const fail = (def: string) => v.error || def;
  if (v.kind === 'list') {
    const items = listItems(v, sheet, engine).map(lower);
    return items.includes(lower(text.trim())) ? null : fail($L('Choisissez une valeur dans la liste.'));
  }
  const op = v.op ?? 'between';
  const bound = (s?: string) => (s === undefined ? undefined : s.startsWith('=') ? engine.evaluate(s.slice(1), sheet) : asNumber(s) ?? s);
  const a = bound(v.a), b = bound(v.b);
  let n: number | null = null;
  if (v.kind === 'length') n = text.length;
  else if (typeof value === 'number') n = value;
  if (n === null) return fail(v.kind === 'date' ? $L('Saisissez une date.') : $L('Saisissez un nombre.'));
  if (v.kind === 'whole' && !Number.isInteger(n)) return fail($L('Saisissez un nombre entier.'));
  const ok = compare(op, n, String(n), a ?? undefined, b ?? undefined);
  if (ok) return null;
  const what = v.kind === 'length' ? $L('La longueur du texte') : $L('La valeur');
  const fa = (x: unknown) => (typeof x === 'number' ? formatValue(x, v.kind === 'date' ? DATE_CODE : undefined).text : String(x ?? ''));
  const words: Record<string, string> = {
    between: $L('doit être comprise entre {0} et {1}', fa(a), fa(b)), notBetween: $L('ne doit pas être comprise entre {0} et {1}', fa(a), fa(b)),
    eq: $L('doit être égale à {0}', fa(a)), ne: $L('doit être différente de {0}', fa(a)), gt: $L('doit être supérieure à {0}', fa(a)),
    ge: $L('doit être supérieure ou égale à {0}', fa(a)), lt: $L('doit être inférieure à {0}', fa(a)), le: $L('doit être inférieure ou égale à {0}', fa(a)),
  };
  return fail(`${what} ${words[op] ?? $L('ne convient pas')}.`);
}
