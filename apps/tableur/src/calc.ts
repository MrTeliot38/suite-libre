// Calcul des formules : évaluation, recalcul du classeur et bibliothèque de fonctions.
// SPDX-License-Identifier: MPL-2.0
import { lang } from '@suite/ui/i18n';
import { CellError, Sheet, Workbook, type Scalar } from './model';
import { parse, canSpill, MAX_ROW, MAX_COL, type Node } from './formula';
import { boolText, dateToSerial, formatValue, generalNumber, nowSerial, parseNumber, parseInput, serialToParts, todaySerial } from './numfmt';

const E = {
  div0: new CellError('#DIV/0!'), value: new CellError('#VALUE!'), ref: new CellError('#REF!'), name: new CellError('#NAME?'),
  na: new CellError('#N/A'), num: new CellError('#NUM!'), circ: new CellError('#CIRC!'),
  spill: new CellError('#SPILL!'), calc: new CellError('#CALC!'),
};

/** Plage de cellules passée à une fonction (lue à la demande). */
export class Area {
  constructor(readonly sheet: Sheet, readonly r1: number, readonly c1: number, readonly r2: number, readonly c2: number, private ctx: Ctx) {}
  get rows(): number { return this.r2 - this.r1 + 1; }
  get cols(): number { return this.c2 - this.c1 + 1; }
  at(i: number, j: number): Scalar { return this.ctx.value(this.sheet, this.r1 + i, this.c1 + j); }
  /** Valeurs non vides, ligne par ligne (les plages entières sont bornées à la partie utilisée). */
  *values(): Generator<Scalar> {
    const u = this.ctx.usedOf(this.sheet);
    const r2 = Math.min(this.r2, u.rows), c2 = Math.min(this.c2, u.cols);
    for (let r = this.r1; r <= r2; r++) for (let c = this.c1; c <= c2; c++) yield this.ctx.value(this.sheet, r, c);
  }
  matrix(): Scalar[][] {
    const u = this.ctx.usedOf(this.sheet);
    const rows = Math.min(this.rows, Math.max(0, u.rows - this.r1 + 1)), cols = Math.min(this.cols, Math.max(0, u.cols - this.c1 + 1));
    const full = this.r2 - this.r1 < 100_000 && this.c2 - this.c1 < 1000;
    const R = full ? this.rows : rows, C = full ? this.cols : cols;
    return Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => this.at(i, j)));
  }
}
type Value = Scalar | Area | Scalar[][];
interface Arg { node: Node; get(): Value }

interface Ctx {
  value(s: Sheet, r: number, c: number): Scalar;
  usedOf(s: Sheet): { rows: number; cols: number };
}

// ---------- Moteur ----------
export class Engine implements Ctx {
  private ast = new Map<string, Node | null>();
  private state = new Map<Sheet, Map<number, 0 | 1>>();
  private used = new Map<Sheet, { rows: number; cols: number }>();
  /** Feuille et cellule en cours de calcul (pour LIGNE(), COLONNE() et l'intersection implicite). */
  private stack: { sheet: Sheet; r: number; c: number }[] = [];
  circular = false;
  /** Variables de LET en cours, et noms en cours d'évaluation (pour détecter une définition circulaire). */
  private scope: { name: string; v: Value }[] = [];
  private naming: string[] = [];
  /** Résultats étalés : pour chaque feuille, clé de la formule → dernière ligne et colonne remplies. */
  private spills = new Map<Sheet, Map<number, { r2: number; c2: number }>>();

  constructor(public wb: Workbook) {}

  private compile(f: string): Node | null {
    let n = this.ast.get(f);
    if (n === undefined) {
      try { n = parse(f, 'en'); } catch { n = null; }
      if (this.ast.size > 20000) this.ast.clear();
      this.ast.set(f, n);
    }
    return n;
  }

  usedOf(s: Sheet): { rows: number; cols: number } {
    let u = this.used.get(s);
    if (!u) { u = s.used(); this.used.set(s, u); }
    return u;
  }

  /** Recalcule toutes les formules du classeur. */
  recalc(): void {
    this.state.clear();
    this.used.clear();
    this.circular = false;
    // Formules à résultat étalé : calculées d'abord, plusieurs fois si elles dépendent les unes des autres.
    this.spills.clear();
    const dyn: { s: Sheet; k: number }[] = [];
    for (const s of this.wb.sheets) {
      for (const [k, cell] of s.cells) {
        if (cell.sp !== undefined) { if (cell.s || cell.n !== undefined) { cell.v = null; delete cell.sp; } else s.cells.delete(k); }
        else if (cell.f !== undefined && this.spilling(cell)) dyn.push({ s, k });
      }
    }
    if (dyn.length) {
      dyn.sort((a, b) => a.k - b.k);
      let before = '';
      for (let pass = 0; pass < 6; pass++) {
        this.state.clear();
        this.used.clear();
        this.circular = false;
        for (const { s, k } of dyn) this.value(s, Math.floor(k / 16384), k % 16384);
        const now = JSON.stringify(dyn.map(({ s, k }) => { const g = this.spills.get(s)?.get(k); return g ? this.areaFromRef(s, Math.floor(k / 16384), k % 16384, g.r2, g.c2).matrix() : s.cells.get(k)?.v; }));
        if (now === before) break;
        before = now;
      }
    }
    for (const s of this.wb.sheets) {
      // Du haut vers le bas : les calculs en cascade (soldes, cumuls) restent peu profonds.
      const keys = [...s.cells.keys()].filter((k) => s.cells.get(k)!.f !== undefined).sort((a, b) => a - b);
      for (const k of keys) this.value(s, Math.floor(k / 16384), k % 16384);
    }
  }

  value(s: Sheet, r: number, c: number): Scalar {
    const k = Sheet.key(r, c);
    const cell = s.cells.get(k);
    if (!cell) return null;
    if (cell.f === undefined) return cell.v;
    let st = this.state.get(s);
    if (!st) { st = new Map(); this.state.set(s, st); }
    const done = st.get(k);
    if (done === 1) return cell.v;
    if (done === 0) { this.circular = true; return E.circ; }
    st.set(k, 0);
    let v: Scalar;
    const node = this.compile(cell.f);
    if (!node) v = E.name;
    else {
      this.stack.push({ sheet: s, r, c });
      const scope = this.scope;
      this.scope = [];
      try {
        const res = this.ev(node);
        v = this.spilling(cell) ? this.spill(s, r, c, res) : this.top(res);
      } catch (e) { v = e instanceof RangeError ? E.circ : E.value; if (e instanceof RangeError) this.circular = true; }
      this.scope = scope;
      this.stack.pop();
    }
    cell.v = v;
    st.set(k, 1);
    return v;
  }

  private dynCache = new Map<string, boolean>();
  private spilling(cell: { f?: string; a?: boolean }): boolean {
    if (cell.a) return true;
    let d = this.dynCache.get(cell.f!);
    if (d === undefined) { const n = this.compile(cell.f!); d = !!n && canSpill(n); if (this.dynCache.size > 20000) this.dynCache.clear(); this.dynCache.set(cell.f!, d); }
    return d;
  }
  /** Étale un tableau de valeurs à partir de la cellule (comme Excel 365) ; #PROPAGATION! si la place est prise. */
  private spill(s: Sheet, r: number, c: number, v: Value): Scalar {
    const key = Sheet.key(r, c);
    let map = this.spills.get(s);
    if (!map) this.spills.set(s, (map = new Map()));
    const old = map.get(key);
    if (old) {
      for (let i = r; i <= old.r2; i++) for (let j = c; j <= old.c2; j++) {
        const k = Sheet.key(i, j), cell = s.cells.get(k);
        if (cell?.sp !== key) continue;
        if (cell.s || cell.n !== undefined) { cell.v = null; delete cell.sp; } else s.cells.delete(k);
      }
      map.delete(key);
      this.used.delete(s);
    }
    const m = v instanceof Area ? v.matrix() : v;
    if (!Array.isArray(m)) return m;
    const R = m.length, C = m[0]?.length ?? 0;
    if (!R || !C) return E.calc;
    if (R === 1 && C === 1) return m[0][0];
    if (r + R - 1 > MAX_ROW || c + C - 1 > MAX_COL) return E.spill;
    for (let i = 0; i < R; i++) for (let j = 0; j < C; j++) {
      if (!i && !j) continue;
      const cell = s.cells.get(Sheet.key(r + i, c + j));
      if (cell && (cell.f !== undefined || cell.sp !== undefined || (cell.v !== null && cell.v !== ''))) return E.spill;
    }
    if (s.merges.some((g) => g.r2 >= r && g.r1 < r + R && g.c2 >= c && g.c1 < c + C)) return E.spill;
    for (let i = 0; i < R; i++) for (let j = 0; j < C; j++) {
      if (!i && !j) continue;
      const k = Sheet.key(r + i, c + j), cell = s.cells.get(k), x = m[i][j] ?? null;
      if (cell) { cell.v = x; cell.sp = key; } else s.cells.set(k, { v: x, sp: key });
    }
    map.set(key, { r2: r + R - 1, c2: c + C - 1 });
    this.used.delete(s);
    return m[0][0];
  }
  /** Zone remplie par la formule étalée de cette cellule, ou null. */
  spillOf(s: Sheet, r: number, c: number): { r1: number; c1: number; r2: number; c2: number } | null {
    const g = this.spills.get(s)?.get(Sheet.key(r, c));
    return g ? { r1: r, c1: c, ...g } : null;
  }
  /** Valeur d'un nom : variable de LET, ou nom défini dans le classeur. */
  private nameValue(v: string): Value {
    const k = v.toLowerCase();
    for (let i = this.scope.length - 1; i >= 0; i--) if (this.scope[i].name === k) return this.scope[i].v;
    const def = this.wb.name(v, this.here?.sheet);
    const node = def && this.compile(def.ref);
    if (!node) return E.name;
    if (this.naming.includes(k)) return E.circ;
    this.naming.push(k);
    const scope = this.scope;
    this.scope = [];
    try { return this.ev(node); } finally { this.naming.pop(); this.scope = scope; }
  }
  /** Évalue LET : chaque nom reçoit sa valeur, puis la dernière formule est calculée. */
  let(args: Arg[]): Value {
    const depth = this.scope.length;
    try {
      let i = 0;
      for (; i + 1 < args.length; i += 2) {
        const n = args[i].node;
        if (n.k !== 'name') return E.name;
        const v = args[i + 1].get();
        this.scope.push({ name: n.v.toLowerCase(), v });
      }
      return i < args.length ? args[i].get() : E.value;
    } finally { this.scope.length = depth; }
  }

  /** Évalue une formule hors d'une cellule (pour l'aperçu dans la barre d'état, par exemple). */
  evaluate(f: string, sheet: Sheet, r = 0, c = 0): Scalar {
    const node = this.compile(f);
    if (!node) return E.name;
    this.stack.push({ sheet, r, c });
    try { return this.top(this.ev(node)); } catch { return E.value; } finally { this.stack.pop(); }
  }

  /** Évalue une référence ou une formule et renvoie un tableau de valeurs (listes déroulantes, graphiques). */
  evaluateArea(f: string, sheet: Sheet): Scalar[][] | null {
    const node = this.compile(f.replace(/^=/, ''));
    if (!node) return null;
    this.stack.push({ sheet, r: 0, c: 0 });
    try {
      const v = this.ev(node);
      if (v instanceof Area) return v.matrix();
      if (Array.isArray(v)) return v;
      return [[v]];
    } catch { return null; } finally { this.stack.pop(); }
  }
  /** Feuille et coordonnées visées par une référence (« Feuil1!$A$1:$C$5 »), ou null. */
  areaOf(f: string, sheet: Sheet): { sheet: Sheet; r1: number; c1: number; r2: number; c2: number } | null {
    const node = this.compile(f.replace(/^=/, ''));
    if (!node) return null;
    this.stack.push({ sheet, r: 0, c: 0 });
    try { const v = this.ev(node); return v instanceof Area ? { sheet: v.sheet, r1: v.r1, c1: v.c1, r2: v.r2, c2: v.c2 } : null; }
    catch { return null; } finally { this.stack.pop(); }
  }

  private get here() { return this.stack[this.stack.length - 1]; }

  /** Valeur finale d'une cellule : une plage donne la cellule de la même ligne ou colonne (intersection implicite). */
  private top(v: Value): Scalar {
    if (v instanceof Area) {
      if (v.rows === 1 && v.cols === 1) return v.at(0, 0);
      const h = this.here;
      if (v.cols === 1 && h.r >= v.r1 && h.r <= v.r2) return v.at(h.r - v.r1, 0);
      if (v.rows === 1 && h.c >= v.c1 && h.c <= v.c2) return v.at(0, h.c - v.c1);
      return v.at(0, 0);
    }
    if (Array.isArray(v)) return v[0]?.[0] ?? null;
    return v;
  }

  private sheetOf(name?: string): Sheet | null {
    if (name === undefined) return this.here.sheet;
    return this.wb.sheet(name) ?? null;
  }

  ev(n: Node): Value {
    switch (n.k) {
      case 'num': return n.v;
      case 'str': return n.v;
      case 'bool': return n.v;
      case 'err': return new CellError(n.v as CellError['code']);
      case 'missing': return null;
      case 'name': return this.nameValue(n.v);
      case 'paren': return this.ev(n.a);
      case 'ref': {
        const s = this.sheetOf(n.sheet);
        if (!s) return E.ref;
        return new Area(s, n.r, n.c, n.r, n.c, this);
      }
      case 'range': {
        const s = this.sheetOf(n.sheet);
        if (!s) return E.ref;
        return new Area(s, Math.min(n.r1, n.r2), Math.min(n.c1, n.c2), Math.max(n.r1, n.r2), Math.max(n.c1, n.c2), this);
      }
      case 'arr': return n.rows.map((row) => row.map((x) => this.top(this.ev(x))));
      case 'un': return lift1(this.ev(n.a), (a) => { const x = num(a); return x instanceof CellError ? x : n.op === '-' ? -x : x; });
      case 'pct': return lift1(this.ev(n.a), (a) => { const x = num(a); return x instanceof CellError ? x : x / 100; });
      case 'bin': return lift2(this.ev(n.a), this.ev(n.b), (a, b) => binop(n.op, a, b));
      case 'fn': {
        const impl = FUNCS[n.name];
        if (!impl) return E.name;
        const args: Arg[] = n.args.map((node) => { let memo: Value | undefined; return { node, get: () => (memo ??= this.ev(node)) }; });
        return impl(args, this);
      }
    }
  }

  /** Cellule de la formule en cours. */
  where(): { sheet: Sheet; r: number; c: number } { return this.here; }
  areaFromRef(sheet: Sheet, r1: number, c1: number, r2: number, c2: number): Area { return new Area(sheet, r1, c1, r2, c2, this); }
}

// ---------- Conversions ----------
const isErr = (v: unknown): v is CellError => v instanceof CellError;
function scalar(v: Value): Scalar {
  if (v instanceof Area) return v.rows === 1 && v.cols === 1 ? v.at(0, 0) : E.value;
  if (Array.isArray(v)) return v[0]?.[0] ?? null;
  return v;
}
function num(v: Scalar): number | CellError {
  if (v === null) return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (isErr(v)) return v;
  const t = v.trim();
  if (t === '') return E.value;
  const n = parseNumber(t);
  if (n !== null) return n;
  const p = parseInput(t);
  return typeof p.v === 'number' ? p.v : E.value;
}
function text(v: Scalar): string | CellError {
  if (v === null) return '';
  if (typeof v === 'string') return v;
  if (typeof v === 'boolean') return boolText(v);
  if (isErr(v)) return v;
  return generalNumber(v);
}
function bool(v: Scalar): boolean | CellError {
  if (v === null) return false;
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (isErr(v)) return v;
  const u = v.toUpperCase();
  if (u === 'VRAI' || u === 'TRUE') return true;
  if (u === 'FAUX' || u === 'FALSE') return false;
  return E.value;
}

function lift1(a: Value, f: (a: Scalar) => Scalar): Value {
  if (a instanceof Area) a = a.rows === 1 && a.cols === 1 ? a.at(0, 0) : a.matrix();
  if (Array.isArray(a)) return a.map((row) => row.map(f));
  return f(a);
}
function lift2(a: Value, b: Value, f: (a: Scalar, b: Scalar) => Scalar): Value {
  if (a instanceof Area) a = a.rows === 1 && a.cols === 1 ? a.at(0, 0) : a.matrix();
  if (b instanceof Area) b = b.rows === 1 && b.cols === 1 ? b.at(0, 0) : b.matrix();
  if (!Array.isArray(a) && !Array.isArray(b)) return f(a, b);
  const A = Array.isArray(a) ? a : [[a]], B = Array.isArray(b) ? b : [[b]];
  const R = Math.max(A.length, B.length), C = Math.max(A[0]?.length ?? 0, B[0]?.length ?? 0);
  const pick = (M: Scalar[][], i: number, j: number) => (M.length === 1 ? (M[0].length === 1 ? M[0][0] : M[0][j]) : M[i]?.[M[i].length === 1 ? 0 : j]) ?? E.na;
  return Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => f(pick(A, i, j), pick(B, i, j))));
}

function compare(a: Scalar, b: Scalar): number {
  // Ordre d'Excel : nombres < textes < booléens ; une cellule vide vaut 0 ou "".
  const rank = (x: Scalar) => (typeof x === 'number' ? 0 : typeof x === 'string' ? 1 : typeof x === 'boolean' ? 2 : 0);
  if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
  const ra = rank(a), rb = rank(b);
  if (ra !== rb) return ra - rb;
  if (typeof a === 'string') return a.localeCompare(b as string, 'fr', { sensitivity: 'base' });
  return Number(a) - Number(b);
}

function binop(op: string, a: Scalar, b: Scalar): Scalar {
  if (isErr(a)) return a;
  if (isErr(b)) return b;
  if (op === '&') { const x = text(a), y = text(b); return isErr(x) ? x : isErr(y) ? y : x + y; }
  if (['=', '<>', '<', '>', '<=', '>='].includes(op)) {
    const c = compare(a, b);
    switch (op) { case '=': return c === 0; case '<>': return c !== 0; case '<': return c < 0; case '>': return c > 0; case '<=': return c <= 0; default: return c >= 0; }
  }
  const x = num(a), y = num(b);
  if (isErr(x)) return x;
  if (isErr(y)) return y;
  switch (op) {
    case '+': return x + y;
    case '-': return x - y;
    case '*': return x * y;
    case '/': return y === 0 ? E.div0 : x / y;
    case '^': { const r = x ** y; return Number.isFinite(r) ? r : E.num; }
  }
  return E.value;
}

// ---------- Aides pour les fonctions ----------
/** Toutes les valeurs des arguments : nombres des plages (texte et vide ignorés), valeurs directes converties. */
function* flat(args: Arg[]): Generator<Scalar & {} | null | { direct: Scalar }> {
  for (const a of args) {
    const v = a.get();
    if (v instanceof Area) yield* v.values();
    else if (Array.isArray(v)) for (const row of v) yield* row;
    else yield { direct: v };
  }
}
/** Nombres des arguments, à la manière de SOMME : textes des plages ignorés, texte direct converti. */
function numbers(args: Arg[], opts: { textAsZero?: boolean } = {}): number[] | CellError {
  const out: number[] = [];
  for (const x of flat(args)) {
    if (x !== null && typeof x === 'object' && 'direct' in x) {
      const v = x.direct;
      if (v === null) continue;
      const n = num(v);
      if (isErr(n)) return n;
      out.push(n);
    } else if (typeof x === 'number') out.push(x);
    else if (isErr(x)) return x;
    else if (opts.textAsZero && (typeof x === 'string' || typeof x === 'boolean')) out.push(typeof x === 'boolean' ? (x ? 1 : 0) : 0);
  }
  return out;
}
const arg = (args: Arg[], i: number): Scalar => (i < args.length ? scalar(args[i].get()) : null);
const argNum = (args: Arg[], i: number, def?: number): number | CellError => {
  if (i >= args.length || args[i].node.k === 'missing') return def ?? 0;
  return num(arg(args, i));
};
const argText = (args: Arg[], i: number): string | CellError => text(arg(args, i));
const argArea = (args: Arg[], i: number): Area | Scalar[][] | CellError => {
  const v = args[i]?.get();
  if (v instanceof Area || Array.isArray(v)) return v;
  if (isErr(v)) return v;
  return [[v ?? null]];
};
const rows = (a: Area | Scalar[][]) => (a instanceof Area ? a.rows : a.length);
const cols = (a: Area | Scalar[][]) => (a instanceof Area ? a.cols : a[0]?.length ?? 0);
const at = (a: Area | Scalar[][], i: number, j: number): Scalar => (a instanceof Area ? a.at(i, j) : a[i]?.[j] ?? null);

/** Critère de NB.SI, SOMME.SI… : « >10 », « <>abc », « a* », 5, VRAI. */
function criterion(c: Scalar): (v: Scalar) => boolean {
  if (typeof c === 'number' || typeof c === 'boolean') return (v) => compare(v, c) === 0 && v !== null;
  if (c === null) return (v) => v === null || v === '';
  if (isErr(c)) return (v) => isErr(v) && v.code === c.code;
  const m = /^(<=|>=|<>|<|>|=)?(.*)$/s.exec(c)!;
  const op = m[1] ?? '=';
  const rhs = m[2];
  const n = parseNumber(rhs) ?? (rhs !== '' && typeof parseInput(rhs).v === 'number' ? parseInput(rhs).v as number : null);
  if (n !== null) {
    return (v) => {
      if (typeof v !== 'number') return op === '<>' ;
      const d = v - n;
      return op === '=' ? d === 0 : op === '<>' ? d !== 0 : op === '<' ? d < 0 : op === '>' ? d > 0 : op === '<=' ? d <= 0 : d >= 0;
    };
  }
  if ((op === '=' || op === '<>') && /[*?]/.test(rhs)) {
    const re = new RegExp('^' + rhs.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/~\*/g, '\u0001').replace(/~\?/g, '\u0002')
      .replace(/\*/g, '.*').replace(/\?/g, '.').replace(/\u0001/g, '\\*').replace(/\u0002/g, '\\?') + '$', 'is');
    return (v) => (op === '=') === re.test(v === null ? '' : String(typeof v === 'number' ? generalNumber(v) : v));
  }
  if (rhs === '' && op === '=') return (v) => v === null || v === '';
  if (rhs === '' && op === '<>') return (v) => v !== null && v !== '';
  return (v) => {
    if (typeof v !== 'string') return op === '<>';
    const d = v.localeCompare(rhs, 'fr', { sensitivity: 'base' });
    return op === '=' ? d === 0 : op === '<>' ? d !== 0 : op === '<' ? d < 0 : op === '>' ? d > 0 : op === '<=' ? d <= 0 : d >= 0;
  };
}

/** Cellules (i, j) qui satisfont toutes les paires (plage, critère) à partir de l'argument `from`. */
function matchAll(args: Arg[], from: number): { i: number; j: number }[] | CellError {
  const pairs: { a: Area | Scalar[][]; test: (v: Scalar) => boolean }[] = [];
  for (let k = from; k + 1 < args.length; k += 2) {
    const a = argArea(args, k);
    if (isErr(a)) return a;
    pairs.push({ a, test: criterion(arg(args, k + 1)) });
  }
  if (!pairs.length) return E.value;
  const R = boundedRows(pairs[0].a), C = cols(pairs[0].a);
  const out: { i: number; j: number }[] = [];
  for (let i = 0; i < R; i++) for (let j = 0; j < C; j++) if (pairs.every((p) => p.test(at(p.a, i, j)))) out.push({ i, j });
  return out;
}
/** Nombre de lignes à parcourir (une colonne entière est bornée à la partie utilisée de la feuille). */
function boundedRows(a: Area | Scalar[][]): number {
  if (!(a instanceof Area)) return a.length;
  const used = (a as unknown as { ctx: Ctx }).ctx.usedOf(a.sheet).rows;
  return Math.max(0, Math.min(a.rows, used - a.r1 + 1));
}

const round = (x: number, d: number) => { const f = 10 ** d; return Math.round((x + Math.sign(x) * Number.EPSILON * Math.abs(x)) * f) / f; };
const ok = (x: number): Scalar => (Number.isFinite(x) ? x : E.num);
type Fn = (args: Arg[], e: Engine) => Value;

function agg(f: (xs: number[]) => Scalar, opts?: { textAsZero?: boolean }): Fn {
  return (args) => { const xs = numbers(args, opts); return isErr(xs) ? xs : f(xs); };
}
function mathFn(f: (x: number) => number): Fn {
  return (args) => lift1(args[0]?.get() ?? null, (v) => { const x = num(v); return isErr(x) ? x : ok(f(x)); });
}
function textFn(f: (s: string, args: Arg[]) => Scalar): Fn {
  return (args) => { const s = argText(args, 0); return isErr(s) ? s : f(s, args); };
}
function dateFn(f: (p: ReturnType<typeof serialToParts>) => number): Fn {
  return (args) => { const x = argNum(args, 0); return isErr(x) ? x : x < 0 ? E.num : f(serialToParts(x)); };
}
const median = (xs: number[]) => { if (!xs.length) return E.num; const s = [...xs].sort((a, b) => a - b); const m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; };
const variance = (xs: number[], sample: boolean) => {
  if (xs.length < (sample ? 2 : 1)) return E.div0;
  const m = xs.reduce((a, b) => a + b, 0) / xs.length;
  return xs.reduce((a, b) => a + (b - m) ** 2, 0) / (xs.length - (sample ? 1 : 0));
};
const sqrtOr = (v: number | CellError) => (isErr(v) ? v : Math.sqrt(v));
function percentile(xs: number[], p: number): Scalar {
  if (!xs.length || p < 0 || p > 1) return E.num;
  const s = [...xs].sort((a, b) => a - b);
  const h = (s.length - 1) * p, lo = Math.floor(h);
  return s[lo] + (h - lo) * ((s[lo + 1] ?? s[lo]) - s[lo]);
}

function lookupIndex(needle: Scalar, list: Scalar[], mode: number): number {
  if (mode === 0) {
    const test = typeof needle === 'string' && /[*?]/.test(needle) ? criterion(needle) : (v: Scalar) => compare(v, needle) === 0 && v !== null;
    return list.findIndex(test);
  }
  // Recherche approchée dans une liste triée (croissante si mode 1, décroissante si -1).
  let best = -1;
  for (let i = 0; i < list.length; i++) {
    const v = list[i];
    if (v === null || typeof v !== typeof needle) continue;
    const c = compare(v, needle);
    if (mode === 1 ? c <= 0 : c >= 0) best = i; else break;
  }
  return best;
}

/** Tri stable de lignes, selon plusieurs clés ; les cellules vides restent à la fin. */
function sortLines<T>(lines: T[], keys: { key: (l: T) => Scalar; dir: number }[]): void {
  lines.sort((x, y) => {
    for (const { key, dir } of keys) {
      const a = key(x), b = key(y);
      const ea = a === null || a === '', eb = b === null || b === '';
      if (ea || eb) { if (ea !== eb) return ea ? 1 : -1; continue; }
      const c = isErr(a) || isErr(b) ? Number(isErr(a)) - Number(isErr(b)) : compare(a, b);
      if (c) return c * dir;
    }
    return 0;
  });
}

function workdays(start: number, end: number, holidays: Set<number>): number {
  let n = 0;
  const step = start <= end ? 1 : -1;
  for (let d = Math.floor(start); step > 0 ? d <= end : d >= end; d += step) {
    const wd = serialToParts(d).wd;
    if (wd !== 0 && wd !== 6 && !holidays.has(d)) n++;
  }
  return n * step;
}
function holidaysOf(args: Arg[], i: number): Set<number> {
  const s = new Set<number>();
  if (i < args.length) for (const x of flat([args[i]])) {
    const v = x !== null && typeof x === 'object' && 'direct' in x ? x.direct : x;
    if (typeof v === 'number') s.add(Math.floor(v));
  }
  return s;
}
const addMonths = (serial: number, m: number) => {
  const p = serialToParts(serial);
  const last = new Date(Date.UTC(p.y, p.m - 1 + m + 1, 0)).getUTCDate();
  return dateToSerial(p.y, p.m + m, Math.min(p.d, last));
};

/** TEXTE(valeur; "0,00") : le format est écrit à la française (j, a, virgule décimale). */
export function frFormatToEn(code: string): string {
  let out = '', q = false;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '"') { q = !q; out += ch; continue; }
    if (q || ch === '\\') { out += ch; if (ch === '\\') out += code[++i] ?? ''; continue; }
    if (ch === 'j' || ch === 'J') out += 'd';
    else if (ch === 'a' || ch === 'A') out += /am\/pm/i.test(code.slice(i, i + 5)) ? ch : 'y';
    else if (ch === ',') out += '.';
    else if ((ch === ' ' || ch === '\u00a0' || ch === '\u202f') && /[0#]/.test(code[i - 1] ?? '') && /[0#]/.test(code[i + 1] ?? '')) out += ',';
    else out += ch;
  }
  return out;
}

/** Format écrit par l'utilisateur, selon la langue. En anglais, un format français (fichier venu d'un autre poste) reste compris. */
export function localFormatToEn(code: string): string {
  if (lang === 'fr') return frFormatToEn(code);
  const bare = code.replace(/"[^"]*"/g, '');
  return /j|aa/i.test(bare) || /0,00(?![0#])/.test(bare) ? frFormatToEn(code) : code;
}

function pmt(rate: number, n: number, pv: number, fv = 0, type = 0): number {
  if (rate === 0) return -(pv + fv) / n;
  const f = (1 + rate) ** n;
  return -(rate * (pv * f + fv)) / ((1 + rate * type) * (f - 1));
}

// ---------- Bibliothèque ----------
const FUNCS: Record<string, Fn> = {
  SUM: agg((xs) => xs.reduce((a, b) => a + b, 0)),
  AVERAGE: agg((xs) => (xs.length ? xs.reduce((a, b) => a + b, 0) / xs.length : E.div0)),
  AVERAGEA: agg((xs) => (xs.length ? xs.reduce((a, b) => a + b, 0) / xs.length : E.div0), { textAsZero: true }),
  MIN: agg((xs) => (xs.length ? Math.min(...xs) : 0)),
  MAX: agg((xs) => (xs.length ? Math.max(...xs) : 0)),
  PRODUCT: agg((xs) => xs.reduce((a, b) => a * b, 1)),
  MEDIAN: agg(median),
  'STDEV.S': agg((xs) => sqrtOr(variance(xs, true))), STDEV: agg((xs) => sqrtOr(variance(xs, true))),
  'STDEV.P': agg((xs) => sqrtOr(variance(xs, false))), STDEVP: agg((xs) => sqrtOr(variance(xs, false))),
  VAR: agg((xs) => variance(xs, true)), 'VAR.S': agg((xs) => variance(xs, true)), 'VAR.P': agg((xs) => variance(xs, false)),
  MODE: agg((xs) => {
    const m = new Map<number, number>(); let best: number | null = null, n = 1;
    for (const x of xs) { const c = (m.get(x) ?? 0) + 1; m.set(x, c); if (c > n) { n = c; best = x; } }
    return best ?? E.na;
  }),
  COUNT: (args) => { let n = 0; for (const x of flat(args)) { const v = x !== null && typeof x === 'object' && 'direct' in x ? x.direct : x; if (typeof v === 'number' || (x !== null && typeof x === 'object' && 'direct' in x && v !== null && !isErr(num(v)))) n++; } return n; },
  COUNTA: (args) => { let n = 0; for (const x of flat(args)) { const v = x !== null && typeof x === 'object' && 'direct' in x ? x.direct : x; if (v !== null && v !== undefined) n++; } return n; },
  COUNTBLANK: (args) => {
    const a = argArea(args, 0); if (isErr(a)) return a;
    let n = 0; for (let i = 0; i < rows(a); i++) for (let j = 0; j < cols(a); j++) { const v = at(a, i, j); if (v === null || v === '') n++; } return n;
  },
  COUNTIF: (args) => { const m = matchAll(args, 0); return isErr(m) ? m : m.length; },
  COUNTIFS: (args) => { const m = matchAll(args, 0); return isErr(m) ? m : m.length; },
  SUMIF: (args) => {
    const a = argArea(args, 0); if (isErr(a)) return a;
    const test = criterion(arg(args, 1));
    const s = args.length > 2 ? argArea(args, 2) : a; if (isErr(s)) return s;
    let t = 0; const R = boundedRows(a);
    for (let i = 0; i < R; i++) for (let j = 0; j < cols(a); j++) if (test(at(a, i, j))) { const v = at(s, i, j); if (typeof v === 'number') t += v; }
    return t;
  },
  SUMIFS: (args) => {
    const s = argArea(args, 0); if (isErr(s)) return s;
    const m = matchAll(args, 1); if (isErr(m)) return m;
    return m.reduce((t, { i, j }) => { const v = at(s, i, j); return typeof v === 'number' ? t + v : t; }, 0);
  },
  AVERAGEIF: (args) => {
    const a = argArea(args, 0); if (isErr(a)) return a;
    const test = criterion(arg(args, 1));
    const s = args.length > 2 ? argArea(args, 2) : a; if (isErr(s)) return s;
    let t = 0, n = 0; const R = boundedRows(a);
    for (let i = 0; i < R; i++) for (let j = 0; j < cols(a); j++) if (test(at(a, i, j))) { const v = at(s, i, j); if (typeof v === 'number') { t += v; n++; } }
    return n ? t / n : E.div0;
  },
  AVERAGEIFS: (args) => {
    const s = argArea(args, 0); if (isErr(s)) return s;
    const m = matchAll(args, 1); if (isErr(m)) return m;
    const xs = m.map(({ i, j }) => at(s, i, j)).filter((v): v is number => typeof v === 'number');
    return xs.length ? xs.reduce((a, b) => a + b, 0) / xs.length : E.div0;
  },
  MAXIFS: (args) => {
    const s = argArea(args, 0); if (isErr(s)) return s;
    const m = matchAll(args, 1); if (isErr(m)) return m;
    const xs = m.map(({ i, j }) => at(s, i, j)).filter((v): v is number => typeof v === 'number');
    return xs.length ? Math.max(...xs) : 0;
  },
  MINIFS: (args) => {
    const s = argArea(args, 0); if (isErr(s)) return s;
    const m = matchAll(args, 1); if (isErr(m)) return m;
    const xs = m.map(({ i, j }) => at(s, i, j)).filter((v): v is number => typeof v === 'number');
    return xs.length ? Math.min(...xs) : 0;
  },
  SUMPRODUCT: (args) => {
    const ms = args.map((a) => { const v = a.get(); return v instanceof Area ? v.matrix() : Array.isArray(v) ? v : [[scalar(v)]]; });
    if (!ms.length) return E.value;
    const R = ms[0].length, C = ms[0][0]?.length ?? 0;
    if (ms.some((m) => m.length !== R || (m[0]?.length ?? 0) !== C)) return E.value;
    let t = 0;
    for (let i = 0; i < R; i++) for (let j = 0; j < C; j++) {
      let p = 1;
      for (const m of ms) { const v = m[i][j]; if (isErr(v)) return v; p *= typeof v === 'number' ? v : typeof v === 'boolean' ? (v ? 1 : 0) : 0; }
      t += p;
    }
    return t;
  },
  LARGE: (args) => { const xs = numbers([args[0]]); const k = argNum(args, 1); if (isErr(xs)) return xs; if (isErr(k)) return k; const s = [...xs].sort((a, b) => b - a); return s[Math.ceil(k) - 1] ?? E.num; },
  SMALL: (args) => { const xs = numbers([args[0]]); const k = argNum(args, 1); if (isErr(xs)) return xs; if (isErr(k)) return k; const s = [...xs].sort((a, b) => a - b); return s[Math.ceil(k) - 1] ?? E.num; },
  PERCENTILE: (args) => { const xs = numbers([args[0]]); const p = argNum(args, 1); if (isErr(xs)) return xs; if (isErr(p)) return p; return percentile(xs, p); },
  QUARTILE: (args) => { const xs = numbers([args[0]]); const q = argNum(args, 1); if (isErr(xs)) return xs; if (isErr(q)) return q; return percentile(xs, Math.floor(q) / 4); },
  RANK: (args) => FUNCS['RANK.EQ'](args, null as unknown as Engine),
  'RANK.EQ': (args) => {
    const x = argNum(args, 0); if (isErr(x)) return x;
    const xs = numbers([args[1]]); if (isErr(xs)) return xs;
    const asc = argNum(args, 2, 0);
    if (!xs.includes(x)) return E.na;
    return 1 + xs.filter((y) => (asc ? y < x : y > x)).length;
  },
  SUBTOTAL: (args, e) => {
    const code = argNum(args, 0); if (isErr(code)) return code;
    const map: Record<number, string> = { 1: 'AVERAGE', 2: 'COUNT', 3: 'COUNTA', 4: 'MAX', 5: 'MIN', 6: 'PRODUCT', 7: 'STDEV', 8: 'STDEVP', 9: 'SUM', 10: 'VAR', 11: 'VAR.P' };
    const f = map[code % 100]; return f ? FUNCS[f](args.slice(1), e) : E.value;
  },

  // Logique
  IF: (args) => { const c = bool(arg(args, 0)); if (isErr(c)) return c; return c ? (args[1] ? args[1].get() : true) : args.length > 2 ? args[2].get() : false; },
  IFS: (args) => { for (let i = 0; i + 1 < args.length; i += 2) { const c = bool(arg(args, i)); if (isErr(c)) return c; if (c) return args[i + 1].get(); } return E.na; },
  IFERROR: (args) => { const v = args[0].get(); if (Array.isArray(v)) return v.map((l) => l.map((x) => (isErr(x) ? scalar(args[1]?.get() ?? 0) : x))); const s = scalar(v); return isErr(s) ? args[1]?.get() ?? 0 : v; },
  IFNA: (args) => { const v = args[0].get(); const s = scalar(v); return isErr(s) && s.code === '#N/A' ? args[1]?.get() ?? 0 : v; },
  SWITCH: (args) => {
    const v = arg(args, 0);
    let i = 1;
    for (; i + 1 < args.length; i += 2) if (compare(arg(args, i), v) === 0) return args[i + 1].get();
    return i < args.length ? args[i].get() : E.na;
  },
  AND: (args) => { let r = true; for (const x of flat(args)) { const v = x !== null && typeof x === 'object' && 'direct' in x ? x.direct : x; if (v === null || typeof v === 'string' && !(x !== null && typeof x === 'object' && 'direct' in x)) continue; const b = bool(v); if (isErr(b)) return b; r &&= b; } return r; },
  OR: (args) => { let r = false; for (const x of flat(args)) { const v = x !== null && typeof x === 'object' && 'direct' in x ? x.direct : x; if (v === null || typeof v === 'string' && !(x !== null && typeof x === 'object' && 'direct' in x)) continue; const b = bool(v); if (isErr(b)) return b; r ||= b; } return r; },
  XOR: (args) => { let r = false; for (const x of flat(args)) { const v = x !== null && typeof x === 'object' && 'direct' in x ? x.direct : x; if (v === null || typeof v === 'string') continue; const b = bool(v); if (isErr(b)) return b; if (b) r = !r; } return r; },
  NOT: (args) => { const b = bool(arg(args, 0)); return isErr(b) ? b : !b; },
  TRUE: () => true,
  FALSE: () => false,

  // Mathématiques
  ROUND: (args) => { const x = argNum(args, 0), d = argNum(args, 1); return isErr(x) ? x : isErr(d) ? d : round(x, Math.trunc(d)); },
  ROUNDUP: (args) => { const x = argNum(args, 0), d = argNum(args, 1); if (isErr(x)) return x; if (isErr(d)) return d; const f = 10 ** Math.trunc(d); return Math.sign(x) * Math.ceil(round(Math.abs(x) * f, 9)) / f; },
  ROUNDDOWN: (args) => { const x = argNum(args, 0), d = argNum(args, 1); if (isErr(x)) return x; if (isErr(d)) return d; const f = 10 ** Math.trunc(d); return Math.sign(x) * Math.floor(round(Math.abs(x) * f, 9)) / f; },
  MROUND: (args) => { const x = argNum(args, 0), m = argNum(args, 1); if (isErr(x)) return x; if (isErr(m)) return m; if (m === 0) return 0; if (x * m < 0) return E.num; return round(Math.round(x / m) * m, 10); },
  CEILING: (args) => { const x = argNum(args, 0), m = argNum(args, 1, 1); if (isErr(x)) return x; if (isErr(m)) return m; return m === 0 ? 0 : round(Math.ceil(x / m) * m, 10); },
  FLOOR: (args) => { const x = argNum(args, 0), m = argNum(args, 1, 1); if (isErr(x)) return x; if (isErr(m)) return m; return m === 0 ? E.div0 : round(Math.floor(x / m) * m, 10); },
  INT: mathFn(Math.floor),
  TRUNC: (args) => { const x = argNum(args, 0), d = argNum(args, 1, 0); if (isErr(x)) return x; if (isErr(d)) return d; const f = 10 ** Math.trunc(d); return Math.trunc(x * f) / f; },
  ABS: mathFn(Math.abs), SIGN: mathFn(Math.sign), SQRT: (args) => { const x = argNum(args, 0); return isErr(x) ? x : x < 0 ? E.num : Math.sqrt(x); },
  EXP: mathFn(Math.exp), LN: (args) => { const x = argNum(args, 0); return isErr(x) ? x : x <= 0 ? E.num : Math.log(x); },
  LOG10: (args) => { const x = argNum(args, 0); return isErr(x) ? x : x <= 0 ? E.num : Math.log10(x); },
  LOG: (args) => { const x = argNum(args, 0), b = argNum(args, 1, 10); if (isErr(x)) return x; if (isErr(b)) return b; return x <= 0 || b <= 0 || b === 1 ? E.num : Math.log(x) / Math.log(b); },
  POWER: (args) => { const x = argNum(args, 0), y = argNum(args, 1); if (isErr(x)) return x; if (isErr(y)) return y; return ok(x ** y); },
  MOD: (args) => { const x = argNum(args, 0), y = argNum(args, 1); if (isErr(x)) return x; if (isErr(y)) return y; return y === 0 ? E.div0 : round(x - y * Math.floor(x / y), 12); },
  QUOTIENT: (args) => { const x = argNum(args, 0), y = argNum(args, 1); if (isErr(x)) return x; if (isErr(y)) return y; return y === 0 ? E.div0 : Math.trunc(x / y); },
  EVEN: mathFn((x) => { const c = Math.ceil(Math.abs(x)); return Math.sign(x || 1) * (c % 2 ? c + 1 : c); }),
  ODD: mathFn((x) => { const c = Math.ceil(Math.abs(x)); return Math.sign(x || 1) * (c % 2 ? c : c + 1); }),
  FACT: mathFn((x) => { let f = 1; for (let i = 2; i <= Math.floor(x); i++) f *= i; return x < 0 ? NaN : f; }),
  GCD: agg((xs) => xs.reduce((a, b) => { a = Math.floor(a); b = Math.floor(b); while (b) [a, b] = [b, a % b]; return a; }, 0)),
  LCM: agg((xs) => xs.reduce((a, b) => { const g = (x: number, y: number): number => (y ? g(y, x % y) : x); return a && b ? (a * b) / g(a, b) : 0; }, 1)),
  PI: () => Math.PI,
  RAND: () => Math.random(),
  RANDBETWEEN: (args) => { const a = argNum(args, 0), b = argNum(args, 1); if (isErr(a)) return a; if (isErr(b)) return b; return Math.ceil(a) + Math.floor(Math.random() * (Math.floor(b) - Math.ceil(a) + 1)); },

  // Texte
  CONCATENATE: (args) => { let s = ''; for (let i = 0; i < args.length; i++) { const t = argText(args, i); if (isErr(t)) return t; s += t; } return s; },
  CONCAT: (args) => { let s = ''; for (const x of flat(args)) { const v = x !== null && typeof x === 'object' && 'direct' in x ? x.direct : x; const t = text(v); if (isErr(t)) return t; s += t; } return s; },
  TEXTJOIN: (args) => {
    const sep = argText(args, 0); if (isErr(sep)) return sep;
    const skip = bool(arg(args, 1)); if (isErr(skip)) return skip;
    const parts: string[] = [];
    for (const x of flat(args.slice(2))) { const v = x !== null && typeof x === 'object' && 'direct' in x ? x.direct : x; const t = text(v); if (isErr(t)) return t; if (!skip || t !== '') parts.push(t); }
    return parts.join(sep);
  },
  LEFT: textFn((s, a) => { const n = argNum(a, 1, 1); return isErr(n) ? n : n < 0 ? E.value : s.slice(0, n); }),
  RIGHT: textFn((s, a) => { const n = argNum(a, 1, 1); return isErr(n) ? n : n < 0 ? E.value : n === 0 ? '' : s.slice(-n); }),
  MID: textFn((s, a) => { const p = argNum(a, 1), n = argNum(a, 2); if (isErr(p)) return p; if (isErr(n)) return n; return p < 1 || n < 0 ? E.value : s.substr(p - 1, n); }),
  LEN: textFn((s) => s.length),
  UPPER: textFn((s) => s.toLocaleUpperCase('fr')),
  LOWER: textFn((s) => s.toLocaleLowerCase('fr')),
  PROPER: textFn((s) => s.toLocaleLowerCase('fr').replace(/(^|[^\p{L}])(\p{L})/gu, (_m, a, b) => a + b.toLocaleUpperCase('fr'))),
  TRIM: textFn((s) => s.replace(/ +/g, ' ').trim()),
  CLEAN: textFn((s) => s.replace(/[\x00-\x1f]/g, '')),
  REPT: textFn((s, a) => { const n = argNum(a, 1); return isErr(n) ? n : n < 0 ? E.value : s.repeat(Math.floor(n)); }),
  EXACT: (args) => { const a = argText(args, 0), b = argText(args, 1); return isErr(a) ? a : isErr(b) ? b : a === b; },
  SUBSTITUTE: textFn((s, a) => {
    const from = argText(a, 1), to = argText(a, 2); if (isErr(from)) return from; if (isErr(to)) return to;
    if (from === '') return s;
    if (a.length > 3) { const k = argNum(a, 3); if (isErr(k)) return k; let i = -1; for (let n = 0; n < k; n++) { i = s.indexOf(from, i + 1); if (i < 0) return s; } return s.slice(0, i) + to + s.slice(i + from.length); }
    return s.split(from).join(to);
  }),
  REPLACE: textFn((s, a) => { const p = argNum(a, 1), n = argNum(a, 2), t = argText(a, 3); if (isErr(p)) return p; if (isErr(n)) return n; if (isErr(t)) return t; return s.slice(0, p - 1) + t + s.slice(p - 1 + n); }),
  FIND: (args) => { const f = argText(args, 0), s = argText(args, 1), p = argNum(args, 2, 1); if (isErr(f)) return f; if (isErr(s)) return s; if (isErr(p)) return p; const i = s.indexOf(f, p - 1); return i < 0 ? E.value : i + 1; },
  SEARCH: (args) => {
    const f = argText(args, 0), s = argText(args, 1), p = argNum(args, 2, 1); if (isErr(f)) return f; if (isErr(s)) return s; if (isErr(p)) return p;
    const re = new RegExp(f.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.'), 'i');
    const m = re.exec(s.slice(p - 1)); return m ? m.index + p : E.value;
  },
  TEXT: (args) => { const v = arg(args, 0); const f = argText(args, 1); if (isErr(f)) return f; if (isErr(v)) return v; const n = typeof v === 'string' ? num(v) : v; return formatValue(isErr(n) ? v : n, localFormatToEn(f)).text; },
  FIXED: (args) => { const x = argNum(args, 0), d = argNum(args, 1, 2); if (isErr(x)) return x; if (isErr(d)) return d; const noSep = bool(arg(args, 2)); return formatValue(round(x, d), (noSep === true ? '0' : '#,##0') + (d > 0 ? '.' + '0'.repeat(d) : '')).text; },
  VALUE: (args) => { const v = arg(args, 0); if (typeof v === 'number') return v; const n = num(v); return n; },
  DATEVALUE: (args) => { const v = argText(args, 0); if (isErr(v)) return v; const p = parseInput(v); return typeof p.v === 'number' ? Math.floor(p.v) : E.value; },
  CHAR: (args) => { const n = argNum(args, 0); return isErr(n) ? n : String.fromCharCode(n); },
  CODE: textFn((s) => (s ? s.charCodeAt(0) : E.value)),
  N: (args) => { const v = arg(args, 0); return typeof v === 'number' ? v : typeof v === 'boolean' ? (v ? 1 : 0) : isErr(v) ? v : 0; },
  T: (args) => { const v = arg(args, 0); return typeof v === 'string' ? v : ''; },

  // Dates et heures
  TODAY: () => todaySerial(),
  NOW: () => nowSerial(),
  DATE: (args) => {
    const y = argNum(args, 0), m = argNum(args, 1), d = argNum(args, 2); if (isErr(y)) return y; if (isErr(m)) return m; if (isErr(d)) return d;
    const yy = y < 1900 ? y + 1900 : y;
    const s = (Date.UTC(yy, m - 1, d) - Date.UTC(1899, 11, 30)) / 86_400_000;
    return s < 0 ? E.num : s;
  },
  TIME: (args) => { const h = argNum(args, 0), m = argNum(args, 1), s = argNum(args, 2); if (isErr(h)) return h; if (isErr(m)) return m; if (isErr(s)) return s; return ((h * 3600 + m * 60 + s) / 86400) % 1; },
  YEAR: dateFn((p) => p.y), MONTH: dateFn((p) => p.m), DAY: dateFn((p) => p.d), HOUR: dateFn((p) => p.H), MINUTE: dateFn((p) => p.M), SECOND: dateFn((p) => p.S),
  WEEKDAY: (args) => {
    const x = argNum(args, 0), t = argNum(args, 1, 1); if (isErr(x)) return x; if (isErr(t)) return t;
    const wd = serialToParts(x).wd;
    return t === 2 ? (wd + 6) % 7 + 1 : t === 3 ? (wd + 6) % 7 : wd + 1;
  },
  ISOWEEKNUM: (args) => {
    const x = argNum(args, 0); if (isErr(x)) return x;
    const d = new Date(Date.UTC(1899, 11, 30) + Math.floor(x) * 86_400_000);
    const day = (d.getUTCDay() + 6) % 7; d.setUTCDate(d.getUTCDate() - day + 3);
    const first = new Date(Date.UTC(d.getUTCFullYear(), 0, 4));
    return 1 + Math.round(((d.getTime() - first.getTime()) / 86_400_000 - 3 + ((first.getUTCDay() + 6) % 7)) / 7);
  },
  WEEKNUM: (args) => {
    const x = argNum(args, 0), t = argNum(args, 1, 1); if (isErr(x)) return x; if (isErr(t)) return t;
    if (t === 21) return FUNCS.ISOWEEKNUM(args, null as unknown as Engine);
    const p = serialToParts(x); const jan1 = dateToSerial(p.y, 1, 1); const off = t === 2 ? (serialToParts(jan1).wd + 6) % 7 : serialToParts(jan1).wd;
    return Math.floor((Math.floor(x) - jan1 + off) / 7) + 1;
  },
  EDATE: (args) => { const x = argNum(args, 0), m = argNum(args, 1); if (isErr(x)) return x; if (isErr(m)) return m; return addMonths(x, Math.trunc(m)); },
  EOMONTH: (args) => { const x = argNum(args, 0), m = argNum(args, 1); if (isErr(x)) return x; if (isErr(m)) return m; const p = serialToParts(x); return dateToSerial(p.y, p.m + Math.trunc(m) + 1, 1) - 1; },
  DAYS: (args) => { const a = argNum(args, 0), b = argNum(args, 1); if (isErr(a)) return a; if (isErr(b)) return b; return Math.floor(a) - Math.floor(b); },
  DATEDIF: (args) => {
    const a = argNum(args, 0), b = argNum(args, 1), u = argText(args, 2); if (isErr(a)) return a; if (isErr(b)) return b; if (isErr(u)) return u;
    if (a > b) return E.num;
    const p = serialToParts(a), q = serialToParts(b);
    let months = (q.y - p.y) * 12 + q.m - p.m; if (q.d < p.d) months--;
    switch (u.toUpperCase()) {
      case 'D': return Math.floor(b) - Math.floor(a);
      case 'M': return months;
      case 'Y': return Math.floor(months / 12);
      case 'YM': return months % 12;
      case 'MD': return q.d >= p.d ? q.d - p.d : Math.floor(b) - addMonths(a, months);
      case 'YD': { let s = dateToSerial(q.y, p.m, p.d); if (s > b) s = dateToSerial(q.y - 1, p.m, p.d); return Math.floor(b) - s; }
      default: return E.num;
    }
  },
  YEARFRAC: (args) => { const a = argNum(args, 0), b = argNum(args, 1); if (isErr(a)) return a; if (isErr(b)) return b; return Math.abs(b - a) / 365.25; },
  NETWORKDAYS: (args) => { const a = argNum(args, 0), b = argNum(args, 1); if (isErr(a)) return a; if (isErr(b)) return b; return workdays(a, b, holidaysOf(args, 2)); },
  WORKDAY: (args) => {
    const a = argNum(args, 0), n = argNum(args, 1); if (isErr(a)) return a; if (isErr(n)) return n;
    const hol = holidaysOf(args, 2); let d = Math.floor(a), left = Math.trunc(n); const step = left >= 0 ? 1 : -1;
    while (left !== 0) { d += step; const wd = serialToParts(d).wd; if (wd !== 0 && wd !== 6 && !hol.has(d)) left -= step; }
    return d;
  },

  // Recherche
  VLOOKUP: (args) => {
    const needle = arg(args, 0); if (isErr(needle)) return needle;
    const t = argArea(args, 1); if (isErr(t)) return t;
    const col = argNum(args, 2); if (isErr(col)) return col;
    const approx = args.length > 3 ? bool(arg(args, 3)) : true; if (isErr(approx)) return approx;
    if (col < 1 || col > cols(t)) return E.ref;
    const R = boundedRows(t);
    const list = Array.from({ length: R }, (_, i) => at(t, i, 0));
    const i = lookupIndex(needle, list, approx ? 1 : 0);
    return i < 0 ? E.na : at(t, i, col - 1);
  },
  HLOOKUP: (args) => {
    const needle = arg(args, 0); if (isErr(needle)) return needle;
    const t = argArea(args, 1); if (isErr(t)) return t;
    const row = argNum(args, 2); if (isErr(row)) return row;
    const approx = args.length > 3 ? bool(arg(args, 3)) : true; if (isErr(approx)) return approx;
    if (row < 1 || row > rows(t)) return E.ref;
    const list = Array.from({ length: cols(t) }, (_, j) => at(t, 0, j));
    const j = lookupIndex(needle, list, approx ? 1 : 0);
    return j < 0 ? E.na : at(t, row - 1, j);
  },
  XLOOKUP: (args) => {
    const needle = arg(args, 0); if (isErr(needle)) return needle;
    const look = argArea(args, 1); if (isErr(look)) return look;
    const ret = argArea(args, 2); if (isErr(ret)) return ret;
    const mode = argNum(args, 4, 0); if (isErr(mode)) return mode;
    const vertical = cols(look) === 1;
    const n = vertical ? boundedRows(look) : cols(look);
    const list = Array.from({ length: n }, (_, k) => (vertical ? at(look, k, 0) : at(look, 0, k)));
    let i = lookupIndex(needle, list, 0);
    if (i < 0 && (mode === -1 || mode === 1)) {
      let best = -1;
      list.forEach((v, k) => { if (typeof v !== typeof needle) return; const c = compare(v, needle); if (mode === -1 ? c < 0 && (best < 0 || compare(v, list[best]) > 0) : c > 0 && (best < 0 || compare(v, list[best]) < 0)) best = k; });
      i = best;
    }
    if (i < 0) return args.length > 3 && args[3].node.k !== 'missing' ? args[3].get() : E.na;
    return vertical ? at(ret, i, 0) : at(ret, 0, i);
  },
  LOOKUP: (args) => {
    const needle = arg(args, 0); if (isErr(needle)) return needle;
    const look = argArea(args, 1); if (isErr(look)) return look;
    const ret = args.length > 2 ? argArea(args, 2) : look; if (isErr(ret)) return ret;
    const vertical = rows(look) >= cols(look);
    const n = vertical ? boundedRows(look) : cols(look);
    const list = Array.from({ length: n }, (_, k) => (vertical ? at(look, k, 0) : at(look, 0, k)));
    const i = lookupIndex(needle, list, 1);
    if (i < 0) return E.na;
    return rows(ret) >= cols(ret) ? at(ret, i, cols(ret) - 1) : at(ret, rows(ret) - 1, i);
  },
  MATCH: (args) => {
    const needle = arg(args, 0); if (isErr(needle)) return needle;
    const a = argArea(args, 1); if (isErr(a)) return a;
    const mode = argNum(args, 2, 1); if (isErr(mode)) return mode;
    const vertical = cols(a) === 1;
    const n = vertical ? boundedRows(a) : cols(a);
    const list = Array.from({ length: n }, (_, k) => (vertical ? at(a, k, 0) : at(a, 0, k)));
    const i = lookupIndex(needle, list, Math.sign(mode));
    return i < 0 ? E.na : i + 1;
  },
  INDEX: (args, e) => {
    const a = argArea(args, 0); if (isErr(a)) return a;
    let r = argNum(args, 1, 0), c = argNum(args, 2, 0); if (isErr(r)) return r; if (isErr(c)) return c;
    if (rows(a) === 1 && args.length === 2) { c = r; r = 1; }
    if (r < 0 || c < 0 || r > rows(a) || c > cols(a)) return E.ref;
    if (a instanceof Area) {
      if (r === 0 && c === 0) return a;
      if (r === 0) return e.areaFromRef(a.sheet, a.r1, a.c1 + c - 1, a.r2, a.c1 + c - 1);
      if (c === 0) return cols(a) === 1 ? a.at(r - 1, 0) : e.areaFromRef(a.sheet, a.r1 + r - 1, a.c1, a.r1 + r - 1, a.c2);
      return e.areaFromRef(a.sheet, a.r1 + r - 1, a.c1 + c - 1, a.r1 + r - 1, a.c1 + c - 1);
    }
    return at(a, Math.max(0, r - 1), Math.max(0, c - 1));
  },
  CHOOSE: (args) => { const i = argNum(args, 0); if (isErr(i)) return i; return i >= 1 && i < args.length ? args[Math.floor(i)].get() : E.value; },
  ROW: (args, e) => { const v = args[0]?.get(); return v instanceof Area ? v.r1 + 1 : e.where().r + 1; },
  COLUMN: (args, e) => { const v = args[0]?.get(); return v instanceof Area ? v.c1 + 1 : e.where().c + 1; },
  ROWS: (args) => { const a = argArea(args, 0); return isErr(a) ? a : rows(a); },
  COLUMNS: (args) => { const a = argArea(args, 0); return isErr(a) ? a : cols(a); },
  OFFSET: (args, e) => {
    const v = args[0]?.get(); if (!(v instanceof Area)) return E.value;
    const dr = argNum(args, 1), dc = argNum(args, 2); if (isErr(dr)) return dr; if (isErr(dc)) return dc;
    const hgt = argNum(args, 3, v.rows), wid = argNum(args, 4, v.cols); if (isErr(hgt)) return hgt; if (isErr(wid)) return wid;
    const r1 = v.r1 + dr, c1 = v.c1 + dc;
    if (r1 < 0 || c1 < 0 || hgt < 1 || wid < 1 || r1 + hgt - 1 > MAX_ROW || c1 + wid - 1 > MAX_COL) return E.ref;
    return e.areaFromRef(v.sheet, r1, c1, r1 + hgt - 1, c1 + wid - 1);
  },
  INDIRECT: (args, e) => {
    const s = argText(args, 0); if (isErr(s)) return s;
    try { const n = parse(s, 'en'); return n.k === 'ref' || n.k === 'range' ? e.ev(n) : E.ref; } catch { try { const n = parse(s, 'fr'); return n.k === 'ref' || n.k === 'range' ? e.ev(n) : E.ref; } catch { return E.ref; } }
  },
  LET: (args, e) => e.let(args),
  FILTER: (args) => {
    const a = argArea(args, 0), k = argArea(args, 1);
    if (isErr(a)) return a;
    if (isErr(k)) return k;
    const byRow = rows(k) > 1 || (cols(k) === 1 && rows(a) === 1);
    const R = byRow ? Math.min(boundedRows(a), rows(a)) : rows(a), C = cols(a);
    if (byRow ? cols(k) !== 1 : rows(k) !== 1 || cols(k) !== C) return E.value;
    const keep: number[] = [];
    for (let i = 0; i < (byRow ? R : C); i++) {
      const t = byRow ? at(k, i, 0) : at(k, 0, i);
      if (isErr(t)) return t;
      if (t === true || (typeof t === 'number' && t !== 0)) keep.push(i);
    }
    if (!keep.length) return args.length > 2 && args[2].node.k !== 'missing' ? args[2].get() : E.calc;
    return byRow ? keep.map((i) => Array.from({ length: C }, (_, j) => at(a, i, j))) : Array.from({ length: R }, (_, i) => keep.map((j) => at(a, i, j)));
  },
  UNIQUE: (args) => {
    const a = argArea(args, 0);
    if (isErr(a)) return a;
    const byCol = bool(arg(args, 1)) === true, once = bool(arg(args, 2)) === true;
    const R = byCol ? rows(a) : boundedRows(a), C = cols(a);
    const lines = byCol ? Array.from({ length: C }, (_, j) => Array.from({ length: R }, (_, i) => at(a, i, j))) : Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => at(a, i, j)));
    const count = new Map<string, { line: Scalar[]; n: number }>();
    for (const line of lines) {
      const k = JSON.stringify(line.map((v) => (typeof v === 'string' ? 's' + v.toLowerCase() : isErr(v) ? v.code : v)));
      const e = count.get(k);
      if (e) e.n++; else count.set(k, { line, n: 1 });
    }
    const out = [...count.values()].filter((x) => !once || x.n === 1).map((x) => x.line);
    if (!out.length) return E.calc;
    return byCol ? Array.from({ length: R }, (_, i) => out.map((l) => l[i])) : out;
  },
  SORT: (args) => {
    const a = argArea(args, 0);
    if (isErr(a)) return a;
    const index = argNum(args, 1, 1), order = argNum(args, 2, 1), byCol = bool(arg(args, 3)) === true;
    if (isErr(index)) return index;
    if (isErr(order)) return order;
    const R = byCol ? rows(a) : boundedRows(a), C = cols(a);
    if (index < 1 || index > (byCol ? R : C) || (order !== 1 && order !== -1)) return E.value;
    const lines = byCol ? Array.from({ length: C }, (_, j) => Array.from({ length: R }, (_, i) => at(a, i, j))) : Array.from({ length: R }, (_, i) => Array.from({ length: C }, (_, j) => at(a, i, j)));
    sortLines(lines, [{ key: (l) => l[index - 1], dir: order }]);
    return byCol ? Array.from({ length: R }, (_, i) => lines.map((l) => l[i])) : lines;
  },
  SORTBY: (args) => {
    const a = argArea(args, 0);
    if (isErr(a)) return a;
    const R = boundedRows(a), C = cols(a);
    const lines = Array.from({ length: R }, (_, i) => ({ i, line: Array.from({ length: C }, (_, j) => at(a, i, j)) }));
    const keys: { key: (l: { i: number }) => Scalar; dir: number }[] = [];
    for (let k = 1; k < args.length; k += 2) {
      const by = argArea(args, k), dir = argNum(args, k + 1, 1);
      if (isErr(by)) return by;
      if (isErr(dir)) return dir;
      if (rows(by) !== rows(a)) return E.value;
      keys.push({ key: (l) => at(by, l.i, 0), dir: dir === -1 ? -1 : 1 });
    }
    if (!keys.length) return E.value;
    sortLines(lines, keys);
    return lines.map((l) => l.line);
  },
  SEQUENCE: (args) => {
    const R = argNum(args, 0, 1), C = argNum(args, 1, 1), start = argNum(args, 2, 1), step = argNum(args, 3, 1);
    for (const x of [R, C, start, step]) if (isErr(x)) return x;
    const [r, c, a, d] = [Math.floor(R as number), Math.floor(C as number), start as number, step as number];
    if (r < 1 || c < 1 || r * c > 1_000_000) return E.calc;
    return Array.from({ length: r }, (_, i) => Array.from({ length: c }, (_, j) => a + (i * c + j) * d));
  },
  ANCHORARRAY: (args, e) => {
    const v = args[0]?.get();
    if (!(v instanceof Area)) return E.ref;
    const first = v.at(0, 0), g = e.spillOf(v.sheet, v.r1, v.c1);
    return g ? e.areaFromRef(v.sheet, g.r1, g.c1, g.r2, g.c2) : isErr(first) ? first : E.ref;
  },
  TRANSPOSE: (args) => { const a = argArea(args, 0); if (isErr(a)) return a; return Array.from({ length: cols(a) }, (_, j) => Array.from({ length: rows(a) }, (_, i) => at(a, i, j))); },

  // Informations
  ISBLANK: (args) => arg(args, 0) === null,
  ISNUMBER: (args) => typeof arg(args, 0) === 'number',
  ISTEXT: (args) => typeof arg(args, 0) === 'string',
  ISNONTEXT: (args) => typeof arg(args, 0) !== 'string',
  ISLOGICAL: (args) => typeof arg(args, 0) === 'boolean',
  ISERROR: (args) => isErr(arg(args, 0)),
  ISERR: (args) => { const v = arg(args, 0); return isErr(v) && v.code !== '#N/A'; },
  ISNA: (args) => { const v = arg(args, 0); return isErr(v) && v.code === '#N/A'; },
  ISEVEN: (args) => { const x = argNum(args, 0); return isErr(x) ? x : Math.floor(Math.abs(x)) % 2 === 0; },
  ISODD: (args) => { const x = argNum(args, 0); return isErr(x) ? x : Math.floor(Math.abs(x)) % 2 === 1; },
  ISFORMULA: (args) => { const v = args[0]?.get(); return v instanceof Area ? v.sheet.get(v.r1, v.c1)?.f !== undefined : false; },
  NA: () => E.na,
  TYPE: (args) => { const v = arg(args, 0); return typeof v === 'number' || v === null ? 1 : typeof v === 'string' ? 2 : typeof v === 'boolean' ? 4 : 16; },

  // Finances
  PMT: (args) => { const r = argNum(args, 0), n = argNum(args, 1), pv = argNum(args, 2), fv = argNum(args, 3, 0), t = argNum(args, 4, 0); for (const x of [r, n, pv, fv, t]) if (isErr(x)) return x; return n === 0 ? E.num : ok(pmt(r as number, n as number, pv as number, fv as number, t as number)); },
  FV: (args) => {
    const r = argNum(args, 0), n = argNum(args, 1), p = argNum(args, 2), pv = argNum(args, 3, 0), t = argNum(args, 4, 0); for (const x of [r, n, p, pv, t]) if (isErr(x)) return x;
    const [R, N, P, PV, T] = [r, n, p, pv, t] as number[];
    if (R === 0) return -(PV + P * N);
    const f = (1 + R) ** N; return ok(-(PV * f + P * (1 + R * T) * (f - 1) / R));
  },
  PV: (args) => {
    const r = argNum(args, 0), n = argNum(args, 1), p = argNum(args, 2), fv = argNum(args, 3, 0), t = argNum(args, 4, 0); for (const x of [r, n, p, fv, t]) if (isErr(x)) return x;
    const [R, N, P, FV, T] = [r, n, p, fv, t] as number[];
    if (R === 0) return -(FV + P * N);
    const f = (1 + R) ** N; return ok(-(FV + P * (1 + R * T) * (f - 1) / R) / f);
  },
  NPER: (args) => {
    const r = argNum(args, 0), p = argNum(args, 1), pv = argNum(args, 2), fv = argNum(args, 3, 0), t = argNum(args, 4, 0); for (const x of [r, p, pv, fv, t]) if (isErr(x)) return x;
    const [R, P, PV, FV, T] = [r, p, pv, fv, t] as number[];
    if (R === 0) return P === 0 ? E.num : -(PV + FV) / P;
    const z = P * (1 + R * T) / R; return ok(Math.log((z - FV) / (z + PV)) / Math.log(1 + R));
  },
  RATE: (args) => {
    const n = argNum(args, 0), p = argNum(args, 1), pv = argNum(args, 2), fv = argNum(args, 3, 0), t = argNum(args, 4, 0), g = argNum(args, 5, 0.1);
    for (const x of [n, p, pv, fv, t, g]) if (isErr(x)) return x;
    const [N, P, PV, FV, T] = [n, p, pv, fv, t] as number[];
    let r = g as number;
    const f = (x: number) => (x === 0 ? PV + P * N + FV : PV * (1 + x) ** N + P * (1 + x * T) * ((1 + x) ** N - 1) / x + FV);
    for (let k = 0; k < 100; k++) {
      const y = f(r), d = (f(r + 1e-7) - y) / 1e-7;
      if (!d) break;
      const nr = r - y / d;
      if (Math.abs(nr - r) < 1e-10) return nr;
      r = nr;
    }
    return E.num;
  },
  NPV: (args) => { const r = argNum(args, 0); if (isErr(r)) return r; const xs = numbers(args.slice(1)); if (isErr(xs)) return xs; return xs.reduce((s, x, i) => s + x / (1 + r) ** (i + 1), 0); },
  IPMT: (args) => {
    const r = argNum(args, 0), per = argNum(args, 1), n = argNum(args, 2), pv = argNum(args, 3), fv = argNum(args, 4, 0); for (const x of [r, per, n, pv, fv]) if (isErr(x)) return x;
    const [R, PER, N, PV, FV] = [r, per, n, pv, fv] as number[];
    const p = pmt(R, N, PV, FV);
    const bal = PV * (1 + R) ** (PER - 1) + p * ((1 + R) ** (PER - 1) - 1) / R;
    return ok(-bal * R);
  },
  PPMT: (args, e) => {
    const p = FUNCS.PMT([args[0], args[2], args[3], ...(args[4] ? [args[4]] : [])], e);
    const i = FUNCS.IPMT(args, e);
    return typeof p === 'number' && typeof i === 'number' ? p - i : E.num;
  },
};
FUNCS.STDEVA = FUNCS.STDEV;
/** Noms anglais des fonctions disponibles (pour la saisie semi-automatique). */
export const FUNCTION_NAMES = Object.keys(FUNCS).filter((n) => n !== 'ANCHORARRAY');
