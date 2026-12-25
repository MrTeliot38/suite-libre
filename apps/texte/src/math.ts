// Équations : écriture de type LaTeX, affichage MathML, formats Word (OMML) et OpenDocument (MathML).
// SPDX-License-Identifier: MPL-2.0

export type M =
  | { t: 'row'; c: M[] }
  | { t: 'i' | 'n' | 'o' | 'text' | 'fn'; v: string }
  | { t: 'frac'; a: M; b: M; bar?: boolean }
  | { t: 'root'; x: M; n?: M }
  | { t: 'script'; base: M; sub?: M; sup?: M }
  | { t: 'big'; v: string; sub?: M; sup?: M }
  | { t: 'delim'; open: string; close: string; x: M }
  | { t: 'matrix'; rows: M[][] }
  | { t: 'accent'; ch: string; x: M };

const SYMBOLS: Record<string, string> = {
  alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', epsilon: 'ϵ', varepsilon: 'ε', zeta: 'ζ', eta: 'η', theta: 'θ', vartheta: 'ϑ', iota: 'ι', kappa: 'κ', lambda: 'λ', mu: 'μ', nu: 'ν', xi: 'ξ',
  pi: 'π', rho: 'ρ', sigma: 'σ', tau: 'τ', upsilon: 'υ', phi: 'ϕ', varphi: 'φ', chi: 'χ', psi: 'ψ', omega: 'ω',
  Gamma: 'Γ', Delta: 'Δ', Theta: 'Θ', Lambda: 'Λ', Xi: 'Ξ', Pi: 'Π', Sigma: 'Σ', Phi: 'Φ', Psi: 'Ψ', Omega: 'Ω', infty: '∞', partial: '∂', nabla: '∇', ell: 'ℓ', hbar: 'ℏ', emptyset: '∅', degree: '°',
};
const OPS: Record<string, string> = {
  times: '×', div: '÷', cdot: '⋅', pm: '±', mp: '∓', ast: '∗', circ: '∘', leq: '≤', le: '≤', geq: '≥', ge: '≥', neq: '≠', ne: '≠', approx: '≈', equiv: '≡', sim: '∼', simeq: '≃', propto: '∝', ll: '≪', gg: '≫',
  in: '∈', notin: '∉', ni: '∋', subset: '⊂', subseteq: '⊆', supset: '⊃', supseteq: '⊇', cup: '∪', cap: '∩', setminus: '∖', forall: '∀', exists: '∃', neg: '¬', land: '∧', lor: '∨',
  to: '→', rightarrow: '→', leftarrow: '←', leftrightarrow: '↔', Rightarrow: '⇒', Leftarrow: '⇐', Leftrightarrow: '⇔', iff: '⇔', implies: '⇒', mapsto: '↦', uparrow: '↑', downarrow: '↓',
  ldots: '…', cdots: '⋯', dots: '…', vdots: '⋮', ddots: '⋱', perp: '⊥', parallel: '∥', angle: '∠', mid: '∣', prime: '′', oplus: '⊕', otimes: '⊗', langle: '⟨', rangle: '⟩', lfloor: '⌊', rfloor: '⌋', lceil: '⌈', rceil: '⌉',
};
const BIG: Record<string, string> = { sum: '∑', prod: '∏', int: '∫', iint: '∬', iiint: '∭', oint: '∮', bigcup: '⋃', bigcap: '⋂' };
const FUNCS = new Set(['sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'arcsin', 'arccos', 'arctan', 'sinh', 'cosh', 'tanh', 'ln', 'log', 'exp', 'lim', 'max', 'min', 'sup', 'inf', 'det', 'dim', 'ker', 'gcd', 'deg', 'arg', 'Pr']);
const ACCENTS: Record<string, string> = { hat: '^', widehat: '^', bar: '¯', overline: '¯', vec: '→', overrightarrow: '→', dot: '˙', ddot: '¨', tilde: '~', widetilde: '~' };
const SETS: Record<string, string> = { R: 'ℝ', N: 'ℕ', Z: 'ℤ', Q: 'ℚ', C: 'ℂ', P: 'ℙ' };
const SPACES: Record<string, string> = { ',': '\u2009', ':': '\u2005', ';': '\u2004', '!': '', ' ': '\u00a0', quad: '\u2003', qquad: '\u2003\u2003' };
const FENCES: Record<string, [string, string]> = { pmatrix: ['(', ')'], bmatrix: ['[', ']'], Bmatrix: ['{', '}'], vmatrix: ['|', '|'], Vmatrix: ['‖', '‖'], cases: ['{', ''], matrix: ['', ''] };
const row = (c: M[]): M => (c.length === 1 ? c[0] : { t: 'row', c });

// ---------- Lecture de l'écriture LaTeX ----------
export function parseTex(src: string): M {
  const tok = src.match(/\\[a-zA-Z]+|\\.|[{}^_&]|\d+(?:[.,]\d+)*|\s+|[^\s]/gu) ?? [];
  let p = 0;
  const skip = () => { while (p < tok.length && /^\s+$/.test(tok[p])) p++; };
  const raw = (): string => { // contenu brut entre accolades
    skip();
    if (tok[p] !== '{') return tok[p++] ?? '';
    let depth = 1, s = '';
    for (p++; p < tok.length; p++) { if (tok[p] === '{') depth++; else if (tok[p] === '}' && !--depth) { p++; break; } s += tok[p]; }
    return s;
  };
  const arg = (): M => {
    skip();
    if (tok[p] === '{') { p++; const r = seq((t) => t === '}'); p++; return r; }
    return atom() ?? row([]);
  };
  const fence = (): string => { skip(); const t = tok[p++] ?? ''; if (t === '.') return ''; if (t === '\\|') return '‖'; if (t.length === 2 && t[0] === '\\') return t[1]; return t[0] === '\\' ? OPS[t.slice(1)] ?? '' : t; };
  const atom = (): M | null => {
    skip();
    const t = tok[p++];
    if (t === undefined) return null;
    if (t === '{') { const r = seq((x) => x === '}'); p++; return r; }
    if (/^\d/.test(t)) return { t: 'n', v: t };
    if (t === "'") return { t: 'o', v: '′' };
    if (t[0] !== '\\' || t.length === 1) return /\p{L}/u.test(t) ? { t: 'i', v: t } : { t: 'o', v: t === '-' ? '−' : t === '*' ? '∗' : t };
    const k = t.slice(1);
    if (k in SPACES) return { t: 'text', v: SPACES[k] };
    if (k === 'frac' || k === 'dfrac' || k === 'tfrac') { const a = arg(); return { t: 'frac', a, b: arg() }; }
    if (k === 'binom') { const a = arg(); return { t: 'delim', open: '(', close: ')', x: { t: 'frac', a, b: arg(), bar: false } }; }
    if (k === 'sqrt') {
      skip();
      let n: M | undefined;
      if (tok[p] === '[') { p++; n = seq((x) => x === ']'); p++; }
      return { t: 'root', x: arg(), n };
    }
    if (k === 'text' || k === 'mathrm' || k === 'textrm' || k === 'operatorname') { const v = raw(); return { t: k === 'operatorname' ? 'fn' : 'text', v }; }
    if (k === 'mathbb') { const v = raw(); return { t: 'i', v: SETS[v] ?? v }; }
    if (k === 'left') {
      const open = fence(), x = seq((y) => y === '\\right');
      p++;
      return { t: 'delim', open, close: fence(), x };
    }
    if (k === 'begin') {
      const env = raw(), rows: M[][] = [[]];
      while (p < tok.length) {
        rows.at(-1)!.push(seq((x) => x === '&' || x === '\\\\' || x === '\\end'));
        const e = tok[p++];
        if (e === '\\\\') rows.push([]); else if (e !== '&') { raw(); break; }
      }
      const keep = rows.filter((r, i) => i < rows.length - 1 || r.some((c) => c.t !== 'row' || c.c.length));
      const f = FENCES[env] ?? ['', ''], x: M = { t: 'matrix', rows: keep.length ? keep : [[row([])]] };
      return f[0] || f[1] ? { t: 'delim', open: f[0], close: f[1], x } : x;
    }
    if (k in ACCENTS) return { t: 'accent', ch: ACCENTS[k], x: arg() };
    if (k in BIG) return { t: 'big', v: BIG[k] };
    if (FUNCS.has(k)) return { t: 'fn', v: k };
    if (k in SYMBOLS) return { t: 'i', v: SYMBOLS[k] };
    if (k in OPS) return { t: 'o', v: OPS[k] };
    if (k.length === 1) return { t: 'o', v: k };
    return { t: 'text', v: k };
  };
  const seq = (end: (t: string) => boolean): M => {
    const out: M[] = [];
    for (;;) {
      skip();
      if (p >= tok.length || end(tok[p])) break;
      if (tok[p] === '}' || tok[p] === '&' || tok[p] === '\\right' || tok[p] === '\\end') { p++; continue; }
      let a: M | null = tok[p] === '^' || tok[p] === '_' ? row([]) : atom();
      if (!a) break;
      for (skip(); tok[p] === '^' || tok[p] === '_'; skip()) {
        const which = tok[p++] === '^' ? 'sup' : 'sub', v = arg();
        a = a.t === 'big' ? { ...a, [which]: v } : a.t === 'script' && !a[which] ? { ...a, [which]: v } : { t: 'script', base: a, [which]: v };
      }
      out.push(a);
    }
    return row(out);
  };
  return seq(() => false);
}

// ---------- Écriture LaTeX ----------
const inv = (o: Record<string, string>) => { const r: Record<string, string> = {}; for (const [k, v] of Object.entries(o)) r[v] ??= k; return r; };
const SYM_INV = { ...inv(OPS), ...inv(SYMBOLS), ...inv(BIG) } as Record<string, string>, ACC_INV = inv(ACCENTS), SET_INV = inv(SETS);
const cmd = (v: string): string => (SET_INV[v] ? `\\mathbb{${SET_INV[v]}}` : v === '−' ? '-' : v === '{' || v === '}' ? `\\${v}` : SYM_INV[v] ? `\\${SYM_INV[v]} ` : v);
const fenceTex = (v: string) => (v === '' ? '.' : v === '{' || v === '}' ? `\\${v}` : v === '‖' ? '\\|' : SYM_INV[v] ? `\\${SYM_INV[v]} ` : v);
export function toTex(m: M): string {
  const g = (x: M | undefined) => `{${x ? toTex(x) : ''}}`;
  switch (m.t) {
    case 'row': return m.c.map(toTex).join('');
    case 'i': case 'o': return [...m.v].map(cmd).join('');
    case 'n': return m.v;
    case 'text': { const sp = Object.entries(SPACES).find(([, v]) => v === m.v && v); return sp ? `\\${sp[0]}${sp[0].length > 1 ? ' ' : ''}` : `\\text{${m.v}}`; }
    case 'fn': return FUNCS.has(m.v) ? `\\${m.v} ` : `\\operatorname{${m.v}}`;
    case 'frac': return m.bar === false ? `\\binom${g(m.a)}${g(m.b)}` : `\\frac${g(m.a)}${g(m.b)}`;
    case 'root': return `\\sqrt${m.n ? `[${toTex(m.n)}]` : ''}${g(m.x)}`;
    case 'script': { const b = toTex(m.base); return `${m.base.t === 'row' || m.base.t === 'frac' || m.base.t === 'script' ? `{${b}}` : b.trimEnd()}${m.sub ? `_${g(m.sub)}` : ''}${m.sup ? `^${g(m.sup)}` : ''}`; }
    case 'big': return `${cmd(m.v).trimEnd()}${m.sub ? `_${g(m.sub)}` : ''}${m.sup ? `^${g(m.sup)}` : ''} `;
    case 'delim': {
      if (m.x.t === 'matrix') { const e = Object.entries(FENCES).find(([, f]) => f[0] === m.open && f[1] === m.close); if (e) return `\\begin{${e[0]}}${rowsTex(m.x.rows)}\\end{${e[0]}}`; }
      if (m.open === '(' && m.close === ')' && m.x.t === 'frac' && m.x.bar === false) return toTex(m.x);
      return `\\left${fenceTex(m.open)}${toTex(m.x)}\\right${fenceTex(m.close)}`;
    }
    case 'matrix': return `\\begin{matrix}${rowsTex(m.rows)}\\end{matrix}`;
    case 'accent': return `\\${ACC_INV[m.ch] ?? 'hat'}${g(m.x)}`;
  }
}
const rowsTex = (rows: M[][]) => rows.map((r) => r.map(toTex).join(' & ')).join(' \\\\ ');

/** Écriture sur une ligne, pour le texte brut : « (a+b)/2 ». */
export function toLinear(m: M): string {
  const g = (x: M | undefined): string => { const s = x ? toLinear(x) : ''; return [...s].length > 1 && !/^[\p{L}\d.,]+$/u.test(s) ? `(${s})` : s; };
  switch (m.t) {
    case 'row': return m.c.map(toLinear).join('');
    case 'i': case 'n': case 'text': return m.v;
    case 'o': return /[=≤≥≠≈+−×→⇒⇔∈]/.test(m.v) ? ` ${m.v} ` : m.v;
    case 'fn': return `${m.v} `;
    case 'frac': return `${g(m.a)}/${g(m.b)}`;
    case 'root': return m.n ? `racine${toLinear(m.n)}(${toLinear(m.x)})` : `√${g(m.x)}`;
    case 'script': return `${g(m.base)}${m.sub ? `_${g(m.sub)}` : ''}${m.sup ? `^${g(m.sup)}` : ''}`;
    case 'big': return `${m.v}${m.sub ? `_${g(m.sub)}` : ''}${m.sup ? `^${g(m.sup)}` : ''} `;
    case 'delim': return `${m.open}${toLinear(m.x)}${m.close}`;
    case 'matrix': return m.rows.map((r) => r.map(toLinear).join(', ')).join(' ; ');
    case 'accent': return toLinear(m.x) + ({ '^': '\u0302', '¯': '\u0304', '→': '\u20d7', '˙': '\u0307', '¨': '\u0308', '~': '\u0303' }[m.ch] ?? '');
  }
}

// ---------- MathML (écran, page web, OpenDocument) ----------
const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);
export function toMathML(m: M, display = false, prefix = ''): string {
  const e = (tag: string, inner: string, attrs = '') => `<${prefix}${tag}${attrs}>${inner}</${prefix}${tag}>`;
  const limits = (v: string) => display && !'∫∬∭∮'.includes(v);
  const w = (x: M | undefined): string => {
    if (!x) return e('mrow', '');
    switch (x.t) {
      case 'row': return e('mrow', x.c.map(w).join(''));
      case 'i': return e('mi', esc(x.v));
      case 'n': return e('mn', esc(x.v));
      case 'o': return e('mo', esc(x.v), /^[()[\]{}|]$/.test(x.v) ? ' stretchy="false"' : '');
      case 'text': return e('mtext', esc(x.v.replace(/ /g, '\u00a0')));
      case 'fn': return e('mi', esc(x.v), ' mathvariant="normal"');
      case 'frac': return e('mfrac', w(x.a) + w(x.b), x.bar === false ? ' linethickness="0"' : '');
      case 'root': return x.n ? e('mroot', w(x.x) + w(x.n)) : e('msqrt', w(x.x));
      case 'script': {
        const under = display && x.base.t === 'fn' && /^(lim|max|min|sup|inf)$/.test(x.base.v);
        if (x.sub && x.sup) return e(under ? 'munderover' : 'msubsup', w(x.base) + w(x.sub) + w(x.sup));
        return x.sub ? e(under ? 'munder' : 'msub', w(x.base) + w(x.sub)) : e(under ? 'mover' : 'msup', w(x.base) + w(x.sup));
      }
      case 'big': {
        const o = e('mo', x.v, ' largeop="true"'), u = limits(x.v);
        if (x.sub && x.sup) return e(u ? 'munderover' : 'msubsup', o + w(x.sub) + w(x.sup));
        return x.sub ? e(u ? 'munder' : 'msub', o + w(x.sub)) : x.sup ? e(u ? 'mover' : 'msup', o + w(x.sup)) : o;
      }
      case 'delim': return e('mrow', (x.open ? e('mo', esc(x.open), ' fence="true" stretchy="true" form="prefix"') : '') + w(x.x) + (x.close ? e('mo', esc(x.close), ' fence="true" stretchy="true" form="postfix"') : ''));
      case 'matrix': return e('mtable', x.rows.map((r) => e('mtr', r.map((c) => e('mtd', w(c))).join(''))).join(''));
      case 'accent': return e('mover', w(x.x) + e('mo', esc(x.ch), ` stretchy="${x.ch === '→' || x.ch === '¯'}"`), ' accent="true"');
    }
  };
  return `<${prefix}math xmlns${prefix ? `:${prefix.slice(0, -1)}` : ''}="http://www.w3.org/1998/Math/MathML"${display ? ' display="block"' : ''}>${e('semantics', w(m) + e('annotation', esc(toTex(m)), ' encoding="application/x-tex"'))}</${prefix}math>`;
}

const kids = (el: Element | undefined | null) => (el ? Array.from(el.children) : []);
const FN_WORD = /^[a-zA-Z]{2,}$/;
const opNode = (v: string): M => (Object.values(BIG).includes(v) ? { t: 'big', v } : { t: 'o', v });
/** Lecture de MathML (formules LibreOffice, pages web). */
export function fromMathML(root: Element): M {
  const tex = Array.from(root.getElementsByTagName('*')).find((x) => x.localName === 'annotation' && x.getAttribute('encoding') === 'application/x-tex')?.textContent;
  if (tex) return parseTex(tex);
  const list = (el: Element): M => row(join(kids(el).map(r)));
  const join = (c: M[]) => { // parenthèses extensibles autour d'un contenu
    const out: M[] = [];
    for (const m of c) out.push(m);
    return out;
  };
  const script = (el: Element, sub: number, sup: number): M => {
    const k = kids(el), base = k[0] ? r(k[0]) : row([]);
    const o = { ...(sub ? { sub: r(k[sub]) } : {}), ...(sup ? { sup: r(k[sup]) } : {}) };
    return base.t === 'big' ? { ...base, ...o } : { t: 'script', base, ...o };
  };
  const r = (el: Element): M => {
    const v = (el.textContent ?? '').trim(), k = kids(el);
    switch (el.localName) {
      case 'mi': return FN_WORD.test(v) ? { t: 'fn', v } : { t: 'i', v };
      case 'mn': return { t: 'n', v };
      case 'mo': return opNode(v === '-' ? '−' : v);
      case 'mtext': case 'ms': return { t: 'text', v: el.textContent ?? '' };
      case 'mspace': return { t: 'text', v: '\u2009' };
      case 'mfrac': return { t: 'frac', a: r(k[0]), b: r(k[1]), ...(/^0/.test(el.getAttribute('linethickness') ?? '') ? { bar: false } : {}) };
      case 'msqrt': return { t: 'root', x: list(el) };
      case 'mroot': return { t: 'root', x: r(k[0]), n: r(k[1]) };
      case 'msub': case 'munder': return script(el, 1, 0);
      case 'msup': return script(el, 0, 1);
      case 'mover': { const ch = (k[1]?.textContent ?? '').trim(); const acc = ({ '^': '^', 'ˆ': '^', '¯': '¯', '‾': '¯', '→': '→', '⃗': '→', '˙': '˙', '¨': '¨', '~': '~', '˜': '~' } as Record<string, string>)[ch]; return acc ? { t: 'accent', ch: acc, x: r(k[0]) } : script(el, 0, 1); }
      case 'msubsup': case 'munderover': return script(el, 1, 2);
      case 'mtable': return { t: 'matrix', rows: k.map((tr) => kids(tr).map(list)) };
      case 'mfenced': return { t: 'delim', open: el.getAttribute('open') ?? '(', close: el.getAttribute('close') ?? ')', x: list(el) };
      case 'annotation': case 'annotation-xml': case 'mphantom': return row([]);
      case 'mrow': {
        const a = k[0], b = k.at(-1);
        if (k.length > 2 && a?.localName === 'mo' && b?.localName === 'mo' && (a.getAttribute('fence') === 'true' || a.getAttribute('stretchy') === 'true')) return { t: 'delim', open: (a.textContent ?? '').trim(), close: (b.textContent ?? '').trim(), x: row(k.slice(1, -1).map(r)) };
        return list(el);
      }
      default: return list(el);
    }
  };
  return r(root);
}

// ---------- OMML (Word) ----------
export function toOmml(m: M, display = false): string {
  const run = (t: string, plain = false) => `<m:r>${plain ? '<m:rPr><m:sty m:val="p"/></m:rPr>' : ''}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t xml:space="preserve">${esc(t)}</m:t></m:r>`;
  const box = (tag: string, x: M | undefined) => `<m:${tag}>${x ? items(x) : ''}</m:${tag}>`;
  const items = (x: M): string => {
    if (x.t !== 'row') return w(x);
    let s = '';
    for (let i = 0; i < x.c.length; i++) {
      const c = x.c[i];
      if (c.t !== 'big') { s += w(c); continue; }
      // La somme ou l'intégrale porte sur ce qui suit, jusqu'à une relation.
      let j = i + 1;
      while (j < x.c.length && !(x.c[j].t === 'o' && /[=≤≥≠≈<>→⇒⇔]/.test((x.c[j] as { v: string }).v))) j++;
      s += nary(c, items({ t: 'row', c: x.c.slice(i + 1, j) }));
      i = j - 1;
    }
    return s;
  };
  const nary = (c: M & { t: 'big' }, body: string) => `<m:nary><m:naryPr><m:chr m:val="${c.v}"/><m:limLoc m:val="${'∫∬∭∮'.includes(c.v) ? 'subSup' : 'undOvr'}"/>${c.sub ? '' : '<m:subHide m:val="1"/>'}${c.sup ? '' : '<m:supHide m:val="1"/>'}</m:naryPr>${box('sub', c.sub)}${box('sup', c.sup)}<m:e>${body}</m:e></m:nary>`;
  const w = (x: M): string => {
    switch (x.t) {
      case 'row': return items(x);
      case 'i': case 'n': case 'o': return run(x.v);
      case 'text': case 'fn': return run(x.v, true);
      case 'frac': return `<m:f>${x.bar === false ? '<m:fPr><m:type m:val="noBar"/></m:fPr>' : ''}${box('num', x.a)}${box('den', x.b)}</m:f>`;
      case 'root': return `<m:rad>${x.n ? '' : '<m:radPr><m:degHide m:val="1"/></m:radPr>'}${box('deg', x.n)}${box('e', x.x)}</m:rad>`;
      case 'script':
        if (x.base.t === 'fn' && x.sub && !x.sup && /^(lim|max|min|sup|inf)$/.test(x.base.v)) return `<m:limLow>${box('e', x.base)}${box('lim', x.sub)}</m:limLow>`;
        if (x.sub && x.sup) return `<m:sSubSup>${box('e', x.base)}${box('sub', x.sub)}${box('sup', x.sup)}</m:sSubSup>`;
        return x.sub ? `<m:sSub>${box('e', x.base)}${box('sub', x.sub)}</m:sSub>` : `<m:sSup>${box('e', x.base)}${box('sup', x.sup)}</m:sSup>`;
      case 'big': return nary(x, '');
      case 'delim': return `<m:d><m:dPr><m:begChr m:val="${esc(x.open)}"/><m:endChr m:val="${esc(x.close)}"/></m:dPr>${box('e', x.x)}</m:d>`;
      case 'matrix': return `<m:m><m:mPr><m:mcs><m:mc><m:mcPr><m:count m:val="${Math.max(1, ...x.rows.map((r) => r.length))}"/><m:mcJc m:val="center"/></m:mcPr></m:mc></m:mcs></m:mPr>${x.rows.map((r) => `<m:mr>${r.map((c) => box('e', c)).join('')}</m:mr>`).join('')}</m:m>`;
      case 'accent': return x.ch === '¯' ? `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr>${box('e', x.x)}</m:bar>`
        : `<m:acc><m:accPr><m:chr m:val="${({ '^': '\u0302', '→': '\u20d7', '˙': '\u0307', '¨': '\u0308', '~': '\u0303' } as Record<string, string>)[x.ch] ?? x.ch}"/></m:accPr>${box('e', x.x)}</m:acc>`;
    }
  };
  const math = `<m:oMath>${items(m)}</m:oMath>`;
  return display ? `<m:oMathPara>${math}</m:oMathPara>` : math;
}
export function fromOmml(root: Element): M {
  const get = (el: Element, name: string) => kids(el).find((k) => k.localName === name);
  const val = (el: Element | undefined, ...path: string[]) => { for (const n of path) el = el && get(el, n); return el?.getAttribute('m:val') ?? el?.getAttribute('w:val') ?? null; };
  const list = (el: Element | undefined): M => row(kids(el).flatMap(r));
  const has = (m: M): M | undefined => (m.t === 'row' && !m.c.length ? undefined : m);
  const r = (el: Element): M[] => {
    switch (el.localName) {
      case 'r': {
        const t = Array.from(el.children).filter((k) => k.localName === 't').map((k) => k.textContent ?? '').join('');
        const plain = val(get(el, 'rPr'), 'sty') === 'p' || !!get(el, 'rPr') && !!get(get(el, 'rPr')!, 'nor');
        if (plain && FUNCS.has(t.trim())) return [{ t: 'fn', v: t.trim() }];
        if (plain && !(t.length === 1 && !/\p{L}/u.test(t)) && !/^[\d\s=+−-]*$/.test(t)) return [{ t: 'text', v: t }];
        return (t.match(/\d+(?:[.,]\d+)*|\s+|[^\s]/gu) ?? []).flatMap((x): M[] => (/^\s+$/.test(x) ? [] : /^\d/.test(x) ? [{ t: 'n', v: x }] : /\p{L}/u.test(x) || '∞∂∇∅°'.includes(x) ? [{ t: 'i', v: x.normalize('NFKC') }] : [opNode(x === '-' ? '−' : x)]));
      }
      case 'f': return [{ t: 'frac', a: list(get(el, 'num')), b: list(get(el, 'den')), ...(val(el, 'fPr', 'type') === 'noBar' ? { bar: false } : {}) }];
      case 'rad': { const n = has(list(get(el, 'deg'))); return [{ t: 'root', x: list(get(el, 'e')), ...(n ? { n } : {}) }]; }
      case 'sSub': return [{ t: 'script', base: list(get(el, 'e')), sub: list(get(el, 'sub')) }];
      case 'sSup': return [{ t: 'script', base: list(get(el, 'e')), sup: list(get(el, 'sup')) }];
      case 'sSubSup': return [{ t: 'script', base: list(get(el, 'e')), sub: list(get(el, 'sub')), sup: list(get(el, 'sup')) }];
      case 'limLow': return [{ t: 'script', base: list(get(el, 'e')), sub: list(get(el, 'lim')) }];
      case 'limUpp': return [{ t: 'script', base: list(get(el, 'e')), sup: list(get(el, 'lim')) }];
      case 'nary': { const sub = has(list(get(el, 'sub'))), sup = has(list(get(el, 'sup'))), e = list(get(el, 'e')); return [{ t: 'big', v: val(el, 'naryPr', 'chr') ?? '∫', ...(sub ? { sub } : {}), ...(sup ? { sup } : {}) }, ...(e.t === 'row' ? e.c : [e])]; }
      case 'd': {
        const sep = val(el, 'dPr', 'sepChr') ?? '|', es = kids(el).filter((k) => k.localName === 'e');
        const c = es.flatMap((e, i): M[] => [...(i ? [{ t: 'o', v: sep } as M] : []), list(e)]);
        return [{ t: 'delim', open: val(el, 'dPr', 'begChr') ?? '(', close: val(el, 'dPr', 'endChr') ?? ')', x: row(c) }];
      }
      case 'm': return [{ t: 'matrix', rows: kids(el).filter((k) => k.localName === 'mr').map((mr) => kids(mr).filter((k) => k.localName === 'e').map(list)) }];
      case 'eqArr': return [{ t: 'matrix', rows: kids(el).filter((k) => k.localName === 'e').map((e) => [list(e)]) }];
      case 'func': return [...(() => { const f = list(get(el, 'fName')); return f.t === 'row' ? f.c : [f]; })(), list(get(el, 'e'))];
      case 'bar': return [{ t: 'accent', ch: '¯', x: list(get(el, 'e')) }];
      case 'acc': { const c = val(el, 'accPr', 'chr') ?? '\u0302'; return [{ t: 'accent', ch: ({ '\u0302': '^', '\u0305': '¯', '\u0304': '¯', '\u20d7': '→', '\u0307': '˙', '\u0308': '¨', '\u0303': '~' } as Record<string, string>)[c] ?? '^', x: list(get(el, 'e')) }]; }
      case 'ctrlPr': case 'rPr': return [];
      default: return /Pr$/.test(el.localName) ? [] : kids(el).flatMap(r);
    }
  };
  return row(kids(root).flatMap(r));
}
