// Texte mis en forme : conversion entre le HTML de l'éditeur et une liste de paragraphes et de passages,
// commune aux formats PowerPoint (.pptx) et OpenDocument (.odp).
// SPDX-License-Identifier: MPL-2.0

export interface Run {
  text: string;
  b?: boolean; i?: boolean; u?: boolean; s?: boolean;
  color?: string;
  /** Taille en points. */
  size?: number;
  font?: string;
  hl?: string;
  /** Saut de ligne dans le paragraphe. */
  br?: boolean;
  /** Lien : adresse, ou « #diapo:identifiant » pour une diapositive. */
  href?: string;
}
export interface Para {
  /** Niveau de liste (0 = premier niveau). */
  level: number;
  list: 'bullet' | 'number' | null;
  align?: 'left' | 'center' | 'right' | 'justify';
  runs: Run[];
}

const toHex = (c: string): string | undefined => {
  const v = c.trim();
  if (/^#[0-9a-f]{6}$/i.test(v)) return v.toUpperCase();
  if (/^#[0-9a-f]{3}$/i.test(v)) return `#${v.slice(1).split('').map((x) => x + x).join('')}`.toUpperCase();
  const m = /^rgba?\((\d+),\s*(\d+),\s*(\d+)/i.exec(v);
  if (m) return `#${[m[1], m[2], m[3]].map((n) => Number(n).toString(16).padStart(2, '0')).join('')}`.toUpperCase();
  return undefined;
};
const sizePt = (v: string): number | undefined => {
  const m = /^([\d.]+)(pt|px)?$/.exec(v.trim());
  if (!m) return undefined;
  return m[2] === 'px' ? Math.round((Number(m[1]) * 72) / 96 * 2) / 2 : Number(m[1]);
};

export function htmlToParas(html: string): Para[] {
  const doc = new DOMParser().parseFromString(`<body>${html || ''}</body>`, 'text/html');
  const out: Para[] = [];
  const inline = (n: Node, fmt: Omit<Run, 'text'>, runs: Run[]) => {
    if (n.nodeType === 3) { const t = n.nodeValue ?? ''; if (t) runs.push({ ...fmt, text: t }); return; }
    if (!(n instanceof HTMLElement)) return;
    const tag = n.tagName.toLowerCase();
    if (tag === 'br') { runs.push({ ...fmt, text: '', br: true }); return; }
    const f = { ...fmt };
    if (tag === 'strong' || tag === 'b') f.b = true;
    if (tag === 'em' || tag === 'i') f.i = true;
    if (tag === 'u') f.u = true;
    if (tag === 's' || tag === 'del' || tag === 'strike') f.s = true;
    if (tag === 'a') f.href = n.getAttribute('href') || undefined;
    const st = n.style;
    if (st.color) f.color = toHex(st.color) ?? f.color;
    if (st.fontSize) f.size = sizePt(st.fontSize) ?? f.size;
    if (st.fontFamily) f.font = st.fontFamily.replace(/["']/g, '').split(',')[0].trim();
    if (st.backgroundColor) f.hl = toHex(st.backgroundColor) ?? f.hl;
    if (st.fontWeight === 'bold' || Number(st.fontWeight) >= 600) f.b = true;
    if (st.fontStyle === 'italic') f.i = true;
    for (const c of n.childNodes) inline(c, f, runs);
  };
  const para = (el: Element, level: number, list: Para['list']) => {
    const runs: Run[] = [];
    for (const c of el.childNodes) {
      if (c instanceof HTMLElement && /^(ul|ol)$/i.test(c.tagName)) continue;
      inline(c, {}, runs);
    }
    const a = (el as HTMLElement).style?.textAlign as Para['align'] | '';
    out.push({ level, list, align: a || undefined, runs });
  };
  const walkList = (ul: Element, level: number) => {
    const kind: Para['list'] = ul.tagName.toLowerCase() === 'ol' ? 'number' : 'bullet';
    for (const li of ul.children) {
      if (li.tagName.toLowerCase() !== 'li') continue;
      const ps = [...li.children].filter((c) => c.tagName.toLowerCase() === 'p');
      if (ps.length) for (const p of ps) para(p, level, kind);
      else para(li, level, kind);
      for (const sub of li.children) if (/^(ul|ol)$/i.test(sub.tagName)) walkList(sub, level + 1);
    }
  };
  for (const n of doc.body.childNodes) {
    if (n instanceof HTMLElement) {
      const tag = n.tagName.toLowerCase();
      if (tag === 'ul' || tag === 'ol') walkList(n, 0);
      else if (tag === 'p' || /^h\d$/.test(tag) || tag === 'div') para(n, 0, null);
      else { const runs: Run[] = []; inline(n, {}, runs); out.push({ level: 0, list: null, runs }); }
    } else if (n.nodeType === 3 && n.nodeValue?.trim()) out.push({ level: 0, list: null, runs: [{ text: n.nodeValue }] });
  }
  return out.length ? out : [{ level: 0, list: null, runs: [] }];
}

const esc = (t: string) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

function runHtml(r: Run): string {
  if (r.br) return '<br>';
  let t = esc(r.text);
  const style = [r.color && `color: ${r.color}`, r.size && `font-size: ${r.size}pt`, r.font && `font-family: ${r.font}`, r.hl && `background-color: ${r.hl}`].filter(Boolean).join('; ');
  if (style) t = `<span style="${style}">${t}</span>`;
  if (r.s) t = `<s>${t}</s>`;
  if (r.u) t = `<u>${t}</u>`;
  if (r.i) t = `<em>${t}</em>`;
  if (r.b) t = `<strong>${t}</strong>`;
  if (r.href) t = `<a href="${esc(r.href).replace(/"/g, '&quot;')}">${t}</a>`;
  return t;
}
/** Paragraphes vers le HTML de l'éditeur (listes imbriquées selon les niveaux). */
export function parasToHtml(paras: Para[]): string {
  let html = '';
  const stack: ('ul' | 'ol')[] = [];
  const openLi: boolean[] = [];
  const closeTo = (depth: number) => {
    while (stack.length > depth) {
      if (openLi[stack.length - 1]) html += '</li>';
      html += `</${stack.pop()}>`;
      openLi.pop();
    }
  };
  for (const p of paras) {
    const pa = p.align && p.align !== 'left' ? ` style="text-align: ${p.align}"` : '';
    const body = `<p${pa}>${p.runs.map(runHtml).join('')}</p>`;
    if (!p.list) { closeTo(0); html += body; continue; }
    const depth = p.level + 1;
    const tag = p.list === 'number' ? 'ol' : 'ul';
    if (stack.length > depth) closeTo(depth);
    if (stack.length === depth && stack[depth - 1] !== tag) closeTo(depth - 1);
    while (stack.length < depth) {
      // Un niveau plus profond s'ouvre dans l'élément de liste en cours (ou dans un nouvel élément s'il n'y en a pas).
      if (stack.length && !openLi[stack.length - 1]) { html += '<li>'; openLi[stack.length - 1] = true; }
      html += `<${tag}>`;
      stack.push(tag);
      openLi.push(false);
    }
    if (openLi[depth - 1]) html += '</li>';
    html += `<li>${body}`;
    openLi[depth - 1] = true;
  }
  closeTo(0);
  return html || '<p></p>';
}
