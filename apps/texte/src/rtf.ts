// Format RTF (Rich Text Format) : lecture et écriture. Compris par presque tous les logiciels de texte.
// SPDX-License-Identifier: MPL-2.0
import { $L, locale } from '@suite/ui/i18n';
import type { JSONContent } from '@tiptap/core';
import { DOC_THEMES, defaultPage, emptyHF, fontStack, firstFont, nearestPaper, type HeaderFooter, type PageSettings } from './page';
import { sectionPage, type SectionPage } from './sections';
import { parseTabs, type TabStop, type TocEntry } from './editor';
const twip = (mm: number) => Math.round(mm * 1440 / 25.4);
const mmOf = (tw: number) => Math.round(tw * 2540 / 1440 / 5) * 5 / 100; // au 0,05 mm près
import { dataUrlBytes, imageSize, toRaster } from './docx-export';
import { inkToPng, shapeToPng, type ShapeAttrs } from './objects';

const TW = 56.6929; // twips par mm

// =====================================================================================
// Écriture
// =====================================================================================
export async function toRtf(json: JSONContent, page: PageSettings, toc: TocEntry[], title: string): Promise<Blob> {
  const theme = DOC_THEMES[page.theme];
  const fonts = [theme.body, theme.heading, 'Courier New', 'Symbol'];
  const colors = ['#000000', theme.color, '#555555'];
  const fi = (f: string) => { let i = fonts.indexOf(f); if (i < 0) { fonts.push(f); i = fonts.length - 1; } return i; };
  const ci = (c: string) => { const k = c.toLowerCase(); let i = colors.indexOf(k); if (i < 0) { colors.push(k); i = colors.length - 1; } return i + 1; };
  let textW = ((page.landscape ? page.height : page.width) - page.margins.left - page.margins.right) * 96 / 25.4;
  const esc = (s: string) => {
    let o = '';
    for (const ch of s) {
      const c = ch.codePointAt(0)!;
      if (ch === '\\' || ch === '{' || ch === '}') o += `\\${ch}`;
      else if (ch === '\t') o += '\\tab ';
      else if (c < 128) o += ch;
      else if (c < 0x10000) o += `\\u${c > 32767 ? c - 65536 : c}?`;
      else { const hi = Math.floor((c - 0x10000) / 0x400) + 0xd800, lo = ((c - 0x10000) % 0x400) + 0xdc00; o += `\\u${hi - 65536}?\\u${lo - 65536}?`; }
    }
    return o;
  };
  const pict = async (src: string, w: number, h: number) => {
    const r = dataUrlBytes(await toRaster(src));
    if (!r || (r.type !== 'png' && r.type !== 'jpg')) return '';
    let hex = '';
    for (const b of r.data) hex += b.toString(16).padStart(2, '0');
    return `{\\pict${r.type === 'png' ? '\\pngblip' : '\\jpegblip'}\\picwgoal${Math.round(w * 15)}\\pichgoal${Math.round(h * 15)}\n${hex}}`;
  };
  const inline = async (nodes: JSONContent[] = [], base = ''): Promise<string> => {
    let o = '';
    for (const n of nodes) {
      if (n.type === 'hardBreak') { o += '\\line '; continue; }
      if (n.type === 'footnote') { o += `{\\super\\chftn}{\\footnote${n.attrs?.end ? '\\ftnalt' : ''}\\pard\\plain\\fs18{\\super\\chftn} ${esc(n.attrs?.text ?? '')}}`; continue; }
      if (n.type === 'shape') { const a = n.attrs as ShapeAttrs; o += await pict(await shapeToPng(a), a.width, a.height); continue; }
      const field = n.type === 'mergeField' ? String(n.attrs?.name ?? '') : null, plain = field !== null ? `«${field}»` : n.text;
      if (field === null && n.type !== 'text' || !plain) continue;
      const marks = Object.fromEntries((n.marks ?? []).map((m) => [m.type, m.attrs ?? {}]));
      const ts = marks.textStyle ?? {};
      let f = base;
      if ('bold' in marks) f += '\\b';
      if ('italic' in marks) f += '\\i';
      if ('underline' in marks || 'link' in marks) f += '\\ul';
      if ('strike' in marks) f += '\\strike';
      if ('superscript' in marks) f += '\\super';
      if ('subscript' in marks) f += '\\sub';
      if (ts.color) f += `\\cf${ci(ts.color)}`;
      if (ts.fontSize) f += `\\fs${Math.round(parseFloat(ts.fontSize) * 2)}`;
      if (ts.fontFamily) f += `\\f${fi(firstFont(ts.fontFamily))}`;
      if (marks.highlight) f += `\\highlight${ci(marks.highlight.color ?? '#ffff00')}`;
      const t = f ? `{${f} ${esc(plain)}}` : `{${esc(plain)}}`;
      if (field !== null) { o += `{\\field{\\*\\fldinst MERGEFIELD "${esc(field)}"}{\\fldrslt ${t}}}`; continue; }
      o += marks.link?.href ? `{\\field{\\*\\fldinst HYPERLINK "${esc(marks.link.href)}"}{\\fldrslt ${t}}}` : t;
    }
    return o;
  };
  const pardOf = (a: Record<string, unknown> = {}) => {
    let p = '\\pard\\plain\\sa160';
    p += ({ center: '\\qc', right: '\\qr', justify: '\\qj' } as Record<string, string>)[a.textAlign as string] ?? '\\ql';
    p += `\\sl${Math.round(240 * (parseFloat(a.lineSpacing as string) || 1.15))}\\slmult1`;
    if (Number(a.indentLeft)) p += `\\li${twip(Number(a.indentLeft))}`;
    if (Number(a.indentRight)) p += `\\ri${twip(Number(a.indentRight))}`;
    if (Number(a.indentFirst)) p += `\\fi${twip(Number(a.indentFirst))}`;
    for (const t of parseTabs(a.tabs)) {
      p += ({ center: '\\tqc', right: '\\tqr', decimal: '\\tqdec', left: '' } as Record<string, string>)[t.align];
      p += ({ dot: '\\tldot', hyphen: '\\tlhyph', underscore: '\\tlul', none: '' } as Record<string, string>)[t.leader ?? 'none'];
      p += `\\tx${twip(t.pos)}`;
    }
    return `${p}\\f0\\fs22 `;
  };
  const block = async (nodes: JSONContent[] = [], listLevel = -1, cell = false): Promise<string> => {
    let o = '';
    const intbl = cell ? '\\intbl' : '';
    for (const n of nodes) {
      switch (n.type) {
        case 'paragraph': o += `${pardOf(n.attrs)}${intbl}${await inline(n.content)}\\par\n`; break;
        case 'heading': {
          const l = n.attrs?.level ?? 1;
          o += `${pardOf(n.attrs)}${intbl}\\s${l}\\outlinelevel${l - 1}\\sb${l === 1 ? 360 : 240}\\keepn{\\f1\\fs${[0, 32, 26, 24][l]}\\cf2 ${await inline(n.content, `\\f1\\fs${[0, 32, 26, 24][l]}\\cf2`)}}\\par\n`;
          break;
        }
        case 'blockquote':
          for (const p of n.content ?? []) o += `${pardOf(p.attrs)}\\li720\\ri720{\\i\\cf3 ${await inline(p.content, '\\i\\cf3')}}\\par\n`;
          break;
        case 'codeBlock': for (const line of (n.content?.[0]?.text ?? '').split('\n')) o += `\\pard\\plain\\f2\\fs20 ${esc(line)}\\par\n`; break;
        case 'bulletList': case 'orderedList': {
          let k = 0;
          for (const item of n.content ?? []) {
            k++;
            for (const [j, child] of (item.content ?? []).entries()) {
              if (child.type === 'bulletList' || child.type === 'orderedList') { o += await block([child], listLevel + 1, cell); continue; }
              const li = 360 * (listLevel + 2);
              const marker = j > 0 ? '' : n.type === 'bulletList' ? '\\bullet' : `${k}.`;
              o += `${pardOf(child.attrs)}${intbl}\\li${li}\\fi-360 ${marker}\\tab ${await inline(child.content)}\\par\n`;
            }
          }
          break;
        }
        case 'table': {
          const rows = n.content ?? [];
          for (const r of rows) {
            const cells = r.content ?? [];
            const total = cells.reduce((t, c) => t + (c.attrs?.colspan ?? 1), 0) || 1;
            const unit = (textW * 15) / total;
            let x = 0;
            o += '\\trowd\\trgaph108';
            for (const c of cells) { x += unit * (c.attrs?.colspan ?? 1); o += `\\clbrdrt\\brdrs\\clbrdrl\\brdrs\\clbrdrb\\brdrs\\clbrdrr\\brdrs${c.type === 'tableHeader' ? '\\clshdng1500' : ''}\\cellx${Math.round(x)}`; }
            o += '\n';
            for (const c of cells) {
              const inner = (await block(c.content, -1, true)).replace(/\\par\n$/, '');
              o += `${inner || '\\pard\\intbl '}\\cell\n`;
            }
            o += '\\row\n';
          }
          o += '\\pard\n';
          break;
        }
        case 'image': {
          const nat = await imageSize(n.attrs?.src);
          const w = Math.min(n.attrs?.width ?? nat.w, textW);
          o += `\\pard\\plain${intbl} ${await pict(n.attrs?.src, w, (w * nat.h) / nat.w)}\\par\n`;
          break;
        }
        case 'ink': {
          const h = n.attrs?.height ?? 220;
          o += `\\pard\\plain ${await pict(await inkToPng(n.attrs?.strokes ?? '[]', textW, h), textW, h)}\\par\n`;
          break;
        }
        case 'sectionBreak': {
          const s = { ...page, ...(n.attrs?.page as SectionPage | null ?? {}) }, [sw, sh] = s.landscape ? [s.height, s.width] : [s.width, s.height], t = (v: number) => Math.round(v * TW);
          textW = (sw - s.margins.left - s.margins.right) * 96 / 25.4;
          o += `\\sect\\sectd\\sbkpage\\pgwsxn${t(sw)}\\pghsxn${t(sh)}\\marglsxn${t(s.margins.left)}\\margrsxn${t(s.margins.right)}\\margtsxn${t(s.margins.top)}\\margbsxn${t(s.margins.bottom)}${s.landscape ? '\\lndscpsxn' : ''}\n`;
          break;
        }
        case 'pageBreak': o += '\\page\n'; break;
        case 'horizontalRule': o += '\\pard\\brdrb\\brdrs\\brdrw10\\brsp20 \\par\n'; break;
        case 'tableOfContents':
          o += `\\pard\\plain\\sa120{\\f1\\fs28\\cf2 ${esc($L('Table des matières'))}}\\par\n`;
          for (const e of toc) o += `\\pard\\plain\\li${(e.level - 1) * 360}${e.level === 1 ? '\\b' : ''} ${esc(e.text)}\\par\n`;
          break;
      }
    }
    return o;
  };
  const body = await block(json.content);
  const hf = (kw: string, d: HeaderFooter) => {
    if (!d.left && !d.center && !d.right) return '';
    const f = (s: string) => s.split(/(\{PAGE\}|\{PAGES\}|\{DATE\}|\{TITRE\})/).map((t) => t === '{PAGE}' ? '\\chpgn ' : t === '{PAGES}' ? '{\\field{\\*\\fldinst NUMPAGES}{\\fldrslt 1}}'
      : t === '{DATE}' ? esc(new Date().toLocaleDateString(locale)) : t === '{TITRE}' ? esc(title) : esc(t)).join('');
    const tw = Math.round(textW * 15);
    return `{\\${kw}\\pard\\plain\\tqc\\tx${Math.round(tw / 2)}\\tqr\\tx${tw}\\fs18 ${f(d.left)}\\tab ${f(d.center)}\\tab ${f(d.right)}\\par}`;
  };
  const [w, h] = page.landscape ? [page.height, page.width] : [page.width, page.height];
  const m = page.margins;
  const head = `{\\rtf1\\ansi\\ansicpg1252\\deff0\\uc1{\\fonttbl${fonts.map((f, i) => `{\\f${i}\\fnil ${f};}`).join('')}}` +
    `{\\colortbl;${colors.map((c) => `\\red${parseInt(c.slice(1, 3), 16)}\\green${parseInt(c.slice(3, 5), 16)}\\blue${parseInt(c.slice(5, 7), 16)};`).join('')}}` +
    `{\\stylesheet{\\s0 Normal;}{\\s1 heading 1;}{\\s2 heading 2;}{\\s3 heading 3;}}{\\info{\\title ${esc(title)}}}\n` +
    `\\paperw${Math.round(w * TW)}\\paperh${Math.round(h * TW)}\\margl${Math.round(m.left * TW)}\\margr${Math.round(m.right * TW)}\\margt${Math.round(m.top * TW)}\\margb${Math.round(m.bottom * TW)}` +
    `${page.landscape ? '\\landscape' : ''}${page.columns > 1 ? `\\cols${page.columns}` : ''}${page.differentFirst ? '\\titlepg' : ''}\\viewkind1\\fet2\\aenddoc\\aftnnrlc\n` +
    hf('header', page.header) + hf('footer', page.footer) + '\n';
  // Les tables de polices et couleurs sont complétées pendant la conversion du corps : on les écrit en dernier.
  return new Blob([`${head}${body}}`], { type: 'application/rtf' });
}

// =====================================================================================
// Lecture
// =====================================================================================
interface CharState { b: boolean; i: boolean; u: boolean; strike: boolean; sup: boolean; sub: boolean; fs: number; f: number; cf: number; hl: number; uc: number }
interface ParaState { align?: string; sl?: number; li: number; ri?: number; fi?: number; tabs?: TabStop[]; nextTab?: Partial<TabStop>; intbl: boolean; outline: number; style: number }
interface Group { dest: string | null; ch: CharState; skip: boolean }

const CP1252: Record<number, string> = { 0x80: '€', 0x82: '‚', 0x83: 'ƒ', 0x84: '„', 0x85: '…', 0x86: '†', 0x87: '‡', 0x88: 'ˆ', 0x89: '‰', 0x8a: 'Š', 0x8b: '‹', 0x8c: 'Œ', 0x8e: 'Ž',
  0x91: '‘', 0x92: '’', 0x93: '“', 0x94: '”', 0x95: '•', 0x96: '–', 0x97: '—', 0x98: '˜', 0x99: '™', 0x9a: 'š', 0x9b: '›', 0x9c: 'œ', 0x9e: 'ž', 0x9f: 'Ÿ' };
const PARA_WORDS = new Set(['pard', 's', 'qc', 'qr', 'qj', 'ql', 'sl', 'li', 'outlinelevel', 'intbl']);
const SKIP = new Set(['info', 'stylesheet', 'listtable', 'listoverridetable', 'rsidtbl', 'generator', 'xmlnstbl', 'themedata', 'colorschememapping', 'latentstyles', 'datastore', 'filetbl', 'revtbl', 'pgdsctbl', 'object', 'nonshppict', 'headerl', 'headerr', 'headerf', 'footerl', 'footerr', 'footerf', 'bkmkstart', 'bkmkend', 'pntext', 'pntxtb', 'pntxta', 'listtext', 'mmathPr', 'docvar', 'shpinst']);

export function readRtf(data: ArrayBuffer): { doc: JSONContent; page: PageSettings; warnings: string[] } {
  const src = new TextDecoder('latin1').decode(data);
  const warnings = new Set<string>();
  const fonts = new Map<number, string>();
  const colors: string[] = [];
  const styleNames = new Map<number, string>();
  const page = defaultPage();
  const out: JSONContent[] = [];
  let header = '', footer = '', noteEnd = false;
  /** Réglages propres à chaque section (\\sectd, \\pgwsxn…). */
  const sects: { w?: number; h?: number; l?: number; r?: number; t?: number; b?: number; land?: boolean; cont?: boolean }[] = [{}];

  const ch0 = (): CharState => ({ b: false, i: false, u: false, strike: false, sup: false, sub: false, fs: 22, f: 0, cf: 0, hl: 0, uc: 1 });
  let g: Group = { dest: null, ch: ch0(), skip: false };
  const stack: Group[] = [];
  let pa: ParaState = { li: 0, intbl: false, outline: -1, style: 0 };
  let inline: JSONContent[] = [];
  let fontText = '', colorBuf = { r: 0, g: 0, b: 0 }, styleText = '', noteText = '', hfText = '';
  let pictHex = '', pictType = '', pictW = 0, pictH = 0;
  let row: JSONContent[] = [], cellBlocks: JSONContent[] = [], rows: JSONContent[] = [];
  let pendingUnicodeSkip = 0;
  let fldInst = '';
  /** Champ de fusion en attente : ajouté avec la mise en forme de sa valeur affichée. */
  let mergeName = '';
  const putMerge = (mk: JSONContent['marks']) => { if (mergeName) inline.push({ type: 'mergeField', attrs: { name: mergeName }, marks: mk }); mergeName = ''; };
  let deff = 0;

  const marks = (c: CharState, linkHref?: string) => {
    const m: JSONContent['marks'] = [];
    if (c.b) m.push({ type: 'bold' });
    if (c.i) m.push({ type: 'italic' });
    if (c.u && !linkHref) m.push({ type: 'underline' });
    if (c.strike) m.push({ type: 'strike' });
    if (c.sup) m.push({ type: 'superscript' });
    if (c.sub) m.push({ type: 'subscript' });
    if (c.hl && colors[c.hl]) m.push({ type: 'highlight', attrs: { color: colors[c.hl] } });
    const ts: Record<string, string> = {};
    if (c.cf && colors[c.cf] && colors[c.cf] !== '#000000') ts.color = colors[c.cf];
    if (c.fs !== 22) ts.fontSize = `${c.fs / 2}pt`;
    const fname = fonts.get(c.f);
    if (fname && c.f !== deff) ts.fontFamily = fontStack(fname);
    if (Object.keys(ts).length) m.push({ type: 'textStyle', attrs: ts });
    return m.length ? m : undefined;
  };
  const addText = (t: string) => {
    if (!t) return;
    switch (g.dest) {
      case null: {
        const last = inline.at(-1);
        const mk = marks(g.ch);
        if (last?.type === 'text' && JSON.stringify(last.marks) === JSON.stringify(mk)) last.text += t;
        else inline.push({ type: 'text', text: t, marks: mk });
        break;
      }
      case 'fonttbl': fontText += t; break;
      case 'stylesheet-entry': styleText += t; break;
      case 'footnote': noteText += t; break;
      case 'header': case 'footer': hfText += t; break;
      case 'pict': pictHex += t.replace(/[^0-9a-fA-F]/g, ''); break;
      case 'fldinst': fldInst += t; break;
      case 'mergefield': putMerge(marks(g.ch)); break;
    }
  };
  const endPara = () => {
    const sty = styleNames.get(pa.style) ?? '';
    const hm = /heading\s*(\d)|titre\s*(\d)/i.exec(sty);
    const level = pa.outline >= 0 ? Math.min(3, pa.outline + 1) : hm ? Math.min(3, Number(hm[1] ?? hm[2])) : 0;
    const attrs: Record<string, unknown> = {};
    if (pa.align) attrs.textAlign = pa.align;
    if (pa.sl && pa.sl > 0 && Math.abs(pa.sl / 240 - 1.15) > 0.02) attrs.lineSpacing = String(Math.round((pa.sl / 240) * 100) / 100);
    if (pa.li && !pa.intbl) attrs.indentLeft = mmOf(pa.li);
    if (pa.ri && !pa.intbl) attrs.indentRight = mmOf(pa.ri);
    if (pa.fi && !pa.intbl) attrs.indentFirst = mmOf(pa.fi);
    if (pa.tabs?.length) attrs.tabs = [...pa.tabs].sort((x, y) => x.pos - y.pos);
    // Les puces écrites en texte (« • ») deviennent de vraies listes.
    let content = inline;
    let listType: string | null = null;
    const first = content[0];
    if (first?.type === 'text' && /^[•·▪◦-]\s*\t?\s*/.test(first.text!)) { listType = 'bulletList'; first.text = first.text!.replace(/^[•·▪◦-]\s*\t?\s*/, ''); }
    else if (first?.type === 'text' && /^\d+[.)]\t/.test(first.text!)) { listType = 'orderedList'; first.text = first.text!.replace(/^\d+[.)]\t/, ''); }
    content = content.filter((n) => n.type !== 'text' || n.text);
    const node: JSONContent = level ? { type: 'heading', attrs: { ...attrs, level }, content } : { type: 'paragraph', attrs, content };
    if (!content.length) delete node.content;
    inline = [];
    const target = pa.intbl ? cellBlocks : out;
    if (listType && !level) {
      const prev = target.at(-1);
      for (const k of ['indentLeft', 'indentFirst', 'indentRight', 'tabs']) delete node.attrs![k];
      if (prev?.type === listType) prev.content!.push({ type: 'listItem', content: [node] });
      else target.push({ type: listType, content: [{ type: 'listItem', content: [node] }] });
    } else target.push(node);
  };
  const flushTable = () => {
    if (rows.length) out.push({ type: 'table', content: rows });
    rows = [];
  };

  let i = 0;
  const n = src.length;
  while (i < n) {
    const c = src[i];
    if (c === '{') {
      stack.push(g);
      g = { dest: g.dest, ch: { ...g.ch }, skip: g.skip };
      if (g.dest === 'stylesheet') { g.dest = 'stylesheet-entry'; styleText = ''; }
      i++;
      continue;
    }
    if (c === '}') {
      const ended = g;
      g = stack.pop() ?? g;
      if (ended.dest !== g.dest) {
        if (ended.dest === 'mergefield') putMerge(marks(g.ch));
        if (ended.dest === 'footnote') { inline.push({ type: 'footnote', attrs: { text: noteText.trim(), ...(noteEnd ? { end: true } : {}) } }); noteText = ''; }
        if (ended.dest === 'header') { header = hfText; hfText = ''; }
        if (ended.dest === 'footer') { footer = hfText; hfText = ''; }
        if (ended.dest === 'pict' && pictHex) {
          if (pictType) {
            const bytes = pictHex.match(/.{2}/g)!.map((h) => String.fromCharCode(parseInt(h, 16))).join('');
            const node: JSONContent = { type: 'image', attrs: { src: `data:${pictType};base64,${btoa(bytes)}`, width: pictW || undefined } };
            if (inline.length) endPara();
            (pa.intbl ? cellBlocks : out).push(node);
          } else warnings.add($L('Images au format Windows (WMF/EMF) ignorées'));
          pictHex = ''; pictType = ''; pictW = pictH = 0;
        }
      }
      i++;
      continue;
    }
    if (c === '\\') {
      const nx = src[i + 1];
      if (nx === '\\' || nx === '{' || nx === '}') { if (!g.skip) addText(nx); i += 2; continue; }
      if (nx === "'") {
        const code = parseInt(src.substr(i + 2, 2), 16);
        if (pendingUnicodeSkip > 0) pendingUnicodeSkip--;
        else if (!g.skip) addText(CP1252[code] ?? String.fromCharCode(code));
        i += 4;
        continue;
      }
      // « \\* » : destination facultative, ignorée sauf exceptions (images).
      if (nx === '*') { g.skip = true; if (g.dest === null) g.dest = 'ignorable'; i += 2; continue; }
      if (nx === '~') { if (!g.skip) addText('\u00a0'); i += 2; continue; }
      if (nx === '-' ) { i += 2; continue; }
      if (nx === '_') { if (!g.skip) addText('-'); i += 2; continue; }
      if (nx === '\n' || nx === '\r') { if (!g.skip && g.dest === null) endPara(); i += 2; continue; }
      const m = /^\\([a-zA-Z]+)(-?\d+)? ?/.exec(src.slice(i, i + 40));
      if (!m) { i++; continue; }
      i += m[0].length;
      const word = m[1];
      const param = m[2] !== undefined ? Number(m[2]) : null;
      if (word === 'fldinst') { g.dest = 'fldinst'; g.skip = false; fldInst = ''; continue; }
      if (word === 'fldrslt') {
        // Champ « nombre de pages » d'un en-tête ou pied de page : on garde le champ, pas sa valeur figée.
        const parent = stack.at(-1)?.dest ?? null;
        const mf = /^\s*MERGEFIELD\s+(?:"([^"]+)"|(\S+))/i.exec(fldInst);
        if (mf && parent === null) { mergeName = mf[1] ?? mf[2]; g.dest = 'mergefield'; continue; }
        if (/NUMPAGES/.test(fldInst) && (parent === 'header' || parent === 'footer')) { hfText += '{PAGES}'; g.skip = true; g.dest = 'ignorable'; }
        else if (/^\s*PAGE\b/.test(fldInst) && (parent === 'header' || parent === 'footer')) { hfText += '{PAGE}'; g.skip = true; g.dest = 'ignorable'; }
        continue;
      }
      if (g.dest === 'ignorable' && word !== 'shppict' && word !== 'pict') continue;
      if (word === 'shppict') { g.dest = null; g.skip = false; continue; }
      if (SKIP.has(word)) { g.skip = true; g.dest = 'ignorable'; continue; }
      if (g.skip && word !== 'pict') continue;
      // Les réglages de paragraphe d'une note ou d'un en-tête ne touchent pas le paragraphe en cours.
      if (g.dest !== null && PARA_WORDS.has(word)) continue;
      switch (word) {
        case 'fonttbl': g.dest = 'fonttbl'; break;
        case 'colortbl': g.dest = 'colortbl'; colorBuf = { r: 0, g: 0, b: 0 }; break;
        case 'stylesheet': g.dest = 'stylesheet'; break;
        case 'footnote': g.dest = 'footnote'; noteText = ''; noteEnd = false; break;
        case 'ftnalt': noteEnd = true; break;
        case 'header': case 'footer': g.dest = word; hfText = ''; break;
        case 'pict': g.dest = 'pict'; g.skip = false; pictHex = ''; break;
        case 'pngblip': pictType = 'image/png'; break;
        case 'jpegblip': pictType = 'image/jpeg'; break;
        case 'picwgoal': pictW = Math.round((param ?? 0) / 15); break;
        case 'pichgoal': pictH = Math.round((param ?? 0) / 15); void pictH; break;
        case 'red': colorBuf.r = param ?? 0; break;
        case 'green': colorBuf.g = param ?? 0; break;
        case 'blue': colorBuf.b = param ?? 0; break;
        case 'deff': deff = param ?? 0; break;
        case 'f':
          if (g.dest === 'fonttbl') { fontText = ''; g.ch.f = param ?? 0; }
          else g.ch.f = param ?? 0;
          break;
        case 's': if (g.dest === 'stylesheet-entry') styleText = `\\s${param}`; else pa.style = param ?? 0; break;
        case 'par': if (g.dest === null) endPara(); else if (g.dest === 'footnote') noteText += ' '; break;
        case 'line': if (g.dest === null) inline.push({ type: 'hardBreak' }); break;
        case 'tab': addText('\t'); break;
        case 'bullet': addText('•'); break;
        case 'emdash': addText('—'); break;
        case 'endash': addText('–'); break;
        case 'lquote': addText('‘'); break;
        case 'rquote': addText('’'); break;
        case 'ldblquote': addText('“'); break;
        case 'rdblquote': addText('”'); break;
        case 'page': if (g.dest === null) { if (inline.length) endPara(); flushTable(); out.push({ type: 'pageBreak' }); } break;
        case 'chpgn': if (g.dest === 'header' || g.dest === 'footer') hfText += '{PAGE}'; break;
        case 'pard': pa = { li: 0, intbl: false, outline: -1, style: 0 }; break;
        case 'plain': { const uc = g.ch.uc; g.ch = ch0(); g.ch.uc = uc; g.ch.f = deff; break; }
        case 'b': g.ch.b = param !== 0; break;
        case 'i': g.ch.i = param !== 0; break;
        case 'ul': g.ch.u = param !== 0; break;
        case 'ulnone': g.ch.u = false; break;
        case 'strike': g.ch.strike = param !== 0; break;
        case 'super': g.ch.sup = true; break;
        case 'sub': g.ch.sub = true; break;
        case 'nosupersub': g.ch.sup = g.ch.sub = false; break;
        case 'fs': g.ch.fs = param ?? 22; break;
        case 'cf': g.ch.cf = param ?? 0; break;
        case 'highlight': case 'cb': g.ch.hl = param ?? 0; break;
        case 'uc': g.ch.uc = param ?? 1; break;
        case 'u': { let code = param ?? 63; if (code < 0) code += 65536; addText(String.fromCharCode(code)); pendingUnicodeSkip = g.ch.uc; break; }
        case 'qc': pa.align = 'center'; break;
        case 'qr': pa.align = 'right'; break;
        case 'qj': pa.align = 'justify'; break;
        case 'ql': pa.align = undefined; break;
        case 'sl': pa.sl = param ?? 0; break;
        case 'li': pa.li = param ?? 0; break;
        case 'ri': pa.ri = param ?? 0; break;
        case 'fi': pa.fi = param ?? 0; break;
        // Taquets : type et points de suite précèdent la position (\tx).
        case 'tqc': (pa.nextTab ??= {}).align = 'center'; break;
        case 'tqr': (pa.nextTab ??= {}).align = 'right'; break;
        case 'tqdec': (pa.nextTab ??= {}).align = 'decimal'; break;
        case 'tldot': case 'tlmdot': (pa.nextTab ??= {}).leader = 'dot'; break;
        case 'tlhyph': (pa.nextTab ??= {}).leader = 'hyphen'; break;
        case 'tlul': case 'tlth': case 'tleq': (pa.nextTab ??= {}).leader = 'underscore'; break;
        case 'tx': {
          if (param && param > 0) (pa.tabs ??= []).push({ pos: mmOf(param), align: pa.nextTab?.align ?? 'left', leader: pa.nextTab?.leader ?? 'none' });
          pa.nextTab = undefined;
          break;
        }
        case 'outlinelevel': pa.outline = param ?? -1; break;
        case 'intbl': pa.intbl = true; break;
        case 'cell': {
          if (inline.length) { endPara(); }
          row.push({ type: 'tableCell', attrs: { colspan: 1, rowspan: 1 }, content: cellBlocks.length ? cellBlocks : [{ type: 'paragraph' }] });
          cellBlocks = [];
          break;
        }
        case 'row': if (row.length) rows.push({ type: 'tableRow', content: row }); row = []; break;
        case 'sect': if (g.dest === null) { if (inline.length) endPara(); flushTable(); out.push({ type: 'sectionBreak' }); sects.push({}); } break;
        case 'pgwsxn': sects.at(-1)!.w = param ?? undefined; break;
        case 'pghsxn': sects.at(-1)!.h = param ?? undefined; break;
        case 'marglsxn': sects.at(-1)!.l = param ?? undefined; break;
        case 'margrsxn': sects.at(-1)!.r = param ?? undefined; break;
        case 'margtsxn': sects.at(-1)!.t = param ?? undefined; break;
        case 'margbsxn': sects.at(-1)!.b = param ?? undefined; break;
        case 'lndscpsxn': sects.at(-1)!.land = true; break;
        case 'sbknone': sects.at(-1)!.cont = true; break;
        case 'paperw': page.width = Math.round((param ?? 11906) / TW * 10) / 10; break;
        case 'paperh': page.height = Math.round((param ?? 16838) / TW * 10) / 10; break;
        case 'margl': page.margins.left = Math.round((param ?? 1417) / TW * 10) / 10; break;
        case 'margr': page.margins.right = Math.round((param ?? 1417) / TW * 10) / 10; break;
        case 'margt': page.margins.top = Math.round((param ?? 1417) / TW * 10) / 10; break;
        case 'margb': page.margins.bottom = Math.round((param ?? 1417) / TW * 10) / 10; break;
        case 'landscape': page.landscape = true; break;
        case 'cols': page.columns = Math.min(3, Math.max(1, param ?? 1)) as 1 | 2 | 3; break;
        case 'titlepg': page.differentFirst = true; break;
      }
      continue;
    }
    if (c === '\r' || c === '\n') { i++; continue; }
    // Texte brut jusqu'au prochain caractère spécial.
    let j = i;
    while (j < n && src[j] !== '\\' && src[j] !== '{' && src[j] !== '}' && src[j] !== '\r' && src[j] !== '\n') j++;
    let t = src.slice(i, j);
    i = j;
    if (pendingUnicodeSkip > 0) { const k = Math.min(pendingUnicodeSkip, t.length); t = t.slice(k); pendingUnicodeSkip -= k; }
    if (g.skip) continue;
    if (g.dest === 'fonttbl') {
      for (const ch of t) {
        if (ch === ';') { fonts.set(g.ch.f, fontText.trim()); fontText = ''; } else fontText += ch;
      }
      continue;
    }
    if (g.dest === 'colortbl') {
      for (const ch of t) if (ch === ';') { colors.push(`#${[colorBuf.r, colorBuf.g, colorBuf.b].map((v) => v.toString(16).padStart(2, '0')).join('')}`); colorBuf = { r: 0, g: 0, b: 0 }; }
      continue;
    }
    if (g.dest === 'stylesheet-entry') {
      const name = t.replace(/;.*$/, '').trim();
      const m = /\\s(\d+)/.exec(styleText);
      if (name) styleNames.set(m ? Number(m[1]) : 0, name);
      continue;
    }
    if (!pa.intbl && rows.length && g.dest === null && t.trim()) flushTable();
    addText(t);
  }
  if (inline.length) endPara();
  if (row.length) rows.push({ type: 'tableRow', content: row });
  flushTable();
  if (!out.length) out.push({ type: 'paragraph' });
  const w = page.width, h = page.height;
  if (w > h) { page.width = h; page.height = w; page.landscape = true; }
  page.paper = nearestPaper(page.width, page.height);
  // Sections : chaque saut porte la mise en page de la section qui le suit.
  const sized = (s: (typeof sects)[number]): SectionPage => {
    const mm = (v: number | undefined, d: number) => (v === undefined ? d : Math.round(v / TW * 10) / 10), m = page.margins;
    let sw = mm(s.w, page.landscape ? page.height : page.width), sh = mm(s.h, page.landscape ? page.width : page.height);
    const landscape = !!s.land || sw > sh;
    if (sw > sh) [sw, sh] = [sh, sw];
    return { width: sw, height: sh, landscape, paper: nearestPaper(sw, sh), margins: { top: mm(s.t, m.top), right: mm(s.r, m.right), bottom: mm(s.b, m.bottom), left: mm(s.l, m.left) } };
  };
  Object.assign(page, sized(sects[0]));
  let before = sectionPage(page), k = 0;
  for (let i = 0; i < out.length; i++) {
    if (out[i].type !== 'sectionBreak') continue;
    const next = sized(sects[++k]), same = JSON.stringify(next) === JSON.stringify(before);
    before = next;
    if (same && sects[k].cont) out.splice(i--, 1); else if (same) out[i] = { type: 'pageBreak' }; else out[i].attrs = { page: next };
  }
  const hfOf = (s: string): HeaderFooter => {
    const parts = s.replace(/\s+$/, '').split('\t');
    return parts.length >= 2 ? { left: parts[0].trim(), center: parts[1].trim(), right: parts.slice(2).join(' ').trim() } : { ...emptyHF(), left: s.trim() };
  };
  page.header = hfOf(header);
  page.footer = hfOf(footer);
  return { doc: { type: 'doc', content: out }, page, warnings: [...warnings] };
}
