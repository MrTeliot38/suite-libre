// Lecteur Microsoft Word (.docx) : conserve polices, couleurs, tailles, alignements, interlignes,
// retraits, listes, tableaux (cellules fusionnées), images, liens, notes, en-têtes et pieds de page,
// format et marges de la page.
// SPDX-License-Identifier: MPL-2.0
import { $L } from '@suite/ui/i18n';
import JSZip from 'jszip';
import { anchorWrap, attrsFromMeta, drawingMlFx, readMeta } from './picture-io';
import type { JSONContent } from '@tiptap/core';
import { DOC_THEMES, defaultPage, emptyHF, fontStack, nearestPaper, type HeaderFooter, type PageSettings, type ThemeKey } from './page';
import type { TabStop } from './editor';
import { fromOmml, toTex } from './math';
import { readSources, readWatermark } from './docx-extra';
import { finishRefs, readField } from './field-import';
import { sectionPage } from './sections';
import { newCommentId, type CommentData, type ParaMark, type Reply, type Stamp } from './review';
/** twips (1/20 pt) → mm, arrondi au centième. */
const mmOf = (tw: number) => Math.round(tw * 2540 / 1440 / 5) * 5 / 100; // au 0,05 mm près

type El = Element;
const kids = (el: El | null | undefined, name?: string): El[] => (el ? Array.from(el.children).filter((c) => !name || c.localName === name) : []);
const kid = (el: El | null | undefined, name: string): El | undefined => kids(el, name)[0];
const attr = (el: El | null | undefined, name: string) => el?.getAttribute(`w:${name}`) ?? el?.getAttribute(name) ?? null;
const on = (el: El | undefined) => !!el && !['0', 'false', 'off', 'none'].includes(attr(el, 'val') ?? 'true');
const parseXml = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
const MIME: Record<string, string> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' };
const HIGHLIGHT: Record<string, string> = {
  yellow: '#FFFF00', green: '#00FF00', cyan: '#00FFFF', magenta: '#FF00FF', blue: '#0000FF', red: '#FF0000', darkBlue: '#000080',
  darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000', darkYellow: '#808000', lightGray: '#C0C0C0', darkGray: '#808080', black: '#000000',
};

interface RunProps { b?: boolean; i?: boolean; u?: boolean; strike?: boolean; vert?: string; color?: string; sz?: number; font?: string; hl?: string }
interface ParaProps { jc?: string; line?: number; ind?: number; indR?: number; first?: number; tabs?: Map<number, TabStop>; numId?: string; ilvl?: number; pageBreakBefore?: boolean }
interface Style { name: string; basedOn?: string; rPr?: El; pPr?: El; type: string }

export interface DocxResult { doc: JSONContent; page: PageSettings; warnings: string[]; track?: boolean }
interface Rev { ins?: Stamp; del?: Stamp }

export async function readDocx(data: ArrayBuffer): Promise<DocxResult> {
  const zip = await JSZip.loadAsync(data);
  const text = async (path: string) => (await zip.file(path)?.async('string')) ?? null;
  const warnings = new Set<string>();
  const docXml = await text('word/document.xml');
  if (!docXml) throw new Error($L('document.xml introuvable'));
  const rels = async (path: string) => {
    const map = new Map<string, string>();
    const x = await text(path);
    if (x) for (const r of Array.from(parseXml(x).getElementsByTagName('Relationship'))) map.set(r.getAttribute('Id')!, r.getAttribute('Target')!);
    return map;
  };
  const docRels = await rels('word/_rels/document.xml.rels');

  // ---------- Thème, styles, numérotation, notes ----------
  const themeFonts = { minor: 'Calibri', major: 'Calibri Light' };
  const themeXml = await text('word/theme/theme1.xml');
  if (themeXml) {
    const t = parseXml(themeXml);
    const latin = (tag: string) => t.getElementsByTagName(tag)[0]?.getElementsByTagName('a:latin')[0]?.getAttribute('typeface');
    themeFonts.minor = latin('a:minorFont') || themeFonts.minor;
    themeFonts.major = latin('a:majorFont') || themeFonts.major;
  }
  const styles = new Map<string, Style>();
  let defaultRPr: El | undefined;
  const stylesXml = await text('word/styles.xml');
  if (stylesXml) {
    const sx = parseXml(stylesXml).documentElement;
    defaultRPr = kid(kid(kid(sx, 'docDefaults'), 'rPrDefault'), 'rPr');
    for (const st of kids(sx, 'style')) {
      styles.set(attr(st, 'styleId')!, { name: (attr(kid(st, 'name'), 'val') ?? '').toLowerCase(), basedOn: attr(kid(st, 'basedOn'), 'val') ?? undefined,
        rPr: kid(st, 'rPr'), pPr: kid(st, 'pPr'), type: attr(st, 'type') ?? '' });
    }
  }
  const numFormats = new Map<string, Map<number, string>>();
  const numXml = await text('word/numbering.xml');
  if (numXml) {
    const nx = parseXml(numXml).documentElement;
    const abstract = new Map<string, Map<number, string>>();
    for (const a of kids(nx, 'abstractNum')) {
      const lv = new Map<number, string>();
      for (const l of kids(a, 'lvl')) lv.set(Number(attr(l, 'ilvl')), attr(kid(l, 'numFmt'), 'val') ?? 'decimal');
      abstract.set(attr(a, 'abstractNumId')!, lv);
    }
    for (const n of kids(nx, 'num')) numFormats.set(attr(n, 'numId')!, abstract.get(attr(kid(n, 'abstractNumId'), 'val')!) ?? new Map());
  }

  const parseRPr = (r: El | undefined, into: RunProps = {}): RunProps => {
    if (!r) return into;
    for (const c of kids(r)) {
      switch (c.localName) {
        case 'b': into.b = on(c); break;
        case 'i': into.i = on(c); break;
        case 'u': into.u = attr(c, 'val') !== 'none'; break;
        case 'strike': case 'dstrike': into.strike = on(c); break;
        case 'vertAlign': into.vert = attr(c, 'val') ?? undefined; break;
        case 'color': { const v = attr(c, 'val'); if (v && v !== 'auto') into.color = `#${v.toUpperCase()}`; break; }
        case 'sz': into.sz = Number(attr(c, 'val')) / 2; break;
        case 'rFonts': {
          const th = attr(c, 'asciiTheme');
          into.font = attr(c, 'ascii') ?? attr(c, 'hAnsi') ?? (th ? (th.startsWith('major') ? themeFonts.major : themeFonts.minor) : into.font) ?? undefined;
          break;
        }
        case 'highlight': { const v = attr(c, 'val'); if (v && v !== 'none') into.hl = HIGHLIGHT[v] ?? '#FFFF00'; break; }
        case 'shd': { const f = attr(c, 'fill'); if (f && f !== 'auto' && f !== 'FFFFFF') into.hl = `#${f}`; break; }
      }
    }
    return into;
  };
  const styleChain = (id: string | null | undefined): Style[] => {
    const chain: Style[] = [];
    for (let s = id ? styles.get(id) : undefined, guard = 0; s && guard < 20; s = s.basedOn ? styles.get(s.basedOn) : undefined, guard++) chain.unshift(s);
    return chain;
  };
  const normalStyle = [...styles.entries()].find(([, s]) => s.type === 'paragraph' && s.name === 'normal')?.[0];
  const base = parseRPr(defaultRPr);
  for (const s of styleChain(normalStyle)) parseRPr(s.rPr, base);
  const baseFont = base.font ?? themeFonts.minor;
  const baseSize = base.sz ?? 11;
  const theme = (Object.keys(DOC_THEMES) as ThemeKey[]).find((k) => DOC_THEMES[k].body === baseFont);

  const readNotes = async (which: 'footnote' | 'endnote') => {
    const map = new Map<string, string>(), xml = await text(`word/${which}s.xml`);
    if (xml) for (const f of kids(parseXml(xml).documentElement, which))
      if (!attr(f, 'type')) map.set(attr(f, 'id')!, Array.from(f.getElementsByTagName('w:t')).map((t) => t.textContent).join('').trim());
    return map;
  };
  const footnotes = await readNotes('footnote'), endnotes = await readNotes('endnote');
  /** Repères visés par un renvoi (les autres signets de Word ne servent pas ici). */
  const wanted = new Set(Array.from(docXml.matchAll(/(?:PAGE)?REF\s+([\w.]+)/g)).map((m) => m[1]));
  /** Lettrine lue, en attente du paragraphe qu'elle ouvre. */
  let drop: { lines: number; text: string } | null = null;

  // ---------- Commentaires : fil, réponses, état résolu ----------
  const stampOf = (el: El): Stamp => ({ author: attr(el, 'author') ?? '', date: (attr(el, 'date') ?? '').replace(/\.\d+Z$/, 'Z') });
  const threads = new Map<string, { id: string; data: CommentData }>();
  const cmXml = await text('word/comments.xml');
  if (cmXml) {
    const ext = new Map<string, { done: boolean; parent: string | null }>();
    const exXml = await text('word/commentsExtended.xml');
    if (exXml) for (const e of kids(parseXml(exXml).documentElement, 'commentEx'))
      ext.set(e.getAttribute('w15:paraId') ?? '', { done: ['1', 'true'].includes(e.getAttribute('w15:done') ?? ''), parent: e.getAttribute('w15:paraIdParent') });
    const byPara = new Map<string, string>();
    const list = kids(parseXml(cmXml).documentElement, 'comment').map((c) => {
      const ps = Array.from(c.getElementsByTagName('w:p'));
      const para = ps.at(-1)?.getAttribute('w14:paraId') ?? '';
      const id = attr(c, 'id')!;
      if (para) byPara.set(para, id);
      const body = ps.map((p) => Array.from(p.getElementsByTagName('*')).map((t) => (t.localName === 't' ? t.textContent : t.localName === 'tab' ? '\t' : t.localName === 'br' ? '\n' : '')).join('')).join('\n').trim();
      return { id, para, reply: { ...stampOf(c), text: body } as Reply };
    });
    for (const c of list) {
      const e = ext.get(c.para);
      let parent = e?.parent ? byPara.get(e.parent) : undefined;
      for (let g = 0; parent && g < 20; g++) { const up = ext.get(list.find((x) => x.id === parent)?.para ?? '')?.parent; if (!up) break; parent = byPara.get(up); }
      const root = parent ? threads.get(parent) : undefined;
      if (root) { (root.data.replies ??= []).push(c.reply); continue; }
      threads.set(c.id, { id: newCommentId(), data: { ...c.reply, ...(e?.done ? { done: true } : {}) } });
    }
  }
  /** Repères des renvois : début lu, et ceux qui ne couvrent que le numéro d'une légende. */
  const marks = new Map<string, { name: string; at: number }>(), labels = new Set<string>();
  const openComments = new Set<string>(), seenComments = new Set<string>();
  const reviewMarks = (rev: Rev): NonNullable<JSONContent['marks']> => [
    ...(rev.ins ? [{ type: 'insertion', attrs: rev.ins }] : []), ...(rev.del ? [{ type: 'deletion', attrs: rev.del }] : []),
    ...[...openComments].map((id) => ({ type: 'comment', attrs: { ...threads.get(id)! } }))];
  const commentEdge = (n: El): boolean => {
    const id = attr(n, 'id') ?? '';
    if (n.localName === 'commentRangeStart') { if (threads.has(id)) { openComments.add(id); seenComments.add(id); } return true; }
    if (n.localName === 'commentRangeEnd') { openComments.delete(id); return true; }
    return false;
  };

  // ---------- Images ----------
  const image = async (rid: string | null, relMap: Map<string, string>, folder = 'word/') => {
    const target = rid ? relMap.get(rid) : undefined;
    if (!target) return null;
    const path = target.startsWith('/') ? target.slice(1) : folder + target.replace(/^\.\//, '');
    const ext = path.split('.').pop()!.toLowerCase();
    if (!MIME[ext]) { warnings.add($L('Image au format {0} non prise en charge', ext.toUpperCase())); return null; }
    const b64 = await zip.file(path)?.async('base64');
    return b64 ? `data:${MIME[ext]};base64,${b64}` : null;
  };

  // ---------- Paragraphes ----------
  const headingLevel = (styleId: string | null): number => {
    for (const s of styleChain(styleId).reverse()) {
      const m = /^(heading|titre)\s*(\d)$/.exec(s.name);
      if (m) return Math.min(3, Number(m[2]));
      if (s.name === 'title' || s.name === 'titre') return 1;
      const ol = attr(kid(s.pPr, 'outlineLvl'), 'val');
      if (ol !== null && Number(ol) < 9) return Math.min(3, Number(ol) + 1);
    }
    return 0;
  };
  const isQuote = (styleId: string | null) => styleChain(styleId).some((s) => /quote|citation/.test(s.name));
  const isCaption = (styleId: string | null) => styleChain(styleId).some((s) => /^(caption|légende)$/.test(s.name));
  const isToc = (styleId: string | null) => /^(toc|tm|tdm)\s*\d|toc heading|en-tête de table des matières/.test(styleChain(styleId).at(-1)?.name ?? '');

  const paraProps = (pPr: El | undefined, styleId: string | null): ParaProps => {
    const p: ParaProps = {};
    for (const src of [...styleChain(styleId).map((s) => s.pPr), pPr]) {
      if (!src) continue;
      const jc = attr(kid(src, 'jc'), 'val');
      if (jc) p.jc = jc;
      const sp = kid(src, 'spacing');
      if (sp && attr(sp, 'line') && (attr(sp, 'lineRule') ?? 'auto') === 'auto') p.line = Number(attr(sp, 'line')) / 240;
      const ind = kid(src, 'ind');
      const left = attr(ind, 'left') ?? attr(ind, 'start');
      if (left !== null) p.ind = Number(left);
      const right = attr(ind, 'right') ?? attr(ind, 'end');
      if (right !== null) p.indR = Number(right);
      const hanging = attr(ind, 'hanging'), firstLine = attr(ind, 'firstLine');
      if (hanging !== null) p.first = -Number(hanging);
      else if (firstLine !== null) p.first = Number(firstLine);
      // Taquets : ceux du style, puis ceux du paragraphe (« clear » retire un taquet hérité).
      for (const t of kids(kid(src, 'tabs')).filter((x) => x.localName === 'tab')) {
        const pos = Number(attr(t, 'pos'));
        const val = attr(t, 'val') ?? 'left';
        if (!Number.isFinite(pos)) continue;
        p.tabs ??= new Map();
        if (val === 'clear') { p.tabs.delete(pos); continue; }
        const align = ({ left: 'left', start: 'left', center: 'center', right: 'right', end: 'right', decimal: 'decimal' } as Record<string, TabStop['align']>)[val];
        if (!align || pos <= 0) continue;
        const ld = attr(t, 'leader');
        p.tabs.set(pos, { pos: mmOf(pos), align, leader: ld === 'dot' || ld === 'middleDot' ? 'dot' : ld === 'hyphen' ? 'hyphen' : ld === 'underscore' || ld === 'heavy' ? 'underscore' : 'none' });
      }
      if (on(kid(src, 'pageBreakBefore'))) p.pageBreakBefore = true;
    }
    const num = kid(pPr, 'numPr');
    if (num) { p.numId = attr(kid(num, 'numId'), 'val') ?? undefined; p.ilvl = Number(attr(kid(num, 'ilvl'), 'val') ?? 0); }
    if (p.numId === '0') p.numId = undefined;
    return p;
  };

  const marksFor = (rp: RunProps, heading: boolean, link?: string) => {
    const marks: JSONContent['marks'] = [];
    if (rp.b && !heading) marks.push({ type: 'bold' });
    if (rp.i) marks.push({ type: 'italic' });
    if (rp.u && !link) marks.push({ type: 'underline' });
    if (rp.strike) marks.push({ type: 'strike' });
    if (rp.vert === 'superscript') marks.push({ type: 'superscript' });
    if (rp.vert === 'subscript') marks.push({ type: 'subscript' });
    if (rp.hl) marks.push({ type: 'highlight', attrs: { color: rp.hl } });
    if (link) marks.push({ type: 'link', attrs: { href: link } });
    const ts: Record<string, string> = {};
    if (rp.color && rp.color !== '#000000') ts.color = rp.color;
    if (rp.sz && rp.sz !== baseSize && !heading) ts.fontSize = `${rp.sz}pt`;
    if (rp.font && (rp.font !== baseFont || !theme) && !heading) ts.fontFamily = fontStack(rp.font);
    if (Object.keys(ts).length) marks.push({ type: 'textStyle', attrs: ts });
    return marks.length ? marks : undefined;
  };

  /** Convertit le contenu d'un paragraphe ; les images et sauts de page le découpent en plusieurs blocs. */
  const paragraph = async (p: El, out: JSONContent[]) => {
    const pPr = kid(p, 'pPr');
    const styleId = attr(kid(pPr, 'pStyle'), 'val');
    const level = headingLevel(styleId);
    const pp = paraProps(pPr, styleId);
    const styleRun: RunProps = { ...base }, caption = !level && isCaption(styleId);
    if (!caption) for (const s of styleChain(styleId)) parseRPr(s.rPr, styleRun);
    const attrs: Record<string, unknown> = {};
    const frame = kid(pPr, 'framePr');
    if (frame && ['drop', 'margin'].includes(attr(frame, 'dropCap') ?? '')) {
      drop = { lines: Math.min(10, Math.max(2, Number(attr(frame, 'lines') ?? 3))), text: Array.from(p.getElementsByTagName('w:t')).map((t) => t.textContent).join('') };
      return { blocks: [], pp: {} as ParaProps, quote: false, toc: false, level: 0 };
    }
    if (caption) attrs.caption = true;
    const align = ({ center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify' } as Record<string, string>)[pp.jc ?? ''];
    if (align) attrs.textAlign = align;
    if (pp.line && Math.abs(pp.line - 1.15) > 0.02) attrs.lineSpacing = String(Math.round(pp.line * 100) / 100);
    // Dans une liste, les retraits viennent de la liste elle-même.
    if (!pp.numId) {
      if (pp.ind) attrs.indentLeft = mmOf(pp.ind);
      if (pp.indR) attrs.indentRight = mmOf(pp.indR);
      if (pp.first) attrs.indentFirst = mmOf(pp.first);
    }
    if (pp.tabs?.size) attrs.tabs = [...pp.tabs.values()].sort((a, b) => a.pos - b.pos);
    const block = (): JSONContent => (level ? { type: 'heading', attrs: { ...attrs, level }, content: [] } : { type: 'paragraph', attrs, content: [] });
    let cur = block();
    const blocks: JSONContent[] = [cur];
    if (pp.pageBreakBefore) out.push({ type: 'pageBreak' });
    let fieldDepth = 0;
    /** Champ en cours de lecture : son code, puis sa valeur affichée (gardée seulement si le champ n'est pas reconnu). */
    let instr = '', taken: { node: JSONContent; depth: number; rp?: RunProps } | null = null, shown = '';
    if (drop) { const d: { lines: number; text: string } = drop; drop = null; if (d.text && !level) { attrs.dropCap = d.lines; cur.content!.push({ type: 'text', text: d.text }); } }

    /** Ajoute un élément au paragraphe, avec ses marques de révision et ses commentaires. */
    const push = (n: JSONContent, rev: Rev) => {
      const extra = reviewMarks(rev);
      if (extra.length) n.marks = [...(n.marks ?? []), ...extra];
      cur.content!.push(n);
    };
    const runs = async (parent: El, link?: string, rev: Rev = {}) => {
      for (const node of kids(parent)) {
        if (commentEdge(node)) continue;
        switch (node.localName) {
          case 'bookmarkStart': {
            const name = attr(node, 'name') ?? '';
            if (wanted.has(name)) { marks.set(attr(node, 'id') ?? '', { name, at: cur.content!.length }); (cur.attrs ??= {}); cur.attrs['§marks'] = [...((cur.attrs['§marks'] as string[] | undefined) ?? []), name]; }
            break;
          }
          case 'bookmarkEnd': {
            const b = marks.get(attr(node, 'id') ?? '');
            // Le repère s'arrête après le numéro d'une légende : c'est « Figure 1 », pas le texte entier.
            if (b && cur.content!.at(-1)?.type === 'seqField') labels.add(b.name);
            break;
          }
          case 'oMath': push({ type: 'equation', attrs: { tex: toTex(fromOmml(node)), display: false } }, rev); break;
          case 'oMathPara':
            for (const m of kids(node, 'oMath')) push({ type: 'equation', attrs: { tex: toTex(fromOmml(m)), display: true } }, rev);
            if (!cur.attrs?.textAlign) cur.attrs = { ...cur.attrs, textAlign: 'center' };
            break;
          case 'r': {
            const rp = parseRPr(kid(node, 'rPr'), { ...styleRun, ...parseRPr(styles.get(attr(kid(kid(node, 'rPr'), 'rStyle'), 'val') ?? '')?.rPr) });
            for (const c of kids(node)) {
              if (c.localName === 'fldChar') {
                const t = attr(c, 'fldCharType');
                if (t === 'begin') { fieldDepth++; if (!taken) instr = ''; }
                else if (t === 'separate') { if (!taken) { const node = readField(instr); if (node) { taken = { node, depth: fieldDepth }; shown = ''; } } }
                else if (t === 'end') {
                  const node = !taken ? readField(instr) : fieldDepth <= taken.depth ? taken.node : null;
                  if (node) {
                    if (node.type === 'crossRef') node.attrs!['§text'] = shown;
                    push({ ...node, marks: marksFor(taken?.rp ?? rp, !!level, link) }, rev);
                    taken = null;
                  }
                  fieldDepth = Math.max(0, fieldDepth - 1);
                  if (!taken) instr = '';
                }
                continue;
              }
              if (c.localName === 'instrText' || c.localName === 'delInstrText') { if (!taken) instr += c.textContent ?? ''; continue; }
              if (taken) { if (c.localName !== 'rPr') { taken.rp ??= rp; if (c.localName === 't') shown += c.textContent ?? ''; } continue; }
              let t = '';
              if (c.localName === 't' || c.localName === 'delText') t = c.textContent ?? '';
              else if (c.localName === 'commentReference') {
                // Commentaire posé sur un point, sans passage : il s'attache au mot qui précède.
                const id = attr(c, 'id') ?? '', last = cur.content!.at(-1);
                if (threads.has(id) && !seenComments.has(id) && last) { seenComments.add(id); last.marks = [...(last.marks ?? []), { type: 'comment', attrs: { ...threads.get(id)! } }]; }
                continue;
              }
              else if (c.localName === 'tab') t = '\t';
              else if (c.localName === 'noBreakHyphen') t = '-';
              else if (c.localName === 'sym') t = String.fromCharCode(parseInt(attr(c, 'char') ?? '20', 16) || 32);
              else if (c.localName === 'br' || c.localName === 'cr') {
                if (attr(c, 'type') === 'page') { cur = block(); blocks.push({ type: 'pageBreak' }, cur); }
                else push({ type: 'hardBreak' }, rev);
                continue;
              } else if (c.localName === 'footnoteReference') {
                push({ type: 'footnote', attrs: { text: footnotes.get(attr(c, 'id')!) ?? '' } }, rev);
                continue;
              } else if (c.localName === 'endnoteReference') {
                push({ type: 'footnote', attrs: { text: endnotes.get(attr(c, 'id')!) ?? '', end: true } }, rev);
                continue;
              } else if (c.localName === 'drawing' || c.localName === 'pict') {
                await drawing(c, rev);
                continue;
              }
              if (t) push({ type: 'text', text: t, marks: marksFor(rp, !!level, link) }, rev);
            }
            break;
          }
          case 'hyperlink': {
            const rid = node.getAttribute('r:id');
            await runs(node, rid ? docRels.get(rid) : undefined, rev);
            break;
          }
          case 'ins': case 'moveTo': await runs(node, link, { ...rev, ins: stampOf(node) }); break;
          case 'del': case 'moveFrom': await runs(node, link, { ...rev, del: stampOf(node) }); break;
          case 'fldSimple': {
            const f = readField(attr(node, 'instr') ?? '');
            if (!f) { await runs(node, link, rev); break; }
            if (f.type === 'crossRef') f.attrs!['§text'] = Array.from(node.getElementsByTagName('w:t')).map((t) => t.textContent).join('');
            push({ ...f, marks: marksFor(parseRPr(kid(kid(node, 'r'), 'rPr'), { ...styleRun }), !!level, link) }, rev);
            break;
          }
          case 'smartTag': case 'customXml': await runs(node, link, rev); break;
          case 'sdt': await runs(kid(node, 'sdtContent')!, link, rev); break;
        }
      }
    };
    const drawing = async (c: El, rev: Rev) => {
      const docPr = c.getElementsByTagName('wp:docPr')[0];
      const descr = docPr?.getAttribute('descr') ?? '';
      const ext = c.getElementsByTagName('wp:extent')[0];
      const w = ext ? Math.round(Number(ext.getAttribute('cx')) / 9525) : undefined;
      const h = ext ? Math.round(Number(ext.getAttribute('cy')) / 9525) : undefined;
      // Formes et dessins créés par Texte : on retrouve l'objet modifiable.
      if (descr.startsWith('texte-shape:')) { try { push({ type: 'shape', attrs: JSON.parse(descr.slice(12)) }, rev); return; } catch { /* image ordinaire */ } }
      if (descr.startsWith('texte-ink:')) { try { cur = block(); blocks.push({ type: 'ink', attrs: JSON.parse(descr.slice(10)) }, cur); return; } catch { /* image ordinaire */ } }
      const blip = c.getElementsByTagName('a:blip')[0] ?? c.getElementsByTagName('v:imagedata')[0];
      const rid = blip?.getAttribute('r:embed') ?? blip?.getAttribute('r:id') ?? null;
      const src = await image(rid, docRels);
      if (!src) { if (!blip) warnings.add($L('Formes ou zones de texte Word simplifiées')); return; }
      const alt = docPr?.getAttribute('descr') ?? '';
      const anchor = c.getElementsByTagName('wp:anchor')[0];
      const meta = readMeta(docPr?.getAttribute('title'));
      let attrs: Record<string, unknown>;
      if (meta) {
        // Image enregistrée par Texte : on retrouve l'image d'origine et ses réglages.
        const orig = meta.orig ? await zip.file(`word/media/${meta.orig}`)?.async('base64') : undefined;
        const ext = meta.orig?.split('.').pop()?.toLowerCase() ?? '';
        attrs = attrsFromMeta(meta, src, orig && MIME[ext] ? `data:${MIME[ext]};base64,${orig}` : null, alt, w);
      } else {
        // Image de Word : rognage, rotation, couleurs et habillage repris tels quels.
        const fx = drawingMlFx(c);
        const turned = !!fx?.rot && fx.rot % 180 !== 0;
        attrs = { src, alt, width: turned ? h : w, fx, ...(anchor ? anchorWrap(anchor) : {}) };
      }
      const img: JSONContent = { type: 'image', attrs };
      cur = block();
      blocks.push(img, cur);
    };
    await runs(p);
    const pr = kid(pPr, 'rPr'), pi = kid(pr, 'ins') ?? kid(pr, 'moveTo'), pd = kid(pr, 'del') ?? kid(pr, 'moveFrom');
    if (pi || pd) cur.attrs = { ...cur.attrs, pmark: { kind: pd ? 'del' : 'ins', ...stampOf((pd ?? pi)!) } as ParaMark };
    for (const b of blocks) {
      if ((b.type === 'paragraph' || b.type === 'heading') && !b.content!.length) delete b.content;
    }
    // On évite les paragraphes vides créés autour d'une image ou d'un saut de page.
    const cleaned = blocks.length > 1 ? blocks.filter((b) => !((b.type === 'paragraph' || b.type === 'heading') && !b.content && !b.attrs?.pmark)) : blocks;
    return { blocks: cleaned, pp, quote: isQuote(styleId), toc: isToc(styleId), level };
  };

  // ---------- Tableaux ----------
  const table = async (tbl: El): Promise<JSONContent> => {
    const grid = kids(kid(tbl, 'tblGrid'), 'gridCol').map((g) => Math.round(Number(attr(g, 'w') ?? 0) / 15));
    const rows: JSONContent[] = [];
    const openMerge = new Map<number, JSONContent>();
    for (const tr of kids(tbl, 'tr')) {
      const header = on(kid(kid(tr, 'trPr'), 'tblHeader'));
      const cells: JSONContent[] = [];
      let col = 0;
      for (const tc of kids(tr, 'tc')) {
        const tcPr = kid(tc, 'tcPr');
        const span = Number(attr(kid(tcPr, 'gridSpan'), 'val') ?? 1);
        const vm = kid(tcPr, 'vMerge');
        const vmVal = vm ? attr(vm, 'val') ?? 'continue' : null;
        if (vmVal === 'continue' && openMerge.has(col)) {
          openMerge.get(col)!.attrs!.rowspan++;
          col += span;
          continue;
        }
        const content = await blocks(tc);
        const widths = grid.slice(col, col + span);
        const cell: JSONContent = { type: header ? 'tableHeader' : 'tableCell',
          attrs: { colspan: span, rowspan: 1, colwidth: widths.every((w) => w > 0) ? widths : null },
          content: content.length ? content : [{ type: 'paragraph' }] };
        if (vmVal === 'restart') openMerge.set(col, cell); else openMerge.delete(col);
        cells.push(cell);
        col += span;
      }
      if (cells.length) rows.push({ type: 'tableRow', content: cells });
    }
    return { type: 'table', content: rows };
  };

  // ---------- Blocs (corps, cellules) ----------
  const ends: El[] = [];
  async function blocks(parent: El): Promise<JSONContent[]> {
    const out: JSONContent[] = [];
    type Lvl = { level: number; ordered: boolean; list: JSONContent; lastItem?: JSONContent };
    let stack: Lvl[] = [];
    let quote: JSONContent | null = null;
    let tocOpen = false;
    const visit = async (nodes: El[]) => {
      for (const n of nodes) {
        if (n.localName === 'p') {
          const r = await paragraph(n, out), sect = kid(kid(n, 'pPr'), 'sectPr');
          // Fin de section : Word range les réglages de la section qui se termine dans son dernier paragraphe.
          if (sect && parent.localName === 'body') {
            if (!(r.blocks.length === 1 && r.blocks[0].type === 'paragraph' && !r.blocks[0].content)) out.push(...r.blocks);
            stack = []; quote = null; tocOpen = false;
            ends.push(sect);
            out.push({ type: 'sectionBreak', attrs: { page: null } });
            continue;
          }
          if (!r.blocks.length) continue;
          if (r.toc) {
            if (!tocOpen) { out.push({ type: 'tableOfContents' }); tocOpen = true; }
            continue;
          }
          tocOpen = false;
          if (r.pp.numId && !r.level) {
            quote = null;
            const fmt = numFormats.get(r.pp.numId)?.get(r.pp.ilvl ?? 0) ?? 'bullet';
            const ordered = fmt !== 'bullet' && fmt !== 'none';
            const level = r.pp.ilvl ?? 0;
            while (stack.length && (stack.at(-1)!.level > level || (stack.at(-1)!.level === level && stack.at(-1)!.ordered !== ordered))) stack.pop();
            if (!stack.length || stack.at(-1)!.level < level) {
              const list: JSONContent = { type: ordered ? 'orderedList' : 'bulletList', content: [] };
              const parentItem = stack.at(-1)?.lastItem;
              if (parentItem) parentItem.content!.push(list); else out.push(list);
              stack.push({ level, ordered, list });
            }
            const top = stack.at(-1)!;
            const item: JSONContent = { type: 'listItem', content: r.blocks.filter((b) => b.type !== 'pageBreak') };
            if (!item.content!.length) item.content = [{ type: 'paragraph' }];
            top.list.content!.push(item);
            top.lastItem = item;
            continue;
          }
          stack = [];
          if (r.quote && !r.level) {
            if (!quote) { quote = { type: 'blockquote', content: [] }; out.push(quote); }
            quote.content!.push(...r.blocks.filter((b) => b.type === 'paragraph'));
            continue;
          }
          quote = null;
          out.push(...r.blocks);
        } else if (n.localName === 'tbl') {
          stack = []; quote = null; tocOpen = false;
          out.push(await table(n));
        } else if (n.localName === 'sdt') {
          const gallery = n.getElementsByTagName('w:docPartGallery')[0]?.getAttribute('w:val') ?? '';
          if (/table of contents/i.test(gallery)) { out.push({ type: 'tableOfContents' }); continue; }
          if (/bibliograph/i.test(gallery) || kid(kid(n, 'sdtPr'), 'bibliography')) { out.push({ type: 'bibliography' }); continue; }
          await visit(kids(kid(n, 'sdtContent')));
        } else if (n.localName === 'customXml') {
          await visit(kids(n));
        } else commentEdge(n);
      }
    };
    await visit(kids(parent));
    return out;
  }

  const body = kid(parseXml(docXml).documentElement, 'body')!;
  const content = await blocks(body);

  finishRefs(content, labels);

  // ---------- Pages (une par section), en-têtes et pieds de page ----------
  const readSect = (sect: El): PageSettings => {
    const page = defaultPage();
    if (theme) page.theme = theme;
    const sz = kid(sect, 'pgSz');
    if (sz) {
      let w = Number(attr(sz, 'w')) / 56.6929, h = Number(attr(sz, 'h')) / 56.6929;
      const landscape = attr(sz, 'orient') === 'landscape' || w > h;
      if (w > h) [w, h] = [h, w];
      Object.assign(page, { width: Math.round(w * 10) / 10, height: Math.round(h * 10) / 10, landscape, paper: nearestPaper(w, h) });
    }
    const mar = kid(sect, 'pgMar');
    if (mar) {
      const mm = (k: string) => Math.max(0, Math.round(Math.abs(Number(attr(mar, k) ?? 1417)) / 56.6929 * 10) / 10);
      page.margins = { top: mm('top'), right: mm('right'), bottom: mm('bottom'), left: mm('left') };
    }
    const cols = Number(attr(kid(sect, 'cols'), 'num') ?? 1);
    page.columns = (Math.min(3, Math.max(1, cols)) as 1 | 2 | 3);
    page.differentFirst = !!kid(sect, 'titlePg') && on(kid(sect, 'titlePg'));
    const top = kids(kid(sect, 'pgBorders')).find((b) => !['nil', 'none'].includes(attr(b, 'val') ?? 'none'));
    if (top) {
      const v = attr(top, 'val') ?? 'single', sp = Number(attr(top, 'space') ?? 24) * 25.4 / 72, c = attr(top, 'color');
      page.border = { style: v === 'double' ? 'double' : /dash/i.test(v) ? 'dashed' : v === 'dotted' ? 'dotted' : 'single', width: Math.max(0.25, Number(attr(top, 'sz') ?? 4) / 8), color: c && c !== 'auto' ? `#${c}` : '#000000',
        inset: Math.round((attr(kid(sect, 'pgBorders'), 'offsetFrom') === 'page' ? sp : Math.max(0, page.margins.left - sp)) * 10) / 10 };
    }
    return page;
  };
  const last = kid(body, 'sectPr') ?? body.getElementsByTagName('w:sectPr')[0], sects = [...ends, ...(last && !ends.includes(last) ? [last] : [])];
  const all = sects.map(readSect), page = all[0] ?? defaultPage();
  if (!all.length && theme) page.theme = theme;
  if (sects.length) {
    const hf = async (tag: 'headerReference' | 'footerReference'): Promise<HeaderFooter> => {
      for (const sect of sects) {
        const ref = kids(sect, tag).find((r) => attr(r, 'type') === 'default') ?? kids(sect, tag)[0];
        const target = ref ? docRels.get(ref.getAttribute('r:id')!) : undefined, xml = target ? await text(`word/${target}`) : null;
        if (!xml) continue;
        const root = parseXml(xml).documentElement;
        page.watermark ??= readWatermark(root);
        const r = readHeaderFooter(root);
        if (r.left || r.center || r.right) return r;
      }
      return emptyHF();
    };
    page.header = await hf('headerReference');
    page.footer = await hf('footerReference');
  }
  // Chaque saut porte la mise en page de la section qui le suit ; une section « continue » de même format est ignorée.
  let sectionN = 0;
  for (let i = 0; i < content.length; i++) {
    if (content[i].type !== 'sectionBreak') continue;
    const prev = all[sectionN], next = all[++sectionN], same = !!next && JSON.stringify(sectionPage(prev)) === JSON.stringify(sectionPage(next));
    if (!next || (same && attr(kid(sects[sectionN], 'type'), 'val') === 'continuous')) { content.splice(i--, 1); continue; }
    if (next.columns !== page.columns) warnings.add($L('Les colonnes sont les mêmes dans tout le document'));
    content[i].attrs = { page: sectionPage(next) };
  }
  if (content.at(-1)?.type === 'sectionBreak') content.push({ type: 'paragraph' });
  if (content.some((c) => c.type === 'sectionBreak')) page.columns = 1;
  // Sources bibliographiques.
  for (const f of zip.file(/^customXml\/item\d+\.xml$/)) {
    const r = readSources(parseXml(await f.async('string')).documentElement);
    if (r) { if (r.sources.length) { page.sources = r.sources; page.citeStyle = r.style; } break; }
  }
  if (!content.length) content.push({ type: 'paragraph' });
  const setXml = await text('word/settings.xml');
  const track = setXml ? on(kid(parseXml(setXml).documentElement, 'trackRevisions')) : false;
  return { doc: { type: 'doc', content }, page, warnings: [...warnings], track };
}

/** Texte d'un en-tête ou pied de page Word, avec ses champs (numéro de page…), réparti en 3 zones. */
function readHeaderFooter(root: El): HeaderFooter {
  const FIELDS: Record<string, string> = { PAGE: '{PAGE}', NUMPAGES: '{PAGES}', SECTIONPAGES: '{PAGES}', DATE: '{DATE}', TIME: '{DATE}', TITLE: '{TITRE}' };
  for (const p of Array.from(root.getElementsByTagName('w:p'))) {
    let s = '';
    let field: string | null = null, inResult = false;
    const walk = (el: El) => {
      for (const c of kids(el)) {
        if (c.localName === 'pPr' || c.localName === 'rPr') continue;
        if (c.localName === 'fldSimple') { s += FIELDS[(attr(c, 'instr') ?? '').trim().split(/\s+/)[0]] ?? ''; continue; }
        if (c.localName === 'fldChar') {
          const t = attr(c, 'fldCharType');
          if (t === 'begin') { field = ''; inResult = false; }
          else if (t === 'separate') { inResult = true; s += FIELDS[(field ?? '').trim().split(/\s+/)[0]] ?? ''; }
          else if (t === 'end') { if (!inResult && field !== null) s += FIELDS[field.trim().split(/\s+/)[0]] ?? ''; field = null; inResult = false; }
          continue;
        }
        if (c.localName === 'instrText') { if (field !== null) field += c.textContent ?? ''; continue; }
        // La valeur affichée d'un champ (ex. « 3 ») est ignorée, mais on continue d'explorer pour trouver sa fin.
        if (c.localName === 't') { if (!inResult) s += c.textContent ?? ''; }
        else if (c.localName === 'tab' || c.localName === 'ptab') { if (!inResult) s += '\t'; }
        else walk(c);
      }
    };
    walk(p);
    if (!s.trim()) continue;
    const parts = s.split('\t');
    if (parts.length >= 2) return { left: parts[0].trim(), center: parts.length === 2 ? parts[1].trim() : parts[1].trim(), right: parts.slice(2).join(' ').trim() };
    const jc = attr(kid(kid(p, 'pPr'), 'jc'), 'val');
    const t = s.trim();
    return jc === 'center' ? { left: '', center: t, right: '' } : jc === 'right' || jc === 'end' ? { left: '', center: '', right: t } : { left: t, center: '', right: '' };
  }
  return emptyHF();
}
