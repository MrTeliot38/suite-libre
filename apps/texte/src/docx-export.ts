// Conversion du document Texte vers Microsoft Word (.docx).
// SPDX-License-Identifier: MPL-2.0
import { $L, locale } from '@suite/ui/i18n';
import JSZip from 'jszip';
import { PIC_MARK, preparePicture, type PicMeta } from './picture-io';
import {
  AlignmentType, Document, ExternalHyperlink, FootnoteReferenceRun, Footer, Header, HeadingLevel, ImageRun, LevelFormat,
  HorizontalPositionAlign, HorizontalPositionRelativeFrom, type IFloating, Packer, PageBreak, TextWrappingSide, TextWrappingType, VerticalPositionRelativeFrom, PageNumber, PageOrientation, Paragraph, ShadingType, Table, TableCell, TableRow, TabStopType, TextRun, WidthType,
  type IParagraphOptions, type IRunOptions, type ParagraphChild,
  Tab, CommentRangeEnd, CommentRangeStart, CommentReference, DeletedTextRun, InsertedTextRun, XmlAttributeComponent, XmlComponent,
  type ICommentOptions, EndnoteReferenceRun, SectionType, type ISectionOptions,
} from 'docx';
import { commentRanges, initials, type ParaMark, type Stamp } from './review';
import type { JSONContent } from '@tiptap/core';
import { DOC_THEMES, firstFont, hfIsEmpty, type HeaderFooter, type PageSettings } from './page';
import { parseTabs, type TocEntry } from './editor';
import { inkToPng, shapeToPng, type ShapeAttrs } from './objects';
import { geometry } from './page';
import type { SectionPage } from './sections';
import { bibliography, computeFields, pageOfAnchor } from './fields';
import { parseTex, toOmml } from './math';
import { addSources, LCID, watermarkXml } from './docx-extra';

const MM = 56.6929; // twips par millimètre
const hex = (c?: string) => (c && /^#[0-9a-f]{6}$/i.test(c) ? c.slice(1).toUpperCase() : undefined);
const ALIGN: Record<string, (typeof AlignmentType)[keyof typeof AlignmentType]> = {
  left: AlignmentType.LEFT, center: AlignmentType.CENTER, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED,
};
const HEADINGS = [HeadingLevel.HEADING_1, HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3];

export function imageSize(src: string): Promise<{ w: number; h: number }> {
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve({ w: img.naturalWidth || 1, h: img.naturalHeight || 1 });
    img.onerror = () => resolve({ w: 300, h: 200 });
    img.src = src;
  });
}
export function dataUrlBytes(src: string): { data: Uint8Array; type: 'png' | 'jpg' | 'gif' | 'bmp'; mime: string } | null {
  const m = /^data:image\/(png|jpe?g|gif|bmp);base64,(.*)$/i.exec(src);
  if (!m) return null;
  const bin = atob(m[2]);
  const data = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) data[i] = bin.charCodeAt(i);
  const t = m[1].toLowerCase();
  return { data, type: t === 'jpeg' ? 'jpg' : (t as 'png' | 'jpg' | 'gif' | 'bmp'), mime: `image/${t === 'jpg' ? 'jpeg' : t}` };
}
/** Les images WebP ou SVG sont converties en PNG, seul format universel. */
export async function toRaster(src: string): Promise<string> {
  if (/^data:image\/(png|jpe?g|gif|bmp);/i.test(src)) return src;
  const { w, h } = await imageSize(src);
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement('canvas');
      c.width = w; c.height = h;
      c.getContext('2d')!.drawImage(img, 0, 0);
      resolve(c.toDataURL('image/png'));
    };
    img.onerror = () => resolve('');
    img.src = src;
  });
}

/** Ajout ou suppression suivis (w:ins, w:del) autour d'un élément quelconque. */
class RevAttrs extends XmlAttributeComponent<{ id: number; author: string; date: string }> {
  protected readonly xmlKeys = { id: 'w:id', author: 'w:author', date: 'w:date' };
}
class Revision extends XmlComponent {
  constructor(tag: 'w:ins' | 'w:del', a: { id: number; author: string; date: string }, child: XmlComponent) {
    super(tag);
    this.root.push(new RevAttrs(a), child);
  }
}

/** Élément Word simple : une balise, ses attributs éventuels, puis son texte ou ses enfants. */
class Raw extends XmlComponent {
  constructor(tag: string, attrs?: Record<string, string>, text?: string, children: (XmlComponent | ParagraphChild)[] = []) {
    super(tag);
    if (attrs && Object.keys(attrs).length) this.root.push({ _attr: attrs } as unknown as XmlComponent);
    if (text !== undefined) this.root.push(text);
    this.root.push(...children as XmlComponent[]);
  }
}
/** Morceau de Word déjà écrit en XML (équation, filigrane). */
function rawXml(xml: string): Raw {
  const wrap = `<x xmlns:w="w" xmlns:m="m" xmlns:v="v" xmlns:o="o">${xml}</x>`;
  const build = (el: Element): Raw => new Raw(el.nodeName, Object.fromEntries(Array.from(el.attributes).map((a) => [a.name, a.value])), el.children.length ? undefined : el.textContent || undefined, Array.from(el.children).map(build));
  return build(new DOMParser().parseFromString(wrap, 'application/xml').documentElement.firstElementChild!);
}
const char = (t: string) => new Raw('w:fldChar', { 'w:fldCharType': t });
/** Champ Word : son code, puis sa valeur affichée. */
function field(code: string, value: string, opts: IRunOptions, del = false): TextRun[] {
  const sp = { 'xml:space': 'preserve' };
  return [char('begin'), new Raw(del ? 'w:delInstrText' : 'w:instrText', sp, ` ${code} `), char('separate'), new Raw(del ? 'w:delText' : 'w:t', sp, value), char('end')].map((c) => new TextRun({ ...opts, children: [c as unknown as string] }));
}
const bookmark = (ctx: Ctx, name: string, inner: ParagraphChild[]): ParagraphChild[] => {
  const id = String(++ctx.rev);
  return [new Raw('w:bookmarkStart', { 'w:id': id, 'w:name': name }) as unknown as ParagraphChild, ...inner, new Raw('w:bookmarkEnd', { 'w:id': id }) as unknown as ParagraphChild];
};

interface Ctx {
  /** Révision : numéros des modifications, début et fin des commentaires. */
  rev: number; comments: ReturnType<typeof commentRanges>; commentIds: number[][];
  /** Valeur des champs (numéros, renvois, citations) et bibliographie. */
  fields: Map<unknown, string>; biblio: ReturnType<typeof bibliography>; ends: Record<number, { children: Paragraph[] }>; endId: number;
  heading: { font: string; color?: string };
  toc: TocEntry[]; notes: Record<number, { children: Paragraph[] }>; noteId: number; textW: number;
  /** Images flottantes à ancrer dans le paragraphe suivant. */
  float: ImageRun[];
  /** Images d'origine à joindre (pour pouvoir annuler le rognage, la rotation…). */
  origs: { name: string; data: Uint8Array }[];
}

async function image(src: string, w: number, h: number, alt?: string, opts: { title?: string; floating?: IFloating } = {}): Promise<ImageRun | null> {
  const img = dataUrlBytes(await toRaster(src));
  if (!img) return null;
  return new ImageRun({ type: img.type, data: img.data, transformation: { width: Math.round(w), height: Math.round(h) },
    altText: alt || opts.title ? { name: 'Image', title: opts.title ?? '', description: alt ?? '' } : undefined, floating: opts.floating });
}

const EMU = 9525;
/** Habillage Word correspondant à celui de Texte. */
function floatingOf(meta: PicMeta): IFloating | undefined {
  const gap = { left: 114300, right: 114300, top: 0, bottom: 57150 };
  const H = { relative: HorizontalPositionRelativeFrom.COLUMN } as const;
  const V = { relative: VerticalPositionRelativeFrom.PARAGRAPH, offset: 0 } as const;
  switch (meta.wrap) {
    case 'left': case 'right':
      return { horizontalPosition: { ...H, align: meta.wrap === 'right' ? HorizontalPositionAlign.RIGHT : HorizontalPositionAlign.LEFT }, verticalPosition: V,
        wrap: { type: TextWrappingType.SQUARE, side: TextWrappingSide.BOTH_SIDES }, margins: gap, allowOverlap: false };
    case 'top':
      return { horizontalPosition: { ...H, align: meta.align === 'center' ? HorizontalPositionAlign.CENTER : meta.align === 'right' ? HorizontalPositionAlign.RIGHT : HorizontalPositionAlign.LEFT },
        verticalPosition: V, wrap: { type: TextWrappingType.TOP_AND_BOTTOM }, margins: gap, allowOverlap: false };
    case 'behind': case 'front':
      return { horizontalPosition: { ...H, offset: Math.round((meta.x ?? 0) * EMU) }, verticalPosition: { ...V, offset: Math.round((meta.y ?? 0) * EMU) },
        wrap: { type: TextWrappingType.NONE }, behindDocument: meta.wrap === 'behind', allowOverlap: true };
    default: return undefined;
  }
}
/** Paragraphe minuscule qui ne sert qu'à ancrer des images flottantes. */
const anchorPara = (ctx: Ctx) => new Paragraph({ children: ctx.float.splice(0), spacing: { before: 0, after: 0, line: 20, lineRule: 'exact' } });

async function runs(nodes: JSONContent[] = [], ctx: Ctx): Promise<ParagraphChild[]> {
  const out: ParagraphChild[] = [];
  const stamp = (a: Record<string, unknown>) => ({ id: ++ctx.rev, author: (a as unknown as Stamp).author || $L('Auteur inconnu'), date: (a as unknown as Stamp).date || new Date(0).toISOString() });
  for (const n of nodes) {
    for (const i of ctx.comments.starts.get(n) ?? []) for (const id of ctx.commentIds[i]) out.push(new CommentRangeStart(id));
    out.push(...await one(n));
    for (const i of ctx.comments.ends.get(n) ?? []) for (const id of ctx.commentIds[i]) out.push(new CommentRangeEnd(id), new TextRun({ children: [new CommentReference(id)] }));
  }
  return out;

  async function one(n: JSONContent): Promise<ParagraphChild[]> {
    const marks = Object.fromEntries((n.marks ?? []).map((m) => [m.type, m.attrs ?? {}]));
    const { insertion, deletion } = marks;
    /** Objets autres que du texte : entourés de w:ins ou w:del. */
    const wrap = (r: ParagraphChild): ParagraphChild => {
      if (deletion) r = new Revision('w:del', stamp(deletion), r as XmlComponent) as unknown as ParagraphChild;
      if (insertion) r = new Revision('w:ins', stamp(insertion), r as XmlComponent) as unknown as ParagraphChild;
      return r;
    };
    if (n.type === 'hardBreak') return [wrap(new TextRun({ text: '', break: 1 }))];
    if (n.type === 'footnote' && n.attrs?.end) {
      const id = ++ctx.endId;
      ctx.ends[id] = { children: [new Paragraph({ children: [new TextRun({ text: n.attrs?.text ?? '', size: 18 })] })] };
      return [wrap(new EndnoteReferenceRun(id))];
    }
    if (n.type === 'equation') return [wrap(rawXml(toOmml(parseTex(String(n.attrs?.tex ?? '')), !!n.attrs?.display)) as unknown as ParagraphChild)];
    if (n.type === 'footnote') {
      const id = ++ctx.noteId;
      ctx.notes[id] = { children: [new Paragraph({ children: [new TextRun({ text: n.attrs?.text ?? '', size: 18 })] })] };
      return [wrap(new FootnoteReferenceRun(id))];
    }
    if (n.type === 'shape') {
      const a = n.attrs as ShapeAttrs;
      const png = await shapeToPng(a);
      const r = png && await image(png, a.width, a.height, `texte-shape:${JSON.stringify(a)}`);
      return r ? [wrap(r)] : [];
    }
    // Champs : même écriture que Word, relus par Word et LibreOffice.
    let code: string | null = null, value = ctx.fields.get(n) ?? '';
    const a = n.attrs ?? {};
    if (n.type === 'mergeField') { code = `MERGEFIELD "${String(a.name ?? '').replace(/"/g, '')}"`; value = `«${a.name ?? ''}»`; }
    else if (n.type === 'seqField') code = `SEQ ${String(a.name).replace(/\s/g, '_')} \\* ARABIC`;
    else if (n.type === 'crossRef') code = a.kind === 'page' ? `PAGEREF ${a.target} \\h` : `REF ${a.target}${a.kind === 'label' ? 'L' : ''} \\h`;
    else if (n.type === 'citation') code = `CITATION ${a.tag}${a.pages ? ` \\p "${String(a.pages).replace(/"/g, '')}"` : ''} \\l ${LCID()}`;
    if (code === null && (n.type !== 'text' || !n.text)) return [];
    const ts = marks.textStyle ?? {};
    const size = typeof ts.fontSize === 'string' ? parseFloat(ts.fontSize) : undefined;
    const opts: IRunOptions = {
      // Les tabulations deviennent de vraies tabulations Word (<w:tab/>).
      ...(!n.text ? {} : n.text.includes('\t') ? { children: n.text.split('\t').flatMap((t, k) => (k ? [new Tab(), ...(t ? [t] : [])] : t ? [t] : [])) } : { text: n.text }),
      bold: 'bold' in marks || undefined,
      italics: 'italic' in marks || undefined,
      underline: 'underline' in marks ? {} : undefined,
      strike: 'strike' in marks || undefined,
      subScript: 'subscript' in marks || undefined,
      superScript: 'superscript' in marks || undefined,
      color: hex(ts.color),
      font: ts.fontFamily ? firstFont(ts.fontFamily) : 'code' in marks ? 'Courier New' : undefined,
      size: size ? Math.round(size * 2) : undefined,
      shading: marks.highlight ? { type: ShadingType.CLEAR, color: 'auto', fill: hex(marks.highlight.color) ?? 'FFFF00' } : undefined,
      style: marks.link ? 'Hyperlink' : undefined,
    };
    if (code !== null) {
      const parts = field(code, value, opts, !!deletion).map(wrap);
      if (n.type !== 'citation') return parts;
      return [new Raw('w:sdt', {}, undefined, [new Raw('w:sdtPr', {}, undefined, [new Raw('w:id', { 'w:val': String(700000 + ++ctx.rev) }), new Raw('w:citation')]), new Raw('w:sdtContent', {}, undefined, parts)]) as unknown as ParagraphChild];
    }
    let run: ParagraphChild = deletion ? new DeletedTextRun({ ...opts, ...stamp(deletion) }) : insertion ? new InsertedTextRun({ ...opts, ...stamp(insertion) }) : new TextRun(opts);
    if (deletion && insertion) run = new Revision('w:ins', stamp(insertion), run as XmlComponent) as unknown as ParagraphChild;
    return [marks.link?.href ? new ExternalHyperlink({ link: marks.link.href, children: [run] }) : run];
  }
}

const twip = (mm: number) => Math.round(mm * 1440 / 25.4);
/** Retraits du paragraphe (mm → twips) ; la 1re ligne est positive (« firstLine ») ou négative (« hanging »). */
function indentOf(a: Record<string, unknown> | undefined): IParagraphOptions['indent'] {
  const l = Number(a?.indentLeft) || 0, r = Number(a?.indentRight) || 0, f = Number(a?.indentFirst) || 0;
  if (!l && !r && !f) return undefined;
  return { left: twip(l), right: r ? twip(r) : undefined, firstLine: f > 0 ? twip(f) : undefined, hanging: f < 0 ? twip(-f) : undefined };
}

/** Saut de paragraphe ajouté ou supprimé (suivi des modifications). */
function paraMark(p: ParaMark | null | undefined, ctx: Ctx): IParagraphOptions['run'] {
  if (!p) return undefined;
  const a = { id: ++ctx.rev, author: p.author || $L('Auteur inconnu'), date: p.date || new Date(0).toISOString() };
  return p.kind === 'ins' ? { insertion: a } : { deletion: a };
}

/** Contenu d'un titre ou d'une légende, entouré du repère que visent les renvois (tout le texte, et « Figure 1 » seul). */
async function anchored(n: JSONContent, list: JSONContent[], ctx: Ctx): Promise<ParagraphChild[]> {
  const id = n.attrs?.anchor as string | null, k = n.attrs?.caption ? list.findIndex((c) => c.type === 'seqField') : -1;
  if (!id) return runs(list, ctx);
  return bookmark(ctx, id, k < 0 ? await runs(list, ctx) : [...bookmark(ctx, `${id}L`, await runs(list.slice(0, k + 1), ctx)), ...await runs(list.slice(k + 1), ctx)]);
}

async function blocks(nodes: JSONContent[] = [], ctx: Ctx, extra: Partial<IParagraphOptions> = {}, listLevel = -1): Promise<(Paragraph | Table)[]> {
  const out: (Paragraph | Table)[] = [];
  for (const n of nodes) {
    const align = ALIGN[n.attrs?.textAlign as string];
    const ls = parseFloat(n.attrs?.lineSpacing);
    const para: Partial<IParagraphOptions> = {
      alignment: align,
      spacing: ls ? { line: Math.round(240 * ls) } : undefined,
      indent: indentOf(n.attrs),
      run: paraMark(n.attrs?.pmark as ParaMark | null, ctx),
      tabStops: parseTabs(n.attrs?.tabs).map((t) => ({ type: t.align, position: twip(t.pos), leader: t.leader && t.leader !== 'none' ? t.leader : undefined })),
    };
    // Une image flottante s'ancre au paragraphe qui la suit ; sinon dans un paragraphe à elle.
    if (ctx.float.length && !['paragraph', 'heading', 'image', 'blockquote', 'bulletList', 'orderedList'].includes(n.type ?? '')) out.push(anchorPara(ctx));
    switch (n.type) {
      case 'paragraph':
      {
        let list = n.content ?? [];
        const dc = Number(n.attrs?.dropCap) || 0, first = list[0], m = dc && first?.type === 'text' ? /^[\s\u00a0«“"'(]*\S/u.exec(first.text!) : null;
        if (m) {
          // Lettrine : comme dans Word, la lettre vit dans un petit cadre placé avant le paragraphe.
          const h = 15.4 * dc;
          out.push(new Paragraph({ keepNext: true, spacing: { before: 0, after: 0, line: Math.round(h * 20), lineRule: 'exact' },
            frame: { type: 'alignment', dropCap: 'drop', lines: dc, wrap: 'around', width: 0, height: 0, anchor: { horizontal: 'text', vertical: 'text' }, alignment: {} as never },
            children: [new TextRun({ text: m[0], size: Math.round(h * 1.32) * 2, font: ctx.heading.font, color: ctx.heading.color, position: `-${Math.round(dc * 1.5)}pt` })] }));
          list = [{ ...first, text: first.text!.slice(m[0].length) }, ...list.slice(1)];
        }
        const caption = n.attrs?.caption ? { style: 'Caption' } : {};
        out.push(new Paragraph({ ...para, ...extra, ...caption, children: [...ctx.float.splice(0), ...await anchored(n, list, ctx)] }));
        break;
      }
      case 'heading':
        out.push(new Paragraph({ ...para, heading: HEADINGS[n.attrs?.level ?? 1], children: [...ctx.float.splice(0), ...await anchored(n, n.content ?? [], ctx)] }));
        break;
      case 'blockquote':
        out.push(...await blocks(n.content, ctx, { style: 'Quote' }));
        break;
      case 'codeBlock':
        for (const line of (n.content?.[0]?.text ?? '').split('\n'))
          out.push(new Paragraph({ children: [new TextRun({ text: line, font: 'Courier New', size: 20 })] }));
        break;
      case 'bulletList':
      case 'orderedList': {
        const reference = n.type === 'bulletList' ? 'puces' : 'numeros';
        for (const item of n.content ?? []) {
          for (const child of item.content ?? []) {
            if (child.type === 'bulletList' || child.type === 'orderedList') out.push(...await blocks([child], ctx, {}, listLevel + 1));
            else out.push(...await blocks([child], ctx, { numbering: { reference, level: Math.min(listLevel + 1, 8) } }, listLevel + 1));
          }
        }
        break;
      }
      case 'table': {
        const rows: TableRow[] = [];
        for (const r of n.content ?? []) {
          const isHeader = r.content?.every((c) => c.type === 'tableHeader') ?? false;
          const cells: TableCell[] = [];
          for (const c of r.content ?? []) {
            const kids = (await blocks(c.content, ctx)).filter((b): b is Paragraph => b instanceof Paragraph);
            const cw = c.attrs?.colwidth as number[] | null;
            cells.push(new TableCell({ children: kids.length ? kids : [new Paragraph('')],
              columnSpan: (c.attrs?.colspan ?? 1) > 1 ? c.attrs!.colspan : undefined, rowSpan: (c.attrs?.rowspan ?? 1) > 1 ? c.attrs!.rowspan : undefined,
              width: cw?.length ? { size: Math.round(cw.reduce((a, b) => a + b, 0) * 15), type: WidthType.DXA } : undefined,
              shading: c.type === 'tableHeader' ? { type: ShadingType.CLEAR, color: 'auto', fill: 'E8ECF8' } : undefined }));
          }
          rows.push(new TableRow({ children: cells, tableHeader: isHeader || undefined }));
        }
        out.push(new Table({ rows, width: { size: 100, type: WidthType.PERCENTAGE } }));
        break;
      }
      case 'image': {
        const p = await preparePicture(n.attrs ?? {}, ctx.textW);
        let title: string | undefined;
        if (p.meta) {
          const orig = p.original ? dataUrlBytes(await toRaster(p.original)) : null;
          if (orig) { p.meta.orig = `texte-orig-${ctx.origs.length + 1}.${orig.type}`; ctx.origs.push({ name: p.meta.orig, data: orig.data }); }
          title = PIC_MARK + JSON.stringify(p.meta);
        }
        const floating = p.meta ? floatingOf(p.meta) : undefined;
        const r = await image(p.url, p.w, p.h, n.attrs?.alt ?? undefined, { title, floating });
        if (!r) break;
        if (floating) ctx.float.push(r);
        else out.push(new Paragraph({ children: [r], alignment: ALIGN[(n.attrs?.align as string) ?? 'left'] }));
        break;
      }
      case 'ink': {
        const h = n.attrs?.height ?? 220;
        const png = await inkToPng(n.attrs?.strokes ?? '[]', ctx.textW, h);
        const r = png && await image(png, ctx.textW, h, `texte-ink:${JSON.stringify(n.attrs)}`);
        if (r) out.push(new Paragraph({ children: [r] }));
        break;
      }
      case 'pageBreak':
        out.push(new Paragraph({ children: [new PageBreak()] }));
        break;
      case 'bibliography': {
        const list = ctx.biblio.length ? ctx.biblio : [[{ t: '' }]];
        const kids = [new Paragraph({ style: 'TOCHeading', children: [new TextRun($L('Bibliographie'))] }), ...list.map((e, i) => new Paragraph({ indent: { left: 709, hanging: 709 }, children: [
          ...(i ? [] : [char('begin'), new Raw('w:instrText', { 'xml:space': 'preserve' }, ` BIBLIOGRAPHY \\l ${LCID()} `), char('separate')].map((c) => new TextRun({ children: [c as unknown as string] }))),
          ...e.map((x) => new TextRun({ text: x.t, italics: ('i' in x && x.i) || undefined })),
          ...(i === list.length - 1 ? [new TextRun({ children: [char('end') as unknown as string] })] : [])] }))];
        out.push(new Raw('w:sdt', {}, undefined, [new Raw('w:sdtPr', {}, undefined, [new Raw('w:id', { 'w:val': String(700000 + ++ctx.rev) }), new Raw('w:bibliography')]), new Raw('w:sdtContent', {}, undefined, kids)]) as unknown as Paragraph);
        break;
      }
      case 'horizontalRule':
        out.push(new Paragraph({ border: { bottom: { style: 'single', size: 6, color: 'AAAAAA', space: 1 } }, children: [] }));
        break;
      case 'tableOfContents':
        out.push(new Paragraph({ style: 'TOCHeading', children: [new TextRun($L('Table des matières'))] }));
        for (const e of ctx.toc) out.push(new Paragraph({ style: `TOC${e.level}`, children: [new TextRun(e.text)] }));
        break;
    }
  }
  return out;
}

/** Une zone d'en-tête Word : trois parties séparées par des tabulations, champs de page compris. */
function hfParagraph(hf: HeaderFooter, title: string, widthTw: number): Paragraph {
  const parts = (text: string): TextRun[] => text.split(/(\{PAGE\}|\{PAGES\}|\{DATE\}|\{TITRE\})/).filter(Boolean).map((t) =>
    t === '{PAGE}' ? new TextRun({ children: [PageNumber.CURRENT], size: 18 })
      : t === '{PAGES}' ? new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 18 })
        : new TextRun({ text: t === '{DATE}' ? new Date().toLocaleDateString(locale) : t === '{TITRE}' ? title : t, size: 18 }));
  return new Paragraph({
    tabStops: [{ type: TabStopType.CENTER, position: Math.round(widthTw / 2) }, { type: TabStopType.RIGHT, position: Math.round(widthTw) }],
    children: [...parts(hf.left), new TextRun({ children: [new Tab()], size: 18 }), ...parts(hf.center), new TextRun({ children: [new Tab()], size: 18 }), ...parts(hf.right)],
  });
}

export async function toDocx(json: JSONContent, page: PageSettings, toc: TocEntry[], title: string, track = false): Promise<Blob> {
  const m = page.margins;
  const theme = DOC_THEMES[page.theme];
  const color = hex(theme.color);
  const textWmm = (page.landscape ? page.height : page.width) - m.left - m.right;
  const info = computeFields(json, page, pageOfAnchor);
  const ctx: Ctx = { fields: new Map(info.values.map((v) => [v.node, v.text])), biblio: bibliography(page, info.cited), ends: {}, endId: 0, heading: { font: theme.heading, color }, toc, notes: {}, noteId: 0, textW: Math.round(textWmm * 96 / 25.4), float: [], origs: [], rev: 1000, comments: commentRanges(json), commentIds: [] };
  // Commentaires : chaque réponse est un commentaire rattaché au premier, comme dans Word.
  const comments: ICommentOptions[] = [];
  for (const { data } of ctx.comments.list) {
    const ids: number[] = [];
    for (const c of [data, ...(data.replies ?? [])]) {
      ids.push(comments.length);
      comments.push({ id: comments.length, parentId: ids.length > 1 ? ids[0] : undefined, resolved: !!data.done, author: c.author, initials: initials(c.author), date: new Date(c.date || 0),
        children: c.text.split('\n').map((t) => new Paragraph(t)) });
    }
    ctx.commentIds.push(ids);
  }
  const levels = (format: (typeof LevelFormat)[keyof typeof LevelFormat], texts: string[]) =>
    texts.map((text, level) => ({ level, format, text, alignment: AlignmentType.LEFT,
      style: { paragraph: { indent: { left: 720 * (level + 1), hanging: 360 } } } }));
  // Une section Word par mise en page ; l'en-tête est réécrit quand la largeur du texte change.
  const parts: { page: PageSettings; nodes: JSONContent[] }[] = [{ page, nodes: [] }];
  for (const n of json.content ?? []) if (n.type === 'sectionBreak') parts.push({ page: { ...page, columns: 1, ...(n.attrs?.page as SectionPage | null ?? {}) }, nodes: [] }); else parts.at(-1)!.nodes.push(n);
  const sections: ISectionOptions[] = [];
  let lastW = -1, marks = 0;
  for (const [i, part] of parts.entries()) {
    const s = part.page, wmm = (s.landscape ? s.height : s.width) - s.margins.left - s.margins.right, hfW = wmm * MM, same = Math.abs(hfW - lastW) < 1 && !page.watermark;
    ctx.textW = Math.round(wmm * 96 / 25.4);
    lastW = hfW;
    const children = await blocks(part.nodes, ctx);
    if (ctx.float.length) children.push(anchorPara(ctx));
    const wm = () => (page.watermark?.text ? [new Paragraph({ children: [new TextRun({ children: [rawXml(watermarkXml(page.watermark, geometry(s, 0), ++marks)) as unknown as string] })] })] : []);
    const empty = () => new Paragraph('');
    const headers = same || (hfIsEmpty(page.header) && !page.watermark?.text) ? undefined : { default: new Header({ children: [...(hfIsEmpty(page.header) ? [] : [hfParagraph(page.header, title, hfW)]), ...wm()] }), ...(page.differentFirst && !i ? { first: new Header({ children: [empty(), ...wm()] }) } : {}) };
    const footers = same || hfIsEmpty(page.footer) ? undefined : { default: new Footer({ children: [hfParagraph(page.footer, title, hfW)] }), ...(page.differentFirst && !i ? { first: new Footer({ children: [empty()] }) } : {}) };
    const sm = s.margins, b = page.border && { style: page.border.style === 'dashed' ? 'dashed' as const : page.border.style, size: Math.round(page.border.width * 8), color: hex(page.border.color) ?? '000000', space: Math.min(31, Math.round(page.border.inset * 72 / 25.4)) };
    sections.push({
      properties: {
        type: i ? SectionType.NEXT_PAGE : undefined,
        page: {
          size: { width: s.width * MM, height: s.height * MM, orientation: s.landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT },
          margin: { top: sm.top * MM, right: sm.right * MM, bottom: sm.bottom * MM, left: sm.left * MM, header: Math.min(709, (sm.top * MM) / 2), footer: Math.min(709, (sm.bottom * MM) / 2) },
          borders: b ? { pageBorders: { offsetFrom: 'page' }, pageBorderTop: b, pageBorderRight: b, pageBorderBottom: b, pageBorderLeft: b } : undefined,
        },
        column: s.columns > 1 && parts.length === 1 ? { count: s.columns, space: 708 } : undefined,
        titlePage: (page.differentFirst && !i) || undefined,
      },
      headers, footers, children,
    });
  }

  const doc = new Document({
    title, creator: 'Texte',
    comments: comments.length ? { children: comments } : undefined,
    features: track ? { trackRevisions: true } : undefined,
    footnotes: ctx.notes,
    endnotes: ctx.endId ? ctx.ends : undefined,
    styles: {
      default: {
        document: { run: { font: theme.body, size: 22 }, paragraph: { spacing: { after: 160, line: 276 } } },
        heading1: { run: { font: theme.heading, size: 32, color }, paragraph: { spacing: { before: 360, after: 120 } } },
        heading2: { run: { font: theme.heading, size: 26, color }, paragraph: { spacing: { before: 240, after: 80 } } },
        heading3: { run: { font: theme.heading, size: 24, color }, paragraph: { spacing: { before: 200, after: 60 } } },
        hyperlink: { run: { color: '1F5FBF', underline: {} } },
      },
      paragraphStyles: [
        { id: 'Quote', name: 'Quote', basedOn: 'Normal', run: { italics: true, color: '555555' },
          paragraph: { indent: { left: 720, right: 720 }, border: { left: { style: 'single', size: 18, color: color ?? '999999', space: 8 } } } },
        { id: 'Caption', name: 'caption', basedOn: 'Normal', next: 'Normal', run: { italics: true, size: 18, color }, paragraph: { spacing: { after: 200 } } },
        { id: 'TOCHeading', name: 'TOC Heading', basedOn: 'Normal', run: { font: theme.heading, size: 28, color } },
        { id: 'TOC1', name: 'toc 1', basedOn: 'Normal', run: { bold: true }, paragraph: { spacing: { after: 60 } } },
        { id: 'TOC2', name: 'toc 2', basedOn: 'Normal', paragraph: { indent: { left: 360 }, spacing: { after: 40 } } },
        { id: 'TOC3', name: 'toc 3', basedOn: 'Normal', paragraph: { indent: { left: 720 }, spacing: { after: 40 } } },
      ],
    },
    numbering: { config: [
      { reference: 'puces', levels: levels(LevelFormat.BULLET, ['•', '◦', '▪', '•', '◦', '▪', '•', '◦', '▪']) },
      { reference: 'numeros', levels: levels(LevelFormat.DECIMAL, ['%1.', '%2.', '%3.', '%4.', '%5.', '%6.', '%7.', '%8.', '%9.']) },
    ] },
    sections,
  });
  const blob = await Packer.toBlob(doc);
  return ctx.origs.length || page.sources?.length ? complete(blob, ctx.origs, page) : blob;
}

/** Joint les images d'origine au .docx (Word les ignore ; Texte s'en sert pour annuler les retouches) et la liste des sources. */
async function complete(blob: Blob, origs: Ctx['origs'], page: PageSettings): Promise<Blob> {
  const zip = await JSZip.loadAsync(await blob.arrayBuffer());
  if (page.sources?.length) await addSources(zip, page.sources, page.citeStyle ?? 'apa');
  let types = await zip.file('[Content_Types].xml')!.async('string');
  for (const o of origs) {
    zip.file(`word/media/${o.name}`, o.data);
    const ext = o.name.split('.').pop()!;
    if (!new RegExp(`Extension="${ext}"`, 'i').test(types))
      types = types.replace('<Default ', `<Default Extension="${ext}" ContentType="image/${ext === 'jpg' ? 'jpeg' : ext}"/><Default `);
  }
  zip.file('[Content_Types].xml', types);
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE' });
}
