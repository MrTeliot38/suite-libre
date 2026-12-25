// Format OpenDocument Texte (.odt) : lecture et écriture (LibreOffice, Collabora, OnlyOffice…).
// SPDX-License-Identifier: MPL-2.0
import { $L, langAttrs } from '@suite/ui/i18n';
import JSZip from 'jszip';
import type { JSONContent } from '@tiptap/core';
import { geometry, watermarkSize, DOC_THEMES, defaultPage, emptyHF, fontStack, firstFont, nearestPaper, type HeaderFooter, type PageSettings, type ThemeKey } from './page';
import { cssToMm, parseTabs, type TabStop, type TocEntry } from './editor';
import { dataUrlBytes, imageSize, toRaster } from './docx-export';
import { inkToPng, shapeToPng, type ShapeAttrs } from './objects';
import { commentRanges, initials, newCommentId, type CommentData, type ParaMark, type Stamp } from './review';
import { sectionPage, type SectionPage } from './sections';
import { bibliography, computeFields, pageOfAnchor } from './fields';
import { equationHtml } from './equation';
import { fromMathML, parseTex, toMathML, toTex } from './math';
import { finishRefs } from './field-import';
import type { Source, SourceType } from './sources';
import { PIC_MARK, attrsFromMeta, preparePicture, readMeta, type PicMeta } from './picture-io';

const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" ' +
  'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" ' +
  'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" ' +
  'xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" ' +
  'xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" ' +
  'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" office:version="1.3"';

const BIB: Record<SourceType, string> = { Book: 'book', JournalArticle: 'article', InternetSite: 'www', Report: 'techreport', Misc: 'misc' };
const BIB_FIELDS: [keyof Source, string][] = [['author', 'author'], ['title', 'title'], ['year', 'year'], ['publisher', 'publisher'], ['city', 'address'], ['journal', 'journal'], ['volume', 'volume'], ['issue', 'number'], ['pages', 'pages'], ['url', 'url'], ['accessed', 'note']];
/** Dessin du filigrane à la taille de la page : OpenDocument n'a que l'image de fond. */
function watermarkPng(page: PageSettings): string {
  const g = geometry(page, 0), w = page.watermark!, c = document.createElement('canvas');
  c.width = Math.round(g.pageW); c.height = Math.round(g.pageH);
  const x = c.getContext('2d');
  if (!x) return '';
  x.translate(c.width / 2, c.height / 2);
  if (w.diagonal) x.rotate(-Math.PI / 4);
  x.globalAlpha = 0.55; x.fillStyle = w.color; x.textAlign = 'center'; x.textBaseline = 'middle';
  x.font = `700 ${watermarkSize(w, g.pageW, g.pageH)}px Calibri, Carlito, Arial, sans-serif`;
  x.fillText(w.text, 0, 0);
  return c.toDataURL('image/png');
}
/** Taille à l'écran d'une équation, pour le cadre de l'objet. */
function mathSize(tex: string, display: boolean): { w: number; h: number } {
  const s = document.createElement('span');
  s.className = `equation${display ? ' display' : ''}`;
  s.style.cssText = 'position:absolute;visibility:hidden;white-space:nowrap;font-size:11pt';
  s.innerHTML = equationHtml(tex, display);
  document.body.append(s);
  const r = (s.querySelector('math') ?? s).getBoundingClientRect();
  s.remove();
  return { w: r.width || Math.max(20, tex.replace(/\\[a-z]+/g, 'x').length * 7), h: r.height || (display ? 44 : 20) };
}

// =====================================================================================
// Écriture
// =====================================================================================
export async function toOdt(json: JSONContent, page: PageSettings, toc: TocEntry[], title: string, track = false): Promise<Blob> {
  const zip = new JSZip();
  zip.file('mimetype', 'application/vnd.oasis.opendocument.text', { compression: 'STORE' });
  const theme = DOC_THEMES[page.theme];
  const fonts = new Set<string>([theme.body, theme.heading]);
  const pStyles = new Map<string, string>(); // clé de propriétés → nom
  const tStyles = new Map<string, string>();
  const pictures: string[] = [];
  let noteN = 0, endN = 0;
  const calc = computeFields(json, page, pageOfAnchor), fields = new Map<unknown, string>(calc.values.map((v) => [v.node, v.text]));
  const objects: string[] = [], seqNames = new Set<string>(['Figure', 'Tableau']);
  let seqN = 0;
  /** Sections : page maîtresse à appliquer au prochain paragraphe. */
  let master = '';
  const sections: PageSettings[] = [page];
  let textW = ((page.landscape ? page.height : page.width) - page.margins.left - page.margins.right) * 96 / 25.4;

  const tblStyles = new Map<string, string>(), colStyles = new Map<string, string>();
  const cmStyle = (m: Map<string, string>, prefix: string) => (px: number) => { const k = (px * 2.54 / 96).toFixed(2); if (!m.has(k)) m.set(k, `${prefix}${m.size + 1}`); return m.get(k)!; };
  const tblStyle = cmStyle(tblStyles, 'Tbl'), colStyle = cmStyle(colStyles, 'Col');
  const pStyle = (props: string, parent = 'Standard') => {
    const k = `${parent}|${props}|${master}`;
    master = '';
    if (!pStyles.has(k)) pStyles.set(k, `P${pStyles.size + 1}`);
    return pStyles.get(k)!;
  };
  const tStyle = (props: string) => {
    if (!tStyles.has(props)) tStyles.set(props, `T${tStyles.size + 1}`);
    return tStyles.get(props)!;
  };
  const paraProps = (a: Record<string, unknown> = {}) => {
    let s = '';
    if (a.textAlign) s += ` fo:text-align="${a.textAlign === 'left' ? 'start' : a.textAlign === 'right' ? 'end' : a.textAlign}"`;
    if (a.lineSpacing) s += ` fo:line-height="${Math.round(parseFloat(a.lineSpacing as string) * 100)}%"`;
    const mm = (k: string) => Number(a[k]) || 0;
    if (mm('indentLeft')) s += ` fo:margin-left="${(mm('indentLeft') / 10).toFixed(3)}cm"`;
    if (mm('indentRight')) s += ` fo:margin-right="${(mm('indentRight') / 10).toFixed(3)}cm"`;
    if (mm('indentFirst')) s += ` fo:text-indent="${(mm('indentFirst') / 10).toFixed(3)}cm"`;
    // Taquets : en OpenDocument (LibreOffice), leur position se compte depuis le retrait gauche.
    const tabs = parseTabs(a.tabs);
    if (tabs.length) {
      const leader = (l?: string) => (l === 'dot' ? ' style:leader-style="dotted" style:leader-text="."' : l === 'hyphen' ? ' style:leader-style="dash" style:leader-text="-"' : l === 'underscore' ? ' style:leader-style="solid" style:leader-text="_"' : '');
      s += '¤<style:tab-stops>' + tabs.map((t) => `<style:tab-stop style:position="${((t.pos - mm('indentLeft')) / 10).toFixed(3)}cm"${t.align === 'left' ? '' : ` style:type="${t.align === 'decimal' ? 'char' : t.align}"`}${t.align === 'decimal' ? ' style:char=","' : ''}${leader(t.leader)}/>`).join('') + '</style:tab-stops>';
    }
    if (Number(a.dropCap)) s += `${tabs.length ? '' : '¤'}<style:drop-cap style:lines="${a.dropCap}" style:length="1" style:distance="0.1cm"/>`;
    return s;
  };
  const text = (t: string) => esc(t).replace(/\t/g, '<text:tab/>').replace(/ {2,}/g, (m) => ` <text:s text:c="${m.length - 1}"/>`);
  const gStyles = new Map<string, string>(); // propriétés d'habillage → nom du style d'image
  let floats = ''; // images flottantes à ancrer dans le paragraphe suivant
  const addPicture = (raster: NonNullable<ReturnType<typeof dataUrlBytes>>, name = `Pictures/img${pictures.length + 1}.${raster.type}`) => {
    pictures.push(name);
    zip.file(name, raster.data);
    return name;
  };
  const frame = async (src: string, w: number, h: number, desc = '', opts: { title?: string; graphic?: string; anchor?: string; x?: number; y?: number } = {}) => {
    const raster = dataUrlBytes(await toRaster(src));
    if (!raster) return '';
    const name = addPicture(raster);
    let style = '';
    if (opts.graphic) {
      if (!gStyles.has(opts.graphic)) gStyles.set(opts.graphic, `fr${gStyles.size + 1}`);
      style = ` draw:style-name="${gStyles.get(opts.graphic)}"`;
    }
    const pos = opts.x !== undefined ? ` svg:x="${(opts.x * 0.02646).toFixed(2)}cm" svg:y="${((opts.y ?? 0) * 0.02646).toFixed(2)}cm"` : '';
    return `<draw:frame draw:name="img${pictures.length}"${style} text:anchor-type="${opts.anchor ?? 'as-char'}"${pos} svg:width="${(w * 0.02646).toFixed(2)}cm" svg:height="${(h * 0.02646).toFixed(2)}cm">` +
      `<draw:image xlink:href="${name}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>${opts.title ? `<svg:title>${esc(opts.title)}</svg:title>` : ''}${desc ? `<svg:desc>${esc(desc)}</svg:desc>` : ''}</draw:frame>`;
  };
  /** Habillage LibreOffice correspondant à celui de Texte. */
  const graphicOf = (m: PicMeta): string => {
    const gap = ' fo:margin-left="0.3cm" fo:margin-right="0.3cm" fo:margin-bottom="0.15cm"';
    const rel = ' style:vertical-pos="top" style:vertical-rel="paragraph" style:horizontal-rel="paragraph"';
    switch (m.wrap) {
      case 'left': case 'right': return ` style:wrap="parallel" style:number-wrapped-paragraphs="no-limit" style:horizontal-pos="${m.wrap}"${rel}${gap}`;
      case 'top': return ` style:wrap="none" style:horizontal-pos="${m.align === 'center' ? 'center' : m.align === 'right' ? 'right' : 'left'}"${rel}${gap}`;
      default: return ` style:wrap="run-through" style:run-through="${m.wrap === 'behind' ? 'background' : 'foreground'}" style:horizontal-pos="from-left" style:horizontal-rel="paragraph" style:vertical-pos="from-top" style:vertical-rel="paragraph"`;
    }
  };

  // Révision : zones modifiées (texte supprimé gardé à part) et commentaires.
  const cm = commentRanges(json);
  let regions = '', regionN = 0, reopen = '';
  const info = (s: Stamp) => `<office:change-info><dc:creator>${esc(s.author)}</dc:creator><dc:date>${esc((s.date || '1970-01-01T00:00:00Z').replace(/Z$/, ''))}</dc:date></office:change-info>`;
  const region = (tag: 'insertion' | 'deletion', s: Stamp, inner = '') => {
    const id = `ct${++regionN}`;
    regions += `<text:changed-region xml:id="${id}" text:id="${id}"><text:${tag}>${info(s)}${inner}</text:${tag}></text:changed-region>`;
    return id;
  };
  const annotation = (i: number): string => {
    const { data } = cm.list[i];
    return [data, ...(data.replies ?? [])].map((c, k) => `<office:annotation office:name="cm${i}${k ? `r${k}` : ''}"${k ? ` loext:parent-name="cm${i}"` : ''}${data.done ? ' loext:resolved="true"' : ''}>` +
      `<dc:creator>${esc(c.author)}</dc:creator><dc:date>${esc((c.date || '1970-01-01T00:00:00Z').replace(/Z$/, ''))}</dc:date><loext:sender-initials>${esc(initials(c.author))}</loext:sender-initials>` +
      `${c.text.split('\n').map((t) => `<text:p>${esc(t)}</text:p>`).join('')}</office:annotation>`).join('');
  };
  const annotationEnd = (i: number): string => [0, ...(cm.list[i].data.replies ?? []).map((_, k) => k + 1)].map((k) => `<office:annotation-end office:name="cm${i}${k ? `r${k}` : ''}"/>`).join('');
  const inline = async (nodes: JSONContent[] = []): Promise<string> => {
    let out = reopen;
    reopen = '';
    for (const n of nodes) {
      for (const i of cm.starts.get(n) ?? []) out += annotation(i);
      const t = await piece([n]);
      const ins = n.marks?.find((m) => m.type === 'insertion')?.attrs as Stamp | undefined, del = n.marks?.find((m) => m.type === 'deletion')?.attrs as Stamp | undefined;
      if (del) out += `<text:change text:change-id="${region('deletion', del, `<text:p text:style-name="Standard">${t}</text:p>`)}"/>`;
      else if (ins) { const id = region('insertion', ins); out += `<text:change-start text:change-id="${id}"/>${t}<text:change-end text:change-id="${id}"/>`; }
      else out += t;
      for (const i of cm.ends.get(n) ?? []) out += annotationEnd(i);
    }
    return out;
  };
  /** Contenu d'un paragraphe, avec sa marque de fin ajoutée (le passage continue dans le paragraphe suivant). */
  const inlineOf = async (n: JSONContent): Promise<string> => {
    // Repères visés par les renvois : tout le texte, et « Figure 1 » seul pour une légende.
    const anchor = n.attrs?.anchor as string | null, k = anchor && n.attrs?.caption ? (n.content ?? []).findIndex((c) => c.type === 'seqField') : -1;
    const mark = (name: string, x: string) => `<text:bookmark-start text:name="${name}"/>${x}<text:bookmark-end text:name="${name}"/>`;
    const inner = k < 0 ? await inline(n.content) : mark(`${anchor}L`, await inline(n.content!.slice(0, k + 1))) + await inline(n.content!.slice(k + 1));
    const s = anchor ? mark(anchor, inner) : inner, p = n.attrs?.pmark as ParaMark | null;
    if (p?.kind !== 'ins') return s;
    const id = region('insertion', p);
    reopen = `<text:change-end text:change-id="${id}"/>`;
    return `${s}<text:change-start text:change-id="${id}"/>`;
  };
  /** Paragraphe dont la fin est supprimée : le suivant s'y rattache, la coupure est notée. */
  const joined = async (nodes: JSONContent[], i: number): Promise<[string, number]> => {
    let s = await inlineOf(nodes[i]);
    while ((nodes[i].attrs?.pmark as ParaMark | null)?.kind === 'del' && ['paragraph', 'heading'].includes(nodes[i + 1]?.type ?? '')) {
      s += `<text:change text:change-id="${region('deletion', nodes[i].attrs!.pmark as ParaMark, '<text:p text:style-name="Standard"/><text:p text:style-name="Standard"/>')}"/>`;
      s += await inlineOf(nodes[++i]);
    }
    return [s, i];
  };
  const piece = async (nodes: JSONContent[] = []): Promise<string> => {
    let out = '';
    for (const n of nodes) {
      if (n.type === 'hardBreak') { out += '<text:line-break/>'; continue; }
      if (n.type === 'footnote' && n.attrs?.end) {
        endN++;
        out += `<text:note text:id="edn${endN}" text:note-class="endnote"><text:note-citation>${fields.get(n)}</text:note-citation>` +
          `<text:note-body><text:p text:style-name="Endnote">${text(n.attrs?.text ?? '')}</text:p></text:note-body></text:note>`;
        continue;
      }
      if (n.type === 'equation') {
        const tex = String(n.attrs?.tex ?? ''), display = !!n.attrs?.display, size = mathSize(tex, display), name = `Object ${objects.length + 1}`;
        objects.push(name);
        zip.file(`${name}/content.xml`, `<?xml version="1.0" encoding="UTF-8"?>${toMathML(parseTex(tex), display)}`);
        const g = ' style:vertical-pos="middle" style:vertical-rel="text" fo:margin-left="0.02cm" fo:margin-right="0.02cm"';
        if (!gStyles.has(g)) gStyles.set(g, `fr${gStyles.size + 1}`);
        out += `<draw:frame draw:name="eq${objects.length}" draw:style-name="${gStyles.get(g)}" text:anchor-type="as-char" svg:width="${(size.w * 0.02646).toFixed(2)}cm" svg:height="${(size.h * 0.02646).toFixed(2)}cm"><draw:object xlink:href="./${name}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>`;
        continue;
      }
      if (n.type === 'footnote') {
        noteN++;
        out += `<text:note text:id="ftn${noteN}" text:note-class="footnote"><text:note-citation>${noteN}</text:note-citation>` +
          `<text:note-body><text:p text:style-name="Footnote">${text(n.attrs?.text ?? '')}</text:p></text:note-body></text:note>`;
        continue;
      }
      if (n.type === 'shape') {
        const a = n.attrs as ShapeAttrs;
        out += await frame(await shapeToPng(a), a.width, a.height, `texte-shape:${JSON.stringify(a)}`);
        continue;
      }
      const at = n.attrs ?? {}, shown = text(fields.get(n) ?? '');
      let fieldXml = '';
      if (n.type === 'seqField') { seqNames.add(String(at.name)); fieldXml = `<text:sequence text:ref-name="ref${esc(String(at.name))}${seqN++}" text:name="${esc(String(at.name))}" text:formula="ooow:${esc(String(at.name))}+1" style:num-format="1">${shown}</text:sequence>`; }
      else if (n.type === 'crossRef') fieldXml = `<text:bookmark-ref text:reference-format="${at.kind === 'page' ? 'page' : 'text'}" text:ref-name="${esc(String(at.target))}${at.kind === 'label' ? 'L' : ''}">${shown}</text:bookmark-ref>`;
      else if (n.type === 'citation') {
        const s = page.sources?.find((x) => x.tag === at.tag);
        fieldXml = `<text:bibliography-mark text:identifier="${esc(String(at.tag))}" text:bibliography-type="${s ? BIB[s.type] : 'misc'}"${s ? BIB_FIELDS.filter(([k]) => s[k]).map(([k, x]) => ` text:${x}="${esc(s[k]!)}"`).join('') : ''}${at.pages ? ` text:custom1="${esc(String(at.pages))}"` : ''}>${shown}</text:bibliography-mark>`;
      }
      if (n.type !== 'mergeField' && !fieldXml && (n.type !== 'text' || !n.text)) continue;
      const marks = Object.fromEntries((n.marks ?? []).map((m) => [m.type, m.attrs ?? {}]));
      const ts = marks.textStyle ?? {};
      let props = '';
      if ('bold' in marks) props += ' fo:font-weight="bold"';
      if ('italic' in marks) props += ' fo:font-style="italic"';
      if ('underline' in marks || 'link' in marks) props += ' style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"';
      if ('strike' in marks) props += ' style:text-line-through-style="solid"';
      if ('superscript' in marks) props += ' style:text-position="super 58%"';
      if ('subscript' in marks) props += ' style:text-position="sub 58%"';
      if (ts.color) props += ` fo:color="${ts.color}"`;
      if (ts.fontSize) props += ` fo:font-size="${parseFloat(ts.fontSize)}pt"`;
      if (ts.fontFamily) { const f = firstFont(ts.fontFamily); fonts.add(f); props += ` style:font-name="${esc(f)}"`; }
      if (marks.highlight) props += ` fo:background-color="${marks.highlight.color ?? '#FFFF00'}"`;
      let t = fieldXml ? fieldXml : n.type === 'mergeField' ? `<text:database-display text:table-name="" text:table-type="table" text:column-name="${esc(n.attrs?.name ?? '')}" text:database-name="">${text(`«${n.attrs?.name ?? ''}»`)}</text:database-display>` : text(n.text!);
      if (props) t = `<text:span text:style-name="${tStyle(props)}">${t}</text:span>`;
      if (marks.link?.href) t = `<text:a xlink:type="simple" xlink:href="${esc(marks.link.href)}">${t}</text:a>`;
      out += t;
    }
    return out;
  };

  const takeFloats = () => { const f = floats; floats = ''; return f; };
  const block = async (nodes: JSONContent[] = [], parent = 'Standard'): Promise<string> => {
    let out = '';
    for (let i = 0; i < nodes.length; i++) {
      const n = nodes[i];
      // Une image flottante s'ancre au paragraphe qui la suit ; sinon dans un paragraphe à elle.
      if (floats && !['paragraph', 'heading', 'image', 'blockquote', 'bulletList', 'orderedList'].includes(n.type ?? '')) out += `<text:p text:style-name="Standard">${takeFloats()}</text:p>`;
      // Une section qui commence par un tableau, une liste… : un paragraphe minuscule porte le changement de page.
      if (master && !['paragraph', 'heading', 'sectionBreak'].includes(n.type ?? '')) out += `<text:p text:style-name="${pStyle('', 'SectionStart')}"/>`;
      switch (n.type) {
        case 'sectionBreak': {
          const s: PageSettings = { ...page, columns: 1, ...(n.attrs?.page as SectionPage | null ?? {}) };
          sections.push(s);
          master = `Section${sections.length}`;
          textW = geometry(s, 0).textW;
          break;
        }
        case 'bibliography': {
          const span = (t: string) => `<text:index-entry-span>${t}</text:index-entry-span>`, f = (t: string) => `<text:index-entry-bibliography text:bibliography-data-field="${t}"/>`;
          out += `<text:bibliography text:name="Bibliographie" text:protected="true"><text:bibliography-source><text:index-title-template text:style-name="Contents_20_Heading">${$L('Bibliographie')}</text:index-title-template>` +
            Object.values(BIB).map((t) => `<text:bibliography-entry-template text:bibliography-type="${t}" text:style-name="Bibliography_20_1">${f('author')}${span(' (')}${f('year')}${span('). ')}${f('title')}${span('. ')}${f(t === 'article' ? 'journal' : 'publisher')}</text:bibliography-entry-template>`).join('') +
            `</text:bibliography-source><text:index-body><text:index-title text:name="Bibliographie_Head"><text:p text:style-name="Contents_20_Heading">${$L('Bibliographie')}</text:p></text:index-title>` +
            bibliography(page, calc.cited).map((e) => `<text:p text:style-name="Bibliography_20_1">${e.map((x) => (x.i ? `<text:span text:style-name="${tStyle(' fo:font-style="italic"')}">${text(x.t)}</text:span>` : text(x.t))).join('')}</text:p>`).join('') + '</text:index-body></text:bibliography>';
          break;
        }
        case 'paragraph': { const f = takeFloats(), own = n.attrs?.caption ? 'Caption' : parent; const [s, to] = await joined(nodes, i); i = to; out += `<text:p text:style-name="${pStyle(paraProps(n.attrs), own)}">${f}${s}</text:p>`; break; }
        case 'heading': {
          const l = n.attrs?.level ?? 1;
          const f = takeFloats();
          const [s, to] = await joined(nodes, i);
          i = to;
          out += `<text:h text:style-name="${pStyle(paraProps(n.attrs), `Heading_20_${l}`)}" text:outline-level="${l}">${f}${s}</text:h>`;
          break;
        }
        case 'blockquote': out += await block(n.content, 'Quotations'); break;
        case 'codeBlock': for (const line of (n.content?.[0]?.text ?? '').split('\n')) out += `<text:p text:style-name="Preformatted_20_Text">${text(line)}</text:p>`; break;
        case 'bulletList': case 'orderedList': {
          out += `<text:list text:style-name="${n.type === 'bulletList' ? 'LBullet' : 'LNumber'}">`;
          for (const item of n.content ?? []) out += `<text:list-item>${await block(item.content, parent)}</text:list-item>`;
          out += '</text:list>';
          break;
        }
        case 'table': {
          const rows = n.content ?? [];
          let cols = 0;
          for (const c of rows[0]?.content ?? []) cols += c.attrs?.colspan ?? 1;
          // Largeurs de colonnes posées à la souris, sinon parts égales de la largeur du texte.
          let widths = (rows[0]?.content ?? []).flatMap((c) => (c.attrs?.colwidth as number[] | null) ?? new Array<number>(c.attrs?.colspan ?? 1).fill(0));
          if (widths.length !== cols || widths.some((w) => !w)) widths = new Array<number>(cols).fill(textW / Math.max(1, cols));
          const covered = new Set<string>();
          out += `<table:table table:name="Tableau${Math.random().toString(36).slice(2, 6)}" table:style-name="${tblStyle(widths.reduce((x, y) => x + y, 0))}">${widths.map((w) => `<table:table-column table:style-name="${colStyle(w)}"/>`).join('')}`;
          for (let r = 0; r < rows.length; r++) {
            const head = rows[r].content?.every((c) => c.type === 'tableHeader') ?? false;
            const prevHead = r > 0 && (rows[r - 1].content?.every((c) => c.type === 'tableHeader') ?? false);
            if (head && !prevHead) out += '<table:table-header-rows>';
            out += '<table:table-row>';
            let col = 0;
            for (const c of rows[r].content ?? []) {
              while (covered.has(`${r},${col}`)) { out += '<table:covered-table-cell/>'; col++; }
              const cs = c.attrs?.colspan ?? 1, rs = c.attrs?.rowspan ?? 1;
              for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) if (i || j) covered.add(`${r + i},${col + j}`);
              out += `<table:table-cell table:style-name="${c.type === 'tableHeader' ? 'CellHead' : 'Cell'}" office:value-type="string"` +
                `${cs > 1 ? ` table:number-columns-spanned="${cs}"` : ''}${rs > 1 ? ` table:number-rows-spanned="${rs}"` : ''}>` +
                `${await block(c.content, c.type === 'tableHeader' ? 'Table_20_Heading' : 'Table_20_Contents')}</table:table-cell>`;
              for (let j = 1; j < cs; j++) out += '<table:covered-table-cell/>';
              col += cs;
            }
            while (col < cols && covered.has(`${r},${col}`)) { out += '<table:covered-table-cell/>'; col++; }
            out += '</table:table-row>';
            const nextHead = rows[r + 1]?.content?.every((c) => c.type === 'tableHeader') ?? false;
            if (head && !nextHead) out += '</table:table-header-rows>';
          }
          out += '</table:table>';
          break;
        }
        case 'image': {
          const p = await preparePicture(n.attrs ?? {}, textW);
          let title: string | undefined;
          if (p.meta) {
            const orig = p.original ? dataUrlBytes(await toRaster(p.original)) : null;
            if (orig) p.meta.orig = addPicture(orig, `Pictures/texte-orig-${pictures.length + 1}.${orig.type}`).slice(9);
            title = PIC_MARK + JSON.stringify(p.meta);
          }
          const alt = (n.attrs?.alt as string) ?? '';
          const m = p.meta, wrap = m?.wrap ?? 'inline';
          if (wrap === 'inline' || !m) {
            const al = (n.attrs?.align as string) ?? 'left';
            out += `<text:p text:style-name="${al === 'left' ? 'Standard' : pStyle(paraProps({ textAlign: al }))}">${await frame(p.url, p.w, p.h, alt, { title })}</text:p>`;
          } else {
            const free = wrap === 'behind' || wrap === 'front';
            floats += await frame(p.url, p.w, p.h, alt, { title, graphic: graphicOf(m), anchor: 'paragraph', ...(free ? { x: m.x ?? 0, y: m.y ?? 0 } : {}) });
          }
          break;
        }
        case 'ink': {
          const h = n.attrs?.height ?? 220;
          out += `<text:p text:style-name="Standard">${await frame(await inkToPng(n.attrs?.strokes ?? '[]', textW, h), textW, h, `texte-ink:${JSON.stringify(n.attrs)}`)}</text:p>`;
          break;
        }
        case 'pageBreak': out += '<text:p text:style-name="PageBreak"/>'; break;
        case 'horizontalRule': out += '<text:p text:style-name="Horizontal_20_Line"/>'; break;
        case 'tableOfContents':
          out += `<text:p text:style-name="Contents_20_Heading">${$L('Table des matières')}</text:p>`;
          for (const e of toc) out += `<text:p text:style-name="Contents_20_${e.level}">${text(e.text)}</text:p>`;
          break;
      }
    }
    return out;
  };
  let body = await block(json.content);
  if (floats) body += `<text:p text:style-name="Standard">${takeFloats()}</text:p>`;
  if (reopen) body += `<text:p text:style-name="Standard">${reopen}</text:p>`;
  body = `<text:sequence-decls>${[...seqNames].map((s) => `<text:sequence-decl text:display-outline-level="0" text:name="${esc(s)}"/>`).join('')}</text:sequence-decls>${body}`;
  if (regions || track) body = `<text:tracked-changes${track ? '' : ' text:track-changes="false"'}>${regions}</text:tracked-changes>${body}`;

  const fontDecls = [...fonts].map((f) => `<style:font-face style:name="${esc(f)}" svg:font-family="'${esc(f)}'"/>`).join('');
  const autoP = [...pStyles].map(([k, name]) => {
    const [parent, rest, page] = k.split('|');
    const [props, tabs] = rest.split('¤');
    return `<style:style style:name="${name}" style:family="paragraph" style:parent-style-name="${parent}"${page ? ` style:master-page-name="${page}"` : ''}><style:paragraph-properties${props}${tabs ? `>${tabs}</style:paragraph-properties>` : '/>'}</style:style>`;
  }).join('');
  const autoT = [...tStyles].map(([props, name]) => `<style:style style:name="${name}" style:family="text"><style:text-properties${props}/></style:style>`).join('');
  const content = `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:font-face-decls>${fontDecls}</office:font-face-decls>` +
    `<office:automatic-styles>${autoP}${autoT}` +
    [...gStyles].map(([props, name]) => `<style:style style:name="${name}" style:family="graphic"><style:graphic-properties${props}/></style:style>`).join('') +
    '<style:style style:name="PageBreak" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:break-after="page"/></style:style>' +
    [...tblStyles].map(([w, name]) => `<style:style style:name="${name}" style:family="table"><style:table-properties style:width="${w}cm" table:align="left"/></style:style>`).join('') +
    [...colStyles].map(([w, name]) => `<style:style style:name="${name}" style:family="table-column"><style:table-column-properties style:column-width="${w}cm"/></style:style>`).join('') +
    '<style:style style:name="Cell" style:family="table-cell"><style:table-cell-properties fo:padding="0.1cm" fo:border="0.5pt solid #9aa0aa"/></style:style>' +
    '<style:style style:name="CellHead" style:family="table-cell"><style:table-cell-properties fo:padding="0.1cm" fo:border="0.5pt solid #9aa0aa" fo:background-color="#E8ECF8"/></style:style>' +
    `</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`;

  const hf = (tag: 'header' | 'footer', d: HeaderFooter, n: number) => {
    if (!d.left && !d.center && !d.right) return '';
    const f = (s: string) => esc(s).replace(/\{PAGE\}/g, '<text:page-number text:select-page="current"/>').replace(/\{PAGES\}/g, '<text:page-count/>')
      .replace(/\{DATE\}/g, '<text:date/>').replace(/\{TITRE\}/g, '<text:title/>');
    return `<style:${tag}><text:p text:style-name="${tag === 'header' ? 'Header' : 'Footer'}${n || ''}">${f(d.left)}<text:tab/>${f(d.center)}<text:tab/>${f(d.right)}</text:p></style:${tag}>` +
      (page.differentFirst && !n ? `<style:${tag}-first><text:p/></style:${tag}-first>` : '');
  };
  const HF_MM = 9;
  const hfProps = '<style:header-footer-properties fo:min-height="0.6cm" fo:margin-bottom="0.3cm" fo:margin-top="0.3cm"/>';
  const tabStops = (s: PageSettings) => { const cm = geometry(s, 0).textW * 2.54 / 96; return `<style:tab-stops><style:tab-stop style:position="${(cm / 2).toFixed(2)}cm" style:type="center"/><style:tab-stop style:position="${cm.toFixed(2)}cm" style:type="right"/></style:tab-stops>`; };
  /** Mise en page d'une section ; avec une bordure, la marge s'arrête à la bordure et le reste devient son espacement intérieur. */
  const layout = (s: PageSettings, n: number): string => {
    const [w, h] = s.landscape ? [s.height, s.width] : [s.width, s.height], m = s.margins, b = page.border;
    // En OpenDocument, l'en-tête et le pied s'ajoutent à la marge, et l'épaisseur de la bordure aussi.
    const used = (d: HeaderFooter) => (d.left || d.center || d.right ? HF_MM : 0), bw = b ? b.width * (b.style === 'double' ? 3 : 1) * 0.3528 : 0;
    const inner = { top: Math.max(0, m.top - used(page.header)), bottom: Math.max(0, m.bottom - used(page.footer)), left: m.left, right: m.right };
    const out = (v: number) => (b ? Math.max(0, Math.min(b.inset, v - bw)) : v);
    let back = '';
    if (page.watermark?.text) {
      const img = dataUrlBytes(watermarkPng({ ...s, watermark: page.watermark }));
      if (img) back = `<style:background-image xlink:href="${addPicture(img, `Pictures/filigrane${n + 1}.png`)}" xlink:type="simple" xlink:actuate="onLoad" style:position="center center" style:repeat="no-repeat"/>`;
    }
    return `<style:page-layout style:name="PL${n || ''}"><style:page-layout-properties fo:page-width="${w}mm" fo:page-height="${h}mm" style:print-orientation="${s.landscape ? 'landscape' : 'portrait'}" ` +
      `fo:margin-top="${out(inner.top)}mm" fo:margin-bottom="${out(inner.bottom)}mm" fo:margin-left="${out(m.left)}mm" fo:margin-right="${out(m.right)}mm"` +
      (b ? ` fo:border="${b.style === 'double' ? b.width * 3 : b.width}pt ${b.style === 'single' ? 'solid' : b.style} ${b.color}"${b.style === 'double' ? ` style:border-line-width="${b.width}pt ${b.width}pt ${b.width}pt"` : ''}${(['top', 'bottom', 'left', 'right'] as const).map((k) => ` fo:padding-${k}="${Math.max(0, inner[k] - out(inner[k]) - bw).toFixed(2)}mm"`).join('')}` : '') + '>' +
      `${back}${s.columns > 1 && sections.length === 1 ? `<style:columns fo:column-count="${s.columns}" fo:column-gap="1.25cm"/>` : ''}</style:page-layout-properties>` +
      `<style:header-style>${hfProps}</style:header-style><style:footer-style>${hfProps}</style:footer-style></style:page-layout>`;
  };
  const heading = (l: number, size: number) => `<style:style style:name="Heading_20_${l}" style:display-name="Heading ${l}" style:family="paragraph" style:parent-style-name="Heading" style:next-style-name="Standard" style:default-outline-level="${l}" style:class="text">` +
    `<style:paragraph-properties fo:margin-top="${l === 1 ? 0.63 : 0.42}cm" fo:margin-bottom="0.15cm"/><style:text-properties style:font-name="${esc(theme.heading)}" fo:font-size="${size}pt" fo:color="${theme.color}"/></style:style>`;
  const styles = `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS}><office:font-face-decls>${fontDecls}</office:font-face-decls><office:styles>` +
    `<style:default-style style:family="paragraph"><style:paragraph-properties fo:margin-bottom="0.28cm" fo:line-height="115%"/><style:text-properties style:font-name="${esc(theme.body)}" fo:font-size="11pt" ${langAttrs}/></style:default-style>` +
    '<style:style style:name="Standard" style:family="paragraph" style:class="text"/>' +
    '<style:style style:name="Heading" style:family="paragraph" style:parent-style-name="Standard" style:class="text"><style:paragraph-properties fo:keep-with-next="always"/></style:style>' +
    heading(1, 16) + heading(2, 13) + heading(3, 12) +
    `<style:style style:name="Quotations" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-left="1.25cm" fo:margin-right="1.25cm" fo:border-left="1.5pt solid ${theme.color}" fo:padding-left="0.25cm"/><style:text-properties fo:font-style="italic" fo:color="#555555"/></style:style>` +
    '<style:style style:name="Preformatted_20_Text" style:display-name="Preformatted Text" style:family="paragraph" style:parent-style-name="Standard"><style:text-properties style:font-name="Courier New" fo:font-size="10pt"/></style:style>' +
    '<style:style style:name="Table_20_Contents" style:display-name="Table Contents" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-bottom="0cm"/></style:style>' +
    '<style:style style:name="Table_20_Heading" style:display-name="Table Heading" style:family="paragraph" style:parent-style-name="Table_20_Contents"><style:text-properties fo:font-weight="bold"/></style:style>' +
    '<style:style style:name="SectionStart" style:display-name="Section Start" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-bottom="0cm" fo:line-height="0.05cm"/><style:text-properties fo:font-size="1pt"/></style:style>' +
    `<style:style style:name="Caption" style:family="paragraph" style:parent-style-name="Standard" style:class="extra"><style:text-properties fo:font-size="9pt" fo:font-style="italic" fo:color="${theme.color}"/></style:style>` +
    '<style:style style:name="Endnote" style:family="paragraph" style:parent-style-name="Standard"><style:text-properties fo:font-size="9pt"/></style:style>' +
    '<style:style style:name="Bibliography_20_1" style:display-name="Bibliography 1" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-left="1.25cm" fo:text-indent="-1.25cm"/></style:style>' +
    '<style:style style:name="Footnote" style:family="paragraph" style:parent-style-name="Standard"><style:text-properties fo:font-size="9pt"/></style:style>' +
    `<style:style style:name="Header" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties>${tabStops(page)}</style:paragraph-properties><style:text-properties fo:font-size="9pt" fo:color="#555555"/></style:style>` +
    '<style:style style:name="Footer" style:family="paragraph" style:parent-style-name="Header"/>' +
    sections.slice(1).map((s, i) => ['Header', 'Footer'].map((k) => `<style:style style:name="${k}${i + 1}" style:family="paragraph" style:parent-style-name="Header"><style:paragraph-properties>${tabStops(s)}</style:paragraph-properties></style:style>`).join('')).join('') +
    `<style:style style:name="Contents_20_Heading" style:display-name="Contents Heading" style:family="paragraph" style:parent-style-name="Standard"><style:text-properties fo:font-size="14pt" fo:color="${theme.color}"/></style:style>` +
    '<style:style style:name="Contents_20_1" style:display-name="Contents 1" style:family="paragraph" style:parent-style-name="Standard"><style:text-properties fo:font-weight="bold"/></style:style>' +
    '<style:style style:name="Contents_20_2" style:display-name="Contents 2" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-left="0.5cm"/></style:style>' +
    '<style:style style:name="Contents_20_3" style:display-name="Contents 3" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:margin-left="1cm"/></style:style>' +
    '<style:style style:name="Horizontal_20_Line" style:display-name="Horizontal Line" style:family="paragraph" style:parent-style-name="Standard"><style:paragraph-properties fo:border-bottom="0.5pt solid #aaaaaa"/></style:style>' +
    '<text:list-style style:name="LBullet">' + [...Array(9)].map((_, i) => `<text:list-level-style-bullet text:level="${i + 1}" text:bullet-char="${'•◦▪'[i % 3]}"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" fo:text-indent="-0.635cm" fo:margin-left="${(1.27 * (i + 1)).toFixed(2)}cm"/></style:list-level-properties></text:list-level-style-bullet>`).join('') + '</text:list-style>' +
    '<text:list-style style:name="LNumber">' + [...Array(9)].map((_, i) => `<text:list-level-style-number text:level="${i + 1}" style:num-suffix="." style:num-format="1"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" fo:text-indent="-0.635cm" fo:margin-left="${(1.27 * (i + 1)).toFixed(2)}cm"/></style:list-level-properties></text:list-level-style-number>`).join('') + '</text:list-style>' +
    '</office:styles><office:automatic-styles>' +
    sections.map(layout).join('') +
    `</office:automatic-styles><office:master-styles><style:master-page style:name="Standard" style:page-layout-name="PL">${hf('header', page.header, 0)}${hf('footer', page.footer, 0)}</style:master-page>${sections.slice(1).map((_, i) => `<style:master-page style:name="Section${i + 2}" style:display-name="Section ${i + 2}" style:page-layout-name="PL${i + 1}">${hf('header', page.header, i + 1)}${hf('footer', page.footer, i + 1)}</style:master-page>`).join('')}</office:master-styles></office:document-styles>`;
  zip.file('content.xml', content);
  zip.file('styles.xml', styles);
  // Réglages sans équivalent exact en OpenDocument : gardés dans les propriétés du document.
  const own = { ...(page.watermark ? { watermark: page.watermark } : {}), ...(page.sources?.length ? { sources: page.sources, citeStyle: page.citeStyle } : {}) };
  zip.file('meta.xml', `<?xml version="1.0" encoding="UTF-8"?><office:document-meta ${NS}><office:meta><dc:title>${esc(title)}</dc:title><meta:generator>Texte/0.4</meta:generator>${Object.keys(own).length ? `<meta:user-defined meta:name="texte" meta:value-type="string">${esc(JSON.stringify(own))}</meta:user-defined>` : ''}</office:meta></office:document-meta>`);
  zip.file('META-INF/manifest.xml', '<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3">' +
    '<manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>' +
    ['content.xml', 'styles.xml', 'meta.xml'].map((f) => `<manifest:file-entry manifest:full-path="${f}" manifest:media-type="text/xml"/>`).join('') +
    objects.map((o) => `<manifest:file-entry manifest:full-path="${o}/" manifest:media-type="application/vnd.oasis.opendocument.formula"/><manifest:file-entry manifest:full-path="${o}/content.xml" manifest:media-type="text/xml"/>`).join('') +
    pictures.map((p) => `<manifest:file-entry manifest:full-path="${p}" manifest:media-type="image/${p.endsWith('jpg') ? 'jpeg' : p.split('.').pop()}"/>`).join('') +
    '</manifest:manifest>');
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.oasis.opendocument.text' });
}

// =====================================================================================
// Lecture
// =====================================================================================
type El = Element;
const kids = (el: El | null | undefined) => (el ? Array.from(el.children) : []);
const a = (el: El | null | undefined, name: string) => el?.getAttribute(name) ?? null;

interface StyleInfo { parent?: string; display?: string; master?: string; text: Record<string, string>; para: Record<string, string>; graphic?: Record<string, string>; listBullet?: boolean }

export async function readOdt(data: ArrayBuffer): Promise<{ doc: JSONContent; page: PageSettings; warnings: string[]; track?: boolean }> {
  const zip = await JSZip.loadAsync(data);
  const read = async (p: string) => (await zip.file(p)?.async('string')) ?? null;
  const contentXml = await read('content.xml');
  if (!contentXml) throw new Error($L('content.xml introuvable'));
  const parse = (s: string) => new DOMParser().parseFromString(s, 'application/xml');
  const content = parse(contentXml);
  const stylesDoc = parse((await read('styles.xml')) ?? '<x/>');
  const warnings = new Set<string>();

  const styles = new Map<string, StyleInfo>();
  const listStyles = new Map<string, boolean>(); // nom → puces ?
  const collect = (root: Document) => {
    for (const st of Array.from(root.getElementsByTagName('style:style'))) {
      const info: StyleInfo = { parent: a(st, 'style:parent-style-name') ?? undefined, display: a(st, 'style:display-name') ?? a(st, 'style:name') ?? '', master: a(st, 'style:master-page-name') || undefined, text: {}, para: {} };
      for (const c of kids(st)) {
        if (c.localName === 'graphic-properties') info.graphic = {};
        const target = c.localName === 'text-properties' ? info.text : c.localName === 'paragraph-properties' ? info.para : c.localName === 'graphic-properties' ? info.graphic! : null;
        if (target) for (const at of Array.from(c.attributes)) target[at.name] = at.value;
        // Taquets de tabulation, gardés sous une clé à part.
        const ts = c.localName === 'paragraph-properties' ? kids(c).find((x) => x.localName === 'tab-stops') : undefined;
        const dc = c.localName === 'paragraph-properties' ? kids(c).find((x) => x.localName === 'drop-cap') : undefined;
        if (dc && Number(a(dc, 'style:lines')) > 1) info.para['§drop'] = a(dc, 'style:lines')!;
        if (ts) info.para['§tabs'] = JSON.stringify(kids(ts).filter((x) => x.localName === 'tab-stop').map((t) => ({
          pos: a(t, 'style:position'), type: a(t, 'style:type') ?? 'left',
          leader: a(t, 'style:leader-style') ?? (a(t, 'style:leader-text') ? 'dotted' : 'none'), text: a(t, 'style:leader-text'),
        })));
      }
      styles.set(a(st, 'style:name')!, info);
    }
    for (const ls of Array.from(root.getElementsByTagName('text:list-style')))
      listStyles.set(a(ls, 'style:name')!, kids(ls)[0]?.localName === 'list-level-style-bullet');
  };
  collect(stylesDoc);
  collect(content);
  const chain = (name: string | null) => {
    const out: StyleInfo[] = [];
    for (let s = name ? styles.get(name) : undefined, g = 0; s && g < 20; s = s.parent ? styles.get(s.parent) : undefined, g++) out.unshift(s);
    return out;
  };
  const props = (name: string | null, kind: 'text' | 'para') => Object.assign({}, ...chain(name).map((s) => s[kind])) as Record<string, string>;
  /** Habillage d'une image de LibreOffice. */
  const odfWrap = (f: El, cm: (v: string | null) => number | undefined): Record<string, unknown> => {
    const anchor = a(f, 'text:anchor-type');
    if (!anchor || anchor === 'as-char') return {};
    const g = Object.assign({}, ...chain(a(f, 'draw:style-name')).map((s) => s.graphic ?? {})) as Record<string, string>;
    const wrap = g['style:wrap'] ?? 'none', hp = g['style:horizontal-pos'] ?? 'left';
    const align = hp === 'center' ? 'center' : hp === 'right' || hp === 'outside' ? 'right' : 'left';
    if (wrap === 'run-through') return { wrap: g['style:run-through'] === 'background' ? 'behind' : 'front', align, x: cm(a(f, 'svg:x')) ?? 0, y: cm(a(f, 'svg:y')) ?? 0 };
    if (wrap === 'none') return { wrap: 'top', align };
    return { wrap: align === 'right' ? 'right' : 'left', align };
  };
  const fontFaces = new Map<string, string>();
  for (const ff of Array.from(content.getElementsByTagName('style:font-face')).concat(Array.from(stylesDoc.getElementsByTagName('style:font-face'))))
    fontFaces.set(a(ff, 'style:name')!, (a(ff, 'svg:font-family') ?? a(ff, 'style:name')!).replace(/['"]/g, ''));
  const defaultText: Record<string, string> = {};
  for (const ds of Array.from(stylesDoc.getElementsByTagName('style:default-style')))
    if (a(ds, 'style:family') === 'paragraph') for (const c of kids(ds)) if (c.localName === 'text-properties') for (const at of Array.from(c.attributes)) defaultText[at.name] = at.value;
  const baseFont = fontFaces.get(defaultText['style:font-name']) ?? defaultText['style:font-name'] ?? 'Calibri';
  const theme = (Object.keys(DOC_THEMES) as ThemeKey[]).find((k) => DOC_THEMES[k].body === baseFont);

  const marksOf = (tp: Record<string, string>, link?: string) => {
    const marks: JSONContent['marks'] = [];
    if (/bold|[6-9]00/.test(tp['fo:font-weight'] ?? '')) marks.push({ type: 'bold' });
    if (tp['fo:font-style'] === 'italic') marks.push({ type: 'italic' });
    if (tp['style:text-underline-style'] && tp['style:text-underline-style'] !== 'none' && !link) marks.push({ type: 'underline' });
    if (tp['style:text-line-through-style'] && tp['style:text-line-through-style'] !== 'none') marks.push({ type: 'strike' });
    const pos = tp['style:text-position'] ?? '';
    if (pos.startsWith('super') || /^\d/.test(pos) && parseFloat(pos) > 0) marks.push({ type: 'superscript' });
    if (pos.startsWith('sub') || pos.startsWith('-')) marks.push({ type: 'subscript' });
    const bg = tp['fo:background-color'];
    if (bg && bg !== 'transparent' && bg.toLowerCase() !== '#ffffff') marks.push({ type: 'highlight', attrs: { color: bg } });
    if (link) marks.push({ type: 'link', attrs: { href: link } });
    const ts: Record<string, string> = {};
    if (tp['fo:color'] && tp['fo:color'] !== '#000000') ts.color = tp['fo:color'];
    if (tp['fo:font-size'] && tp['fo:font-size'].endsWith('pt') && parseFloat(tp['fo:font-size']) !== 11) ts.fontSize = `${parseFloat(tp['fo:font-size'])}pt`;
    const fn = tp['style:font-name'] ? fontFaces.get(tp['style:font-name']) ?? tp['style:font-name'] : null;
    if (fn && (fn !== baseFont || !theme)) ts.fontFamily = fontStack(fn);
    if (Object.keys(ts).length) marks.push({ type: 'textStyle', attrs: ts });
    return marks.length ? marks : undefined;
  };

  // Révision : zones modifiées et commentaires.
  const childText = (el: El, name: string) => Array.from(el.getElementsByTagName(name))[0]?.textContent ?? '';
  const stampOf = (el: El): Stamp => { const d = childText(el, 'dc:date'); return { author: childText(el, 'dc:creator'), date: d ? `${d.slice(0, 19)}Z` : '' }; };
  const regions = new Map<string, { kind: string; stamp: Stamp; el: El }>();
  const tracked = content.getElementsByTagName('text:tracked-changes')[0];
  for (const r of kids(tracked)) {
    const k = kids(r)[0];
    if (k) regions.set(a(r, 'xml:id') ?? a(r, 'text:id') ?? '', { kind: k.localName, stamp: stampOf(kids(k).find((x) => x.localName === 'change-info') ?? k), el: k });
  }
  const threads = new Map<string, { id: string; data: CommentData }>();
  for (const an of Array.from(content.getElementsByTagName('office:annotation'))) {
    const name = a(an, 'office:name') ?? `§${threads.size}`;
    const reply = { ...stampOf(an), text: kids(an).filter((x) => x.localName === 'p' || x.localName === 'list').map((x) => x.textContent ?? '').join('\n').trim() };
    const parent = a(an, 'loext:parent-name') ? threads.get(a(an, 'loext:parent-name')!) : undefined;
    if (parent) (parent.data.replies ??= []).push(reply);
    else threads.set(name, { id: newCommentId(), data: { ...reply, ...(a(an, 'loext:resolved') === 'true' ? { done: true } : {}) } });
  }
  const ends = new Set(Array.from(content.getElementsByTagName('office:annotation-end')).map((x) => a(x, 'office:name')));
  const openComments = new Set<string>(), openIns = new Map<string, Stamp>();
  let deleting: Stamp | null = null;
  const review = (n: JSONContent): JSONContent => {
    const ins = deleting ? undefined : [...openIns.values()].at(-1);
    const extra = [...(ins ? [{ type: 'insertion', attrs: ins }] : []), ...(deleting ? [{ type: 'deletion', attrs: deleting }] : []),
      ...[...openComments].map((id) => ({ type: 'comment', attrs: { ...threads.get(id)! } }))];
    return extra.length ? { ...n, marks: [...(n.marks ?? []), ...extra] } : n;
  };
  const inline = async (el: El, tp: Record<string, string>, target: JSONContent[], blocksOut: JSONContent[], link?: string) => {
    const out = { push: (n: JSONContent) => target.push(review(n)) };
    for (const node of Array.from(el.childNodes)) {
      if (node.nodeType === 1 && /^(change|change-start|change-end|annotation|annotation-end)$/.test((node as El).localName)) {
        const c = node as El, id = a(c, 'text:change-id') ?? '', name = a(c, 'office:name') ?? '';
        const reg = regions.get(id);
        if (c.localName === 'change-start') { if (reg?.kind === 'insertion') openIns.set(id, reg.stamp); }
        else if (c.localName === 'change-end') openIns.delete(id);
        else if (c.localName === 'annotation-end') openComments.delete(name);
        else if (c.localName === 'annotation') {
          if (!threads.has(name)) continue;
          if (ends.has(name)) openComments.add(name);
          else if (target.length) { const last = target[target.length - 1]; last.marks = [...(last.marks ?? []), { type: 'comment', attrs: { ...threads.get(name)! } }]; }
        } else if (reg?.kind === 'deletion') {
          // Texte supprimé : remis à sa place, barré ; chaque paragraphe de plus est une coupure supprimée.
          deleting = reg.stamp;
          const ps = kids(reg.el).filter((x) => x.localName === 'p' || x.localName === 'h');
          for (let i = 0; i < ps.length; i++) {
            if (i) target.push({ type: '§break', attrs: { ...reg.stamp } });
            await inline(ps[i], { ...tp, ...props(a(ps[i], 'text:style-name'), 'text') }, target, blocksOut);
          }
          deleting = null;
        }
        continue;
      }
      if (node.nodeType === 3) { const t = (node.textContent ?? '').replace(/\s+/g, ' '); if (t) out.push({ type: 'text', text: t, marks: marksOf(tp, link) }); continue; }
      if (node.nodeType !== 1) continue;
      const c = node as El;
      switch (c.localName) {
        case 'span': await inline(c, { ...tp, ...props(a(c, 'text:style-name'), 'text') }, target, blocksOut, link); break;
        case 'a': await inline(c, tp, target, blocksOut, a(c, 'xlink:href') ?? undefined); break;
        case 's': out.push({ type: 'text', text: ' '.repeat(Number(a(c, 'text:c') ?? 1)), marks: marksOf(tp, link) }); break;
        case 'tab': out.push({ type: 'text', text: '\t', marks: marksOf(tp, link) }); break;
        case 'line-break': out.push({ type: 'hardBreak' }); break;
        case 'database-display': { const name = a(c, 'text:column-name'); if (name) out.push({ type: 'mergeField', attrs: { name }, marks: marksOf(tp, link) }); else await inline(c, tp, target, blocksOut, link); break; }
        case 'note': out.push({ type: 'footnote', attrs: { text: (c.getElementsByTagName('text:note-body')[0]?.textContent ?? '').trim(), ...(a(c, 'text:note-class') === 'endnote' ? { end: true } : {}) } }); break;
        case 'sequence': {
          const id = a(c, 'text:ref-name');
          if (id) { marksHere.push(id); labels.add(id); }
          out.push({ type: 'seqField', attrs: { name: a(c, 'text:name') === 'Table' ? 'Tableau' : a(c, 'text:name') ?? 'Figure' }, marks: marksOf(tp, link) });
          break;
        }
        case 'bookmark-ref': case 'sequence-ref': case 'reference-ref': {
          const f = a(c, 'text:reference-format');
          out.push({ type: 'crossRef', attrs: { target: a(c, 'text:ref-name') ?? '', kind: f === 'page' ? 'page' : 'text', '§text': c.textContent ?? '' }, marks: marksOf(tp, link) });
          break;
        }
        case 'bibliography-mark': {
          const tag = a(c, 'text:identifier') ?? '';
          if (tag && !found.some((s) => s.tag === tag)) found.push(Object.assign({ tag, type: (Object.keys(BIB) as SourceType[]).find((k) => BIB[k] === a(c, 'text:bibliography-type')) ?? 'Misc', author: '', title: '', year: '' } as Source, Object.fromEntries(BIB_FIELDS.map(([k, x]) => [k, a(c, `text:${x}`) ?? '']).filter(([, v]) => v))));
          out.push({ type: 'citation', attrs: { tag, pages: a(c, 'text:custom1') ?? '' }, marks: marksOf(tp, link) });
          break;
        }
        case 'frame': {
          const desc = c.getElementsByTagName('svg:desc')[0]?.textContent ?? '';
          if (desc.startsWith('texte-shape:')) { try { out.push({ type: 'shape', attrs: JSON.parse(desc.slice(12)) }); break; } catch { /* image */ } }
          if (desc.startsWith('texte-ink:')) { try { blocksOut.push({ type: 'ink', attrs: JSON.parse(desc.slice(10)) }); break; } catch { /* image */ } }
          const obj = c.getElementsByTagName('draw:object')[0], oh = a(obj, 'xlink:href')?.replace(/^\.\//, '').replace(/\/$/, '');
          const mx = oh ? await read(`${oh}/content.xml`) : null;
          const math = mx ? parse(mx).documentElement : c.getElementsByTagName('math:math')[0];
          if (math?.localName === 'math') { out.push({ type: 'equation', attrs: { tex: toTex(fromMathML(math)), display: math.getAttribute('display') === 'block' && el.childNodes.length === 1 } }); break; }
          const img = c.getElementsByTagName('draw:image')[0];
          const href = a(img, 'xlink:href');
          const file = href ? zip.file(href) : null;
          if (!file) { warnings.add($L('Certains objets dessinés ont été ignorés')); break; }
          const ext = href!.split('.').pop()!.toLowerCase();
          const mime = ({ png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' } as Record<string, string>)[ext];
          if (!mime) { warnings.add($L('Image au format {0} non prise en charge', ext.toUpperCase())); break; }
          const cm = (v: string | null) => { if (!v) return undefined; const n = parseFloat(v); return Math.round(v.endsWith('cm') ? n * 37.8 : v.endsWith('mm') ? n * 3.78 : v.endsWith('in') ? n * 96 : n); };
          const src = `data:${mime};base64,${await file.async('base64')}`;
          const alt = c.getElementsByTagName('svg:desc')[0]?.textContent ?? '';
          const meta = readMeta(c.getElementsByTagName('svg:title')[0]?.textContent);
          const width = cm(a(c, 'svg:width'));
          let attrs: Record<string, unknown>;
          if (meta) {
            const of = meta.orig ? zip.file(`Pictures/${meta.orig}`) : null;
            const oext = meta.orig?.split('.').pop()?.toLowerCase() ?? '';
            const omime = ({ png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp' } as Record<string, string>)[oext];
            attrs = attrsFromMeta(meta, src, of && omime ? `data:${omime};base64,${await of.async('base64')}` : null, alt, width);
          } else {
            attrs = { src, alt, width, height: cm(a(c, 'svg:height')), ...odfWrap(c, cm) };
          }
          blocksOut.push({ type: 'image', attrs });
          break;
        }
        case 'bookmark-start': { const id = a(c, 'text:name') ?? ''; if (wanted.has(id)) marksHere.push(id); break; }
        case 'bookmark-end': { const id = a(c, 'text:name') ?? ''; if (wanted.has(id) && target.at(-1)?.type === 'seqField') labels.add(id); break; }
        case 'soft-page-break': case 'bookmark': case 'sequence-decls': break;
        default: await inline(c, tp, target, blocksOut, link);
      }
    }
  };

  const metaXml = await read('meta.xml'), metaDoc = metaXml ? parse(metaXml) : null;
  const oldTexte = metaDoc?.getElementsByTagName('meta:generator')[0]?.textContent === 'Texte';
  const colWidths = new Map(Array.from(content.getElementsByTagName('style:table-column-properties')).map((x) => {
    const m = /^([\d.]+)(cm|mm|in|pt)/.exec(a(x, 'style:column-width') ?? '');
    return [a(x.parentElement as El, 'style:name') ?? '', m ? Number(m[1]) * { cm: 96 / 2.54, mm: 96 / 25.4, in: 96, pt: 96 / 72 }[m[2] as 'cm'] : 0] as const;
  }));
  /** Repères des renvois, dans le paragraphe en cours et dans tout le document ; sources citées. */
  let marksHere: string[] = [];
  const wanted = new Set(['text:bookmark-ref', 'text:sequence-ref'].flatMap((t) => Array.from(content.getElementsByTagName(t))).map((r) => a(r, 'text:ref-name') ?? '')), labels = new Set<string>(), found: Source[] = [];
  /** Pages maîtresses rencontrées : la première donne la mise en page du document, les suivantes ouvrent des sections. */
  let firstMaster: string | undefined, started = false;
  const paragraph = async (p: El, out: JSONContent[]) => {
    marksHere = [];
    const name = a(p, 'text:style-name');
    const pp = props(name, 'para');
    const names = chain(name).map((s) => (s.display ?? '').toLowerCase());
    if (names.some((n) => /^contents( |_20_)/.test(n) || n.startsWith('contents heading'))) return 'toc';
    const attrs: Record<string, unknown> = {}, caption = p.localName === 'p' && names.includes('caption');
    if (caption) attrs.caption = true;
    if (pp['§drop']) attrs.dropCap = Math.min(10, Number(pp['§drop']));
    const al = pp['fo:text-align'];
    if (al) attrs.textAlign = al === 'start' || al === 'left' ? 'left' : al === 'end' || al === 'right' ? 'right' : al === 'center' ? 'center' : al === 'justify' ? 'justify' : undefined;
    if (pp['fo:line-height']?.endsWith('%') && pp['fo:line-height'] !== '115%') attrs.lineSpacing = String(parseFloat(pp['fo:line-height']) / 100);
    // Retraits (sauf pour les citations, dont le retrait vient du style).
    const quote = names.some((n) => /quotation|citation/.test(n));
    const left = quote ? 0 : cssToMm(pp['fo:margin-left']);
    if (left) attrs.indentLeft = left;
    if (!quote && cssToMm(pp['fo:margin-right'])) attrs.indentRight = cssToMm(pp['fo:margin-right']);
    if (cssToMm(pp['fo:text-indent'])) attrs.indentFirst = cssToMm(pp['fo:text-indent']);
    if (pp['§tabs']) {
      const raw = JSON.parse(pp['§tabs']) as { pos: string; type: string; leader: string; text: string | null }[];
      const tabs: TabStop[] = raw.map((t) => ({
        pos: Math.round((cssToMm(t.pos) + left) * 100) / 100,
        align: t.type === 'center' ? 'center' : t.type === 'right' ? 'right' : t.type === 'char' ? 'decimal' : 'left',
        leader: t.leader === 'none' && !t.text ? 'none' : t.text === '-' || t.leader === 'dash' ? 'hyphen' : t.text === '_' || t.leader === 'solid' ? 'underscore' : t.leader === 'none' ? 'none' : 'dot',
      }));
      const ok = tabs.filter((t) => t.pos > 0);
      if (ok.length) attrs.tabs = ok;
    }
    const level = p.localName === 'h' ? Math.min(3, Number(a(p, 'text:outline-level') ?? 1)) : 0;
    const inl: JSONContent[] = [];
    const extra: JSONContent[] = [];
    const mp = styles.get(name ?? '')?.master;
    if (mp && !started) firstMaster = mp;
    else if (mp) out.push({ type: 'sectionBreak', attrs: { '§master': mp } });
    started = true;
    await inline(p, caption ? {} : props(name, 'text'), inl, extra);
    if (marksHere.length) attrs['§marks'] = marksHere;
    // Paragraphe minuscule ajouté par Texte pour ouvrir une section par un tableau ou une liste.
    if (!inl.length && !extra.length && names.includes('section start')) return 'p';
    if (!mp && pp['fo:break-before'] === 'page') out.push({ type: 'pageBreak' });
    const node: JSONContent = level ? { type: 'heading', attrs: { ...attrs, level }, content: inl } : { type: 'paragraph', attrs, content: inl };
    if (openIns.size) node.attrs = { ...node.attrs, pmark: { kind: 'ins', ...[...openIns.values()].at(-1)! } as ParaMark };
    if (inl.some((n) => n.type === '§break')) {
      const base = { type: node.type, attrs: node.attrs };
      let part: JSONContent[] = [];
      for (const n of inl) {
        if (n.type !== '§break') { part.push(n); continue; }
        out.push({ ...base, attrs: { ...base.attrs, pmark: { kind: 'del', ...n.attrs } }, ...(part.length ? { content: part } : {}) });
        part = [];
      }
      node.content = part;
      inl.splice(0, inl.length, ...part);
      if (!part.length) { delete node.content; out.push(node); }
    }
    if (!inl.length) delete node.content;
    if (inl.length || (!extra.length && !out.includes(node))) out.push(node);
    out.push(...extra);
    if (pp['fo:break-after'] === 'page') out.push({ type: 'pageBreak' });
    return names.some((n) => /quotation|citation/.test(n)) ? 'quote' : 'p';
  };

  const blocks = async (parent: El): Promise<JSONContent[]> => {
    const out: JSONContent[] = [];
    let toc = false;
    let quote: JSONContent | null = null;
    for (const c of kids(parent)) {
      if (c.localName === 'p' || c.localName === 'h') {
        const tmp: JSONContent[] = [];
        const kind = await paragraph(c, tmp);
        if (kind === 'toc') { if (!toc) out.push({ type: 'tableOfContents' }); toc = true; continue; }
        toc = false;
        if (kind === 'quote') { if (!quote) { quote = { type: 'blockquote', content: [] }; out.push(quote); } quote.content!.push(...tmp.filter((b) => b.type === 'paragraph')); continue; }
        quote = null;
        out.push(...tmp);
      } else if (c.localName === 'list') {
        toc = false; quote = null;
        out.push(await list(c, true));
      } else if (c.localName === 'table') {
        toc = false; quote = null;
        const rows: JSONContent[] = [];
        // Lignes directes du tableau (et non celles des tableaux imbriqués).
        const rowEls = kids(c).flatMap((k) => (k.localName === 'table-row' ? [k] : /^table-(header-)?rows$|^table-row-group$/.test(k.localName) ? kids(k).filter((r) => r.localName === 'table-row') : []));
        const colW: number[] = [];
        for (const k of Array.from(c.getElementsByTagName('table:table-column'))) if (k.closest('table') === null || k.parentElement === c || /^table-(header-)?columns$|^table-column-group$/.test(k.parentElement?.localName ?? '')) {
          const w = Math.round(colWidths.get(a(k, 'table:style-name') ?? '') ?? 0);
          for (let i = Math.min(64, Number(a(k, 'table:number-columns-repeated') ?? 1)); i > 0; i--) colW.push(w);
        }
        for (const r of rowEls) {
          const header = r.parentElement?.localName === 'table-header-rows';
          const cells: JSONContent[] = [];
          let at = 0;
          for (const cell of kids(r)) {
            const span = Number(a(cell, 'table:number-columns-spanned') ?? 1), wide = colW.slice(at, at + span);
            at++;
            if (cell.localName !== 'table-cell') continue;
            const inner = await blocks(cell);
            cells.push({ type: header ? 'tableHeader' : 'tableCell', attrs: { colspan: span, colwidth: wide.length === span && wide.every((w) => w > 0) && !oldTexte ? wide : null, rowspan: Number(a(cell, 'table:number-rows-spanned') ?? 1) },
              content: inner.length ? inner : [{ type: 'paragraph' }] });
          }
          if (cells.length) rows.push({ type: 'tableRow', content: cells });
        }
        if (rows.length) out.push({ type: 'table', content: rows });
      } else if (c.localName === 'bibliography') {
        out.push({ type: 'bibliography' });
      } else if (c.localName === 'table-of-content') {
        out.push({ type: 'tableOfContents' });
      } else if (c.localName === 'section') {
        out.push(...await blocks(c));
      }
    }
    return out;
  };
  const list = async (el: El, bulletDefault: boolean, inherited?: string): Promise<JSONContent> => {
    const styleName = a(el, 'text:style-name') ?? inherited;
    const bullet = styleName && listStyles.has(styleName) ? listStyles.get(styleName)! : bulletDefault;
    const items: JSONContent[] = [];
    for (const li of kids(el)) {
      if (li.localName !== 'list-item' && li.localName !== 'list-header') continue;
      const content: JSONContent[] = [];
      for (const c of kids(li)) {
        if (c.localName === 'list') content.push(await list(c, bullet, styleName ?? undefined));
        else if (c.localName === 'p' || c.localName === 'h') { const tmp: JSONContent[] = []; await paragraph(c, tmp); content.push(...tmp.map((b) => (b.type === 'heading' ? { ...b, type: 'paragraph', attrs: {} } : b)).filter((b) => b.type === 'paragraph')); }
      }
      if (!content.length || content[0].type !== 'paragraph') content.unshift({ type: 'paragraph' });
      items.push({ type: 'listItem', content });
    }
    return { type: bullet ? 'bulletList' : 'orderedList', content: items.length ? items : [{ type: 'listItem', content: [{ type: 'paragraph' }] }] };
  };

  const officeText = content.getElementsByTagName('office:text')[0];
  const doc: JSONContent = { type: 'doc', content: officeText ? await blocks(officeText) : [] };
  if (!doc.content!.length) doc.content!.push({ type: 'paragraph' });

  // Mise en page et en-têtes (page maîtresse « Standard » ou la première).
  finishRefs(doc.content!, labels);
  const master = Array.from(stylesDoc.getElementsByTagName('style:master-page')).concat(Array.from(content.getElementsByTagName('style:master-page')));
  const mp = master.find((m) => a(m, 'style:name') === firstMaster) ?? master.find((m) => a(m, 'style:name') === 'Standard') ?? master[0];
  const mmOf = (v: string | null, d: number) => { if (!v) return d; const n = parseFloat(v); return Math.round((v.endsWith('cm') ? n * 10 : v.endsWith('in') ? n * 25.4 : v.endsWith('pt') ? n * 0.3528 : n) * 10) / 10; };
  const readLayout = (mp: El | undefined): PageSettings => {
  const page = defaultPage();
  if (theme) page.theme = theme;
  const layout = Array.from(stylesDoc.getElementsByTagName('style:page-layout')).find((l) => a(l, 'style:name') === a(mp, 'style:page-layout-name'));
  const lp = layout?.getElementsByTagName('style:page-layout-properties')[0];
  if (lp) {
    let w = mmOf(a(lp, 'fo:page-width'), 210), h = mmOf(a(lp, 'fo:page-height'), 297);
    const landscape = a(lp, 'style:print-orientation') === 'landscape' || w > h;
    if (w > h) [w, h] = [h, w];
    Object.assign(page, { width: w, height: h, landscape, paper: nearestPaper(w, h) });
    page.margins = { top: mmOf(a(lp, 'fo:margin-top'), 20), right: mmOf(a(lp, 'fo:margin-right'), 20), bottom: mmOf(a(lp, 'fo:margin-bottom'), 20), left: mmOf(a(lp, 'fo:margin-left'), 20) };
    const bd = /^([\d.]+)(pt|cm|mm|in)\s+(\w+)\s+(#[0-9a-f]{6})/i.exec(a(lp, 'fo:border') ?? a(lp, 'fo:border-top') ?? '');
    if (bd && bd[3] !== 'none') {
      const all = mmOf(a(lp, 'fo:padding'), 0), w = mmOf(bd[1] + bd[2], 1) / 0.3528, double = bd[3] === 'double';
      page.border = { style: double ? 'double' : bd[3] === 'dashed' ? 'dashed' : bd[3] === 'dotted' ? 'dotted' : 'single', width: Math.round((bd[2] === 'pt' ? Number(bd[1]) : w) / (double ? 3 : 1) * 100) / 100, color: bd[4], inset: page.margins.left };
      for (const k of ['top', 'right', 'bottom', 'left'] as const) page.margins[k] = Math.round((page.margins[k] + mmOf(a(lp, `fo:padding-${k}`), all) + w * 0.3528) * 10) / 10;
    }
    // Hauteur prise par l'en-tête et le pied (les versions de Texte avant la 0.4 ne la retiraient pas de la marge).
    if (!oldTexte) for (const [k, tag, gap] of [['top', 'header', 'fo:margin-bottom'], ['bottom', 'footer', 'fo:margin-top']] as const) {
      if (!mp?.getElementsByTagName(`style:${tag}`)[0]?.textContent?.trim() && !mp?.getElementsByTagName(`style:${tag}`)[0]?.getElementsByTagName('text:page-number')[0]) continue;
      const hp = layout?.getElementsByTagName(`style:${tag}-style`)[0]?.getElementsByTagName('style:header-footer-properties')[0];
      page.margins[k] = Math.round((page.margins[k] + Math.max(5, mmOf(a(hp, 'fo:min-height') ?? a(hp, 'svg:height'), 5)) + mmOf(a(hp, gap), 0)) * 10) / 10;
    }
    const cc = Number(a(lp.getElementsByTagName('style:columns')[0], 'fo:column-count') ?? 1);
    page.columns = Math.min(3, Math.max(1, cc)) as 1 | 2 | 3;
  }
  return page;
  };
  const page = readLayout(mp);
  // Changement de page maîtresse : une section si le format change, sinon un simple saut de page.
  let before = sectionPage(page);
  for (const n of doc.content!) {
    if (n.type !== 'sectionBreak') continue;
    const next = sectionPage(readLayout(master.find((m) => a(m, 'style:name') === n.attrs!['§master'])));
    if (JSON.stringify(next) === JSON.stringify(before)) { n.type = 'pageBreak'; delete n.attrs; } else n.attrs = { page: next };
    before = next;
  }
  if (doc.content!.some((n) => n.type === 'sectionBreak')) page.columns = 1;
  if (found.length) page.sources = found;
  const own = metaDoc ? Array.from(metaDoc.getElementsByTagName('meta:user-defined')).find((m) => a(m, 'meta:name') === 'texte')?.textContent : null;
  if (own) try { const o = JSON.parse(own) as Partial<PageSettings>; if (o.watermark?.text) page.watermark = o.watermark; if (Array.isArray(o.sources)) { page.sources = o.sources; page.citeStyle = o.citeStyle; } } catch { /* propriété modifiée ailleurs */ }
  const hf = (tag: string): HeaderFooter => {
    const el = mp?.getElementsByTagName(tag)[0];
    const p = el?.getElementsByTagName('text:p')[0];
    if (!p) return emptyHF();
    let s = '';
    const walk = (n: Node) => {
      for (const c of Array.from(n.childNodes)) {
        if (c.nodeType === 3) s += c.textContent;
        else if (c.nodeType === 1) {
          const ln = (c as El).localName;
          if (ln === 'page-number') s += '{PAGE}'; else if (ln === 'page-count') s += '{PAGES}'; else if (ln === 'date') s += '{DATE}'; else if (ln === 'title') s += '{TITRE}';
          else if (ln === 'tab') s += '\t'; else walk(c);
        }
      }
    };
    walk(p);
    const parts = s.split('\t');
    if (parts.length >= 2) return { left: parts[0].trim(), center: parts[1].trim(), right: parts.slice(2).join(' ').trim() };
    const al = props(a(p, 'text:style-name'), 'para')['fo:text-align'];
    return al === 'center' ? { left: '', center: s.trim(), right: '' } : al === 'end' || al === 'right' ? { left: '', center: '', right: s.trim() } : { left: s.trim(), center: '', right: '' };
  };
  page.header = hf('style:header');
  page.footer = hf('style:footer');
  page.differentFirst = !!mp?.getElementsByTagName('style:header-first')[0];
  return { doc, page, warnings: [...warnings], track: !!tracked && a(tracked, 'text:track-changes') !== 'false' };
}
