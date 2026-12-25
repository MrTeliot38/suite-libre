// Compléments Word : filigrane et sources bibliographiques (écriture et lecture).
// SPDX-License-Identifier: MPL-2.0
import { lang } from '@suite/ui/i18n';
import type JSZip from 'jszip';
import { watermarkSize, type PageGeometry, type Watermark } from './page';
import { people, type CiteStyle, type Source, type SourceType } from './sources';

const esc = (s: string) => s.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);
/** Filigrane WordArt, tel que Word l'écrit dans l'en-tête. */
export function watermarkXml(w: Watermark, g: PageGeometry, n: number): string {
  const px = watermarkSize(w, g.pageW, g.pageH), c = document.createElement('canvas').getContext('2d');
  let width = w.text.length * px * 0.6;
  if (c) { c.font = `700 ${px}px Calibri, Carlito, Arial, sans-serif`; width = c.measureText(w.text).width || width; }
  const pt = (v: number) => `${(v * 0.75).toFixed(1)}pt`;
  return '<w:pict><v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/><v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles><o:lock v:ext="edit" text="t" shapetype="t"/></v:shapetype>' +
    `<v:shape id="PowerPlusWaterMarkObject${n}" o:spid="_x0000_s${2049 + n}" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:${pt(width)};height:${pt(px * 0.8)};${w.diagonal ? 'rotation:315;' : ''}z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:page;mso-position-vertical:center;mso-position-vertical-relative:page" o:allowincell="f" fillcolor="${w.color}" stroked="f"><v:fill opacity=".55"/><v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt;font-weight:bold" string="${esc(w.text)}"/></v:shape></w:pict>`;
}
export function readWatermark(root: Element): Watermark | undefined {
  for (const shape of Array.from(root.getElementsByTagName('v:shape'))) {
    const text = shape.getElementsByTagName('v:textpath')[0]?.getAttribute('string');
    if (!text) continue;
    const color = /^#[0-9a-f]{6}/i.exec(shape.getAttribute('fillcolor') ?? '')?.[0] ?? '#C0C0C0', rot = /rotation:\s*(-?\d+)/.exec(shape.getAttribute('style') ?? '')?.[1];
    return { text, color, diagonal: !!rot && Number(rot) % 180 !== 0 };
  }
  return undefined;
}

const NS = 'http://schemas.openxmlformats.org/officeDocument/2006/bibliography';
/** Sources au format de Word (Références › Gérer les sources). */
export function sourcesXml(list: Source[], style: CiteStyle): string {
  const [sel, name] = style === 'num' ? ['\\IEEE2006OfficeOnline.xsl', 'IEEE'] : ['\\APASixthEditionOfficeOnline.xsl', 'APA'];
  const f = (tag: string, v?: string) => (v ? `<b:${tag}>${esc(v)}</b:${tag}>` : '');
  return `<?xml version="1.0" encoding="UTF-8" standalone="no"?><b:Sources SelectedStyle="${sel}" StyleName="${name}" Version="6" xmlns:b="${NS}" xmlns="${NS}">${list.map((s, i) => {
    const who = people(s.author), [y, m, d] = (s.accessed ?? '').split(/[-/.]/).length === 3 && /^\d{4}/.test(s.accessed!) ? s.accessed!.split(/[-/.]/) : (s.accessed ?? '').split(/[-/.]/).reverse();
    return `<b:Source><b:Tag>${esc(s.tag)}</b:Tag><b:SourceType>${s.type}</b:SourceType><b:Guid>{00000000-0000-4000-8000-${String(i + 1).padStart(12, '0')}}</b:Guid><b:RefOrder>${i + 1}</b:RefOrder>` +
      (who.length ? `<b:Author><b:Author><b:NameList>${who.map((p) => `<b:Person><b:Last>${esc(p.last)}</b:Last>${p.first ? `<b:First>${esc(p.first)}</b:First>` : ''}</b:Person>`).join('')}</b:NameList></b:Author></b:Author>` : '') +
      f('Title', s.title) + f('Year', s.year) + f('City', s.city) + f(s.type === 'Report' ? 'Institution' : 'Publisher', s.publisher) + f(s.type === 'InternetSite' ? 'InternetSiteTitle' : 'JournalName', s.journal) +
      f('Volume', s.volume) + f('Issue', s.issue) + f('Pages', s.pages) + f('URL', s.url) + (s.accessed ? f('YearAccessed', y) + f('MonthAccessed', m) + f('DayAccessed', d) : '') + '</b:Source>';
  }).join('')}</b:Sources>`;
}
export function readSources(root: Element): { sources: Source[]; style: CiteStyle } | null {
  if (root.localName !== 'Sources' || root.namespaceURI !== NS) return null;
  const kids = (e: Element, n: string) => Array.from(e.children).filter((c) => c.localName === n), v = (e: Element, n: string) => kids(e, n)[0]?.textContent?.trim() ?? '';
  const sources = kids(root, 'Source').map((e): Source => {
    const person = Array.from(e.getElementsByTagNameNS(NS, 'Person')).filter((p) => p.parentElement?.parentElement?.localName === 'Author');
    const author = person.map((p) => [v(p, 'Last'), [v(p, 'First'), v(p, 'Middle')].filter(Boolean).join(' ')].filter(Boolean).join(', ')).join(' ; ') || Array.from(e.getElementsByTagNameNS(NS, 'Corporate'))[0]?.textContent?.trim() || '';
    const t = v(e, 'SourceType'), type: SourceType = t === 'Book' || t === 'BookSection' ? 'Book' : /Journal|Periodical/.test(t) ? 'JournalArticle' : /Internet/.test(t) ? 'InternetSite' : t === 'Report' ? 'Report' : 'Misc';
    const acc = [v(e, 'DayAccessed'), v(e, 'MonthAccessed'), v(e, 'YearAccessed')].filter(Boolean).join('/');
    const s: Source = { tag: v(e, 'Tag'), type, author, title: v(e, 'Title'), year: v(e, 'Year') };
    const opt = { publisher: v(e, 'Publisher') || v(e, 'Institution'), city: v(e, 'City'), journal: v(e, 'JournalName') || v(e, 'PeriodicalTitle') || v(e, 'InternetSiteTitle'), volume: v(e, 'Volume'), issue: v(e, 'Issue'), pages: v(e, 'Pages'), url: v(e, 'URL'), accessed: acc };
    for (const [k, x] of Object.entries(opt)) if (x) (s as unknown as Record<string, string>)[k] = x;
    return s;
  }).filter((s) => s.tag);
  return { sources, style: /IEEE|ISO690Nmerical|Numerical/i.test(root.getAttribute('SelectedStyle') ?? '') ? 'num' : 'apa' };
}
/** Ajoute la liste des sources au fichier, là où Word la cherche. */
export async function addSources(zip: JSZip, list: Source[], style: CiteStyle): Promise<void> {
  zip.file('customXml/item1.xml', sourcesXml(list, style));
  zip.file('customXml/itemProps1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="no"?><ds:datastoreItem ds:itemID="{5F2C1A6E-7B0D-4C55-9E3A-1D7A53C0B1E1}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${NS}"/></ds:schemaRefs></ds:datastoreItem>`);
  zip.file('customXml/_rels/item1.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>');
  const rels = 'word/_rels/document.xml.rels', types = '[Content_Types].xml';
  zip.file(rels, (await zip.file(rels)!.async('string')).replace('</Relationships>', '<Relationship Id="rIdSources" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/></Relationships>'));
  zip.file(types, (await zip.file(types)!.async('string')).replace('</Types>', '<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>'));
}
export const LCID = () => (lang === 'en' ? '1033' : '1036');
