// Impression d'un document dont les pages n'ont pas toutes la même taille.
// Le navigateur ne sait changer de format qu'entre des blocs : chaque page est recopiée dans le sien.
// SPDX-License-Identifier: MPL-2.0
import type { PageBox } from './pagination';

let root: HTMLElement | null = null;
export function clearPrintPages(): void { root?.remove(); root = null; document.body.classList.remove('print-pages-on'); }
export function buildPrintPages(pageEl: HTMLElement, boxes: PageBox[]): void {
  clearPrintPages();
  const sizes = new Set(boxes.map((b) => `${b.g.pageW.toFixed(1)}x${b.g.pageH.toFixed(1)}`));
  if (sizes.size < 2) return;
  const mm = (v: number) => `${(v * 25.4 / 96).toFixed(2)}mm`, names = [...sizes];
  const style = document.createElement('style');
  style.textContent = boxes.filter((b, i) => boxes.findIndex((x) => x.g.pageW === b.g.pageW && x.g.pageH === b.g.pageH) === i)
    .map((b) => { const n = names.indexOf(`${b.g.pageW.toFixed(1)}x${b.g.pageH.toFixed(1)}`); return `@page fmt${n}{size:${mm(b.g.pageW)} ${mm(b.g.pageH)};margin:0} .print-page.fmt${n}{page:fmt${n}}`; }).join('\n');
  root = document.createElement('div');
  root.className = 'print-pages';
  root.setAttribute('style', pageEl.getAttribute('style') ?? '');
  Object.assign(root.style, { width: '', height: '', zoom: '' });
  root.append(style);
  const o = pageEl.getBoundingClientRect(), content = pageEl.querySelector<HTMLElement>('.doc-content')!;
  const blocks = Array.from(content.children).map((el) => ({ el: el as HTMLElement, r: el.getBoundingClientRect() })).filter((b) => b.r.height);
  const layer = (sel: string) => Array.from(pageEl.querySelectorAll<HTMLElement>(sel)).map((el) => ({ el, r: el.getBoundingClientRect() }));
  const sheets = layer('.pg-sheet'), over = layer('.pg-overlay > *');
  for (const b of boxes) {
    const top = b.py, bottom = b.py + b.g.pageH, page = document.createElement('div');
    page.className = `page print-page fmt${names.indexOf(`${b.g.pageW.toFixed(1)}x${b.g.pageH.toFixed(1)}`)}`;
    page.style.cssText = `width:${b.g.pageW}px;height:${b.g.pageH - 0.5}px`;
    const put = (into: HTMLElement, el: HTMLElement, r: DOMRect) => {
      const y = r.top - o.top;
      if (y + r.height <= top + 0.5 || y >= bottom - 0.5) return;
      const c = el.cloneNode(true) as HTMLElement;
      c.classList.remove('sec');
      for (const [k, v] of Object.entries({ position: 'absolute', left: `${r.left - o.left - b.px}px`, top: `${y - top}px`, width: `${r.width}px`, height: 'auto', margin: '0', bottom: 'auto', transform: 'none', 'box-sizing': 'border-box' })) c.style.setProperty(k, v, 'important');
      into.append(c);
    };
    const under = document.createElement('div'), text = document.createElement('div');
    text.className = 'doc-content';
    text.style.cssText = 'padding:0;min-height:0;position:static';
    for (const s of sheets) { const y = s.r.top - o.top; if (Math.abs(y - top) < 1) { put(under, s.el, s.r); (under.lastElementChild as HTMLElement | null)?.style.setProperty('height', `${b.g.pageH}px`, 'important'); } }
    for (const x of blocks) put(text, x.el, x.r);
    const front = document.createElement('div');
    for (const x of over) put(front, x.el, x.r);
    page.append(under, text, front);
    root.append(page);
  }
  document.body.append(root);
  document.body.classList.add('print-pages-on');
}
