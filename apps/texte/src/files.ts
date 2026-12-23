// Formats pris en charge par Texte : ouverture, enregistrement et export.
// SPDX-License-Identifier: MPL-2.0
import { $L, lang } from '@suite/ui/i18n';
import mammoth from 'mammoth';
import type { FileType } from '@suite/platform';

export const TYPES = {
  docx: { description: $L('Document Word (.docx)'), mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', extensions: ['.docx'] },
  txt: { description: $L('Texte brut (.txt)'), mime: 'text/plain', extensions: ['.txt'] },
  html: { description: $L('Page web (.html)'), mime: 'text/html', extensions: ['.html', '.htm'] },
} satisfies Record<string, FileType>;
export const OPENABLE: FileType[] = [
  { description: 'Documents', mime: 'application/octet-stream', extensions: ['.docx', '.txt', '.html', '.htm'] },
];

const escape = (s: string) => s.replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[c]!);

/** Convertit un fichier ouvert en HTML compréhensible par l'éditeur. */
export async function importToHtml(name: string, data: ArrayBuffer): Promise<{ html: string; warnings: number }> {
  const ext = name.toLowerCase().split('.').pop();
  if (ext === 'docx') {
    const r = await mammoth.convertToHtml({ arrayBuffer: data }, {
      styleMap: ['u => u', "p[style-name='Quote'] => blockquote > p:fresh", "p[style-name='Citation'] => blockquote > p:fresh"],
    });
    return { html: r.value, warnings: r.messages.filter((m) => m.type === 'warning').length };
  }
  const text = new TextDecoder().decode(data);
  if (ext === 'html' || ext === 'htm') {
    const body = new DOMParser().parseFromString(text, 'text/html').body;
    body.querySelectorAll('script, style, iframe, object, embed').forEach((e) => e.remove());
    return { html: body.innerHTML, warnings: 0 };
  }
  return { html: text.split(/\r?\n/).map((l) => `<p>${escape(l)}</p>`).join(''), warnings: 0 };
}

export function htmlDocument(title: string, bodyHtml: string, css: string): string {
  return `<!DOCTYPE html>\n<html lang="${lang}"><head><meta charset="utf-8"><title>${escape(title)}</title><style>${css}</style></head>` +
    `<body>${bodyHtml}</body></html>`;
}

export const baseName = (name: string) => name.replace(/\.[^.]+$/, '');
