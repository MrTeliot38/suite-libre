import { createElement, type IconNode } from 'lucide';

export type { IconNode };

/** Crée une icône SVG embarquée (aucun chargement réseau). */
export function icon(node: IconNode, size = 18): SVGElement {
  const svg = createElement(node);
  svg.setAttribute('width', String(size));
  svg.setAttribute('height', String(size));
  svg.setAttribute('aria-hidden', 'true');
  svg.classList.add('ui-icon');
  return svg;
}
