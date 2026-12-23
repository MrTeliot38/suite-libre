type Attrs = Record<string, string | number | boolean | EventListener | undefined>;
type Child = Node | string | null | undefined | false;

/** Petit utilitaire de création d'éléments DOM. Les clés `on*` deviennent des écouteurs. */
export function h<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  attrs: Attrs = {},
  ...children: (Child | Child[])[]
): HTMLElementTagNameMap[K] {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v === undefined || v === false) continue;
    if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2).toLowerCase(), v);
    else if (k === 'class') el.className = String(v);
    else el.setAttribute(k, v === true ? '' : String(v));
  }
  for (const c of children.flat()) if (c) el.append(c);
  return el;
}

let toastTimer: number | undefined;
/** La zone des messages doit exister avant le premier message, sinon les lecteurs d'écran ne le lisent pas. */
export function ensureToast(): HTMLElement {
  let el = document.getElementById('ui-toast');
  if (!el) {
    el = h('div', { id: 'ui-toast', class: 'ui-toast', role: 'status', 'aria-live': 'polite' });
    document.body.append(el);
  }
  return el;
}
export function toast(message: string, ms = 3000): void {
  const el = ensureToast();
  el.textContent = message;
  el.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => el.classList.remove('show'), ms);
}
