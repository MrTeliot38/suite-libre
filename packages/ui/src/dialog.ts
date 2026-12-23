import { $L } from './i18n';
import { h } from './dom';
import { focusables, trapFocus } from './a11y';

export interface DialogButton { label: string; primary?: boolean; action?: () => void | boolean }

/** Boîte de dialogue modale. Un bouton dont l'action renvoie `false` garde la boîte ouverte. */
export function openDialog(title: string, body: HTMLElement, buttons: DialogButton[] = [{ label: $L('Fermer') }], onClose?: () => void): () => void {
  let closed = false;
  const close = () => { if (closed) return; closed = true; giveBack(); overlay.remove(); document.removeEventListener('keydown', onKey); onClose?.(); };
  const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape' && [...document.querySelectorAll('.ui-overlay')].at(-1) === overlay) close(); };
  const overlay = h('div', { class: 'ui-overlay', onclick: (e: Event) => { if (e.target === overlay) close(); } },
    h('div', { class: 'ui-dialog', role: 'dialog', 'aria-modal': 'true', 'aria-label': title },
      h('div', { class: 'ui-dialog-title' }, title),
      h('div', { class: 'ui-dialog-body' }, body),
      h('div', { class: 'ui-dialog-actions' }, ...buttons.map((b) =>
        h('button', { class: `ui-button ${b.primary ? 'primary' : ''}`,
          onclick: () => { if (b.action?.() !== false) close(); } }, b.label)))));
  const giveBack = trapFocus(overlay);
  document.addEventListener('keydown', onKey);
  document.body.append(overlay);
  (overlay.querySelector<HTMLElement>('input:not([type="hidden"]), textarea, select, .ui-button.primary') ?? focusables(overlay)[0])?.focus();
  return close;
}

/** Demande une valeur texte (remplace `prompt`, qui est bloqué dans certaines webviews). */
export function askText(title: string, label: string, initial = ''): Promise<string | null> {
  return new Promise((resolve) => {
    let done = false;
    const input = h('input', { class: 'ui-input', value: initial,
      onkeydown: (e: Event) => { if ((e as KeyboardEvent).key === 'Enter') { done = true; resolve(input.value); close(); } } });
    const close = openDialog(title, h('label', { class: 'ui-field' }, label, input), [
      { label: $L('Annuler'), action: () => { done = true; resolve(null); } },
      { label: 'OK', primary: true, action: () => { done = true; resolve(input.value); } },
    ]);
    const obs = new MutationObserver(() => { if (!document.contains(input)) { obs.disconnect(); if (!done) resolve(null); } });
    obs.observe(document.body, { childList: true });
  });
}
