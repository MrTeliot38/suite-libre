import { $L } from './i18n';
import { h } from './dom';
import { icon, type IconNode } from './icons';
import { applyTheme, APP_FILLS } from './theme';
import { ensureToast } from './dom';
import { installRegions, type Regions } from './a11y';
import { Save, Undo2, Redo2 } from 'lucide';

export interface ShellOptions {
  appName: string;
  /** Lettre affichée dans le badge de l'application (T, Ta, D). */
  badge: string;
  accent: string;
  quickActions: { save: () => void; undo: () => void; redo: () => void };
  onRename: (name: string) => void;
}

/** Structure commune : barre de titre, ruban, zone de travail, barre d'état. */
export class Shell {
  readonly root: HTMLElement;
  readonly ribbonSlot: HTMLElement;
  readonly workspace: HTMLElement;
  readonly statusLeft: HTMLElement;
  readonly statusRight: HTMLElement;
  /** Emplacement du champ « Rechercher » de la barre de titre. */
  readonly searchSlot: HTMLElement;
  /** Bande des onglets de documents, tout en haut (vide tant que l'application n'en met pas). */
  readonly tabsSlot: HTMLElement;
  private titleInput: HTMLInputElement;

  constructor(opts: ShellOptions) {
    applyTheme();
    document.documentElement.style.setProperty('--accent', opts.accent);
    document.documentElement.style.setProperty('--accent-fill', APP_FILLS[opts.accent] ?? opts.accent);
    ensureToast();
    const qa = (label: string, ic: IconNode, fn: () => void) =>
      h('button', { class: 'qa-btn', title: label, 'aria-label': label,
        onmousedown: (e: Event) => e.preventDefault(), onclick: fn }, icon(ic, 16));

    this.titleInput = h('input', { class: 'doc-title', 'aria-label': $L('Nom du document'),
      onchange: () => opts.onRename(this.titleInput.value.trim() || 'Document') });

    const titlebar = h('header', { class: 'titlebar' },
      h('div', { class: 'app-badge', 'aria-hidden': 'true' }, opts.badge),
      h('div', { class: 'qa' },
        qa($L('Enregistrer (Ctrl+S)'), Save, opts.quickActions.save),
        qa($L('Annuler (Ctrl+Z)'), Undo2, opts.quickActions.undo),
        qa($L('Rétablir (Ctrl+Y)'), Redo2, opts.quickActions.redo)),
      h('div', { class: 'title-center' }, this.titleInput, h('span', { class: 'app-name' }, ' – ' + opts.appName)),
      this.searchSlot = h('div', { class: 'title-search' }),
    );
    this.ribbonSlot = h('div', { class: 'ribbon-slot' });
    this.workspace = h('main', { class: 'workspace' });
    this.statusLeft = h('div', { class: 'status-left' });
    this.statusRight = h('div', { class: 'status-right' });
    this.tabsSlot = h('div', { class: 'tabs-slot' });
    this.root = h('div', { class: 'shell' }, this.tabsSlot, titlebar, this.ribbonSlot, this.workspace,
      h('footer', { class: 'statusbar' }, this.statusLeft, this.statusRight));
    document.body.append(this.root);
    trackViewport(this.root);
  }

  /** Clavier : F6 passe d'une zone à l'autre, F10 va au ruban, Échap revient au document. */
  regions(o: Omit<Regions, 'root'>): void { installRegions({ root: this.root, ...o }); }

  setTitle(name: string): void {
    this.titleInput.value = name;
    document.title = name;
  }
}

/**
 * Clavier virtuel (iPad, iPhone, Android) : Safari ne réduit pas la page quand le clavier s'ouvre, il la fait glisser
 * dessous. On cale donc l'application sur la partie visible de l'écran, et on prévient l'application
 * (`app-viewport`) pour qu'elle ramène le curseur en vue. Le clavier ouvert ajoute la classe `kb-open`.
 */
function trackViewport(root: HTMLElement): void {
  const vv = window.visualViewport;
  if (!vv || !matchMedia('(pointer: coarse)').matches) return;
  let full = innerHeight;
  let last = '';
  const apply = () => {
    if (vv.scale > 1.01) return;
    const keyboard = full - vv.height > 120;
    const height = `${Math.round(vv.height)}px`;
    if (window.scrollY || vv.offsetTop) window.scrollTo(0, 0);
    if (height === last) return;
    last = height;
    root.style.height = height;
    document.documentElement.classList.toggle('kb-open', keyboard);
    window.dispatchEvent(new CustomEvent('app-viewport', { detail: { keyboard } }));
  };
  vv.addEventListener('resize', apply);
  vv.addEventListener('scroll', apply);
  window.addEventListener('orientationchange', () => setTimeout(() => { full = innerHeight; apply(); }, 350));
  window.addEventListener('resize', () => { if (!document.documentElement.classList.contains('kb-open')) full = Math.max(innerHeight, vv.height); });
  // Le zoom de toute l'interface au pincement est remplacé par le zoom du document (voir l'application).
  document.addEventListener('gesturestart', (e) => e.preventDefault());
  apply();
}
