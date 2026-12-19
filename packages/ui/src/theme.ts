export type ThemeMode = 'auto' | 'light' | 'dark';
const KEY = 'suite.theme';

export function getTheme(): ThemeMode {
  return (localStorage.getItem(KEY) as ThemeMode) || 'auto';
}

export function applyTheme(mode: ThemeMode = getTheme()): void {
  localStorage.setItem(KEY, mode);
  const dark = mode === 'dark' || (mode === 'auto' && matchMedia('(prefers-color-scheme: dark)').matches);
  document.documentElement.dataset.theme = dark ? 'dark' : 'light';
}

matchMedia('(prefers-color-scheme: dark)').addEventListener('change', () => {
  if (getTheme() === 'auto') applyTheme('auto');
});

/** Couleurs identitaires des trois applications. */
export const APP_COLORS = {
  texte: '#4361EE',
  tableur: '#0F9D7A',
  diapo: '#F08C00',
} as const;
