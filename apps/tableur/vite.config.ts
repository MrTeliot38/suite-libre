import { defineConfig } from 'vite';
import { VitePWA } from 'vite-plugin-pwa';
import { fileURLToPath } from 'node:url';

const modules = fileURLToPath(new URL('../../node_modules/', import.meta.url));

export default defineConfig({
  // Chemins relatifs : fonctionne dans Tauri, en fichier local ou dans un sous-dossier d'hébergement.
  base: './',
  build: { target: 'es2022', chunkSizeWarningLimit: 3000 },
  worker: { format: 'es' },
  // Les dictionnaires Hunspell sont servis comme fichiers de l'application (aucun téléchargement).
  resolve: { alias: [{ find: /^@dict\/(fr|en)\//, replacement: `${modules}dictionary-$1/` }] },
  plugins: [
    VitePWA({
      // Mise à jour uniquement quand l'utilisateur l'accepte.
      registerType: 'prompt',
      injectRegister: 'auto',
      workbox: { globPatterns: ['**/*.{js,css,html,svg,png,woff2,wasm,aff,dic}'], maximumFileSizeToCacheInBytes: 8 * 1024 * 1024 },
      manifest: {
        name: 'Tableur — tableur libre',
        short_name: 'Tableur',
        description: 'Tableur libre, gratuit et 100 % hors ligne.',
        lang: 'fr',
        start_url: './',
        display: 'standalone',
        background_color: '#e9eaee',
        theme_color: '#0F9D7A',
        icons: [
          { src: 'icon.svg', sizes: 'any', type: 'image/svg+xml', purpose: 'any' },
          { src: 'icon-192.png', sizes: '192x192', type: 'image/png', purpose: 'any' },
          { src: 'icon-512.png', sizes: '512x512', type: 'image/png', purpose: 'any' },
          { src: 'icon-maskable-512.png', sizes: '512x512', type: 'image/png', purpose: 'maskable' },
        ],
        file_handlers: [{ action: './', accept: {
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
          'application/vnd.oasis.opendocument.spreadsheet': ['.ods'],
          'text/csv': ['.csv'],
        } }],
      },
    }),
  ],
});
