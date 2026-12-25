import { defineConfig } from 'vitest/config';
import { fileURLToPath } from 'node:url';

const modules = fileURLToPath(new URL('./node_modules/', import.meta.url));

// Essais automatiques : formats de fichiers (aller-retour), formules, suivi des modifications.
export default defineConfig({
  resolve: { alias: [{ find: 'virtual:pwa-register', replacement: fileURLToPath(new URL('./tests/pwa-stub.ts', import.meta.url)) }, { find: /^@dict\/(fr|en)\//, replacement: `${modules}dictionary-$1/` }] },
  test: { environment: 'jsdom', include: ['tests/**/*.test.ts'], setupFiles: ['tests/setup.ts'], testTimeout: 20_000 },
});
