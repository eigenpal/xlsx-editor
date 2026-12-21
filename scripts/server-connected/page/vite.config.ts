// Use a single core for both adapters. The local example ships no
// calculation handler, server transport owner or isolation tooling.
import { fileURLToPath } from 'node:url';
import { defineConfig } from 'vite';
import { UI_PORT } from '../cases.ts';

const file = (relative: string) => fileURLToPath(new URL(relative, import.meta.url));
const pkg = (path: string) => file('../../../packages/' + path);
export default defineConfig({
  root: file('.'),
  publicDir: false,
  oxc: { jsx: { runtime: 'automatic' } },
  define: { __XLSX_SHIPPING__: 'true' },
  resolve: {
    alias: [
      {
        find: /^@xlsx-editor\.dev\/core\/styles\/editor\.css$/,
        replacement: pkg('core/src/styles/editor.css'),
      },
      { find: /^@xlsx-editor\.dev\/core\/(\w+)$/, replacement: pkg('core/src/$1/index.ts') },
      { find: /^@xlsx-editor\.dev\/core$/, replacement: pkg('core/src/index.ts') },
      { find: '@xlsx-editor.dev/react', replacement: pkg('react/src/index.ts') },
      { find: 'virtual:items/vue', replacement: pkg('vue/src/index.ts') },
      { find: /^@xlsx-editor\.dev\/i18n\/([\w-]+)$/, replacement: pkg('i18n/src/$1.ts') },
      { find: /^@xlsx-editor\.dev\/i18n$/, replacement: pkg('i18n/src/index.ts') },
    ],
    dedupe: ['react', 'react-dom', 'vue'],
  },
  build: {
    outDir: file('../../../local/triage/connected-page'),
    emptyOutDir: true,
    target: 'es2022',
  },
  preview: { host: '127.0.0.1', port: UI_PORT, strictPort: true, cors: false },
});
