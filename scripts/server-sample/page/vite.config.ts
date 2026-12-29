import { fileURLToPath } from 'node:url';
import { defineConfig } from 'vite';
import demo from '../../../examples/vite/vite.config.ts';

export default defineConfig({
  root: fileURLToPath(new URL('.', import.meta.url)),
  publicDir: false,
  base: '/calculate/',
  // Resolve the shared components and the editor to one copy of each module.
  define: demo.define,
  resolve: { ...demo.resolve, dedupe: ['react', 'react-dom'] },
  build: {
    outDir: fileURLToPath(new URL('../../../examples/dist/calculate', import.meta.url)),
    emptyOutDir: true,
    target: 'es2022',
  },
  plugins: [
    ...(demo.plugins ?? []),
    {
      name: 'sample-client-boundary',
      generateBundle() {
        for (const id of this.getModuleIds()) {
          if (/[/\\]packages[/\\]server[/\\]/.test(id))
            this.error('The calculation server cannot run in the browser.');
        }
      },
    },
  ],
});
