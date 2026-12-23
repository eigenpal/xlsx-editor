// The page servers of the route checks: one Vite server for each adapter, on a fixed loopback
// port, over the workspace sources. The aliases and the dependency exclusions follow the demo
// configurations (`examples/vite/vite.config.ts`, `examples/vue/vite.config.ts`), which this
// suite neither imports nor runs. Differences: no configuration file, no public folder, a fixed
// port with `strictPort`, and the page folder of this suite as the root.

import react from '@vitejs/plugin-react';
import { join } from 'node:path';
import { createServer, type UserConfig, type ViteDevServer } from 'vite';
import { listenOrClose } from './release.ts';
import type { RouteAdapter } from './types.ts';

const ROOT = join(import.meta.dir, '../../..');
const PAGE = join(import.meta.dir, 'page');
const pkg = (path: string): string => join(ROOT, 'packages', path);

/** The port of each adapter's page. Port 5332 stays free for a later page. */
export const PORTS: Readonly<Record<RouteAdapter, number>> = { react: 5330, vue: 5331 };

function config(adapter: RouteAdapter, port: number): UserConfig {
  // The pages name the Vue adapter and the stylesheets by virtual IDs
  // (`page/virtual-modules.d.ts`), so the root type check never compiles the adapter's Vue TSX
  // and needs no stylesheet declaration.
  const virtualAliases = [
    { find: /^virtual:action-routes\/vue-adapter$/, replacement: pkg('vue/src/index.ts') },
    { find: /^virtual:action-routes\/vue-styles$/, replacement: pkg('vue/src/styles/editor.css') },
    {
      find: /^virtual:action-routes\/react-styles$/,
      replacement: pkg('react/src/styles/editor.css'),
    },
  ];
  const adapterAliases = [
    {
      find: adapter === 'react' ? /^@xlsx-editor\.dev\/react$/ : /^@xlsx-editor\.dev\/vue$/,
      replacement: pkg(`${adapter}/src/index.ts`),
    },
  ];
  return {
    configFile: false,
    root: PAGE,
    publicDir: false,
    define: { __XLSX_SHIPPING__: 'true' },
    plugins: adapter === 'react' ? [react()] : [],
    resolve: {
      alias: [
        {
          find: /^@xlsx-editor\.dev\/core\/styles\/editor\.css$/,
          replacement: pkg('core/src/styles/editor.css'),
        },
        { find: /^@xlsx-editor\.dev\/core\/(\w+)$/, replacement: pkg('core/src/$1/index.ts') },
        { find: /^@xlsx-editor\.dev\/core$/, replacement: pkg('core/src/index.ts') },
        ...adapterAliases,
        ...virtualAliases,
        { find: /^@xlsx-editor\.dev\/i18n\/([\w-]+)$/, replacement: pkg('i18n/src/$1.ts') },
        { find: /^@xlsx-editor\.dev\/i18n$/, replacement: pkg('i18n/src/index.ts') },
      ],
    },
    // Only the framework is pre-bundled, into a cache of this suite. Discovery stays off, so
    // the workspace sources and the font and shaper packages load as modules, as the demos load
    // them, and no other server's cache is read or written.
    cacheDir: join(ROOT, 'local/triage/action-routes/vite', adapter),
    optimizeDeps: {
      noDiscovery: true,
      include:
        adapter === 'react'
          ? ['react', 'react-dom/client', 'react/jsx-runtime', 'react/jsx-dev-runtime']
          : ['vue'],
      exclude: ['harfbuzzjs', '@docx-editor.dev/fonts'],
    },
    ...(adapter === 'vue' ? { oxc: { jsx: { runtime: 'automatic', importSource: 'vue' } } } : {}),
    server: {
      host: '127.0.0.1',
      port,
      strictPort: true,
      fs: { allow: [ROOT] },
      hmr: false,
      watch: null,
    },
    logLevel: 'error',
    clearScreen: false,
  } as UserConfig;
}

/**
 * Starts the page server of one adapter. The caller closes it. When the listen fails, for
 * example on an occupied port, the server is closed before the rejection (`listenOrClose`).
 * `port` lets a run of one owner use another free port than the shared one of the adapter.
 */
export async function startPageServer(
  adapter: RouteAdapter,
  port = PORTS[adapter]
): Promise<{ url: string; server: ViteDevServer }> {
  const server = await listenOrClose(await createServer(config(adapter, port)));
  return { url: `http://127.0.0.1:${port}/${adapter}.html`, server };
}
