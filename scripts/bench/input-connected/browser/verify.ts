import { strict as assert } from 'node:assert';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { chromium } from '@playwright/test';
import { build } from 'vite';
import { ADAPTERS } from '../../action-response/names';
import { exercise } from './browser';
import cfg from '../../../server-connected/page/vite.config';

const adapter = process.argv[2];
assert(
  process.argv.length === 2 || (process.argv.length === 3 && ADAPTERS.some((a) => a === adapter)),
  'expected react or vue'
);
const root = await mkdtemp(join(tmpdir(), 'connected-'));
try {
  const outDir = join(root, 'site');
  const replacement = join(import.meta.dir, 'bridge.ts');
  assert(Array.isArray(cfg.resolve?.alias), 'missing page aliases');
  await build({
    ...cfg,
    configFile: false,
    cacheDir: join(root, 'cache'),
    logLevel: 'error',
    resolve: {
      ...cfg.resolve,
      alias: [{ find: '../transport/browser-transport', replacement }, ...cfg.resolve.alias],
    },
    plugins: [
      {
        name: 'check-client',
        generateBundle(_, chunks) {
          const ids = Object.values(chunks).flatMap((c) =>
            c.type === 'chunk' ? Object.keys(c.modules) : []
          );
          assert(
            ids.includes(replacement) && !ids.some((id) => id.includes('/packages/server/')),
            'wrong client graph'
          );
        },
      },
    ],
    build: { ...cfg.build, outDir, reportCompressedSize: false },
  });
  // Fulfil the closed set of test assets in the driver. This run needs no listener.
  const browser = await chromium.launch({
    headless: true,
    args: ['--disable-background-networking'],
  });
  try {
    const results = [];
    for (const a of ADAPTERS)
      if (!adapter || a === adapter) results.push(await exercise(browser, outDir, a));
    console.log(JSON.stringify({ version: browser.version(), results }));
  } finally {
    await browser.close();
  }
} finally {
  await rm(root, { recursive: true, force: true });
}
