// The work counters of the drawing preview readers are for tests and measurements only. Each count
// sits behind `typeof __XLSX_SHIPPING__ === 'undefined'`, and the package build defines the
// identifier as `true` with syntax minification, as the work probes of the store do. This test
// bundles the preview entry points the same way and checks that no counter survives, while the
// limits do. The negative control bundles them without the definition and finds the counters.

import { describe, expect, test } from 'bun:test';
import { dirname, join } from 'node:path';

const core = join(dirname(new URL(import.meta.url).pathname), '../..');
const ENTRIES = [
  join(core, 'store/drawing-preview/index.ts'),
  join(core, 'layout/frame-previews.ts'),
  join(core, 'store/structure/drawing.ts'),
];
const COUNTERS = [
  'visibleAnchors',
  'framesResolved',
  'decodedObjects',
  'decodedBytes',
  'cacheHits',
  'modelsBuilt',
  'refusedParts',
  'unresolvedBindings',
  'evictions',
  'notRetained',
  'measuredTrees',
];
/** The count of the drawing reference walk (`structure/drawing.ts`). */
const REF_COUNT = /drawingRefWork\.visits\s*\+=/;

async function bundle(shipping: boolean): Promise<string> {
  const out = await Bun.build({
    entrypoints: ENTRIES,
    target: 'browser',
    format: 'esm',
    external: ['@eigenpal/ooxml-core'],
    minify: { syntax: true, whitespace: false, identifiers: false },
    ...(shipping ? { define: { __XLSX_SHIPPING__: 'true' } } : {}),
  });
  expect(out.success).toBe(true);
  return (await Promise.all(out.outputs.map((o) => o.text()))).join('\n');
}

describe('a shipped build of the preview readers', () => {
  test('holds no work counter, and keeps the limits', async () => {
    const text = await bundle(true);
    for (const name of [...COUNTERS, '__XLSX_SHIPPING__']) expect(text).not.toContain(name);
    expect(text).not.toMatch(REF_COUNT);
    for (const limit of ['maxRetainedBytes', 'maxEntries', 'maxPartBytes', 'maxElements'])
      expect(text).toContain(limit);
  });

  test('negative control: a build without the definition holds the counters', async () => {
    const text = await bundle(false);
    for (const name of COUNTERS) expect(text).toContain(name);
    expect(text).toMatch(REF_COUNT);
  });
});
