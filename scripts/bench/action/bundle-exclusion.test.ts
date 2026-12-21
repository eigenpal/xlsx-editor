// The diagnostics of the action work checks stay out of shipped code (design.md, "Initial
// measurements and missing counters": "Verify their absence in built packages"; diagnostics.md,
// "Evidence boundaries"). A fast check from the sources, with no package build:
// - no package source imports the test-side folders of `scripts/bench/`;
// - each core entry, bundled with the shipping define of `packages/core/tsup.config.ts`
//   (`__XLSX_SHIPPING__` as `true`, with syntax minification), holds no work probe call, no work
//   counter name and no test recorder;
// - a positive control: the same entry bundled without the define still holds the work probe, so
//   the check can see what it looks for.
// `scripts/check-package-artifacts.mjs` checks the real built artifacts after `build:packages`.

import { describe, expect, test } from 'bun:test';
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join, relative } from 'node:path';

const ROOT = join(import.meta.dir, '../../..');

/** What a shipped bundle must not hold. */
const DIAGNOSTICS =
  /countWork|workProbeTestRecorder|blockedCellsVisits|TestRecorder\b|scripts\/bench/;

/** The core entries: one for each lane subpath, and the package root. */
const CORE_ENTRIES = [
  'index.ts',
  'store/index.ts',
  'cascade/index.ts',
  'layout/index.ts',
  'output/index.ts',
  'editor/index.ts',
  'contracts/index.ts',
  'automation/index.ts',
].map((p) => join(ROOT, 'packages/core/src', p));

async function bundle(entry: string, shipping: boolean): Promise<string> {
  const result = await Bun.build({
    entrypoints: [entry],
    target: 'browser',
    define: shipping ? { __XLSX_SHIPPING__: 'true' } : {},
    minify: { syntax: true, whitespace: false, identifiers: false },
    // Only the sources of this repository matter here; installed packages stay out.
    packages: 'external',
    external: ['module'],
  });
  if (!result.success) throw new Error(`the bundle of ${relative(ROOT, entry)} failed`);
  return (await Promise.all(result.outputs.map((o) => o.text()))).join('\n');
}

/** Every source file of the packages, without the tests. */
function packageSources(): string[] {
  const out: string[] = [];
  const walk = (dir: string): void => {
    for (const name of readdirSync(dir)) {
      if (name === 'node_modules' || name === 'dist' || name === '__tests__' || name === 'test')
        continue;
      const path = join(dir, name);
      if (statSync(path).isDirectory()) walk(path);
      else if (/\.(?:[cm]?[jt]sx?|vue)$/.test(name) && !/\.test\./.test(name)) out.push(path);
    }
  };
  for (const pkg of readdirSync(join(ROOT, 'packages'))) {
    const src = join(ROOT, 'packages', pkg, 'src');
    try {
      if (statSync(src).isDirectory()) walk(src);
    } catch {
      // A package with no source folder has nothing to check.
    }
  }
  return out;
}

describe('the action diagnostics stay out of shipped code', () => {
  test('no package source imports a test-side bench folder', () => {
    const offenders = packageSources().filter((f) =>
      /from\s+['"][^'"]*scripts\/bench|import\(\s*['"][^'"]*scripts\/bench/.test(
        readFileSync(f, 'utf8')
      )
    );
    expect(offenders.map((f) => relative(ROOT, f))).toEqual([]);
  });

  test('each core entry, bundled for shipping, holds no work probe or test recorder', async () => {
    for (const entry of CORE_ENTRIES) {
      const code = await bundle(entry, true);
      const found = DIAGNOSTICS.exec(code)?.[0];
      expect([relative(ROOT, entry), found]).toEqual([relative(ROOT, entry), undefined]);
    }
  });

  test('positive control: without the shipping define, the store entry holds the work probe', async () => {
    const code = await bundle(join(ROOT, 'packages/core/src/store/index.ts'), false);
    expect(code).toMatch(/countWork/);
  });
});
