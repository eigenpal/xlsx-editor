// The bundles of the workbook study (server-workbook-calculation task 2.2). Test-only. It builds
// the gate, the production payload and the supervisor entry, and starts the entry with Node.js
// without a configuration: it must exit nonzero, print nothing and write nothing. No worker, unit
// or container starts. The build needs `exercise.ts` and the production payload in the checkout.
import { afterAll, describe, expect, test } from 'bun:test';
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readdirSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { buildStudyBundles } from '../server-isolation/build-bundles';

const base = mkdtempSync(join(tmpdir(), 'server-calculation-bundle-'));
afterAll(() => rmSync(base, { recursive: true, force: true }));

describe('the workbook study bundles', () => {
  test('import Node.js built-ins only and refuse a run without a configuration', async () => {
    const node = Bun.which('node');
    expect(node).not.toBeNull();
    const built = await buildStudyBundles(join(base, 'bundles'), 'workbook');
    expect(Object.keys(built).sort()).toEqual(['gate', 'payload', 'study']);
    const run = mkdtempSync(join(base, 'run-'));
    for (const args of [[built.study.file], [built.study.file, ''], [built.study.file, 'a', 'b']]) {
      const r = spawnSync(node!, args, {
        cwd: run,
        env: { PATH: process.env.PATH ?? '' },
        encoding: 'utf8',
        timeout: 30_000,
        killSignal: 'SIGKILL',
      });
      expect(r.error).toBeUndefined();
      expect(r.signal).toBeNull();
      expect(r.status).toBe(1);
      expect(r.stdout).toBe('');
      expect(r.stderr).toBe('');
    }
    expect(readdirSync(run)).toEqual([]);
  }, 120_000);
});
