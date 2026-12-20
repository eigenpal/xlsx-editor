// The real host composer refuses before it touches the host (server-workbook-calculation task
// 1.4). It validates the configuration and the store path only; nothing opens until a case runs.
import { describe, expect, test } from 'bun:test';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { testConfig } from '../../packages/server/src/isolation/__tests__/fake-host';
import type { LinuxExecutorConfigInput } from '../../packages/server/src/isolation/config';
import { createNodeProducerDeps } from './node-deps';

const input = (): LinuxExecutorConfigInput => {
  const { profile: _profile, ...rest } = testConfig();
  return rest;
};

describe('node producer dependencies', () => {
  test('a refused configuration or an existing store path starts nothing', () => {
    const dir = mkdtempSync(join(tmpdir(), 'server-limits-deps-'));
    try {
      const bad = createNodeProducerDeps({
        executor: { ...input(), namespace: 'Bad-Name' },
        storePath: join(dir, 'store.bin'),
        commit: 'a'.repeat(40),
      });
      expect(bad).toEqual({ ok: false, reason: 'config-namespace' });
      const existing = join(dir, 'exists.bin');
      writeFileSync(existing, '');
      expect(
        createNodeProducerDeps({ executor: input(), storePath: existing, commit: 'a'.repeat(40) })
      ).toEqual({ ok: false, reason: 'store-exists' });
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test('a valid configuration gives dependencies without opening anything', () => {
    const dir = mkdtempSync(join(tmpdir(), 'server-limits-deps-'));
    try {
      const r = createNodeProducerDeps({
        executor: input(),
        storePath: join(dir, 'store.bin'),
        commit: 'a'.repeat(40),
      });
      expect(r.ok).toBe(true);
      if (r.ok) expect(r.value.config.namespace).toBe(input().namespace);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
