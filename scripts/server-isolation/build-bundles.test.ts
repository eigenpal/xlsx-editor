// The trusted payload choice of the bundle builder (server-workbook-calculation, task 1.3).
// Test-only. It parses arguments and builds the test payload into a new directory under the
// system temporary directory, then removes it.
import { describe, expect, test } from 'bun:test';
import { existsSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  DEFAULT_PAYLOAD,
  METER_DEFINE,
  PROBE_ENTRIES,
  TRUSTED_PAYLOADS,
  buildBundles,
  isTrustedPayload,
  parseBuildArgs,
} from './build-bundles';

describe('the bundle builder', () => {
  test('accepts only fixed payload names', () => {
    expect(DEFAULT_PAYLOAD).toBe('test');
    for (const name of ['test', 'echo', 'synthetic']) expect(isTrustedPayload(name)).toBe(true);
    for (const name of ['', 'Test', '../test', '/tmp/x.ts', '__proto__', 'constructor', 7])
      expect(isTrustedPayload(name)).toBe(false);
  });

  test('maps each payload to a fixed source and probe supervisor', () => {
    expect({ ...TRUSTED_PAYLOADS }).toEqual({
      test: 'packages/server/src/isolation/test-payload.ts',
      echo: 'packages/server/src/supervisor/payload-echo.ts',
      synthetic: 'scripts/server-isolation/payload-synthetic.ts',
    });
    expect(PROBE_ENTRIES.test.name).toBe('probe-supervisor');
    expect(PROBE_ENTRIES.echo.name).toBe('probe-resident');
    expect(PROBE_ENTRIES.synthetic.name).toBe('probe-resident');
    expect(PROBE_ENTRIES.echo.source).toBe('scripts/server-isolation/probe-resident.ts');
    expect(Object.isFrozen(TRUSTED_PAYLOADS) && Object.isFrozen(PROBE_ENTRIES)).toBe(true);
  });

  test('parses arguments strictly', () => {
    const ok = parseBuildArgs(['out', '--payload', 'echo']);
    expect(ok.ok && ok.options).toEqual({ probe: false, payload: 'echo', testMeter: false });
    const plain = parseBuildArgs(['out']);
    expect(plain.ok && plain.options).toEqual({ probe: false, payload: 'test', testMeter: false });
    const probe = parseBuildArgs(['out', '--probe']);
    expect(probe.ok && probe.options).toEqual({ probe: true, payload: 'test', testMeter: false });
    const metered = parseBuildArgs(['out', '--test-meter', '--payload', 'echo']);
    expect(metered.ok && metered.options).toEqual({
      probe: false,
      payload: 'echo',
      testMeter: true,
    });
    expect(parseBuildArgs(['out', '--test-meter', '--test-meter']).ok).toBe(false);
    const resident = parseBuildArgs(['out', '--probe', '--payload', 'synthetic']);
    expect(resident.ok && resident.options).toEqual({
      probe: true,
      payload: 'synthetic',
      testMeter: false,
    });
    expect(parseBuildArgs(['out', '--payload', 'x.ts'])).toEqual({
      ok: false,
      reason: 'payload-unknown',
    });
    expect(parseBuildArgs(['out', '--payload'])).toEqual({ ok: false, reason: 'payload-unknown' });
    for (const bad of [[], ['--probe'], ['out', '--probe', '--probe'], ['out', '--other']])
      expect(parseBuildArgs(bad).ok).toBe(false);
    expect(parseBuildArgs(['out', '--payload', 'test', '--payload', 'echo']).ok).toBe(false);
  });

  test('builds the test payload with node built-ins only, and pins it', async () => {
    const base = mkdtempSync(join(tmpdir(), 'isolation-bundles-'));
    try {
      const built = await buildBundles(join(base, 'out'), { probe: false, payload: 'test' });
      expect(Object.keys(built).sort()).toEqual(['gate', 'payload']);
      expect(built.payload.sha256).toMatch(/^[0-9a-f]{64}$/);
      await expect(
        buildBundles(join(base, 'out'), { probe: false, payload: 'test' })
      ).rejects.toThrow('exists');
      expect(existsSync(join(base, 'out', 'probe-supervisor.mjs'))).toBe(false);
    } finally {
      rmSync(base, { recursive: true, force: true });
    }
  });

  test('strips the worker meter from normal builds and keeps it only with the switch', async () => {
    const base = mkdtempSync(join(tmpdir(), 'isolation-bundles-'));
    try {
      const read = (dir: string, name: string) => readFileSync(join(base, dir, name), 'utf8');
      await buildBundles(join(base, 'off'), { probe: true, payload: 'test' });
      await buildBundles(join(base, 'on'), { probe: true, payload: 'test', testMeter: true });
      for (const name of ['gate.mjs', 'probe-supervisor.mjs']) {
        const off = read('off', name);
        const on = read('on', name);
        for (const text of [off, on]) expect(text.includes(METER_DEFINE)).toBe(false);
        // No meter module, no record format, no receiver in a normal build.
        for (const marker of ['createGateMeter', 'MAX_METER', 'MeterReceiver', 'WorkerMeterSink'])
          expect(off.includes(marker)).toBe(false);
        expect(off.includes('meter.record')).toBe(false);
        expect(off.includes('.line(text)')).toBe(false);
      }
      // The only trace left in the normal gate is one dead binding.
      expect(read('off', 'gate.mjs').match(/meter/gi)).toEqual(['meter']);
      expect(read('off', 'gate.mjs')).toContain('meter = null');
      expect(read('on', 'gate.mjs')).toContain('createGateMeter');
      expect(read('on', 'probe-supervisor.mjs')).toContain('class MeterReceiver');
      expect(read('on', 'gate.mjs')).not.toBe(read('off', 'gate.mjs'));
    } finally {
      rmSync(base, { recursive: true, force: true });
    }
  });
});
