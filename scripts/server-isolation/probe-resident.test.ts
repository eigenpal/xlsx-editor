/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The resident probe harness on the isolation owner's trusted in-memory host. It runs the real
// executor, the real worker gate and the capsule payloads in one process, with tiny budgets.
// Nothing starts a process or reads host state. Each case checks the evidence that the probe
// asserts, and a negative control checks that a failure is reported, not hidden.
import { describe, expect, test } from 'bun:test';
import {
  FAST,
  FakeWorld,
  makeExecutor,
  testConfig,
} from '../../packages/server/src/isolation/__tests__/fake-host';
import type { PayloadModule } from '../../packages/server/src/isolation/gate';
import { layoutFor } from '../../packages/server/src/residency/region-store';
import { MemoryStore } from '../../packages/server/src/supervisor/__tests__/fakes';
import { capsuleRun } from '../../packages/server/src/supervisor/capsule-payload';
import { resolveSupervisorLimits } from '../../packages/server/src/supervisor/limits';
import { run as syntheticRun } from './payload-synthetic';
import {
  PROBE_LIMITS,
  type ProbePayload,
  type Row,
  parseProbeArgs,
  runResidentProbe,
} from './probe-resident';

/** The in-memory store holds at most 64 KiB, so the tests scale the probe layout down. */
const TEST_RESIDENCY = {
  activeStorageBytes: 16 * 1024,
  idleStorageBytes: 4 * 1024,
  saveSlotBytes: 16 * 1024,
  totalStorageBytes: 64 * 1024,
  ioChunkBytes: 1024,
};

async function probe(payload: ProbePayload, fault?: (world: FakeWorld) => void) {
  const world = new FakeWorld();
  world.faults.payload = (
    payload === 'echo' ? { run: capsuleRun({}) } : { run: syntheticRun }
  ) as PayloadModule;
  fault?.(world);
  const executor = makeExecutor(world, testConfig(FAST));
  const opened = await executor.open();
  if (!opened.ok) throw new Error(opened.reason);
  const limits = resolveSupervisorLimits({ ...PROBE_LIMITS, residency: TEST_RESIDENCY });
  if (!limits.ok) throw new Error(limits.reason);
  const store = new MemoryStore(layoutFor(limits.value.residency));
  const rows = await runResidentProbe({ executor, store, payload, residency: TEST_RESIDENCY });
  return { rows, executor, world };
}

const byCase = (rows: readonly Row[]): Map<string, Row> => new Map(rows.map((r) => [r.case, r]));

describe('resident probe on the in-memory host', () => {
  test('the echo payload passes every case with its evidence', async () => {
    const { rows } = await probe('echo');
    const failed = rows.filter((r) => !r.pass);
    expect(failed).toEqual([]);
    const cases = byCase(rows);
    expect([...cases.keys()]).toEqual([
      'compose',
      'activation',
      'tiny echo',
      'ordered edits',
      'unsupported compute',
      'two-worker admission',
      'confirmed session exit',
      'ordered cleanup',
    ]);
    expect(cases.get('tiny echo')).toMatchObject({ cause: 'completed', bytes: 64 });
    expect(cases.get('two-worker admission')).toMatchObject({ third: 'capacity', slotsPeak: 2 });
    expect(cases.get('confirmed session exit')).toMatchObject({ cleanup: 'verified' });
    expect(cases.get('ordered cleanup')).toMatchObject({ reaped: 'clean', reservedBytes: 0 });
  });

  test('the synthetic payload passes cancellation and eviction through a checkpoint', async () => {
    const { rows } = await probe('synthetic');
    expect(rows.filter((r) => !r.pass)).toEqual([]);
    const cases = byCase(rows);
    expect(cases.get('cancellation')).toMatchObject({ pass: true, cause: 'cancelled' });
    expect(cases.get('two-worker admission')).toMatchObject({ third: 'new', peakResidents: 2 });
    expect(cases.get('ordered cleanup')).toMatchObject({ reaped: 'clean' });
  });

  test('a refused release barrier fails the probe instead of passing it', async () => {
    const { rows } = await probe('echo', (world) => {
      // The worker slice shows another memory limit: the release barrier refuses.
      world.faults.sliceFile = { 'memory.max': '4096\n' };
    });
    const cases = byCase(rows);
    expect(cases.get('activation')).toMatchObject({ pass: false, mode: 'launch-failed' });
    expect(cases.get('tiny echo')?.pass).toBe(false);
    // Cleanup still runs and leaves nothing behind.
    expect(cases.get('ordered cleanup')).toMatchObject({ pass: true, reaped: 'clean' });
  });
});

describe('probe arguments', () => {
  test('are parsed strictly', () => {
    expect(parseProbeArgs(['c.json', 'store', 'r.json', '--payload', 'echo'])).toMatchObject({
      ok: true,
      payload: 'echo',
    });
    expect(parseProbeArgs(['c.json', 'store', 'r.json', '--payload', 'test'])).toMatchObject({
      ok: false,
    });
    expect(parseProbeArgs(['c.json', 'store', 'r.json'])).toMatchObject({ ok: false });
    expect(
      parseProbeArgs(['c.json', 'store', 'r.json', '--payload', 'echo', 'extra'])
    ).toMatchObject({ ok: false });
    expect(parseProbeArgs(['--payload', 'echo', 'c.json', 'store'])).toMatchObject({ ok: false });
  });
});
