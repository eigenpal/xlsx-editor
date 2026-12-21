/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The production composition over the real executor, the real worker gate and the capsule
// payload, on the isolation owner's trusted in-memory host (server-workbook-calculation task
// 1.3). Nothing starts a process or reads host state. Time is the process clock with tiny
// budgets, and every payload is synthetic.
import { describe, expect, test } from 'bun:test';
import {
  FAST,
  FakeWorld,
  makeExecutor,
  sleep,
  testConfig,
} from '../../isolation/__tests__/fake-host';
import type { PayloadModule } from '../../isolation/gate';
import { layoutFor } from '../../residency/region-store';
import { capsuleRun } from '../capsule-payload';
import { resolveSupervisorLimits } from '../limits';
import { createProductionSupervisor } from '../linux-port';
import { run as syntheticRun } from '../../../../../scripts/server-isolation/payload-synthetic';
import { MemoryStore, TINY, bytes, recordingSink } from './fakes';

const KEY = { tenant: 1, workbook: 11, session: 101 };
const LIMITS = { residency: TINY.residency, supervisor: TINY.supervisor };

async function waitFor(pred: () => boolean, ms = 3_000): Promise<void> {
  const end = Date.now() + ms;
  while (!pred()) {
    if (Date.now() > end) throw new Error('condition not met');
    await sleep(5);
  }
}

async function composed(payload: PayloadModule) {
  const world = new FakeWorld();
  world.faults.payload = payload;
  const executor = makeExecutor(world, testConfig(FAST));
  const opened = await executor.open();
  if (!opened.ok) throw new Error(opened.reason);
  const limits = resolveSupervisorLimits(LIMITS);
  if (!limits.ok) throw new Error(limits.reason);
  const store = new MemoryStore(layoutFor(limits.value.residency));
  const created = createProductionSupervisor({ executor, store, limits: LIMITS });
  if (!created.ok) throw new Error(created.reason);
  const supervisor = created.value;
  return {
    world,
    executor,
    supervisor,
    async dispose() {
      await supervisor.close();
      expect(await executor.close()).toBe('clean');
    },
  };
}

describe('production composition', () => {
  test('refuses an executor that is not open and any transport limit', async () => {
    const world = new FakeWorld();
    const executor = makeExecutor(world, testConfig(FAST));
    const store = new MemoryStore(layoutFor(resolveSupervisorLimitsOrThrow()));
    expect(createProductionSupervisor({ executor, store, limits: LIMITS })).toEqual({
      ok: false,
      reason: 'executor-not-open',
    });
    const open = await executor.open();
    if (!open.ok) throw new Error(open.reason);
    const forged = { ...LIMITS, transport: {} } as unknown as typeof LIMITS;
    expect(createProductionSupervisor({ executor, store, limits: forged })).toEqual({
      ok: false,
      reason: 'transport-limits',
    });
    const mode = { ...LIMITS, supervisor: { ...LIMITS.supervisor, capsuleMode: 3 } };
    expect(createProductionSupervisor({ executor, store, limits: mode })).toEqual({
      ok: false,
      reason: 'options-invalid',
    });
    expect(await executor.close()).toBe('clean');
  });

  test('a tiny echo runs end to end through the real executor and gate', async () => {
    const env = await composed({ run: capsuleRun({}) });
    try {
      expect(await env.supervisor.open(KEY)).toEqual({ ok: true, value: { mode: 'new' } });
      const out = recordingSink();
      const body = bytes(40, 9);
      const sent = env.supervisor.submit({
        kind: 'echo',
        ...KEY,
        request: 1,
        revision: 1,
        body,
        sink: out.sink,
      });
      expect(sent).toMatchObject({ ok: true, outcome: 'queued' });
      await waitFor(() => out.ended.length > 0);
      expect(out.ended[0]).toEqual({
        cause: 'completed',
        invalidationsRetained: false,
        shutdown: false,
      });
      expect(out.reply?.bytes).toEqual([...body]);
      // A compute without a handler is a typed refusal, not a fault.
      const compute = recordingSink();
      env.supervisor.submit({
        kind: 'compute',
        ...KEY,
        request: 2,
        revision: 1,
        sink: compute.sink,
      });
      await waitFor(() => compute.ended.length > 0);
      expect(compute.ended[0]?.cause).toBe('refused');
      expect(compute.reply?.reason).toBe('unsupported');
      const counters = env.supervisor.counters();
      expect(counters.supervisor.operationEnds.completed).toBe(1);
      expect(counters.supervisor.operationEnds.refused).toBe(1);
      expect(counters.supervisor.events.proofRejected).toBe(0);
    } finally {
      await env.dispose();
    }
  });

  test('a cancel reaches the synthetic payload and the worker stays resident', async () => {
    const env = await composed({ run: syntheticRun });
    try {
      expect((await env.supervisor.open(KEY)).ok).toBe(true);
      const out = recordingSink();
      // Revision 2 waits for cancellation.
      env.supervisor.submit({ kind: 'compute', ...KEY, request: 1, revision: 2, sink: out.sink });
      await waitFor(() => env.supervisor.counters().supervisor.activeOperations === 1);
      expect(env.supervisor.cancel(KEY.session, 1)).toBe(true);
      await waitFor(() => out.ended.length > 0);
      expect(out.ended[0]).toMatchObject({ cause: 'cancelled', invalidationsRetained: true });
      const next = recordingSink();
      env.supervisor.submit({ kind: 'compute', ...KEY, request: 2, revision: 11, sink: next.sink });
      await waitFor(() => next.ended.length > 0);
      expect(next.ended[0]?.cause).toBe('completed');
      expect(env.supervisor.counters().supervisor.retires.lost).toBe(0);
    } finally {
      await env.dispose();
    }
  });
});

function resolveSupervisorLimitsOrThrow() {
  const limits = resolveSupervisorLimits(LIMITS);
  if (!limits.ok) throw new Error(limits.reason);
  return limits.value.residency;
}
