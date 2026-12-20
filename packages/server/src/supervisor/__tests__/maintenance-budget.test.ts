/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Maintenance results count only inside their budgets by the final readings, and verified input
// bytes whose first loads keep losing workers stop starting workers. Synthetic inputs, a manual
// clock and the fake executor only. Each case has a control.
import { describe, expect, test } from 'bun:test';
import { encodeBook } from '../../workbook/__tests__/test-reader';
import { withinBudget } from '../maintenance';
import type { OperationResult } from '../runner';
import { BOOK, BYTES, type Host, KEY, input, open, settle, workbookHost } from './workbook-host';
import { type WorkerScript, harness } from './fakes';

const host = (wrap?: Parameters<typeof workbookHost>[1]) =>
  workbookHost({}, wrap, {}, { handoff: async () => ({ kind: 'handed-off' }) });
const finish = (h: Host) => settle(h, h.supervisor.close());
const B = encodeBook({ ...BOOK, sheets: [[{ r: 0, c: 0, v: { kind: 'number', value: 22 } }]] });

describe('maintenance budgets', () => {
  test('an open past its CPU or elapsed budget by the final readings is refused', async () => {
    for (const reading of ['below', 'at-cpu', 'past-cpu', 'no-cpu', 'at-elapsed'] as const) {
      const { h } = host();
      const cpu = h.supervisor.limits.own.maintenanceCpuMicros;
      const elapsed = h.supervisor.limits.own.maintenanceElapsedMs;
      const finalReading = {
        below: { cpuMicros: cpu - 1, elapsedMs: elapsed - 1 },
        'at-cpu': { cpuMicros: cpu },
        'past-cpu': { cpuMicros: cpu + 7_000 },
        'no-cpu': { cpuMicros: null },
        'at-elapsed': { elapsedMs: elapsed },
      }[reading];
      h.exec.scripts.push({ finalReading });
      const opened = await open(h, { ...KEY, input: input(BYTES) });
      if (reading === 'below') expect(opened.ok).toBe(true);
      else {
        expect([reading, opened]).toMatchObject([
          reading,
          { ok: false, reason: 'maintenance-budget', residency: 'launch-failed' },
        ]);
        expect(h.supervisor.counters().residency.residentWorkers).toBe(0);
      }
      await finish(h);
    }
  });

  test('a recovery past its budget is refused and counts with the loss before it', async () => {
    for (const over of [true, false]) {
      const { h } = host();
      await open(h, { ...KEY, input: input(BYTES) });
      h.exec.workers[0]!.crash();
      await h.advance(200);
      if (over) h.exec.scripts.push({ finalReading: { cpuMicros: null } });
      const first = await open(h, KEY);
      if (!over) expect(first).toMatchObject({ ok: true, value: { mode: 'recover' } });
      else {
        expect(first).toMatchObject({ reason: 'maintenance-budget', residency: 'launch-failed' });
        // One loss and one load past the budgets: no third worker starts.
        expect(await open(h, KEY)).toMatchObject({ reason: 'residency', residency: 'quarantined' });
        expect(h.exec.workers.length).toBe(2);
      }
      await finish(h);
    }
  });

  test('a checkpoint or a restore past its budget does not count; the control does', async () => {
    for (const step of ['none', 'checkpoint', 'restore'] as const) {
      const first: WorkerScript = {};
      const second: WorkerScript = {};
      const h = harness({
        checkpoint: () => ({ revision: 2, replayBoundary: 1, body: new Uint8Array(16) }),
        restore: async ({ body }) => {
          for (let read = await body.next(); read.kind === 'page'; read = await body.next())
            read.page.release();
        },
      });
      h.exec.scripts.push(first, second);
      expect((await settle(h, h.supervisor.open(KEY))).ok).toBe(true);
      if (step === 'checkpoint') first.finalReading = { cpuMicros: null };
      h.exec.workers[0]!.pressure = 'recycle-soon';
      await h.advance(200);
      const evicted = h.supervisor.counters().residency.evictionsCompleted;
      expect([step, evicted]).toEqual([step, step === 'checkpoint' ? 0 : 1]);
      if (step !== 'checkpoint') {
        if (step === 'restore') second.finalReading = { cpuMicros: null };
        const reopened = await settle(h, h.supervisor.open(KEY));
        expect([step, reopened.ok ? 'ok' : reopened.reason]).toEqual([
          step,
          step === 'none' ? 'ok' : 'maintenance-budget',
        ]);
      }
      await finish(h);
    }
  });

  test('withinBudget: completed, both final readings below the lower budget', () => {
    const limits = host().h.supervisor.limits;
    const cpu = limits.own.maintenanceCpuMicros;
    const result = (end: string, over: object = {}) =>
      ({
        end,
        record: { cpuMicros: 10, cpuBudgetMicros: cpu, elapsedMs: 1, elapsedBudgetMs: 50, ...over },
      }) as unknown as OperationResult;
    expect(withinBudget(result('completed'), limits)).toBe(true);
    expect(withinBudget(result('refused'), limits)).toBe(false);
    expect(withinBudget(result('completed', { cpuBudgetMicros: 10 }), limits)).toBe(false);
    expect(
      withinBudget(result('completed', { cpuBudgetMicros: cpu * 2, cpuMicros: cpu }), limits)
    ).toBe(false);
    expect(withinBudget(result('completed', { elapsedMs: 50 }), limits)).toBe(false);
    expect(
      withinBudget({ end: 'completed', record: null } as unknown as OperationResult, limits)
    ).toBe(false);
  });
});

describe('first loads of verified input bytes', () => {
  /** A host whose reader loses its worker while it opens, while `lose` is set. */
  function losing() {
    const state = { lose: false };
    const { h } = host((handlers) => ({
      open: async (context) => {
        if (state.lose) h.exec.workers.at(-1)!.crash();
        return handlers.open(context);
      },
    }));
    return { h, state };
  }

  test('two lost first loads quarantine the bytes for the document; other bytes open', async () => {
    const { h, state } = losing();
    state.lose = true;
    const answers: unknown[] = [];
    for (let session = 1; session <= 4; session++)
      answers.push(await open(h, { ...KEY, session, input: input(BYTES) }));
    expect(answers.slice(0, 2)).toMatchObject([{ ok: false }, { ok: false }]);
    expect(answers.slice(2)).toMatchObject([
      { ok: false, reason: 'input-quarantined', residency: 'launch-failed' },
      { ok: false, reason: 'input-quarantined' },
    ]);
    expect(h.exec.workers.length).toBe(2);
    expect(h.supervisor.ownerForgotten({ tenant: KEY.tenant, workbook: KEY.workbook })).toBe(false);
    state.lose = false;
    expect((await open(h, { ...KEY, session: 5, input: input(B) })).ok).toBe(true);
    // The same bytes under another workbook are another identity.
    expect((await open(h, { ...KEY, workbook: 12, session: 6, input: input(BYTES) })).ok).toBe(
      true
    );
    await finish(h);
  });

  test('a first load that succeeds clears the count', async () => {
    const { h, state } = losing();
    const answers: boolean[] = [];
    for (const [session, lose] of [
      [1, true],
      [2, false],
      [3, true],
      [4, false],
    ] as const) {
      state.lose = lose;
      const opened = await open(h, { ...KEY, session, input: input(BYTES) });
      answers.push(opened.ok);
      if (opened.ok) await settle(h, h.supervisor.closeSession(session));
    }
    expect(answers).toEqual([false, true, false, true]);
    expect(h.supervisor.ownerForgotten({ tenant: KEY.tenant, workbook: KEY.workbook })).toBe(true);
    await finish(h);
  });
});
