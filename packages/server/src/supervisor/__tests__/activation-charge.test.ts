/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Activation bookkeeping: a first load counts until the session is resident, also when the worker
// is lost after its launch ended, and a restore past the maintenance budgets counts at its
// revision. Synthetic inputs, a manual clock and the fake executor only. Each case has a control.
import { describe, expect, test } from 'bun:test';
import { encodeBook } from '../../workbook/__tests__/test-reader';
import type { SupervisorEvent } from '../telemetry';
import { BOOK, BYTES, type Host, KEY, input, open, settle, workbookHost } from './workbook-host';

const handoff = async () => ({ kind: 'handed-off' as const });
const finish = (h: Host) => settle(h, h.supervisor.close());
const B = encodeBook({ ...BOOK, sheets: [[{ r: 0, c: 0, v: { kind: 'number', value: 22 } }]] });
const answer = (r: Awaited<ReturnType<typeof open>>) =>
  r.ok ? r.value.mode : `${r.reason}/${r.residency}`;

/** A host that loses the newest worker at the event `at` while `lose` is set. */
function losing(at: SupervisorEvent['kind']) {
  const state = { lose: true };
  const box: { h?: Host } = {};
  const onEvent = (event: SupervisorEvent) => {
    if (state.lose && event.kind === at) box.h!.exec.workers.at(-1)!.crash();
  };
  box.h = workbookHost({}, undefined, {}, { handoff, onEvent }).h;
  return { h: box.h, state };
}

describe('first loads until the session is resident', () => {
  test('a loss at the opened or the ready event counts; two quarantine the bytes', async () => {
    for (const at of ['workbook-opened', 'worker-ready'] as const) {
      const { h } = losing(at);
      const answers: string[] = [];
      for (let session = 1; session <= 4; session++)
        answers.push(answer(await open(h, { ...KEY, session, input: input(BYTES) })));
      expect([at, answers]).toEqual([
        at,
        [
          'residency/worker-lost',
          'residency/worker-lost',
          'input-quarantined/launch-failed',
          'input-quarantined/launch-failed',
        ],
      ]);
      expect(h.exec.workers.length).toBe(2);
      // Other bytes for the same document are another input.
      expect(answer(await open(h, { ...KEY, session: 5, input: input(B) }))).toBe(
        'residency/worker-lost'
      );
      await finish(h);
    }
  });

  test('a loss after the open returned does not count toward the first load', async () => {
    const { h, state } = losing('worker-ready');
    state.lose = false;
    for (let session = 1; session <= 3; session++) {
      expect(answer(await open(h, { ...KEY, session, input: input(BYTES) }))).toBe('new');
      h.exec.workers.at(-1)!.crash();
      await h.advance(200);
      expect((await settle(h, h.supervisor.closeSession(session))).ok).toBe(true);
    }
    expect(h.exec.workers.length).toBe(3);
    expect(h.supervisor.ownerForgotten({ tenant: KEY.tenant, workbook: KEY.workbook })).toBe(true);
    await finish(h);
  });
});

describe('loads past the maintenance budgets', () => {
  test('two first opens past a budget quarantine the bytes; a load inside them opens', async () => {
    for (const over of [true, false]) {
      const { h } = workbookHost({}, undefined, {}, { handoff });
      const cpuMicros = h.supervisor.limits.own.maintenanceCpuMicros;
      const answers: string[] = [];
      for (let session = 1; session <= 3; session++) {
        h.exec.scripts.push(over ? { finalReading: { cpuMicros } } : {});
        const opened = await open(h, { ...KEY, session, input: input(BYTES) });
        answers.push(answer(opened));
        if (opened.ok) await settle(h, h.supervisor.closeSession(session));
      }
      h.exec.scripts.length = 0;
      expect(answers).toEqual(
        over
          ? [
              'maintenance-budget/launch-failed',
              'maintenance-budget/launch-failed',
              'input-quarantined/launch-failed',
            ]
          : ['new', 'new', 'new']
      );
      expect(h.exec.workers.length).toBe(over ? 2 : 3);
      await finish(h);
    }
  });

  test('two quarantine the revision; a load inside the budgets after one opens', async () => {
    for (const plan of [
      ['over', 'over', 'over'],
      ['over', 'ok'],
    ] as const) {
      const { h } = workbookHost({}, undefined, {}, { handoff });
      const elapsedMs = h.supervisor.limits.own.maintenanceElapsedMs;
      expect((await open(h, { ...KEY, input: input(BYTES) })).ok).toBe(true);
      h.exec.workers[0]!.pressure = 'recycle-soon';
      await h.advance(200);
      expect(h.supervisor.counters().residency.evictionsCompleted).toBe(1);
      const answers: string[] = [];
      for (const step of plan) {
        h.exec.scripts.length = 0;
        h.exec.scripts.push(step === 'over' ? { finalReading: { elapsedMs } } : {});
        answers.push(answer(await open(h, KEY)));
      }
      h.exec.scripts.length = 0;
      if (plan.length === 3) {
        expect(answers).toEqual([
          'maintenance-budget/launch-failed',
          'maintenance-budget/launch-failed',
          'residency/quarantined',
        ]);
        expect(h.exec.workers.length).toBe(3);
        // A new input for the same document is unaffected.
        expect(answer(await open(h, { ...KEY, session: 202, input: input(B) }))).toBe('new');
      } else expect(answers).toEqual(['maintenance-budget/launch-failed', 'restore']);
      await finish(h);
    }
  });
});
