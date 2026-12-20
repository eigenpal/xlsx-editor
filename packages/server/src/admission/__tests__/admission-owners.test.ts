/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// `ownerForgotten`: admission forgets an owner only when nothing it holds can affect it, and then
// drops the owner's ledgers. Synthetic metadata and a manual clock only. Each case has a control.
import { describe, expect, test } from 'bun:test';
import type { AdmissionRequest } from '../controller-types';
import { AdmissionController } from '../controller';
import { resolveAdmissionLimits } from '../limits';
import { ManualClock, PROVEN, calc } from './admission-fixtures';

function setup(lower: Parameters<typeof resolveAdmissionLimits>[0] = {}) {
  const resolved = resolveAdmissionLimits(lower);
  if (!resolved.ok) throw new Error(resolved.reason);
  const clock = new ManualClock();
  const admission = new AdmissionController({ clock, limits: resolved.limits });
  admission.registerWorker(1, PROVEN);
  admission.observeMemory(1, { measuredBytes: 0, heapBytes: 0 });
  return { clock, admission };
}

function job(admission: AdmissionController, req: AdmissionRequest): number {
  const sent = admission.submit(req);
  if (!sent.ok) throw new Error(sent.reason);
  return sent.job;
}

const OWNER = { tenant: 1, workbook: 1 } as const;
const forgot = (a: AdmissionController, tenant: number, workbook?: number) =>
  a.ownerForgotten(tenant, workbook);

describe('admission owners', () => {
  test('an owner with work is kept; after a completed run its ledger goes', () => {
    const { admission } = setup();
    expect(forgot(admission, 1, 1)).toBe(true);
    const id = job(admission, calc({ ...OWNER }));
    expect([forgot(admission, 1, 1), forgot(admission, 1)]).toEqual([false, false]);
    admission.dispatch();
    expect(forgot(admission, 1, 1)).toBe(false);
    admission.finish(id, 1, { outcome: 'completed', cpuMicros: 10 });
    expect(admission.sizes().ledgers).toBe(1);
    expect(forgot(admission, 2)).toBe(true);
    expect(admission.sizes().ledgers).toBe(1);
    expect(forgot(admission, 1, 1)).toBe(true);
    expect(admission.sizes()).toMatchObject({ ledgers: 0, owners: 0, sessions: 0 });
    // The session index went too: the session id may now name another workbook.
    expect(admission.sessionStatus(1, 1, 2)).toBe('accepted');
  });

  test('a charged input keeps its owner and its tenant at any age, and nothing is dropped', () => {
    const { clock, admission } = setup();
    const charged = job(admission, calc({ ...OWNER }));
    admission.dispatch();
    clock.advance(50);
    admission.cancel(charged);
    admission.finish(charged, 1, { outcome: 'cancelled', cpuMicros: 5_000 });
    const clean = job(admission, calc({ tenant: 1, workbook: 2, session: 2, request: 1 }));
    admission.dispatch();
    admission.finish(clean, 1, { outcome: 'completed', cpuMicros: 0 });
    clock.advance(10_000_000);
    expect([forgot(admission, 1, 1), forgot(admission, 1)]).toEqual([false, false]);
    expect(admission.sizes().ledgers).toBe(2);
    expect(forgot(admission, 1, 2)).toBe(true);
    expect(admission.sizes().ledgers).toBe(1);
    // The budget is still there: the same input resumes from its charge.
    expect(admission.submit(calc({ ...OWNER, request: 2 })).ok).toBe(true);
  });

  test('a floor from a dropped charged input keeps its owner after every input completes', () => {
    const { admission } = setup({ inputEntries: 2 });
    const run = (session: number, revision: number, outcome: 'completed' | 'cancelled') => {
      const id = job(admission, calc({ ...OWNER, session, revision }));
      admission.dispatch();
      if (outcome === 'cancelled') admission.cancel(id);
      admission.finish(id, 1, { outcome, cpuMicros: 5_000 });
    };
    run(1, 1, 'cancelled');
    run(2, 2, 'cancelled');
    run(3, 3, 'completed'); // Drops charged revision 1 and keeps its floor.
    run(4, 2, 'completed');
    expect(forgot(admission, 1, 1)).toBe(false);
    expect(admission.submit(calc({ ...OWNER, session: 5, revision: 1 }))).toMatchObject({
      reason: 'request-expired',
    });
  });

  test('a retry limit keeps the tenant until its bucket is full again, not the workbook', () => {
    const { clock, admission } = setup();
    for (let round = 0; round < 2; round++) {
      const id = job(admission, calc({ ...OWNER, request: 1 }));
      admission.cancel(id);
    }
    expect(admission.sizes().retryBuckets).toBe(1);
    expect(forgot(admission, 1)).toBe(false);
    expect(forgot(admission, 1, 1)).toBe(true);
    clock.advance(5_000);
    expect(forgot(admission, 1)).toBe(true);
    expect(admission.sizes().retryBuckets).toBe(0);
  });

  test('many distinct workbooks of one tenant fit when each forgotten owner leaves', () => {
    for (const forget of [true, false]) {
      const { admission } = setup();
      let refused = 0;
      for (let workbook = 1; workbook <= 40; workbook++) {
        const sent = admission.submit(calc({ tenant: 1, workbook, session: workbook }));
        if (!sent.ok) {
          refused++;
          continue;
        }
        admission.dispatch();
        admission.finish(sent.job, 1, { outcome: 'completed', cpuMicros: 0 });
        if (forget) expect(forgot(admission, 1, workbook)).toBe(true);
      }
      expect(refused).toBe(forget ? 0 : 32);
    }
  });
});
