/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Provisional queue wait (server-workbook-calculation task 1.3, design section 6). A queued
// calculation that moves to a newer revision leaves its wait on the older input as a provisional
// debt. A completion retires it, so successful work never holds a ledger. Any other end keeps it.
// Synthetic metadata and a manual clock only. Each case has a control.
import { describe, expect, test } from 'bun:test';
import type { AdmissionRequest, FinishOutcome } from '../controller-types';
import { AdmissionController } from '../controller';
import { type Job, moveInput } from '../job-state';
import { type AdmissionLimits, resolveAdmissionLimits } from '../limits';
import {
  type InputEntry,
  WorkbookLedger,
  closeInput,
  inputElapsedMs,
  openInput,
} from '../workbook-ledger';
import { ManualClock, PROVEN, calc } from './admission-fixtures';

const RETAIN = 600_000;

function setup(lower: Partial<Record<keyof AdmissionLimits, number>> = {}) {
  const resolved = resolveAdmissionLimits({
    jobElapsedMs: 500,
    queueExpiryMs: 450,
    workbookLedgers: 2,
    ledgersPerTenant: 1,
    ...lower,
  });
  if (!resolved.ok) throw new Error(resolved.reason);
  const clock = new ManualClock(0);
  const admission = new AdmissionController({
    clock,
    limits: resolved.limits,
    exclusiveWorker: true,
  });
  admission.registerWorker(1, PROVEN);
  admission.observeMemory(1, { measuredBytes: 0 });
  return { clock, admission };
}

function admitted(admission: AdmissionController, request: AdmissionRequest) {
  const result = admission.submit(request);
  if (!result.ok) throw new Error(`refused: ${result.reason}`);
  return result.job;
}

/** Queues revision 1, then merges each later revision after `delay` ms. Returns the job. */
function mergedRun(
  setupResult: ReturnType<typeof setup>,
  revisions: readonly number[],
  delay: number
): number {
  const { clock, admission } = setupResult;
  const job = admitted(admission, calc({ request: 1 }));
  for (const revision of revisions) {
    clock.advance(delay);
    expect(admission.submit(calc({ request: 10 + revision, revision }))).toMatchObject({
      ok: true,
      job,
      outcome: 'coalesced',
    });
  }
  clock.advance(1);
  expect(admission.dispatch().filter((e) => e.kind === 'start')).toMatchObject([{ job }]);
  clock.advance(1);
  return job;
}

function finishAs(admission: AdmissionController, job: number, outcome: FinishOutcome) {
  const result = admission.finish(job, 1, { outcome, cpuMicros: 10 });
  expect(result.known).toBe(true);
}

/** Another workbook of the same tenant after the retention time. */
function nextWorkbook(setupResult: ReturnType<typeof setup>) {
  setupResult.clock.advance(RETAIN + 1);
  return setupResult.admission.submit(calc({ workbook: 2, session: 2, request: 9 }));
}

describe('provisional queue wait of a moved calculation', () => {
  for (const [name, revisions, delay] of [
    ['control: same revision', [1], 1],
    ['control: new revision with no wait', [2], 0],
    ['new revision after a 1 ms wait', [2], 1],
    ['three revisions across two input entries', [2, 3], 1],
  ] as const) {
    test(`a completion frees the ledger: ${name}`, () => {
      const lower = revisions.length > 1 ? { inputEntries: 2 } : {};
      const s = setup(lower);
      const job = mergedRun(s, revisions, delay);
      finishAs(s.admission, job, 'completed');
      expect(s.admission.sizes()).toMatchObject({ jobs: 0, lanes: 0 });
      expect(nextWorkbook(s)).toMatchObject({ ok: true });
    });
  }

  for (const outcome of ['failed', 'cancelled', 'refused'] as const) {
    test(`a ${outcome} end keeps the moved wait, so the ledger stays`, () => {
      const s = setup();
      const job = mergedRun(s, [2], 1);
      if (outcome === 'cancelled') s.admission.cancel(job, 'client');
      finishAs(s.admission, job, outcome);
      expect(nextWorkbook(s)).toMatchObject({ ok: false, reason: 'ledger-full' });
    });
  }

  test('the older input keeps the moved wait after a failure, and not after a completion', () => {
    for (const outcome of ['failed', 'completed'] as const) {
      const s = setup();
      const job = admitted(s.admission, calc({ request: 1 }));
      s.clock.advance(100);
      admitted(s.admission, calc({ request: 2, revision: 2 }));
      s.admission.dispatch();
      s.clock.advance(5);
      finishAs(s.admission, job, outcome);
      const again = admitted(s.admission, calc({ request: 3 }));
      const kept = outcome === 'failed' ? 100 : 0;
      expect(s.admission.dispatch()).toMatchObject([
        { kind: 'start', job: again, revision: 1, deadlineMs: s.clock.nowMs() + 500 - kept },
      ]);
    }
  });

  test('an expired moved job keeps its wait, and the control completes', () => {
    for (const expire of [true, false]) {
      const s = setup();
      const job = admitted(s.admission, calc({ request: 1 }));
      s.clock.advance(1);
      admitted(s.admission, calc({ request: 2, revision: 2 }));
      if (expire) {
        s.clock.advance(450);
        expect(s.admission.tick()).toMatchObject([{ kind: 'ended', job, cause: 'expired' }]);
      } else {
        s.admission.dispatch();
        finishAs(s.admission, job, 'completed');
      }
      expect(nextWorkbook(s).ok).toBe(!expire);
    }
  });

  test('a failure after the older entry was dropped raises the floor instead', () => {
    const s = setup({ inputEntries: 2 });
    const job = mergedRun(s, [2, 3], 1);
    expect(s.admission.sizes().inputs).toBe(2);
    finishAs(s.admission, job, 'failed');
    expect(nextWorkbook(s)).toMatchObject({ ok: false, reason: 'ledger-full' });
  });

  test('a failed attempt at the older input stays after a later completion', () => {
    const s = setup();
    const first = admitted(s.admission, calc({ request: 1 }));
    s.admission.dispatch();
    s.clock.advance(5);
    finishAs(s.admission, first, 'failed');
    const retry = admitted(s.admission, calc({ request: 2 }));
    s.clock.advance(1);
    expect(s.admission.submit(calc({ request: 3, revision: 2 }))).toMatchObject({
      ok: true,
      job: retry,
      outcome: 'coalesced',
    });
    s.admission.dispatch();
    finishAs(s.admission, retry, 'completed');
    expect(nextWorkbook(s)).toMatchObject({ ok: false, reason: 'ledger-full' });
  });
});

describe('moveInput and settleProvisional', () => {
  const entry = (revision: number): InputEntry => ({
    queue: 'calculation',
    revision,
    tag: '',
    cpuMicros: 0,
    elapsedMs: 0,
    chargedThroughMs: 0,
    provisionalMs: 0,
    attempts: 0,
    failures: 0,
    live: 0,
  });
  const jobAt = (input: InputEntry) => ({ input, provisional: [] }) as unknown as Job;

  test('a sole job leaves a provisional debt that still counts against the budget', () => {
    const from = entry(1);
    const to = entry(2);
    openInput(from, 100);
    const job = jobAt(from);
    moveInput(job, to, 130);
    expect(from).toMatchObject({ elapsedMs: 0, provisionalMs: 30, live: 0 });
    expect(inputElapsedMs(from, 500)).toBe(30);
    expect(job.provisional).toEqual([{ input: from, ms: 30 }]);
    expect(to).toMatchObject({ live: 1, chargedThroughMs: 130 });
    expect(job.input).toBe(to);
  });

  test('an interval shared with another live job stays a charge, and no wait adds nothing', () => {
    const shared = entry(1);
    openInput(shared, 100);
    openInput(shared, 100);
    const job = jobAt(shared);
    moveInput(job, entry(2), 140);
    expect(shared).toMatchObject({ elapsedMs: 40, provisionalMs: 0, live: 1 });
    expect(job.provisional).toEqual([]);
    const quick = entry(3);
    openInput(quick, 200);
    const other = jobAt(quick);
    moveInput(other, entry(4), 200);
    expect(other.provisional).toEqual([]);
  });

  test('reopening an input with a provisional debt counts the debt once', () => {
    const from = entry(1);
    openInput(from, 0);
    moveInput(jobAt(from), entry(2), 12);
    openInput(from, 30);
    expect(inputElapsedMs(from, 30)).toBe(12);
    closeInput(from, 38);
    expect(from).toMatchObject({ elapsedMs: 8, provisionalMs: 12, live: 0 });
    expect(inputElapsedMs(from, 38)).toBe(20);
    // A second move from the same input takes only its own interval.
    openInput(from, 40);
    const second = jobAt(from);
    moveInput(second, entry(3), 45);
    expect(second.provisional).toEqual([{ input: from, ms: 5 }]);
    expect(from).toMatchObject({ elapsedMs: 8, provisionalMs: 17 });
  });

  test('settlement retires, keeps, moves to a replacement or raises the floor', () => {
    const resolved = resolveAdmissionLimits({ inputEntries: 2 });
    if (!resolved.ok) throw new Error(resolved.reason);
    const ledger = new WorkbookLedger(1, 1, resolved.limits, 0);
    const held = ledger.input('calculation', 1, true) as InputEntry;
    held.provisionalMs = 30;
    ledger.settleProvisional(held, 30, false);
    expect(held).toMatchObject({ provisionalMs: 0, elapsedMs: 0 });
    held.provisionalMs = 30;
    ledger.settleProvisional(held, 30, true);
    expect(held).toMatchObject({ provisionalMs: 0, elapsedMs: 30 });
    // A dropped entry: its key has no entry, so the floor takes the charge.
    const dropped = { ...entry(5), provisionalMs: 10 };
    ledger.settleProvisional(dropped, 10, true);
    expect(ledger.input('calculation', 5, true)).toBe('request-expired');
    expect(ledger.evictable(RETAIN + 1)).toBe(false);
  });
});
