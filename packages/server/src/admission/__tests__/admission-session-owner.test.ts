/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The session status read (`sessionStatus`): it agrees with the session part of `submit`, holds
// after the session's jobs ended, follows the ledger's own session expiry, and changes nothing.
// Synthetic metadata and a manual clock.
import { describe, expect, test } from 'bun:test';
import { AdmissionController } from '../controller';
import { ManualClock, PROVEN, edit } from './admission-fixtures';

function setup() {
  const admission = new AdmissionController({ clock: new ManualClock() });
  expect(admission.registerWorker(1, PROVEN).ok).toBe(true);
  return admission;
}

/** One completed edit for a session, so its ledger keeps a retry record. */
function complete(admission: AdmissionController, session: number, request: number) {
  expect(admission.submit(edit({ session, request })).ok).toBe(true);
  const start = admission.dispatch().find((e) => e.kind === 'start');
  if (start?.kind !== 'start') throw new Error('no start');
  admission.finish(start.job, 1, { outcome: 'completed', cpuMicros: 0 });
  admission.dispatch();
}

describe('session status read', () => {
  test('a key that never had work is accepted, and the read makes no state', () => {
    const admission = setup();
    const before = admission.sizes();
    expect(admission.sessionStatus(7, 1, 1)).toBe('accepted');
    expect(admission.sessionStatus(7, 2, 3)).toBe('accepted');
    expect(admission.sizes()).toEqual(before);
  });

  test('after work ended, only the owner key is accepted, as submit decides', () => {
    const admission = setup();
    complete(admission, 7, 1);
    // The jobs and the lane are gone; the owner stays with the retry records.
    expect(admission.sizes()).toMatchObject({ jobs: 0, lanes: 0, owners: 1 });
    expect(admission.sessionStatus(7, 1, 1)).toBe('accepted');
    for (const [tenant, workbook] of [
      [2, 1],
      [1, 2],
      [2, 2],
    ] as const) {
      expect(admission.sessionStatus(7, tenant, workbook)).toBe('invalid-request');
      expect(admission.submit(edit({ session: 7, tenant, workbook, request: 2 }))).toEqual({
        ok: false,
        reason: 'invalid-request',
      });
    }
    const sizes = admission.sizes();
    expect(admission.sessionStatus(7, 2, 2)).toBe('invalid-request');
    expect(admission.sizes()).toEqual(sizes);
    expect(admission.submit(edit({ session: 7, tenant: 1, workbook: 1, request: 3 })).ok).toBe(
      true
    );
  });

  test('a session id that the ledger evicted is expired, as submit decides', () => {
    const admission = setup();
    // Two session records per workbook: the third evicts the oldest and raises the floor.
    complete(admission, 101, 1);
    complete(admission, 102, 1);
    complete(admission, 103, 1);
    expect(admission.sessionStatus(101, 1, 1)).toBe('request-expired');
    expect(admission.submit(edit({ session: 101, request: 9 }))).toEqual({
      ok: false,
      reason: 'request-expired',
    });
    expect(admission.sessionStatus(102, 1, 1)).toBe('accepted');
    expect(admission.sessionStatus(103, 1, 1)).toBe('accepted');
    expect(admission.sessionStatus(104, 1, 1)).toBe('accepted');
    // Another workbook has its own ledger: the number is free there.
    expect(admission.sessionStatus(101, 1, 2)).toBe('accepted');
  });

  test('an unseen lower session id is expired when the session table is full', () => {
    const admission = setup();
    complete(admission, 102, 1);
    complete(admission, 103, 1);
    expect(admission.sessionStatus(101, 1, 1)).toBe('request-expired');
    expect(admission.submit(edit({ session: 101, request: 9 }))).toEqual({
      ok: false,
      reason: 'request-expired',
    });
    expect(admission.sessionStatus(104, 1, 1)).toBe('accepted');
  });
});
