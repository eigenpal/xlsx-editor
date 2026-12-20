/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// `AdmissionRequest.inputTag`: one input per queue, revision and verified stored bytes, with
// bounded watermarks. Synthetic metadata and a manual clock only. Each case has a control.
import { describe, expect, test } from 'bun:test';
import type { AdmissionRequest } from '../controller-types';
import { AdmissionController } from '../controller';
import { resolveAdmissionLimits } from '../limits';
import { ManualClock, PROVEN, calc } from './admission-fixtures';

const TAG_A = 'a'.repeat(64);
const TAG_B = 'b'.repeat(64);
const tag = (n: number) => n.toString(16).padStart(64, '0');

function setup(lower: Parameters<typeof resolveAdmissionLimits>[0] = {}) {
  const resolved = resolveAdmissionLimits(lower);
  if (!resolved.ok) throw new Error(resolved.reason);
  const admission = new AdmissionController({ clock: new ManualClock(), limits: resolved.limits });
  admission.registerWorker(1, PROVEN);
  admission.observeMemory(1, { measuredBytes: 0, heapBytes: 0 });
  return admission;
}

/** Runs one request to its end. Returns the refusal, or the cause. */
function run(
  admission: AdmissionController,
  req: AdmissionRequest,
  outcome: 'completed' | 'failed'
) {
  const sent = admission.submit(req);
  if (!sent.ok) return sent.reason;
  admission.dispatch();
  admission.finish(sent.job, 1, { outcome, cpuMicros: 1_000 });
  return admission.records().at(-1)?.cause;
}

describe('input tags', () => {
  test('failures count per tag: the same revision of other bytes runs, the same bytes stay', () => {
    const admission = setup();
    let session = 0;
    const at = (inputTag: string | undefined) =>
      calc({ session: ++session, revision: 1, inputTag });
    expect([run(admission, at(TAG_A), 'failed'), run(admission, at(TAG_A), 'failed')]).toEqual([
      'failed',
      'failed',
    ]);
    expect(run(admission, at(TAG_A), 'completed')).toBe('quarantined');
    expect(run(admission, at(TAG_B), 'completed')).toBe('completed');
    expect(run(admission, at(undefined), 'completed')).toBe('completed');
    expect(run(admission, at(TAG_A), 'completed')).toBe('quarantined');
    expect(JSON.stringify(admission.records())).not.toContain(TAG_A);
  });

  test('a tag that is not 64 lowercase hexadecimal digits refuses the request', () => {
    const admission = setup();
    for (const bad of ['A'.repeat(64), 'a'.repeat(63), 'a:b', 7])
      expect(
        admission.submit({ ...calc(), inputTag: bad } as unknown as AdmissionRequest)
      ).toMatchObject({ reason: 'invalid-request' });
    expect(admission.submit(calc({ inputTag: TAG_A })).ok).toBe(true);
  });

  test('watermarks are bounded: a full table of charged inputs refuses as ledger-full', () => {
    const admission = setup({ inputEntries: 2 });
    const answers: unknown[] = [];
    for (let n = 1; n <= 5; n++)
      answers.push(run(admission, calc({ session: n, inputTag: tag(n) }), 'failed'));
    // Inputs 1 and 2 leave as watermarks; then two charged inputs and two watermarks fill it.
    expect(answers).toEqual(['failed', 'failed', 'failed', 'failed', 'ledger-full']);
    expect(run(admission, calc({ session: 6, inputTag: tag(1) }), 'completed')).toBe(
      'request-expired'
    );
    expect(admission.sizes().inputs).toBe(2);
    expect(admission.ownerForgotten(1, 1)).toBe(false);
  });
});

describe('provisional waits of dropped inputs', () => {
  test('a dropped wait reserves its watermark: bounded, and a completion leaves none', () => {
    for (const end of ['cancel', 'complete'] as const) {
      const resolved = resolveAdmissionLimits({ inputEntries: 2 });
      if (!resolved.ok) throw new Error(resolved.reason);
      const clock = new ManualClock();
      const admission = new AdmissionController({ clock, limits: resolved.limits });
      admission.registerWorker(1, PROVEN);
      admission.observeMemory(1, { measuredBytes: 0, heapBytes: 0 });
      let session = 0;
      for (let n = 1; n <= 12; n++) {
        const s = ++session;
        const send = (revision: number) =>
          admission.submit(calc({ session: s, inputTag: tag(n), revision, request: revision }));
        const first = send(1);
        if (!first.ok) break;
        clock.advance(1); // The wait at revision 1 becomes provisional when the job moves on.
        const later = [send(2), send(3)];
        if (end === 'complete') {
          admission.dispatch();
          admission.finish(first.job, 1, { outcome: 'completed', cpuMicros: 1 });
        } else admission.cancel(first.job);
        if (!later.every((r) => r.ok)) break;
      }
      const answers: string[] = [];
      for (let n = 1; n <= 12; n++) {
        const sent = admission.submit(calc({ session: ++session, inputTag: tag(n), request: 1 }));
        answers.push(sent.ok ? 'ok' : sent.reason);
        if (sent.ok) admission.cancel(sent.job);
      }
      const expired = answers.filter((a) => a === 'request-expired').length;
      expect([end, admission.sizes().jobs]).toEqual([end, 0]);
      expect([end, expired <= 2, end === 'complete' ? expired : 0]).toEqual([end, true, 0]);
      // A completion released every reservation: nothing keeps the owner.
      if (end === 'complete') expect(admission.ownerForgotten(1, 1)).toBe(true);
    }
  });
});
