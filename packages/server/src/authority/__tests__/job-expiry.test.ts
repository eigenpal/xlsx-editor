/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The expiry contract of job identities (see `jobs.ts`). A retry of an expired job never runs it
// again and never makes a new job under the old key: it gets `job-expired`, which requires a
// resynchronization. The negative control shows the retry that the key tombstone prevents.

import { describe, expect, test } from 'bun:test';
import type { JobRequest } from '../jobs.ts';
import { RESYNC_REQUIRED } from '../types.ts';
import { digest, expectRefusal, fixture, value, type Fixture } from './support.ts';

const RETENTION = { jobRetentionMs: 1000, jobKeyRetentionMs: 5000 };

function calculation(f: Fixture, key: string, extra: Partial<JobRequest> = {}): JobRequest {
  return {
    key,
    document: f.a.document,
    kind: 'calculation',
    contentDigest: digest('c'),
    ...extra,
  };
}

/** Admits and cancels one job, then sweeps past its retention. Gives the job and the token. */
function expiredJob(f: Fixture) {
  const token = f.grant(
    f.a,
    { operations: ['workbook.calculate', 'output.deliver'] },
    24 * 3600_000
  );
  const job = value(f.authority.gate.admitJob(token, calculation(f, 'k1'))).job;
  value(f.authority.gate.cancelJob(token, job));
  f.clock.advance(RETENTION.jobRetentionMs);
  expect(value(f.authority.sweep()).expiredJobs).toBe(1);
  return { token, job };
}

describe('job expiry', () => {
  test('inside retention, a retry with the same key gets the original job', () => {
    const f = fixture({ retention: RETENTION });
    const token = f.grant(f.a, { operations: ['workbook.calculate'] });
    const job = value(f.authority.gate.admitJob(token, calculation(f, 'k1'))).job;
    value(f.authority.gate.cancelJob(token, job));
    f.clock.advance(RETENTION.jobRetentionMs - 1);
    value(f.authority.sweep());
    const retry = value(f.authority.gate.admitJob(token, calculation(f, 'k1', { retryOf: job })));
    expect(retry).toMatchObject({ job, replay: true, state: 'cancelled' });
  });

  test('after retention, the key and the identity give job-expired', () => {
    const f = fixture({ retention: RETENTION });
    const { token, job } = expiredJob(f);
    const before = f.authority.counters().resyncRefusals;
    expectRefusal(f.authority.gate.admitJob(token, calculation(f, 'k1')), 'job-expired');
    expectRefusal(
      f.authority.gate.admitJob(token, calculation(f, 'k1', { contentDigest: digest('d') })),
      'job-expired'
    );
    expectRefusal(
      f.authority.gate.admitJob(token, calculation(f, 'k2', { retryOf: job })),
      'job-expired'
    );
    expectRefusal(f.authority.gate.cancelJob(token, job), 'job-expired');
    expectRefusal(f.authority.gate.completeJob(token, job, digest('f')), 'job-expired');
    expectRefusal(
      f.authority.gate.authorizeDelivery(token, { job, document: f.a.document }),
      'job-expired'
    );
    expect(RESYNC_REQUIRED).toContain('job-expired');
    expect(f.authority.counters().resyncRefusals - before).toBe(6);
    expect(f.authority.counters().jobAdmissions).toBe(1);
  });

  test('after the key window, the identity still gives job-expired; only a bare key is new', () => {
    const f = fixture({ retention: RETENTION });
    const { token, job } = expiredJob(f);
    f.clock.advance(RETENTION.jobKeyRetentionMs);
    expect(value(f.authority.sweep()).forgottenJobKeys).toBe(1);
    // The watermark still knows the identity.
    expectRefusal(
      f.authority.gate.admitJob(token, calculation(f, 'k1', { retryOf: job })),
      'job-expired'
    );
    expectRefusal(f.authority.gate.cancelJob(token, job), 'job-expired');
    // Documented limit: a request that carries only the key is a new job after the key window.
    const fresh = value(f.authority.gate.admitJob(token, calculation(f, 'k1')));
    expect(fresh.job).not.toBe(job);
    expect(fresh.replay).toBe(false);
  });

  test('negative control: without the key window, a lost-reply retry makes a second job', () => {
    const f = fixture({ retention: { ...RETENTION, jobKeyRetentionMs: 0 } });
    const { token, job } = expiredJob(f);
    const second = value(f.authority.gate.admitJob(token, calculation(f, 'k1')));
    expect(second.job).not.toBe(job);
    expect(f.authority.counters().jobAdmissions).toBe(2);
  });

  test('a job that has not finished never expires', () => {
    const f = fixture({ retention: RETENTION });
    const token = f.grant(f.a, { operations: ['workbook.calculate'] }, 24 * 3600_000);
    const job = value(f.authority.gate.admitJob(token, calculation(f, 'running'))).job;
    f.clock.advance(RETENTION.jobRetentionMs * 10);
    expect(value(f.authority.sweep()).expiredJobs).toBe(0);
    value(f.authority.gate.cancelJob(token, job));
  });

  test('retryOf must name the job of the same key', () => {
    const f = fixture({ retention: RETENTION });
    const token = f.grant(f.a, { operations: ['workbook.calculate'] });
    const first = value(f.authority.gate.admitJob(token, calculation(f, 'k1'))).job;
    const second = value(f.authority.gate.admitJob(token, calculation(f, 'k2'))).job;
    expectRefusal(
      f.authority.gate.admitJob(token, calculation(f, 'k1', { retryOf: second })),
      'job-key-reused'
    );
    expectRefusal(
      f.authority.gate.admitJob(token, calculation(f, 'k3', { retryOf: first })),
      'job-key-reused'
    );
    expectRefusal(
      f.authority.gate.admitJob(token, calculation(f, 'k4', { retryOf: 'job_zz_forged' as never })),
      'job-unknown'
    );
    expectRefusal(
      f.authority.gate.admitJob(token, calculation(f, 'k5', { retryOf: 7 as never })),
      'invalid-request'
    );
  });

  test('the watermark of one tenant says nothing about another tenant', () => {
    const f = fixture({ retention: RETENTION });
    const { job } = expiredJob(f);
    const tokenB = f.grant(f.b, { operations: ['workbook.calculate'] });
    expectRefusal(f.authority.gate.cancelJob(tokenB, job), 'job-unknown');
    // Tenant B gets its own new job under the same key.
    const own = value(
      f.authority.gate.admitJob(tokenB, { ...calculation(f, 'k1'), document: f.b.document })
    );
    expect(own.replay).toBe(false);
  });

  test('expired keys count against the job cap until their window ends', () => {
    const f = fixture({ retention: RETENTION, limits: { maxJobsPerTenant: 1 } });
    const { token } = expiredJob(f);
    expectRefusal(f.authority.gate.admitJob(token, calculation(f, 'other')), 'limit-exceeded');
    f.clock.advance(RETENTION.jobKeyRetentionMs);
    value(f.authority.sweep());
    value(f.authority.gate.admitJob(token, calculation(f, 'other')));
  });
});

describe('job expiry after key reuse', () => {
  test('an explicit retry of an expired job gets job-expired even when a new job holds the key', () => {
    const f = fixture({ retention: { jobRetentionMs: 1, jobKeyRetentionMs: 1 } });
    const token = f.grant(f.a, { operations: ['workbook.calculate'] });
    const first = value(f.authority.gate.admitJob(token, calculation(f, 'k'))).job;
    value(f.authority.gate.cancelJob(token, first));
    f.clock.advance(1);
    value(f.authority.sweep());
    f.clock.advance(1);
    value(f.authority.sweep());
    const second = value(f.authority.gate.admitJob(token, calculation(f, 'k'))).job;
    const before = f.authority.counters().resyncRefusals;
    expectRefusal(
      f.authority.gate.admitJob(token, calculation(f, 'k', { retryOf: first })),
      'job-expired'
    );
    expect(f.authority.counters().resyncRefusals - before).toBe(1);
    // The live job of the key still replays with its own identity.
    expect(
      value(f.authority.gate.admitJob(token, calculation(f, 'k', { retryOf: second }))).replay
    ).toBe(true);
    // Its own identity with other content is a reused key.
    expectRefusal(
      f.authority.gate.admitJob(
        token,
        calculation(f, 'k', { retryOf: second, contentDigest: digest('d') })
      ),
      'job-key-reused'
    );
  });

  test('a delivery handle of an expired job releases its decision slot', () => {
    const f = fixture({
      limits: { maxDecisionsPerGrant: 1 },
      retention: { jobRetentionMs: 1, jobKeyRetentionMs: 1 },
    });
    const token = f.grant(f.a, {
      operations: ['workbook.read', 'workbook.calculate', 'output.deliver'],
    });
    const job = value(f.authority.gate.admitJob(token, calculation(f, 'k'))).job;
    value(f.authority.gate.completeJob(token, job, digest('b')));
    const handle = value(
      f.authority.gate.authorizeDelivery(token, { job, document: f.a.document })
    );
    expectRefusal(
      f.authority.gate.admit(token, { document: f.a.document, operation: 'workbook.read' }),
      'limit-exceeded'
    );
    f.clock.advance(1);
    value(f.authority.sweep());
    expect(f.authority.counters().activeDecisions).toBe(0);
    value(f.authority.gate.admit(token, { document: f.a.document, operation: 'workbook.read' }));
    expectRefusal(f.authority.gate.confirm(handle, 'delivery'), 'decision-released');
  });
});

describe('job refusal counter', () => {
  test('counts every refused job request, whatever check refused it', () => {
    const f = fixture();
    const token = f.grant(f.a, { operations: ['workbook.calculate'] });
    const before = f.authority.counters().jobRefusals;
    expectRefusal(
      f.authority.gate.admitJob(token, calculation(f, 'e', { kind: 'bulk-edit' })),
      'operation-not-granted'
    );
    expectRefusal(f.authority.gate.admitJob(token, calculation(f, '__proto__')), 'invalid-request');
    expectRefusal(f.authority.gate.admitJob('grant_unknown', calculation(f, 'k')), 'unknown-grant');
    value(f.authority.gate.admitJob(token, calculation(f, 'ok')));
    expect(f.authority.counters().jobRefusals - before).toBe(3);
  });
});
