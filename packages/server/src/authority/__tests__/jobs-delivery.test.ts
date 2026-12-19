/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Job identities, retries under the same key, and delivery: denied, cross-tenant, revoked and
// expired before release. Delivery writes to an isolated test sink only.

import { describe, expect, test } from 'bun:test';
import type { AuthorityGate } from '../gate.ts';
import type { AccessDecision } from '../records.ts';
import type { JobRequest } from '../jobs.ts';
import {
  HOUR,
  digest,
  expectRefusal,
  fixture,
  readBoth,
  value,
  type Fixture,
  type TenantFixture,
} from './support.ts';

/** An isolated sink. It releases bytes only after the gate confirms the decision at delivery. */
class TestSink {
  readonly released: Uint8Array[] = [];
  discarded = 0;

  deliver(gate: AuthorityGate, decision: AccessDecision, staged: Uint8Array): boolean {
    const check = gate.confirm(decision, 'delivery');
    if (!check.ok) {
      this.discarded += staged.byteLength;
      return false;
    }
    this.released.push(staged);
    gate.release(decision);
    return true;
  }

  releasedBytes(): number {
    return this.released.reduce((sum, bytes) => sum + bytes.byteLength, 0);
  }
}

function job(t: TenantFixture, key: string, extra: Partial<JobRequest> = {}): JobRequest {
  return {
    key,
    document: t.document,
    kind: 'output',
    contentDigest: digest('c'),
    sources: [t.sources.get('sales')!],
    ...extra,
  };
}

/** A decision that reads the `sales` source: the basis of a job that publishes from it. */
function salesBasis(f: Fixture, t: TenantFixture, token: string) {
  return value(
    f.authority.gate.admit(token, {
      document: t.document,
      operation: 'output.deliver',
      sources: [{ source: t.sources.get('sales')!, operation: 'source.read' }],
    })
  );
}

function completedJob(f: Fixture, t: TenantFixture, token: string, key = 'report-1') {
  const admitted = value(f.authority.gate.admitJob(token, job(t, key)));
  value(f.authority.gate.completeJob(token, admitted.job, digest('f'), salesBasis(f, t, token)));
  return admitted.job;
}

describe('job identities', () => {
  test('the authority mints the job identity, and a retry with the same content gets it again', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const both = [f.a.sources.get('sales')!, f.a.sources.get('costs')!];
    const first = value(f.authority.gate.admitJob(token, job(f.a, 'k1', { sources: both })));
    expect(first.job.startsWith('job_')).toBe(true);
    expect(first.replay).toBe(false);
    const retry = value(
      f.authority.gate.admitJob(token, job(f.a, 'k1', { sources: [...both].reverse() }))
    );
    expect(retry.job).toBe(first.job);
    expect(retry.replay).toBe(true);
    const counters = f.authority.counters();
    expect(counters.jobAdmissions).toBe(1);
    expect(counters.jobReplays).toBe(1);
  });

  test('a reused key with other content is refused and never carries the earlier job', () => {
    const f = fixture();
    const token = f.grant(f.a, {
      ...readBoth(f.a),
      operations: ['workbook.calculate', 'output.deliver'],
    });
    const otherDocument = value(f.authority.registerDocument(f.a.tenant));
    value(f.authority.gate.admitJob(token, job(f.a, 'k1')));
    const variants: Partial<JobRequest>[] = [
      { contentDigest: digest('d') },
      { kind: 'calculation' },
      { sources: [f.a.sources.get('costs')!] },
      { sources: [] },
    ];
    for (const variant of variants) {
      expectRefusal(f.authority.gate.admitJob(token, job(f.a, 'k1', variant)), 'job-key-reused');
    }
    // A key reused for another document is refused before the scope sees the other document.
    expectRefusal(
      f.authority.gate.admitJob(token, job(f.a, 'k1', { document: otherDocument })),
      'document-mismatch'
    );
    // Under a grant for the other file, the same key still cannot name a new job.
    const otherFile = value(
      f.authority.issueGrant({
        tenant: f.a.tenant,
        principal: 'user-2',
        scope: { document: otherDocument, ...readBoth(f.a) } as never,
        expiresAt: f.clock.time + HOUR,
      })
    ).token;
    expectRefusal(
      f.authority.gate.admitJob(otherFile, job(f.a, 'k1', { document: otherDocument })),
      'job-key-reused'
    );
    // Every refused job request counts: the key reuses and the document mismatch.
    expect(f.authority.counters().jobRefusals).toBe(variants.length + 2);
  });

  test('two tenants with the same key get two different jobs', () => {
    const f = fixture();
    const tokenA = f.grant(f.a, readBoth(f.a));
    const tokenB = f.grant(f.b, readBoth(f.b));
    const jobA = value(f.authority.gate.admitJob(tokenA, job(f.a, 'shared-key')));
    const jobB = value(f.authority.gate.admitJob(tokenB, job(f.b, 'shared-key')));
    expect(jobB.job).not.toBe(jobA.job);
    expect(jobB.replay).toBe(false);
    // B cannot complete, cancel or deliver A's job: it does not exist for B.
    expectRefusal(f.authority.gate.completeJob(tokenB, jobA.job, digest('f')), 'job-unknown');
    expectRefusal(f.authority.gate.cancelJob(tokenB, jobA.job), 'job-unknown');
    value(f.authority.gate.completeJob(tokenA, jobA.job, digest('f'), salesBasis(f, f.a, tokenA)));
    expectRefusal(
      f.authority.gate.authorizeDelivery(tokenB, { job: jobA.job, document: f.b.document }),
      'job-unknown'
    );
    expectRefusal(
      f.authority.gate.authorizeDelivery(tokenB, { job: jobA.job, document: f.a.document }),
      'job-unknown'
    );
  });

  test('each job kind needs its document operation and source operation', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    expectRefusal(
      f.authority.gate.admitJob(token, job(f.a, 'e1', { kind: 'bulk-edit' })),
      'operation-not-granted'
    );
    expectRefusal(
      f.authority.gate.admitJob(token, job(f.a, 'r1', { kind: 'refresh' })),
      'source-not-granted'
    );
    expectRefusal(
      f.authority.gate.admitJob(token, job(f.a, 'x1', { sources: [f.b.sources.get('sales')!] })),
      'source-not-granted'
    );
  });

  test('job keys and digests are validated, and jobs per tenant are bounded', () => {
    const f = fixture({ limits: { maxJobsPerTenant: 1 } });
    const token = f.grant(f.a, readBoth(f.a));
    for (const key of ['__proto__', 'constructor', '', 'k'.repeat(129), 'a/b']) {
      expectRefusal(f.authority.gate.admitJob(token, job(f.a, key)), 'invalid-request');
    }
    expectRefusal(
      f.authority.gate.admitJob(token, job(f.a, 'k1', { contentDigest: 'abc' })),
      'invalid-request'
    );
    expectRefusal(
      f.authority.gate.admitJob(token, job(f.a, 'k1', { kind: 'shell' as never })),
      'invalid-request'
    );
    value(f.authority.gate.admitJob(token, job(f.a, 'k1')));
    expectRefusal(f.authority.gate.admitJob(token, job(f.a, 'k2')), 'limit-exceeded');
  });

  test('a finished job does not finish again; a retry sees its final state', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const done = completedJob(f, f.a, token);
    expectRefusal(f.authority.gate.completeJob(token, done, digest('f')), 'job-finished');
    expectRefusal(f.authority.gate.cancelJob(token, done), 'job-finished');
    const cancelled = value(f.authority.gate.admitJob(token, job(f.a, 'k-cancel')));
    expectRefusal(f.authority.gate.completeJob(token, cancelled.job, 'bad'), 'invalid-request');
    value(f.authority.gate.cancelJob(token, cancelled.job));
    const retry = value(f.authority.gate.admitJob(token, job(f.a, 'k-cancel')));
    expect(retry.state).toBe('cancelled');
    expect(retry.replay).toBe(true);
  });

  test('a finished job keeps its identity for the retention window only', () => {
    const f = fixture({ retention: { jobRetentionMs: 1000 } });
    const token = f.grant(f.a, readBoth(f.a));
    const done = completedJob(f, f.a, token);
    const pending = value(f.authority.gate.admitJob(token, job(f.a, 'still-running'))).job;
    f.clock.advance(1000);
    expect(value(f.authority.sweep()).expiredJobs).toBe(1);
    expectRefusal(
      f.authority.gate.authorizeDelivery(token, { job: done, document: f.a.document }),
      'job-expired'
    );
    value(f.authority.gate.cancelJob(token, pending));
  });
});

describe('delivery', () => {
  test('an authorized delivery releases the staged bytes once', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const done = completedJob(f, f.a, token);
    const decision = value(
      f.authority.gate.authorizeDelivery(token, { job: done, document: f.a.document })
    );
    expect(decision.job).toBe(done);
    expect(decision.operation).toBe('output.deliver');
    const sink = new TestSink();
    expect(sink.deliver(f.authority.gate, decision, new Uint8Array(41))).toBe(true);
    expect(sink.releasedBytes()).toBe(41);
    // The decision was released after use, so the same handle cannot deliver again.
    expect(sink.deliver(f.authority.gate, decision, new Uint8Array(41))).toBe(false);
    expect(sink.releasedBytes()).toBe(41);
  });

  test('a recipient without delivery or source read permission is denied', () => {
    const f = fixture();
    const runner = f.grant(f.a, readBoth(f.a));
    const done = completedJob(f, f.a, runner);
    const noDeliver = f.grant(f.a, { ...readBoth(f.a), operations: ['workbook.read'] });
    const noSource = f.grant(f.a, { operations: ['output.deliver'], sources: [] });
    expectRefusal(
      f.authority.gate.authorizeDelivery(noDeliver, { job: done, document: f.a.document }),
      'operation-not-granted'
    );
    expectRefusal(
      f.authority.gate.authorizeDelivery(noSource, { job: done, document: f.a.document }),
      'source-not-granted'
    );
    const counters = f.authority.counters();
    expect(counters.deliveryChecks).toBe(2);
    expect(counters.deliveryDenials).toBe(2);
  });

  test('delivery needs a completed job of the named document', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const pending = value(f.authority.gate.admitJob(token, job(f.a, 'pending'))).job;
    expectRefusal(
      f.authority.gate.authorizeDelivery(token, { job: pending, document: f.a.document }),
      'job-not-completed'
    );
    const done = completedJob(f, f.a, token, 'done');
    expectRefusal(
      f.authority.gate.authorizeDelivery(token, { job: done, document: f.b.document }),
      'document-mismatch'
    );
    expectRefusal(
      f.authority.gate.authorizeDelivery(token, {
        job: 'job_forged' as never,
        document: f.a.document,
      }),
      'job-unknown'
    );
    expectRefusal(f.authority.gate.authorizeDelivery(token, null as never), 'invalid-request');
  });

  test('revocation after staging and before delivery releases zero bytes', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const done = completedJob(f, f.a, token);
    const decision = value(
      f.authority.gate.authorizeDelivery(token, { job: done, document: f.a.document })
    );
    value(f.authority.gate.confirm(decision, 'staging'));
    f.authority.revokeGrant(token);
    const sink = new TestSink();
    expect(sink.deliver(f.authority.gate, decision, new Uint8Array(20))).toBe(false);
    expect(sink.releasedBytes()).toBe(0);
    expect(sink.discarded).toBe(20);
    expect(f.authority.counters().activeDecisions).toBe(0);
  });

  test('expiry after staging and before delivery releases zero bytes', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a), HOUR);
    const done = completedJob(f, f.a, token);
    const decision = value(
      f.authority.gate.authorizeDelivery(token, { job: done, document: f.a.document })
    );
    value(f.authority.gate.confirm(decision, 'staging'));
    f.clock.advance(HOUR);
    const sink = new TestSink();
    expect(sink.deliver(f.authority.gate, decision, new Uint8Array(21))).toBe(false);
    expect(sink.releasedBytes()).toBe(0);
  });

  test('a scope change that removes a job source blocks delivery of that job', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const done = completedJob(f, f.a, token);
    const decision = value(
      f.authority.gate.authorizeDelivery(token, { job: done, document: f.a.document })
    );
    value(
      f.authority.changeScope(token, {
        document: f.a.document,
        operations: ['output.deliver'],
        sources: [{ source: f.a.sources.get('costs')!, operations: ['source.read'] }],
      })
    );
    const sink = new TestSink();
    expect(sink.deliver(f.authority.gate, decision, new Uint8Array(8))).toBe(false);
    expect(sink.releasedBytes()).toBe(0);
  });
});
