/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Publication from a superseded snapshot version is refused, and a job publishes only with a
// basis that the authority checks again at publication. These tests do not stage or switch a
// replacement version: that belongs to task 1.2.

import { describe, expect, test } from 'bun:test';
import type { HostAuthority } from '../authority.ts';
import type { AccessDecision } from '../records.ts';
import { RESYNC_REQUIRED, type AuthorityStage } from '../types.ts';
import {
  HOUR,
  digest,
  expectRefusal,
  fixture,
  readBoth,
  snapshotInput,
  value,
  type Fixture,
  type TenantFixture,
} from './support.ts';

function readSales(f: Fixture, t: TenantFixture, token: string, operation = 'output.deliver') {
  return value(
    f.authority.gate.admit(token, {
      document: t.document,
      operation: operation as 'output.deliver',
      sources: [{ source: t.sources.get('sales')!, operation: 'source.read' }],
    })
  );
}

function outputJob(f: Fixture, token: string, key = 'out-1') {
  return value(
    f.authority.gate.admitJob(token, {
      key,
      document: f.a.document,
      kind: 'output',
      contentDigest: digest('c'),
      sources: [f.a.sources.get('sales')!],
    })
  ).job;
}

/** Publishes when the check at `stage` accepts. Gives whether the stale result went out. */
function publishAfterCheck(
  authority: HostAuthority,
  decision: AccessDecision,
  stage: AuthorityStage
) {
  return authority.gate.confirm(decision, stage).ok;
}

describe('stale publication', () => {
  test('delivery checks the original input versions even after the job releases its pins', () => {
    const f = fixture();
    const { gate } = f.authority;
    const token = f.grant(f.a, readBoth(f.a));
    const job = outputJob(f, token);
    const basis = readSales(f, f.a, token);
    value(gate.completeJob(token, job, digest('f'), basis));
    gate.release(basis);
    const delivery = () => value(gate.authorizeDelivery(token, { job, document: f.a.document }));
    const handle = delivery();
    expect(f.authority.counters().activeReferences).toBe(0);
    expect(value(gate.confirm(handle, 'delivery')).snapshotsCurrent).toBe(true);
    value(f.authority.publishSnapshot(f.a.tenant, f.a.sources.get('costs')!, snapshotInput('2')));
    expect(value(gate.confirm(handle, 'delivery')).snapshotsCurrent).toBe(true);
    value(f.authority.publishSnapshot(f.a.tenant, f.a.sources.get('sales')!, snapshotInput('2')));
    expect(value(gate.confirm(handle, 'delivery')).snapshotsCurrent).toBe(false);
    const retry = delivery();
    expect(value(gate.confirm(retry, 'delivery')).snapshotsCurrent).toBe(false);
    gate.release(retry);
    expectRefusal(gate.confirm(handle, 'publication'), 'snapshot-superseded');
    expectRefusal(gate.confirm(handle, 'delivery'), 'decision-released');
    expect(f.authority.counters().activeDecisions).toBe(0);
  });

  test('a decision from a superseded version is refused at publication only', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const decision = readSales(f, f.a, token);
    value(f.authority.publishSnapshot(f.a.tenant, f.a.sources.get('sales')!, snapshotInput('2')));
    for (const stage of ['admission', 'staging', 'execution'] as const) {
      expect(value(f.authority.gate.confirm(decision, stage)).snapshotsCurrent).toBe(false);
    }
    const before = f.authority.counters();
    expectRefusal(f.authority.gate.confirm(decision, 'publication'), 'snapshot-superseded');
    const after = f.authority.counters();
    expect(RESYNC_REQUIRED).toContain('snapshot-superseded');
    expect(after.resyncRefusals - before.resyncRefusals).toBe(1);
    // The refusal released the decision and its reference.
    expect(after.activeReferences).toBe(0);
    expectRefusal(f.authority.gate.confirm(decision, 'execution'), 'decision-released');
  });

  test('negative control: a publisher that checks an earlier stage publishes the stale result', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const stale = readSales(f, f.a, token);
    const staleToo = readSales(f, f.a, token);
    value(f.authority.publishSnapshot(f.a.tenant, f.a.sources.get('sales')!, snapshotInput('2')));
    expect(publishAfterCheck(f.authority, stale, 'execution')).toBe(true);
    expect(publishAfterCheck(f.authority, staleToo, 'publication')).toBe(false);
  });

  test('a decision from the current version publishes, and a change of another source is no matter', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const decision = readSales(f, f.a, token);
    value(f.authority.publishSnapshot(f.a.tenant, f.a.sources.get('costs')!, snapshotInput('2')));
    value(f.authority.publishSnapshot(f.b.tenant, f.b.sources.get('sales')!, snapshotInput('2')));
    expect(value(f.authority.gate.confirm(decision, 'publication')).snapshotsCurrent).toBe(true);
  });
});

describe('job publication basis', () => {
  test('a job with sources completes only with a basis that covers it', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const tokenB = f.grant(f.b, readBoth(f.b));
    const job = outputJob(f, token);
    const otherDocument = value(f.authority.registerDocument(f.a.tenant));
    const otherGrant = f.grant(f.a, { ...readBoth(f.a), document: otherDocument });
    const readsCosts = value(
      f.authority.gate.admit(token, {
        document: f.a.document,
        operation: 'output.deliver',
        sources: [{ source: f.a.sources.get('costs')!, operation: 'source.read' }],
      })
    );
    const bad: unknown[] = [
      undefined,
      null,
      { ...readSales(f, f.a, token) },
      readSales(f, f.b, tokenB),
      value(
        f.authority.gate.admit(otherGrant, {
          document: otherDocument,
          operation: 'output.deliver',
          sources: [{ source: f.a.sources.get('sales')!, operation: 'source.read' }],
        })
      ),
      readsCosts,
    ];
    for (const basis of bad) {
      expectRefusal(
        f.authority.gate.completeJob(token, job, digest('f'), basis as AccessDecision),
        'basis-mismatch'
      );
    }
    const done = value(
      f.authority.gate.completeJob(token, job, digest('f'), readSales(f, f.a, token))
    );
    expect(done.state).toBe('completed');
  });

  test('a job does not publish from a superseded version; it stays admitted', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const job = outputJob(f, token);
    const basis = readSales(f, f.a, token);
    value(f.authority.publishSnapshot(f.a.tenant, f.a.sources.get('sales')!, snapshotInput('2')));
    expectRefusal(
      f.authority.gate.completeJob(token, job, digest('f'), basis),
      'snapshot-superseded'
    );
    expectRefusal(
      f.authority.gate.authorizeDelivery(token, { job, document: f.a.document }),
      'job-not-completed'
    );
    // The caller resynchronizes: a new basis reads the current version. No replacement is staged here.
    const fresh = readSales(f, f.a, token);
    expect(fresh.snapshots[0].version).toBe(2);
    expect(value(f.authority.gate.completeJob(token, job, digest('f'), fresh)).state).toBe(
      'completed'
    );
  });

  test('publication checks the authority of the basis again', () => {
    const f = fixture();
    const runner = f.grant(f.a, readBoth(f.a));
    const reader = f.grant(f.a, readBoth(f.a), 1000);
    const job = outputJob(f, runner);
    const revokedBasis = readSales(f, f.a, reader);
    f.authority.revokeGrant(reader);
    expectRefusal(f.authority.gate.completeJob(runner, job, digest('f'), revokedBasis), 'revoked');
    const reader2 = f.grant(f.a, readBoth(f.a), 1000);
    const expiringBasis = readSales(f, f.a, reader2);
    f.clock.advance(1000);
    expectRefusal(f.authority.gate.completeJob(runner, job, digest('f'), expiringBasis), 'expired');
    // A source disposed during the run removes it from every scope: no publication from it.
    const narrowed = readSales(f, f.a, runner);
    value(f.authority.disposeSource(f.a.tenant, f.a.sources.get('sales')!));
    expectRefusal(
      f.authority.gate.completeJob(runner, job, digest('f'), narrowed),
      'source-not-granted'
    );
    expect(f.authority.counters().activeReferences).toBe(0);
  });

  test('a refresh job publishes with a refresh basis, which pins nothing', () => {
    const f = fixture();
    const sales = f.a.sources.get('sales')!;
    const token = f.grant(
      f.a,
      {
        operations: ['workbook.calculate'],
        sources: [{ source: sales, operations: ['source.refresh'] }],
      },
      HOUR
    );
    const job = value(
      f.authority.gate.admitJob(token, {
        key: 'refresh-1',
        document: f.a.document,
        kind: 'refresh',
        contentDigest: digest('c'),
        sources: [sales],
      })
    ).job;
    const basis = value(
      f.authority.gate.admit(token, {
        document: f.a.document,
        operation: 'workbook.calculate',
        sources: [{ source: sales, operation: 'source.refresh' }],
      })
    );
    expect(value(f.authority.gate.completeJob(token, job, digest('f'), basis)).state).toBe(
      'completed'
    );
  });

  test('a job without sources needs no basis', () => {
    const f = fixture();
    const token = f.grant(f.a, { operations: ['workbook.calculate'] });
    const job = value(
      f.authority.gate.admitJob(token, {
        key: 'plain',
        document: f.a.document,
        kind: 'calculation',
        contentDigest: digest('c'),
      })
    ).job;
    expect(value(f.authority.gate.completeJob(token, job, digest('f'))).state).toBe('completed');
  });
});

describe('exact publication basis', () => {
  test('a delivery handle of another job is never a basis, even with no pins', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const first = outputJob(f, token, 'out-1');
    value(f.authority.gate.completeJob(token, first, digest('e'), readSales(f, f.a, token)));
    const handle = value(
      f.authority.gate.authorizeDelivery(token, { job: first, document: f.a.document })
    );
    expect(handle.snapshots).toEqual([]);
    const second = outputJob(f, token, 'out-2');
    value(f.authority.publishSnapshot(f.a.tenant, f.a.sources.get('sales')!, snapshotInput('2')));
    expectRefusal(
      f.authority.gate.completeJob(token, second, digest('e'), handle),
      'basis-mismatch'
    );
  });

  test('the basis reads exactly the job sources with the job document operation', () => {
    const f = fixture();
    const token = f.grant(f.a, {
      ...readBoth(f.a),
      operations: ['workbook.read', 'workbook.calculate', 'output.deliver'],
    });
    const job = outputJob(f, token);
    const both = value(
      f.authority.gate.admit(token, {
        document: f.a.document,
        operation: 'output.deliver',
        sources: [
          { source: f.a.sources.get('sales')!, operation: 'source.read' },
          { source: f.a.sources.get('costs')!, operation: 'source.read' },
        ],
      })
    );
    expectRefusal(f.authority.gate.completeJob(token, job, digest('a'), both), 'basis-mismatch');
    // The same read under another document operation is not the job's read.
    const otherOperation = readSales(f, f.a, token, 'workbook.calculate');
    expectRefusal(
      f.authority.gate.completeJob(token, job, digest('a'), otherOperation),
      'basis-mismatch'
    );
    // A recipient that reads only one source cannot receive output from a two-source basis.
    const recipient = f.grant(f.a, {
      operations: ['output.deliver'],
      sources: [{ source: f.a.sources.get('sales')!, operations: ['source.read'] }],
    });
    expectRefusal(
      f.authority.gate.authorizeDelivery(recipient, { job, document: f.a.document }),
      'job-not-completed'
    );
  });

  test('a released basis refuses with decision-released, and a completed job keeps its inputs', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const job = outputJob(f, token);
    const released = readSales(f, f.a, token);
    f.authority.gate.release(released);
    expectRefusal(
      f.authority.gate.completeJob(token, job, digest('a'), released),
      'decision-released'
    );
    const basis = readSales(f, f.a, token);
    const done = value(f.authority.gate.completeJob(token, job, digest('a'), basis));
    expect(done.inputs).toEqual(basis.snapshots);
    expect(Object.isFrozen(done.inputs)).toBe(true);
  });
});

describe('basis guards that the pin set cannot show', () => {
  test('a delivery handle is refused for a job with no sources, where no pin is expected', () => {
    const f = fixture();
    const token = f.grant(f.a, { operations: ['output.deliver'] });
    const plain = (key: string) =>
      value(
        f.authority.gate.admitJob(token, {
          key,
          document: f.a.document,
          kind: 'output',
          contentDigest: digest('c'),
        })
      ).job;
    const first = plain('plain-1');
    value(f.authority.gate.completeJob(token, first, digest('f')));
    const handle = value(
      f.authority.gate.authorizeDelivery(token, { job: first, document: f.a.document })
    );
    expectRefusal(
      f.authority.gate.completeJob(token, plain('plain-2'), digest('f'), handle),
      'basis-mismatch'
    );
  });

  test('a refresh basis for more sources than the job is refused, though it pins nothing', () => {
    const f = fixture();
    const sales = f.a.sources.get('sales')!;
    const costs = f.a.sources.get('costs')!;
    const token = f.grant(f.a, {
      operations: ['workbook.calculate'],
      sources: [
        { source: sales, operations: ['source.refresh'] },
        { source: costs, operations: ['source.refresh'] },
      ],
    });
    const job = value(
      f.authority.gate.admitJob(token, {
        key: 'refresh-1',
        document: f.a.document,
        kind: 'refresh',
        contentDigest: digest('c'),
        sources: [sales],
      })
    ).job;
    const both = value(
      f.authority.gate.admit(token, {
        document: f.a.document,
        operation: 'workbook.calculate',
        sources: [
          { source: sales, operation: 'source.refresh' },
          { source: costs, operation: 'source.refresh' },
        ],
      })
    );
    expectRefusal(f.authority.gate.completeJob(token, job, digest('f'), both), 'basis-mismatch');
  });
});
