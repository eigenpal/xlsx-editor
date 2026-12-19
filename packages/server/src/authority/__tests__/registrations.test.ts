/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Finite caps and explicit disposal of host registrations: tenants, documents, sources and
// snapshot versions. A long-lived host stays inside its caps when it disposes what it registered.

import { describe, expect, test } from 'bun:test';
import { HOUR, digest, expectRefusal, fixture, readBoth, snapshotInput, value } from './support.ts';

describe('registration caps', () => {
  test('a repeated generator value cannot revive a disposed source or a forgotten token', () => {
    let serial = 0;
    let repeat = false;
    const f = fixture({ random: () => (repeat ? 'repeat' : 'r' + ++serial) });
    const { authority, a } = f;
    repeat = true;
    const first = value(authority.registerSource(a.tenant));
    value(authority.publishSnapshot(a.tenant, first, snapshotInput('1')));
    const request = { document: a.document, operation: 'workbook.read' as const };
    const old = f.grant(a, {});
    expect(authority.revokeGrant(old)).toBe(true);
    f.clock.advance(2 * HOUR);
    value(authority.sweep());
    value(authority.disposeSource(a.tenant, first));
    const next = value(authority.registerSource(a.tenant));
    value(authority.publishSnapshot(a.tenant, next, snapshotInput('2')));
    const token = f.grant(a, {});
    expect(next).not.toBe(first);
    expect(token).not.toBe(old);
    expectRefusal(authority.gate.admit(old, request), 'unknown-grant');
    const fresh = value(authority.gate.admit(token, request));
    authority.gate.release(fresh);
  });

  test('the number of tenants is bounded, and disposal frees a slot', () => {
    const f = fixture({ limits: { maxTenants: 3 } });
    value(f.authority.registerDocument('tenant-c'));
    expectRefusal(f.authority.registerDocument('tenant-d'), 'limit-exceeded');
    expectRefusal(f.authority.registerSource('tenant-d'), 'limit-exceeded');
    // A tenant that already holds a slot can still register.
    value(f.authority.registerDocument(f.a.tenant));
    value(f.authority.disposeTenant('tenant-c'));
    value(f.authority.registerDocument('tenant-d'));
  });

  test('documents and sources per tenant are bounded, and disposal frees a slot', () => {
    const f = fixture({ limits: { maxDocumentsPerTenant: 2, maxSourcesPerTenant: 2 } });
    const second = value(f.authority.registerDocument(f.a.tenant));
    expectRefusal(f.authority.registerDocument(f.a.tenant), 'limit-exceeded');
    expectRefusal(f.authority.registerSource(f.a.tenant), 'limit-exceeded');
    // The caps are per tenant: the other tenant is not affected by tenant A.
    value(f.authority.registerDocument(f.b.tenant));
    value(f.authority.disposeDocument(f.a.tenant, second));
    value(f.authority.registerDocument(f.a.tenant));
    value(f.authority.disposeSource(f.a.tenant, f.a.sources.get('costs')!));
    value(f.authority.registerSource(f.a.tenant));
  });

  test('a host that registers and disposes in a loop stays inside its caps', () => {
    const f = fixture({
      limits: { maxTenants: 3, maxDocumentsPerTenant: 1, maxSourcesPerTenant: 2 },
    });
    for (let i = 0; i < 500; i += 1) {
      const tenant = `cycle-${i}`;
      const document = value(f.authority.registerDocument(tenant));
      const source = value(f.authority.registerSource(tenant));
      value(f.authority.publishSnapshot(tenant, source, snapshotInput('c')));
      value(
        f.authority.issueGrant({
          tenant,
          principal: 'user-1',
          scope: { document, operations: ['workbook.read'] },
          expiresAt: f.clock.time + HOUR,
        })
      );
      value(f.authority.disposeTenant(tenant));
    }
    expect(f.authority.counters().disposals).toBe(500);
    // Negative control: without disposal the next new tenant is refused at once.
    value(f.authority.registerDocument('kept'));
    expectRefusal(f.authority.registerDocument('one-more'), 'limit-exceeded');
  });
});

describe('disposeDocument', () => {
  test('ends and forgets the grants of the document and expires its jobs', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const otherDocument = value(f.authority.registerDocument(f.a.tenant));
    const other = f.grant(f.a, { document: otherDocument, operations: ['workbook.read'] });
    value(
      f.authority.gate.admit(token, {
        document: f.a.document,
        operation: 'workbook.calculate',
        sources: [{ source: f.a.sources.get('sales')!, operation: 'source.read' }],
      })
    );
    const job = value(
      f.authority.gate.admitJob(token, {
        key: 'k1',
        document: f.a.document,
        kind: 'calculation',
        contentDigest: digest('c'),
      })
    ).job;
    const report = value(f.authority.disposeDocument(f.a.tenant, f.a.document));
    expect(report.endedGrants).toBe(1);
    expect(report.removedJobs).toBe(1);
    expect(f.authority.counters().activeReferences).toBe(0);
    expectRefusal(
      f.authority.gate.admit(token, { document: f.a.document, operation: 'workbook.read' }),
      'unknown-grant'
    );
    // The job identity gives `job-expired`: the caller resynchronizes and finds no document.
    expectRefusal(f.authority.gate.cancelJob(other, job), 'job-expired');
    // A new grant cannot name the disposed document.
    expectRefusal(
      f.authority.issueGrant({
        tenant: f.a.tenant,
        principal: 'user-1',
        scope: { document: f.a.document, operations: ['workbook.read'] },
        expiresAt: f.clock.time + HOUR,
      }),
      'tenant-mismatch'
    );
    // The grant of the other document is not affected.
    value(f.authority.gate.admit(other, { document: otherDocument, operation: 'workbook.read' }));
  });

  test('negative control: a tenant cannot dispose another tenant document', () => {
    const f = fixture();
    const tokenA = f.grant(f.a, {});
    expectRefusal(f.authority.disposeDocument(f.b.tenant, f.a.document), 'document-mismatch');
    expectRefusal(
      f.authority.disposeDocument(f.a.tenant, 'doc_unknown' as never),
      'document-mismatch'
    );
    value(f.authority.gate.admit(tokenA, { document: f.a.document, operation: 'workbook.read' }));
    expect(f.authority.counters().disposals).toBe(0);
    value(f.authority.disposeDocument(f.a.tenant, f.a.document));
    expectRefusal(f.authority.disposeDocument(f.a.tenant, f.a.document), 'document-mismatch');
  });
});

describe('disposeSource', () => {
  test('narrows each grant that names the source, then removes every version', () => {
    const f = fixture();
    const sales = f.a.sources.get('sales')!;
    value(f.authority.publishSnapshot(f.a.tenant, sales, snapshotInput('2')));
    const token = f.grant(f.a, readBoth(f.a));
    const readsSales = value(
      f.authority.gate.admit(token, {
        document: f.a.document,
        operation: 'workbook.calculate',
        sources: [{ source: sales, operation: 'source.read' }],
      })
    );
    const readsCosts = value(
      f.authority.gate.admit(token, {
        document: f.a.document,
        operation: 'workbook.calculate',
        sources: [{ source: f.a.sources.get('costs')!, operation: 'source.read' }],
      })
    );
    const report = value(f.authority.disposeSource(f.a.tenant, sales));
    expect(report).toMatchObject({ narrowedGrants: 1, removedSources: 1, removedVersions: 2 });
    expectRefusal(f.authority.gate.confirm(readsSales, 'execution'), 'source-not-granted');
    expect(value(f.authority.gate.confirm(readsCosts, 'execution')).grantRevision).toBe(2);
    expect(f.authority.counters().activeReferences).toBe(1);
    expectRefusal(
      f.authority.publishSnapshot(f.a.tenant, sales, snapshotInput('3')),
      'source-not-granted'
    );
    expectRefusal(f.authority.disposeSource(f.a.tenant, sales), 'source-not-granted');
    // Another tenant cannot dispose tenant B's source.
    expectRefusal(
      f.authority.disposeSource(f.a.tenant, f.b.sources.get('sales')!),
      'source-not-granted'
    );
  });
});

describe('disposeTenant', () => {
  test('removes every record of the tenant and leaves the other tenant intact', () => {
    const f = fixture();
    const tokenA = f.grant(f.a, readBoth(f.a));
    const tokenB = f.grant(f.b, readBoth(f.b));
    const decisionB = value(
      f.authority.gate.admit(tokenB, {
        document: f.b.document,
        operation: 'workbook.calculate',
        sources: [{ source: f.b.sources.get('sales')!, operation: 'source.read' }],
      })
    );
    value(
      f.authority.gate.admit(tokenA, {
        document: f.a.document,
        operation: 'workbook.calculate',
        sources: [{ source: f.a.sources.get('sales')!, operation: 'source.read' }],
      })
    );
    const report = value(f.authority.disposeTenant(f.a.tenant));
    expect(report).toMatchObject({
      endedGrants: 1,
      removedDocuments: 1,
      removedSources: 2,
      removedVersions: 2,
    });
    expect(f.authority.counters().activeReferences).toBe(1);
    expectRefusal(
      f.authority.gate.admit(tokenA, { document: f.a.document, operation: 'workbook.read' }),
      'unknown-grant'
    );
    expectRefusal(f.authority.disposeTenant(f.a.tenant), 'tenant-mismatch');
    value(f.authority.gate.confirm(decisionB, 'publication'));
    // The tenant name can register again, as a new tenant with new identities.
    expect(value(f.authority.registerDocument(f.a.tenant))).not.toBe(f.a.document);
  });
});

describe('jobs of a disposed source', () => {
  test('are cancelled, expire on schedule and free their slot', () => {
    const f = fixture({
      limits: { maxJobsPerTenant: 1 },
      retention: { jobRetentionMs: 1, jobKeyRetentionMs: 1 },
    });
    const token = f.grant(f.a, readBoth(f.a));
    const sales = f.a.sources.get('sales')!;
    const job = value(
      f.authority.gate.admitJob(token, {
        key: 'out-1',
        document: f.a.document,
        kind: 'output',
        contentDigest: digest('a'),
        sources: [sales],
      })
    ).job;
    expect(value(f.authority.disposeSource(f.a.tenant, sales)).cancelledJobs).toBe(1);
    expectRefusal(f.authority.gate.cancelJob(token, job), 'job-finished');
    f.clock.advance(1);
    expect(value(f.authority.sweep()).expiredJobs).toBe(1);
    f.clock.advance(1);
    expect(value(f.authority.sweep()).forgottenJobKeys).toBe(1);
    value(
      f.authority.gate.admitJob(token, {
        key: 'out-2',
        document: f.a.document,
        kind: 'output',
        contentDigest: digest('b'),
        sources: [f.a.sources.get('costs')!],
      })
    );
  });

  test('only the owner can cancel after its grant lost a job source', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const sales = f.a.sources.get('sales')!;
    const outputJob = (key: string) =>
      value(
        f.authority.gate.admitJob(token, {
          key,
          document: f.a.document,
          kind: 'output',
          contentDigest: digest('a'),
          sources: [sales],
        })
      ).job;
    const secondPrincipal = (sources: { source: typeof sales; operations: ['source.read'] }[]) =>
      value(
        f.authority.issueGrant({
          tenant: f.a.tenant,
          principal: 'user-2',
          scope: { document: f.a.document, operations: ['output.deliver'], sources },
          expiresAt: f.clock.time + HOUR,
        })
      ).token;
    const first = outputJob('out-1');
    // Another principal with the same document operation but other sources cannot cancel it.
    const disjoint = secondPrincipal([
      { source: f.a.sources.get('costs')!, operations: ['source.read'] },
    ]);
    expectRefusal(f.authority.gate.cancelJob(disjoint, first), 'source-not-granted');
    const retry = value(
      f.authority.gate.admitJob(token, {
        key: 'out-1',
        document: f.a.document,
        kind: 'output',
        contentDigest: digest('a'),
        sources: [sales],
        retryOf: first,
      })
    );
    expect(retry.state).toBe('admitted');
    // Another principal with full access to the job can cancel it.
    const second = outputJob('out-2');
    const full = secondPrincipal([{ source: sales, operations: ['source.read'] }]);
    expect(value(f.authority.gate.cancelJob(full, second)).state).toBe('cancelled');
    // The owner keeps cancellation after its own grant loses the source.
    value(
      f.authority.changeScope(token, { document: f.a.document, operations: ['output.deliver'] })
    );
    expectRefusal(f.authority.gate.completeJob(token, first, digest('f')), 'source-not-granted');
    expect(value(f.authority.gate.cancelJob(token, first)).state).toBe('cancelled');
    // Negative control: even the owner needs the job's document operation.
    const third = value(
      f.authority.gate.admitJob(token, {
        key: 'out-3',
        document: f.a.document,
        kind: 'output',
        contentDigest: digest('b'),
      })
    ).job;
    value(
      f.authority.changeScope(token, { document: f.a.document, operations: ['workbook.read'] })
    );
    expectRefusal(f.authority.gate.cancelJob(token, third), 'operation-not-granted');
  });
});
