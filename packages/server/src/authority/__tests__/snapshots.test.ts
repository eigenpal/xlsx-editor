/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Versioned snapshot descriptors: immutable versions, pinned references, retention, and tenant
// isolation of sources with the same host label.

import { describe, expect, test } from 'bun:test';
import type { SnapshotInput } from '../snapshots.ts';
import { digest, expectRefusal, fixture, readBoth, snapshotInput, value } from './support.ts';

describe('snapshot versions', () => {
  test('each publication is the next immutable version of its source', () => {
    const f = fixture();
    const sales = f.a.sources.get('sales')!;
    const first = f.a.snapshots.get('sales')!;
    const second = value(f.authority.publishSnapshot(f.a.tenant, sales, snapshotInput('2', 5)));
    expect(first.version).toBe(1);
    expect(second.version).toBe(2);
    expect(second.snapshot).not.toBe(first.snapshot);
    expect(second.source).toBe(sales);
    expect(Object.isFrozen(second)).toBe(true);
    expect(Object.isFrozen(second.columns)).toBe(true);
    expect(Object.isFrozen(second.columns[0])).toBe(true);
    // Another source of the same tenant keeps its own version sequence.
    expect(
      value(f.authority.publishSnapshot(f.a.tenant, f.a.sources.get('costs')!, snapshotInput('3')))
        .version
    ).toBe(2);
  });

  test('a host input that changes after publication changes nothing', () => {
    const f = fixture();
    const input = {
      columns: [{ id: 'amount', type: 'number' as const }],
      rowCount: 1,
      digest: digest('e'),
    };
    const info = value(f.authority.publishSnapshot(f.a.tenant, f.a.sources.get('sales')!, input));
    input.columns.push({ id: 'secret', type: 'number' });
    input.rowCount = 9;
    expect(info.columns.map((c) => c.id)).toEqual(['amount']);
    expect(info.rowCount).toBe(1);
  });

  test('a descriptor holds identity and shape only, and is validated before it is kept', () => {
    const f = fixture({ limits: { maxColumnsPerSnapshot: 2, maxRowsPerSnapshot: 10 } });
    const sales = f.a.sources.get('sales')!;
    const base = snapshotInput('4');
    const bad: unknown[] = [
      null,
      { ...base, digest: 'not-a-digest' },
      { ...base, digest: digest('A') },
      { ...base, rowCount: -1 },
      { ...base, rowCount: 1.5 },
      { ...base, rowCount: 11 },
      { ...base, columns: [] },
      {
        ...base,
        columns: [
          { id: 'a', type: 'number' },
          { id: 'b', type: 'number' },
          { id: 'c', type: 'number' },
        ],
      },
      {
        ...base,
        columns: [
          { id: 'a', type: 'number' },
          { id: 'a', type: 'text' },
        ],
      },
      { ...base, columns: [{ id: '__proto__', type: 'number' }] },
      { ...base, columns: [{ id: 'a', type: 'blob' }] },
      { ...base, columns: [{ id: 'a', type: 'number', unit: 'x'.repeat(33) }] },
      { ...base, columns: [{ id: 'a', type: 'number', unit: 'a\u0000b' }] },
    ];
    for (const input of bad) {
      expectRefusal(
        f.authority.publishSnapshot(f.a.tenant, sales, input as SnapshotInput),
        'invalid-request'
      );
    }
    // Extra fields, such as a location or a credential, are not copied.
    const info = value(
      f.authority.publishSnapshot(f.a.tenant, sales, {
        ...base,
        location: 'synthetic://hidden',
        credential: 'synthetic-secret',
      } as SnapshotInput)
    );
    expect(JSON.stringify(info)).not.toContain('synthetic');
  });

  test('the number of retained versions per source is bounded', () => {
    const f = fixture({ limits: { maxVersionsPerSource: 2 } });
    const sales = f.a.sources.get('sales')!;
    value(f.authority.publishSnapshot(f.a.tenant, sales, snapshotInput('5')));
    expectRefusal(
      f.authority.publishSnapshot(f.a.tenant, sales, snapshotInput('6')),
      'limit-exceeded'
    );
  });
});

describe('snapshot references and retention', () => {
  test('a decision pins the version it admitted, and reports a newer version', () => {
    const f = fixture();
    const sales = f.a.sources.get('sales')!;
    const token = f.grant(f.a, readBoth(f.a));
    const request = {
      document: f.a.document,
      operation: 'workbook.calculate' as const,
      sources: [{ source: sales, operation: 'source.read' as const }],
    };
    const decision = value(f.authority.gate.admit(token, request));
    expect(decision.snapshots).toEqual([
      {
        source: sales,
        snapshot: f.a.snapshots.get('sales')!.snapshot,
        version: 1,
        digest: digest('a'),
      },
    ]);
    expect(value(f.authority.gate.confirm(decision, 'execution')).snapshotsCurrent).toBe(true);
    value(f.authority.publishSnapshot(f.a.tenant, sales, snapshotInput('7')));
    // Before publication, the pinned version stays readable and the check reports it as old.
    const confirmed = value(f.authority.gate.confirm(decision, 'execution'));
    expect(confirmed.snapshotsCurrent).toBe(false);
    // Publication from a version that is known to be superseded is refused.
    expectRefusal(f.authority.gate.confirm(decision, 'publication'), 'snapshot-superseded');
    // A new admission reads the latest version.
    expect(value(f.authority.gate.admit(token, request)).snapshots[0].version).toBe(2);
  });

  test('a pinned version is never retired; an unpinned one is retired after the window', () => {
    const f = fixture({
      retention: { snapshotRecoveryWindowMs: 1000, retainSupersededVersions: 1 },
    });
    const sales = f.a.sources.get('sales')!;
    const v1 = f.a.snapshots.get('sales')!.snapshot;
    const token = f.grant(f.a, readBoth(f.a));
    const pinned = value(
      f.authority.gate.admit(token, {
        document: f.a.document,
        operation: 'workbook.calculate',
        sources: [{ source: sales, operation: 'source.read', snapshot: v1 }],
      })
    );
    value(f.authority.publishSnapshot(f.a.tenant, sales, snapshotInput('8')));
    f.clock.advance(1000);
    expect(value(f.authority.sweep()).retiredSnapshots).toBe(0);
    value(f.authority.gate.confirm(pinned, 'execution'));
    f.authority.gate.release(pinned);
    expect(f.authority.counters().activeReferences).toBe(0);
    expect(value(f.authority.sweep()).retiredSnapshots).toBe(1);
    expectRefusal(
      f.authority.gate.admit(token, {
        document: f.a.document,
        operation: 'workbook.calculate',
        sources: [{ source: sales, operation: 'source.read', snapshot: v1 }],
      }),
      'snapshot-unknown'
    );
  });

  test('inside the window, only the retained count of superseded versions stays readable', () => {
    const f = fixture({
      retention: { snapshotRecoveryWindowMs: 10_000, retainSupersededVersions: 1 },
    });
    const sales = f.a.sources.get('sales')!;
    value(f.authority.publishSnapshot(f.a.tenant, sales, snapshotInput('9')));
    value(f.authority.publishSnapshot(f.a.tenant, sales, snapshotInput('a')));
    // Versions 1 and 2 are superseded; only version 2 is inside the retained count.
    expect(value(f.authority.sweep()).retiredSnapshots).toBe(1);
    expect(value(f.authority.sweep()).retiredSnapshots).toBe(0);
  });
});

describe('two tenants with the same source labels', () => {
  test('a tenant cannot read, pin or publish to the other tenant source', () => {
    const f = fixture();
    const tokenB = f.grant(f.b, readBoth(f.b));
    const salesA = f.a.sources.get('sales')!;
    const salesB = f.b.sources.get('sales')!;
    expect(salesA).not.toBe(salesB);
    // B names A's snapshot under B's own source: the snapshot is unknown to B.
    expectRefusal(
      f.authority.gate.admit(tokenB, {
        document: f.b.document,
        operation: 'workbook.calculate',
        sources: [
          {
            source: salesB,
            operation: 'source.read',
            snapshot: f.a.snapshots.get('sales')!.snapshot,
          },
        ],
      }),
      'snapshot-unknown'
    );
    // B names A's source: not in B's grant.
    expectRefusal(
      f.authority.gate.admit(tokenB, {
        document: f.b.document,
        operation: 'workbook.calculate',
        sources: [{ source: salesA, operation: 'source.read' }],
      }),
      'source-not-granted'
    );
    expectRefusal(
      f.authority.publishSnapshot(f.b.tenant, salesA, snapshotInput('b')),
      'source-not-granted'
    );
    expect(f.authority.counters().activeReferences).toBe(0);
  });

  test('a refresh access pins nothing and cannot name a snapshot', () => {
    const f = fixture();
    const sales = f.a.sources.get('sales')!;
    const token = f.grant(f.a, {
      operations: ['workbook.calculate'],
      sources: [{ source: sales, operations: ['source.refresh'] }],
    });
    const decision = value(
      f.authority.gate.admit(token, {
        document: f.a.document,
        operation: 'workbook.calculate',
        sources: [{ source: sales, operation: 'source.refresh' }],
      })
    );
    expect(decision.snapshots).toEqual([]);
    expectRefusal(
      f.authority.gate.admit(token, {
        document: f.a.document,
        operation: 'workbook.calculate',
        sources: [
          {
            source: sales,
            operation: 'source.refresh',
            snapshot: f.a.snapshots.get('sales')!.snapshot,
          },
        ],
      }),
      'invalid-request'
    );
    expectRefusal(
      f.authority.gate.admit(token, {
        document: f.a.document,
        operation: 'workbook.calculate',
        sources: [{ source: sales, operation: 'source.read' }],
      }),
      'source-not-granted'
    );
  });
});
