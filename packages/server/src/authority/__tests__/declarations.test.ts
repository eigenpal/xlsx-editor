/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// File declarations of external data stay inert: `x:connection` (ECMA-376 Part 1, 18.13.1),
// `x:queryTable` (ECMA-376 Part 1, 18.12.2) and `x:externalLink` (ECMA-376 Part 1, 18.14.8) with
// `x:externalBook` (ECMA-376 Part 1, 18.14.7). A declaration never becomes a grant, a source, a
// snapshot read, a job or a request.

import { describe, expect, test } from 'bun:test';
import { inertDeclarations } from '../declarations.ts';
import { digest, expectRefusal, fixture, readBoth, value } from './support.ts';

/** Synthetic parser output for one workbook. Every value is attacker-controlled. */
function hostileDeclarations(grantedSource: string) {
  return [
    {
      kind: 'connection',
      part: '/xl/connections.xml',
      // The stored name equals the identity of a granted source.
      name: grantedSource,
      sourceFile: 'synthetic-location-1',
      odcFile: 'synthetic-location-2',
      credentials: 'stored',
      refreshOnLoad: true,
      connection: 'synthetic-secret-string',
    },
    {
      kind: 'queryTable',
      part: '/xl/queryTables/queryTable1.xml',
      name: 'Query\u0000Table\u0007One',
      connectionId: 1,
      refreshOnLoad: true,
    },
    {
      kind: 'externalLink',
      part: '/xl/externalLinks/externalLink1.xml',
      name: 'ignored-for-links',
      target: 'synthetic-location-3',
      'r:id': 'rId1',
    },
  ];
}

describe('inert declarations', () => {
  test('keep the kind, part, label and refresh request, and drop every address', () => {
    const result = inertDeclarations(hostileDeclarations('src_r000002'));
    expect(result.rejected).toBe(0);
    expect(result.skipped).toBe(0);
    expect(result.declarations).toEqual([
      {
        kind: 'connection',
        part: '/xl/connections.xml',
        label: 'src_r000002',
        refreshOnLoadRequested: true,
        availability: 'unavailable',
      },
      {
        kind: 'queryTable',
        part: '/xl/queryTables/queryTable1.xml',
        label: 'QueryTableOne',
        refreshOnLoadRequested: true,
        availability: 'unavailable',
      },
      {
        kind: 'externalLink',
        part: '/xl/externalLinks/externalLink1.xml',
        label: null,
        refreshOnLoadRequested: false,
        availability: 'unavailable',
      },
    ]);
    const text = JSON.stringify(result);
    expect(text).not.toContain('synthetic');
    expect(text).not.toContain('stored');
    expect(text).not.toContain('rId1');
    expect(Object.isFrozen(result.declarations[0])).toBe(true);
  });

  test('reject unknown kinds and unsafe part names, and read a bounded count', () => {
    const entries: unknown[] = [
      { kind: 'dde', part: '/xl/x.xml' },
      { kind: 'connection', part: '/xl/../secret.xml' },
      { kind: 'connection', part: '/docProps/app.xml' },
      { kind: 'connection', part: '/xl//x.xml' },
      { kind: '__proto__', part: '/xl/x.xml' },
      null,
      'connection',
    ];
    for (let i = 0; i < 10; i += 1)
      entries.push({ kind: 'connection', part: '/xl/connections.xml', name: 'x'.repeat(400) });
    const result = inertDeclarations(entries, { maxDeclarations: 9, maxLabelLength: 16 });
    expect(result.rejected).toBe(7);
    expect(result.declarations).toHaveLength(2);
    expect(result.skipped).toBe(8);
    expect(result.declarations[0].label).toHaveLength(16);
  });

  test('a declaration grants nothing and starts no read, job or request', () => {
    const f = fixture();
    const sales = f.a.sources.get('sales')!;
    // The grant allows reading only `costs`. The file names `sales` by its exact identity.
    const token = f.grant(f.a, {
      operations: ['workbook.read', 'workbook.calculate'],
      sources: [
        { source: f.a.sources.get('costs')!, operations: ['source.read', 'source.refresh'] },
      ],
    });
    const before = f.authority.counters();
    const { declarations } = inertDeclarations(hostileDeclarations(sales));
    // Opening the workbook reads the declarations. Nothing reaches the authority.
    expect(f.authority.counters()).toEqual(before);
    // A caller that turns each declaration into a request is refused for every field it can use.
    for (const declaration of declarations) {
      for (const candidate of [declaration.label, declaration.part, declaration.kind]) {
        expectRefusal(
          f.authority.gate.admit(token, {
            document: f.a.document,
            operation: 'workbook.calculate',
            sources: [{ source: candidate as never, operation: 'source.refresh' }],
          }),
          // A link has no label: a missing value is not even a well-formed request.
          candidate === null ? 'invalid-request' : 'source-not-granted'
        );
      }
    }
    const after = f.authority.counters();
    expect(after.activeReferences).toBe(0);
    expect(after.activeDecisions).toBe(0);
    expect(after.jobAdmissions).toBe(0);
    // A refresh-on-load request in the file schedules no job by itself.
    expectRefusal(
      f.authority.gate.admitJob(token, {
        key: 'open-refresh',
        document: f.a.document,
        kind: 'refresh',
        contentDigest: digest('0'),
        sources: [sales],
      }),
      'source-not-granted'
    );
  });

  test('a declaration under another tenant grant is equally inert', () => {
    const f = fixture();
    const tokenB = f.grant(f.b, readBoth(f.b));
    const { declarations } = inertDeclarations(hostileDeclarations(f.a.sources.get('sales')!));
    const result = f.authority.gate.admit(tokenB, {
      document: f.b.document,
      operation: 'workbook.calculate',
      sources: [{ source: declarations[0].label as never, operation: 'source.read' }],
    });
    expectRefusal(result, 'source-not-granted');
    expect(
      value(f.authority.gate.admit(tokenB, { document: f.b.document, operation: 'workbook.read' }))
        .snapshots
    ).toEqual([]);
  });
});

describe('declaration limits', () => {
  test('a limit that is not a non-negative safe integer is refused before use', () => {
    const entries = [
      { kind: 'queryTable', part: '/xl/a.xml', name: 'abcdefghij' },
      { kind: 'queryTable', part: '/xl/b.xml', name: 'abcdefghij' },
    ];
    for (const limits of [
      { maxDeclarations: -1, maxLabelLength: 2 },
      { maxDeclarations: 0.1, maxLabelLength: 2 },
      { maxDeclarations: Number.NaN, maxLabelLength: 2 },
      { maxDeclarations: Infinity, maxLabelLength: 2 },
      { maxDeclarations: 2, maxLabelLength: -1 },
      { maxDeclarations: 2, maxLabelLength: 1.5 },
      { maxDeclarations: 2 } as never,
    ]) {
      expect(() => inertDeclarations(entries, limits)).toThrow(RangeError);
    }
    // Zero is a valid limit: nothing is read, and the counts add up.
    const none = inertDeclarations(entries, { maxDeclarations: 0, maxLabelLength: 0 });
    expect(none.declarations.length + none.skipped + none.rejected).toBe(entries.length);
    const short = inertDeclarations(entries, { maxDeclarations: 2, maxLabelLength: 0 });
    expect(short.declarations.map((d) => d.label)).toEqual([null, null]);
  });
});
