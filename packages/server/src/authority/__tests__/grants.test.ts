/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Grants: host-only issue, exact typed scope, document and source identities, time, and no trust
// in fields that a caller supplies.

import { describe, expect, test } from 'bun:test';
import { createHostAuthority } from '../authority.ts';
import type { AccessDecision } from '../records.ts';
import type { AccessRequest } from '../scope.ts';
import {
  HOUR,
  ManualClock,
  countingRandom,
  expectRefusal,
  fixture,
  readBoth,
  value,
} from './support.ts';

describe('grant issue', () => {
  test('a grant takes its tenant, issue time and revision from the authority', () => {
    const f = fixture();
    const info = value(
      f.authority.issueGrant({
        tenant: f.a.tenant,
        principal: 'user-1',
        scope: { document: f.a.document, operations: ['workbook.read'] },
        expiresAt: f.clock.time + HOUR,
      })
    );
    expect(info.tenant as string).toBe(f.a.tenant);
    expect(info.issuedAt).toBe(f.clock.time);
    expect(info.revision).toBe(1);
    expect(info.token.startsWith('grant_')).toBe(true);
    expect(Object.isFrozen(info)).toBe(true);
  });

  test('a scope must be exact', () => {
    const f = fixture();
    const sales = f.a.sources.get('sales')!;
    const issue = (scope: unknown) =>
      f.authority.issueGrant({
        tenant: f.a.tenant,
        principal: 'user-1',
        scope: scope as never,
        expiresAt: f.clock.time + HOUR,
      });
    expectRefusal(issue({ document: f.a.document, operations: [] }), 'invalid-scope');
    expectRefusal(issue({ document: f.a.document, operations: ['*'] }), 'invalid-scope');
    expectRefusal(
      issue({ document: f.a.document, operations: ['workbook.admin'] }),
      'invalid-scope'
    );
    expectRefusal(
      issue({ document: f.a.document, operations: ['workbook.read', 'workbook.read'] }),
      'invalid-scope'
    );
    expectRefusal(
      issue({
        document: f.a.document,
        operations: ['workbook.read'],
        sources: [
          { source: sales, operations: ['source.read'] },
          { source: sales, operations: ['source.refresh'] },
        ],
      }),
      'invalid-scope'
    );
    expectRefusal(
      issue({
        document: f.a.document,
        operations: ['workbook.read'],
        sources: [{ source: sales, operations: [] }],
      }),
      'invalid-scope'
    );
    expectRefusal(issue(null), 'invalid-scope');
  });

  test('a scope that names another tenant document or source is refused', () => {
    const f = fixture();
    const issue = (scope: unknown) =>
      f.authority.issueGrant({
        tenant: f.a.tenant,
        principal: 'user-1',
        scope: scope as never,
        expiresAt: f.clock.time + HOUR,
      });
    expectRefusal(
      issue({ document: f.b.document, operations: ['workbook.read'] }),
      'tenant-mismatch'
    );
    expectRefusal(
      issue({
        document: f.a.document,
        operations: ['workbook.read'],
        sources: [{ source: f.b.sources.get('sales')!, operations: ['source.read'] }],
      }),
      'tenant-mismatch'
    );
    expectRefusal(
      issue({ document: 'doc_unregistered', operations: ['workbook.read'] }),
      'tenant-mismatch'
    );
  });

  test('the scope size is bounded before it is read', () => {
    const f = fixture({ limits: { maxSourcesPerScope: 1 } });
    expectRefusal(
      f.authority.issueGrant({
        tenant: f.a.tenant,
        principal: 'user-1',
        scope: { document: f.a.document, ...readBoth(f.a) } as never,
        expiresAt: f.clock.time + HOUR,
      }),
      'invalid-scope'
    );
  });

  test('identities are bounded identity text and never prototype keys', () => {
    const f = fixture();
    for (const tenant of ['', '__proto__', 'constructor', 'a b', 'x'.repeat(129), 7, null]) {
      expectRefusal(f.authority.registerDocument(tenant as never), 'invalid-identity');
    }
    for (const principal of ['prototype', '-x', 'a\nb']) {
      expectRefusal(
        f.authority.issueGrant({
          tenant: f.a.tenant,
          principal,
          scope: { document: f.a.document, operations: ['workbook.read'] },
          expiresAt: f.clock.time + HOUR,
        }),
        'invalid-identity'
      );
    }
  });

  test('expiry must be in the future and inside the lifetime limit', () => {
    const f = fixture({ limits: { maxGrantLifetimeMs: HOUR } });
    for (const expiresAt of [
      f.clock.time,
      f.clock.time - 1,
      f.clock.time + HOUR + 1,
      Number.NaN,
      Infinity,
    ]) {
      expectRefusal(
        f.authority.issueGrant({
          tenant: f.a.tenant,
          principal: 'user-1',
          scope: { document: f.a.document, operations: ['workbook.read'] },
          expiresAt,
        }),
        'invalid-time'
      );
    }
  });

  test('the number of grants per tenant is bounded', () => {
    const f = fixture({ limits: { maxGrantsPerTenant: 2 } });
    f.grant(f.a, {});
    f.grant(f.a, {});
    expectRefusal(
      f.authority.issueGrant({
        tenant: f.a.tenant,
        principal: 'user-1',
        scope: { document: f.a.document, operations: ['workbook.read'] },
        expiresAt: f.clock.time + HOUR,
      }),
      'limit-exceeded'
    );
    // The other tenant has its own count.
    f.grant(f.b, {});
  });
});

describe('admission', () => {
  test('a request is checked against the grant record, never against caller fields', () => {
    const f = fixture();
    const token = f.grant(f.a, {});
    const decision = value(
      f.authority.gate.admit(token, { document: f.a.document, operation: 'workbook.read' })
    );
    expect(decision.document).toBe(f.a.document);
    expectRefusal(
      f.authority.gate.admit(token, { document: f.a.document, operation: 'workbook.edit' }),
      'operation-not-granted'
    );
    expectRefusal(
      f.authority.gate.admit(token, { document: f.b.document, operation: 'workbook.read' }),
      'document-mismatch'
    );
    // Extra fields that claim a tenant or a scope change nothing.
    const claim = {
      document: f.b.document,
      operation: 'workbook.read',
      tenant: f.b.tenant,
      scope: { document: f.b.document, operations: ['workbook.read'] },
    } as unknown as AccessRequest;
    expectRefusal(f.authority.gate.admit(token, claim), 'document-mismatch');
  });

  test('a forged, mistyped or foreign token is refused', () => {
    const f = fixture();
    const token = f.grant(f.a, {});
    const request: AccessRequest = { document: f.a.document, operation: 'workbook.read' };
    expectRefusal(f.authority.gate.admit('grant_r999999', request), 'unknown-grant');
    expectRefusal(f.authority.gate.admit(f.a.document, request), 'unknown-grant');
    expectRefusal(f.authority.gate.admit({ token } as never, request), 'unknown-grant');
    // A token from another authority instance does not exist here.
    const other = createHostAuthority({ clock: new ManualClock(), random: countingRandom('o') });
    expectRefusal(other.gate.admit(token, request), 'unknown-grant');
  });

  test('a malformed request is refused before any snapshot is pinned', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const sales = f.a.sources.get('sales')!;
    const bad = [
      null,
      { document: f.a.document },
      { document: f.a.document, operation: 'workbook.read', sources: 'all' },
      {
        document: f.a.document,
        operation: 'workbook.read',
        sources: [{ source: sales, operation: 'source.write' }],
      },
      {
        document: f.a.document,
        operation: 'workbook.read',
        sources: [
          { source: sales, operation: 'source.read' },
          { source: sales, operation: 'source.read' },
        ],
      },
    ];
    for (const request of bad)
      expectRefusal(f.authority.gate.admit(token, request as never), 'invalid-request');
    expect(f.authority.counters().activeReferences).toBe(0);
  });

  test('a decision is a handle: a copy or a changed field is not accepted', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const request = {
      document: f.a.document,
      operation: 'workbook.calculate' as const,
      sources: [{ source: f.a.sources.get('sales')!, operation: 'source.read' as const }],
    };
    const decision = value(f.authority.gate.admit(token, request));
    // The caller changes its own request object after admission.
    (request.sources as unknown as unknown[]).push({
      source: f.b.sources.get('sales')!,
      operation: 'source.read',
    });
    expect(value(f.authority.gate.confirm(decision, 'execution')).stage).toBe('execution');
    expect(Object.isFrozen(decision)).toBe(true);
    const copy = { ...decision } as AccessDecision;
    expectRefusal(f.authority.gate.confirm(copy, 'execution'), 'decision-unknown');
    expectRefusal(f.authority.gate.confirm(null as never, 'execution'), 'decision-unknown');
    expectRefusal(f.authority.gate.confirm(decision, 'everything' as never), 'invalid-request');
  });
});

describe('time', () => {
  test('a clock that is not finite or that runs backwards fails closed', () => {
    const clock = new ManualClock();
    const authority = createHostAuthority({ clock, random: countingRandom() });
    const document = value(authority.registerDocument('tenant-a'));
    const token = value(
      authority.issueGrant({
        tenant: 'tenant-a',
        principal: 'user-1',
        scope: { document, operations: ['workbook.read'] },
        expiresAt: clock.time + HOUR,
      })
    ).token;
    const decision = value(authority.gate.admit(token, { document, operation: 'workbook.read' }));
    clock.time -= 1;
    expectRefusal(
      authority.gate.admit(token, { document, operation: 'workbook.read' }),
      'clock-invalid'
    );
    expectRefusal(authority.gate.confirm(decision, 'publication'), 'clock-invalid');
    clock.time = Number.NaN;
    expectRefusal(authority.gate.confirm(decision, 'publication'), 'clock-invalid');
    expectRefusal(authority.sweep(), 'clock-invalid');
  });
});

describe('isolation of authority instances', () => {
  test('two instances share no grants, documents or decisions', () => {
    const one = fixture({ random: countingRandom('same') });
    const two = fixture({ random: countingRandom('same') });
    // The same random sequence gives the same identity text in both instances.
    expect(two.a.document).toBe(one.a.document);
    const token = one.grant(one.a, {});
    const decision = value(
      one.authority.gate.admit(token, { document: one.a.document, operation: 'workbook.read' })
    );
    // The token text was never issued by the second instance's host, so it is unknown there.
    expectRefusal(
      two.authority.gate.admit(token, { document: two.a.document, operation: 'workbook.read' }),
      'unknown-grant'
    );
    expectRefusal(two.authority.gate.confirm(decision, 'admission'), 'decision-unknown');
    expect(two.authority.counters().activeDecisions).toBe(0);
  });

  test('the gate exposes no member that issues, changes or revokes a grant', () => {
    const f = fixture();
    const gate = f.authority.gate as unknown as Record<string, unknown>;
    expect(Object.keys(gate).sort()).toEqual([
      'admit',
      'admitJob',
      'authorizeDelivery',
      'cancelJob',
      'completeJob',
      'confirm',
      'release',
    ]);
    for (const member of [
      'issueGrant',
      'changeScope',
      'revokeGrant',
      'registerSource',
      'publishSnapshot',
      'sweep',
    ]) {
      expect(gate[member]).toBeUndefined();
    }
    expect(Object.isFrozen(f.authority.gate)).toBe(true);
    expect(Object.isFrozen(f.authority)).toBe(true);
  });
});
