/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Revocation, expiry and scope changes at every stage, and the `access.revoke` work check: count
// grant checks and active references before and after a scope change. The fault to inject is a
// gate that reuses a cached decision after revocation. The negative control shows that the same
// assertions reject that gate.

import { describe, expect, test } from 'bun:test';
import type { AuthorityGate } from '../gate.ts';
import type { HostAuthority } from '../authority.ts';
import type { AccessDecision, ConfirmedAccess } from '../records.ts';
import { AUTHORITY_STAGES, type AuthorityResult, type AuthorityStage } from '../types.ts';
import {
  HOUR,
  digest,
  expectRefusal,
  fixture,
  readBoth,
  value,
  type TenantFixture,
} from './support.ts';

function readRequest(t: TenantFixture, ...labels: string[]) {
  return {
    document: t.document,
    operation: 'workbook.calculate' as const,
    sources: labels.map((label) => ({
      source: t.sources.get(label)!,
      operation: 'source.read' as const,
    })),
  };
}

/**
 * Admits a decision, checks it at `stage`, revokes the grant, and checks every stage from
 * `stage` on. Gives the outcome codes. A correct gate gives `revoked` for each later check.
 */
function revocationOutcomes(
  authority: HostAuthority,
  gate: AuthorityGate,
  t: TenantFixture,
  token: string,
  stage: AuthorityStage
): string[] {
  const decision = value(gate.admit(token, readRequest(t, 'sales')));
  value(gate.confirm(decision, stage));
  authority.revokeGrant(token);
  const later = AUTHORITY_STAGES.slice(AUTHORITY_STAGES.indexOf(stage));
  return later.map((s) => {
    const result = gate.confirm(decision, s);
    return result.ok ? 'accepted' : result.refusal.code;
  });
}

function assertRevocationEnforced(make: (authority: HostAuthority) => AuthorityGate): void {
  for (const stage of AUTHORITY_STAGES) {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const outcomes = revocationOutcomes(f.authority, make(f.authority), f.a, token, stage);
    if (outcomes.some((code) => code !== 'revoked')) {
      throw new Error(`A revoked grant was accepted after ${stage}: ${outcomes.join(', ')}`);
    }
    if (f.authority.counters().activeReferences !== 0) {
      throw new Error('A revoked grant kept a snapshot reference.');
    }
  }
}

/** The injected fault: a gate double that answers a repeated check from a cache. */
function cachingGate(authority: HostAuthority): AuthorityGate {
  const cache = new WeakMap<AccessDecision, AuthorityResult<ConfirmedAccess>>();
  return {
    ...authority.gate,
    confirm(decision, stage) {
      const hit = cache.get(decision);
      if (hit !== undefined && hit.ok) return { ok: true, value: { ...hit.value, stage } };
      const result = authority.gate.confirm(decision, stage);
      cache.set(decision, result);
      return result;
    },
  };
}

describe('revocation', () => {
  test('a revoked grant is refused at every stage after the revocation', () => {
    assertRevocationEnforced((authority) => authority.gate);
  });

  test('negative control: a gate that reuses a cached decision fails the same check', () => {
    expect(() => assertRevocationEnforced(cachingGate)).toThrow('A revoked grant was accepted');
  });

  test('revocation releases every reference at once and is counted once', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    value(f.authority.gate.admit(token, readRequest(f.a, 'sales', 'costs')));
    value(f.authority.gate.admit(token, readRequest(f.a, 'sales')));
    expect(f.authority.counters().activeReferences).toBe(3);
    expect(f.authority.revokeGrant(token)).toBe(true);
    expect(f.authority.revokeGrant(token)).toBe(false);
    expect(f.authority.revokeGrant('grant_unknown')).toBe(false);
    const counters = f.authority.counters();
    expect(counters.activeReferences).toBe(0);
    expect(counters.activeDecisions).toBe(0);
    expect(counters.referencesReleased).toBe(3);
    expect(counters.revocations).toBe(1);
  });

  test('a revoked grant cannot admit, run, complete or deliver', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const job = value(
      f.authority.gate.admitJob(token, {
        key: 'k1',
        document: f.a.document,
        kind: 'calculation',
        contentDigest: digest('c'),
      })
    ).job;
    f.authority.revokeGrant(token);
    expectRefusal(f.authority.gate.admit(token, readRequest(f.a, 'sales')), 'revoked');
    expectRefusal(
      f.authority.gate.admitJob(token, {
        key: 'k1',
        document: f.a.document,
        kind: 'calculation',
        contentDigest: digest('c'),
      }),
      'revoked'
    );
    expectRefusal(f.authority.gate.completeJob(token, job, digest('d')), 'revoked');
    expectRefusal(f.authority.gate.cancelJob(token, job), 'revoked');
    expectRefusal(
      f.authority.gate.authorizeDelivery(token, { job, document: f.a.document }),
      'revoked'
    );
  });

  test('an ended grant keeps its refusal code until retention ends, then becomes unknown', () => {
    const f = fixture({ retention: { endedGrantRetentionMs: 1000 } });
    const token = f.grant(f.a, {});
    f.authority.revokeGrant(token);
    f.clock.advance(999);
    value(f.authority.sweep());
    expectRefusal(
      f.authority.gate.admit(token, { document: f.a.document, operation: 'workbook.read' }),
      'revoked'
    );
    f.clock.advance(1);
    expect(value(f.authority.sweep()).forgottenGrants).toBe(1);
    expectRefusal(
      f.authority.gate.admit(token, { document: f.a.document, operation: 'workbook.read' }),
      'unknown-grant'
    );
  });
});

describe('expiry', () => {
  test('an expired grant is refused at every stage and releases its references', () => {
    for (const stage of AUTHORITY_STAGES) {
      const f = fixture();
      const token = f.grant(f.a, readBoth(f.a), 1000);
      const decision = value(f.authority.gate.admit(token, readRequest(f.a, 'sales')));
      value(f.authority.gate.confirm(decision, stage));
      f.clock.advance(1000);
      expectRefusal(f.authority.gate.confirm(decision, stage), 'expired');
      expect(f.authority.counters().activeReferences).toBe(0);
    }
  });

  test('sweep ends expired grants that no caller checks again', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a), 1000);
    value(f.authority.gate.admit(token, readRequest(f.a, 'sales')));
    f.clock.advance(HOUR);
    expect(value(f.authority.sweep()).expiredGrants).toBe(1);
    expect(f.authority.counters().activeReferences).toBe(0);
  });
});

describe('access.revoke: scope change', () => {
  test('counts grant checks and active references before and after a scope change', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const both = value(f.authority.gate.admit(token, readRequest(f.a, 'sales', 'costs')));
    const sales = value(f.authority.gate.admit(token, readRequest(f.a, 'sales')));
    const before = f.authority.counters();
    expect(before.grantChecks).toBe(2);
    expect(before.activeReferences).toBe(3);
    expect(before.activeDecisions).toBe(2);

    const changed = value(
      f.authority.changeScope(token, {
        document: f.a.document,
        operations: ['workbook.read', 'workbook.calculate'],
        sources: [{ source: f.a.sources.get('sales')!, operations: ['source.read'] }],
      })
    );
    expect(changed.revision).toBe(2);
    const after = f.authority.counters();
    expect(after.grantChecks).toBe(3);
    expect(after.scopeChanges).toBe(1);
    // The decision that reads the removed source released its two references at once.
    expect(after.activeReferences).toBe(1);
    expect(after.activeDecisions).toBe(1);
    expect(after.referencesReleased).toBe(2);

    expectRefusal(f.authority.gate.confirm(both, 'execution'), 'source-not-granted');
    expect(value(f.authority.gate.confirm(sales, 'execution')).grantRevision).toBe(2);
    expect(f.authority.counters().grantChecks).toBe(5);
    expectRefusal(f.authority.gate.admit(token, readRequest(f.a, 'costs')), 'source-not-granted');
  });

  test('removing an operation refuses the next check of decisions that need it', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const decision = value(f.authority.gate.admit(token, readRequest(f.a, 'sales')));
    value(
      f.authority.changeScope(token, {
        document: f.a.document,
        operations: ['workbook.read'],
        sources: [],
      })
    );
    expectRefusal(f.authority.gate.confirm(decision, 'publication'), 'operation-not-granted');
    expect(f.authority.counters().activeReferences).toBe(0);
  });

  test('a released decision never confirms again, even after the scope is restored', () => {
    const f = fixture();
    const token = f.grant(f.a, readBoth(f.a));
    const decision = value(f.authority.gate.admit(token, readRequest(f.a, 'sales')));
    value(
      f.authority.changeScope(token, { document: f.a.document, operations: ['workbook.read'] })
    );
    value(f.authority.changeScope(token, { document: f.a.document, ...readBoth(f.a) } as never));
    expectRefusal(f.authority.gate.confirm(decision, 'execution'), 'decision-released');
    f.authority.gate.release(decision);
    expect(f.authority.counters().activeDecisions).toBe(0);
  });

  test('a scope change cannot move a grant to another document or revive an ended grant', () => {
    const f = fixture();
    const token = f.grant(f.a, {});
    const otherDocument = value(f.authority.registerDocument(f.a.tenant));
    expectRefusal(
      f.authority.changeScope(token, { document: otherDocument, operations: ['workbook.read'] }),
      'invalid-scope'
    );
    expectRefusal(
      f.authority.changeScope(token, { document: f.b.document, operations: ['workbook.read'] }),
      'tenant-mismatch'
    );
    f.authority.revokeGrant(token);
    expectRefusal(
      f.authority.changeScope(token, { document: f.a.document, operations: ['workbook.read'] }),
      'revoked'
    );
  });
});
