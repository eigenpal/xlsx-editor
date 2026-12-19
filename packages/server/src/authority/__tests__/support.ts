/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Synthetic fixtures for the host authority tests: a manual clock, a counting random source and
// two tenants that use the same host labels for different documents and sources.

import { expect } from 'bun:test';
import {
  createHostAuthority,
  type HostAuthority,
  type HostAuthorityOptions,
} from '../authority.ts';
import type { DocumentId, GrantToken, SourceId } from '../identity.ts';
import type { AuthorityLimits, RetentionPolicy } from '../limits.ts';
import type { GrantScopeInput } from '../scope.ts';
import type { SnapshotInfo, SnapshotInput } from '../snapshots.ts';
import type { AuthorityResult, RefusalCode } from '../types.ts';

export const HOUR = 60 * 60 * 1000;

export class ManualClock {
  constructor(public time = 1_000_000) {}
  now(): number {
    return this.time;
  }
  advance(ms: number): void {
    this.time += ms;
  }
}

export function countingRandom(label = 'r'): () => string {
  let n = 0;
  return () => `${label}${(n += 1).toString().padStart(6, '0')}`;
}

/** A synthetic SHA-256 digest: 64 hexadecimal digits from one seed digit. */
export function digest(seed: string): string {
  return seed.repeat(64).slice(0, 64);
}

export function snapshotInput(seed: string, rowCount = 3): SnapshotInput {
  return {
    columns: [
      { id: 'region', type: 'text' },
      { id: 'amount', type: 'number', unit: 'EUR' },
    ],
    rowCount,
    digest: digest(seed),
  };
}

export function value<T>(result: AuthorityResult<T>): T {
  if (!result.ok)
    throw new Error(`Expected acceptance, got ${result.refusal.code} at ${result.refusal.stage}.`);
  return result.value;
}

export function expectRefusal<T>(result: AuthorityResult<T>, code: RefusalCode): void {
  expect(result.ok).toBe(false);
  if (!result.ok) expect(result.refusal.code).toBe(code);
}

export interface TenantFixture {
  readonly tenant: string;
  readonly document: DocumentId;
  /** Host labels to source identities. The labels are the same in both tenants. */
  readonly sources: ReadonlyMap<string, SourceId>;
  readonly snapshots: ReadonlyMap<string, SnapshotInfo>;
}

export interface Fixture {
  readonly authority: HostAuthority;
  readonly clock: ManualClock;
  readonly a: TenantFixture;
  readonly b: TenantFixture;
  grant(tenant: TenantFixture, scope: Partial<GrantScopeInput>, ttl?: number): GrantToken;
}

function seedTenant(authority: HostAuthority, tenant: string, seed: string): TenantFixture {
  const document = value(authority.registerDocument(tenant));
  const sources = new Map<string, SourceId>();
  const snapshots = new Map<string, SnapshotInfo>();
  for (const label of ['sales', 'costs']) {
    const source = value(authority.registerSource(tenant));
    sources.set(label, source);
    snapshots.set(label, value(authority.publishSnapshot(tenant, source, snapshotInput(seed))));
  }
  return { tenant, document, sources, snapshots };
}

export function fixture(
  options: {
    limits?: Partial<AuthorityLimits>;
    retention?: Partial<RetentionPolicy>;
  } & Partial<Pick<HostAuthorityOptions, 'random'>> = {}
): Fixture {
  const clock = new ManualClock();
  const authority = createHostAuthority({
    clock,
    random: options.random ?? countingRandom(),
    limits: options.limits,
    retention: options.retention,
  });
  const a = seedTenant(authority, 'tenant-a', 'a');
  const b = seedTenant(authority, 'tenant-b', 'b');
  return {
    authority,
    clock,
    a,
    b,
    grant(tenant, scope, ttl = HOUR) {
      return value(
        authority.issueGrant({
          tenant: tenant.tenant,
          principal: 'user-1',
          scope: { document: tenant.document, operations: ['workbook.read'], ...scope },
          expiresAt: clock.time + ttl,
        })
      ).token;
    },
  };
}

/** A scope that reads both sources of a tenant for calculation. */
export function readBoth(t: TenantFixture): Partial<GrantScopeInput> {
  return {
    operations: ['workbook.read', 'workbook.calculate', 'output.deliver'],
    sources: [
      { source: t.sources.get('sales')!, operations: ['source.read'] },
      { source: t.sources.get('costs')!, operations: ['source.read'] },
    ],
  };
}
