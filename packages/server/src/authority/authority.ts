/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The host authority: grants, versioned snapshots, revocation, retention and job identities for
 * the server writer and server jobs.
 *
 * `createHostAuthority` gives two objects. The host keeps `HostAuthority`: it registers documents
 * and sources, publishes snapshot descriptors, issues, narrows and revokes grants, and sweeps
 * records past retention. The writer and the job runner get only `host.gate`
 * (`AuthorityGate`), which can check a grant but never create or change one. Neither object
 * exposes the state behind it, and each authority instance has its own state.
 *
 * The authority makes no request of its own. It has no transport, it reads no address, and it
 * accepts no file declaration (see `declarations.ts`). Credentials and source locations stay with
 * the host, outside the authority's records, the workbook, job messages and diagnostics.
 */

import { AuthorityCore, type GrantRecord } from './core.ts';
import { disposeDocument, disposeSource, disposeTenant, type DisposalReport } from './disposal.ts';
import { createGate, type AuthorityGate } from './gate.ts';
import { defaultRandom, type DocumentId, type SourceId } from './identity.ts';
import {
  resolveLimits,
  resolveRetention,
  type AuthorityClock,
  type AuthorityLimits,
  type RetentionPolicy,
} from './limits.ts';
import type { AuthorityCounters, GrantInfo, GrantInput, SweepReport } from './records.ts';
import type { GrantScopeInput } from './scope.ts';
import type { SnapshotInfo, SnapshotInput } from './snapshots.ts';
import { accept, refuse, type AuthorityResult } from './types.ts';

export interface HostAuthorityOptions {
  readonly clock: AuthorityClock;
  /** Random text for minted identities. Defaults to the platform's cryptographic UUID. */
  readonly random?: () => string;
  readonly limits?: Partial<AuthorityLimits>;
  readonly retention?: Partial<RetentionPolicy>;
}

export interface HostAuthority {
  registerDocument(tenant: string): AuthorityResult<DocumentId>;
  registerSource(tenant: string): AuthorityResult<SourceId>;
  /** Publishes the next immutable version of a source. The previous version is superseded. */
  publishSnapshot(
    tenant: string,
    source: SourceId,
    input: SnapshotInput
  ): AuthorityResult<SnapshotInfo>;
  issueGrant(input: GrantInput): AuthorityResult<GrantInfo>;
  /**
   * Replaces the scope of a live grant for the same document. Decisions that the new scope does
   * not cover release their references now, and refuse at their next check.
   */
  changeScope(token: string, scope: GrantScopeInput): AuthorityResult<GrantInfo>;
  /** Ends a grant now. Every decision under it releases its references. Gives false if unknown. */
  revokeGrant(token: string): boolean;
  /**
   * Removes a document. Ends and forgets its grants, and removes its jobs and job keys. Its job
   * identities then give `job-expired`.
   */
  disposeDocument(tenant: string, document: DocumentId): AuthorityResult<DisposalReport>;
  /** Removes a source and all its versions. Grants that name it lose it from their scope. */
  disposeSource(tenant: string, source: SourceId): AuthorityResult<DisposalReport>;
  /** Removes every record of a tenant and frees its slot. Its grant tokens become unknown. */
  disposeTenant(tenant: string): AuthorityResult<DisposalReport>;
  /** Ends expired grants and forgets records past the retention policy. */
  sweep(): AuthorityResult<SweepReport>;
  counters(): AuthorityCounters;
  readonly gate: AuthorityGate;
}

function newGrant(
  core: AuthorityCore,
  input: GrantInput,
  now: number
): AuthorityResult<GrantRecord> {
  if (typeof input !== 'object' || input === null) return refuse('invalid-request', 'admission');
  const tenant = core.tenant(input.tenant);
  const principal = core.principal(input.principal);
  if (tenant === null || principal === null) return refuse('invalid-identity', 'admission');
  const scope = core.scopeFor(tenant, input.scope);
  if (!scope.ok) return scope;
  const { expiresAt } = input;
  if (
    typeof expiresAt !== 'number' ||
    !Number.isFinite(expiresAt) ||
    expiresAt <= now ||
    expiresAt - now > core.limits.maxGrantLifetimeMs
  ) {
    return refuse('invalid-time', 'admission');
  }
  return core.addGrant({
    token: core.minter.mint('grant', (v) => core.isTaken('grant', v)),
    tenant,
    principal,
    issuedAt: now,
    expiresAt,
    scope: scope.value,
    revision: 1,
    ended: null,
    endedAt: null,
    decisions: new Set(),
  });
}

export function createHostAuthority(options: HostAuthorityOptions): HostAuthority {
  const core = new AuthorityCore(
    options.clock,
    options.random ?? defaultRandom,
    resolveLimits(options.limits),
    resolveRetention(options.retention)
  );
  const gate = createGate(core);

  const host: HostAuthority = {
    registerDocument(tenant) {
      const owner = core.tenant(tenant);
      if (owner === null) return refuse('invalid-identity', 'admission');
      return core.registerDocument(owner);
    },

    registerSource(tenant) {
      const owner = core.tenant(tenant);
      if (owner === null) return refuse('invalid-identity', 'admission');
      return core.registerSource(owner);
    },

    disposeDocument(tenant, document) {
      const now = core.now();
      if (now === null) return refuse('clock-invalid', 'admission');
      const owner = core.tenant(tenant);
      if (owner === null) return refuse('invalid-identity', 'admission');
      return disposeDocument(core, owner, document, now);
    },

    disposeSource(tenant, source) {
      const now = core.now();
      if (now === null) return refuse('clock-invalid', 'admission');
      const owner = core.tenant(tenant);
      if (owner === null) return refuse('invalid-identity', 'admission');
      return disposeSource(core, owner, source, now);
    },

    disposeTenant(tenant) {
      const now = core.now();
      if (now === null) return refuse('clock-invalid', 'admission');
      const owner = core.tenant(tenant);
      if (owner === null) return refuse('invalid-identity', 'admission');
      return disposeTenant(core, owner, now);
    },

    publishSnapshot(tenant, source, input) {
      const now = core.now();
      if (now === null) return refuse('clock-invalid', 'staging');
      const owner = core.tenant(tenant);
      if (owner === null) return refuse('invalid-identity', 'staging');
      if (core.ownerOf('source', source) !== owner) return refuse('source-not-granted', 'staging');
      const snapshot = core.minter.mint<SnapshotInfo['snapshot']>('snapshot', (v) =>
        core.isTaken('snapshot', v)
      );
      return core.snapshots.publish(owner, source, input, now, snapshot);
    },

    issueGrant(input) {
      const now = core.now();
      if (now === null) return refuse('clock-invalid', 'admission');
      const record = newGrant(core, input, now);
      return record.ok ? accept(core.grantInfo(record.value)) : record;
    },

    changeScope(token, scope) {
      const now = core.now();
      if (now === null) return refuse('clock-invalid', 'admission');
      const grant = core.liveGrant(token, 'admission', now);
      if (!grant.ok) return grant;
      const next = core.scopeFor(grant.value.tenant, scope);
      if (!next.ok) return next;
      if (next.value.document !== grant.value.scope.document) {
        return refuse('invalid-scope', 'admission');
      }
      grant.value.scope = next.value;
      grant.value.revision += 1;
      core.counters.scopeChanges += 1;
      core.releaseUncovered(grant.value);
      return accept(core.grantInfo(grant.value));
    },

    revokeGrant(token) {
      const now = core.now();
      const record =
        typeof token === 'string' ? core.grants.get(token as GrantInfo['token']) : undefined;
      if (record === undefined) return false;
      // A revocation never waits for a valid clock reading: it ends the grant at once.
      const ended = core.endGrant(record, 'revoked', now ?? record.issuedAt);
      if (ended) core.counters.revocations += 1;
      return ended;
    },

    sweep() {
      const now = core.now();
      if (now === null) return refuse('clock-invalid', 'admission');
      const grants = core.sweepGrants(now);
      const jobs = core.jobs.sweep(now, core.retention);
      return accept(
        Object.freeze({
          expiredGrants: grants.expired,
          forgottenGrants: grants.forgotten,
          retiredSnapshots: core.snapshots.sweep(now, core.retention),
          expiredJobs: jobs.expiredJobs,
          forgottenJobKeys: jobs.forgottenJobKeys,
        })
      );
    },

    counters() {
      return Object.freeze({
        ...core.counters,
        activeReferences: core.snapshots.activePins(),
      });
    },

    gate,
  };
  return Object.freeze(host);
}
