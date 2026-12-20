/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The private state of one host authority: documents, sources, grants, decisions and jobs.
 *
 * Nothing here is a module global. Each `createHostAuthority` call makes one `AuthorityCore`, and
 * only the two facades in `authority.ts` hold it. Every check reads the live grant record. A
 * decision is a handle to private state, never a cached answer: `confirm` checks revocation,
 * expiry, scope, job state and tenant again at each stage.
 */

import {
  IdentityMinter,
  hasMintedForm,
  parsePrincipalId,
  parseTenantId,
  type DocumentId,
  type GrantToken,
  type JobId,
  type PrincipalId,
  type SourceId,
  type TenantId,
} from './identity.ts';
import { JobRegistry } from './jobs.ts';
import {
  MonotonicReader,
  type AuthorityClock,
  type AuthorityLimits,
  type RetentionPolicy,
} from './limits.ts';
import {
  emptyCounters,
  type AccessDecision,
  type GrantInfo,
  type MutableCounters,
  type PinnedSnapshot,
} from './records.ts';
import { normalizeScope, uncoveredReason, type AccessRequest, type GrantScope } from './scope.ts';
import { SnapshotRegistry, type SnapshotRecord } from './snapshots.ts';
import type { JobRecord } from './jobs.ts';
import { accept, refuse, type AuthorityResult, type AuthorityStage } from './types.ts';

export interface GrantRecord {
  readonly token: GrantToken;
  readonly tenant: TenantId;
  readonly principal: PrincipalId;
  readonly issuedAt: number;
  readonly expiresAt: number;
  scope: GrantScope;
  revision: number;
  ended: 'revoked' | 'expired' | null;
  endedAt: number | null;
  readonly decisions: Set<DecisionState>;
}

/** What a live decision holds. Cleared at release, so nothing heavy outlives the decision. */
export interface LiveDecision {
  readonly grant: GrantRecord;
  readonly pins: readonly SnapshotRecord[];
  readonly job: JobRecord | null;
}

/**
 * The private state behind one decision handle. A caller can keep the handle forever. After
 * release, the state keeps only identities and the small request copy, which give precise
 * refusal codes. It no longer reaches the grant record, the snapshot descriptors or the job.
 */
export interface DecisionState {
  readonly id: string;
  readonly kind: 'access' | 'delivery';
  readonly grantToken: GrantToken;
  readonly tenant: TenantId;
  readonly request: AccessRequest;
  live: LiveDecision | null;
}

/** What one tenant holds. Each set is bounded by its per-tenant limit. */
export interface TenantUsage {
  readonly documents: Set<DocumentId>;
  readonly sources: Set<SourceId>;
  /** Live and ended grant records that the authority still keeps. */
  readonly grants: Set<GrantRecord>;
}

export class AuthorityCore {
  readonly counters: MutableCounters = emptyCounters();
  readonly snapshots: SnapshotRegistry;
  readonly jobs: JobRegistry;
  readonly minter: IdentityMinter;
  readonly documents = new Map<DocumentId, TenantId>();
  readonly grants = new Map<GrantToken, GrantRecord>();
  readonly decisions = new WeakMap<AccessDecision, DecisionState>();
  /** Live delivery decisions by job, so a retired job releases them. */
  private readonly jobDecisions = new Map<JobId, Set<DecisionState>>();
  readonly tenants = new Map<TenantId, TenantUsage>();
  private readonly time: MonotonicReader;

  constructor(
    clock: AuthorityClock,
    random: () => string,
    readonly limits: AuthorityLimits,
    readonly retention: RetentionPolicy
  ) {
    this.time = new MonotonicReader(clock);
    this.minter = new IdentityMinter(random, limits.maxIdentityLength);
    this.snapshots = new SnapshotRegistry(limits);
    this.jobs = new JobRegistry(limits, (record) => this.releaseJobDecisions(record.id));
  }

  now(): number | null {
    return this.time.read();
  }

  tenant(value: unknown): TenantId | null {
    return parseTenantId(value, this.limits.maxIdentityLength);
  }

  principal(value: unknown): PrincipalId | null {
    return parsePrincipalId(value, this.limits.maxIdentityLength);
  }

  /** The tenant of a registered document or source, or `null`. */
  ownerOf(kind: 'document' | 'source', id: string): TenantId | null {
    if (kind === 'document') return this.documents.get(id as DocumentId) ?? null;
    return this.snapshots.sourceTenant(id);
  }

  /** Checks that a host scope is exact and that it names only the tenant's own records. */
  scopeFor(tenant: TenantId, input: unknown): AuthorityResult<GrantScope> {
    const scope = normalizeScope(input, this.limits.maxSourcesPerScope);
    if (scope === null) return refuse('invalid-scope', 'admission');
    if (this.ownerOf('document', scope.document) !== tenant) {
      return refuse('tenant-mismatch', 'admission');
    }
    for (const source of scope.sources.keys()) {
      if (this.ownerOf('source', source) !== tenant) return refuse('tenant-mismatch', 'admission');
    }
    return accept(scope);
  }

  /**
   * The usage record of a tenant. A tenant takes one of `maxTenants` slots at its first
   * registration and frees it only at `disposeTenant`.
   */
  usage(tenant: TenantId): AuthorityResult<TenantUsage> {
    const existing = this.tenants.get(tenant);
    if (existing !== undefined) return accept(existing);
    if (this.tenants.size >= this.limits.maxTenants) return refuse('limit-exceeded', 'admission');
    const created: TenantUsage = { documents: new Set(), sources: new Set(), grants: new Set() };
    this.tenants.set(tenant, created);
    return accept(created);
  }

  addGrant(record: GrantRecord): AuthorityResult<GrantRecord> {
    const usage = this.tenants.get(record.tenant);
    // `scopeFor` already found the tenant's document, so its usage record exists.
    if (usage === undefined) return refuse('tenant-mismatch', 'admission');
    if (usage.grants.size >= this.limits.maxGrantsPerTenant) {
      return refuse('limit-exceeded', 'admission');
    }
    usage.grants.add(record);
    this.grants.set(record.token, record);
    return accept(record);
  }

  /** Removes a grant record at once. Its token then gives `unknown-grant`. */
  forgetGrant(record: GrantRecord): void {
    this.grants.delete(record.token);
    this.tenants.get(record.tenant)?.grants.delete(record);
  }

  /**
   * Checks a presented grant token against the live record. Counts one grant check. An expired
   * grant ends here, and its decisions release their references.
   */
  liveGrant(token: unknown, stage: AuthorityStage, now: number): AuthorityResult<GrantRecord> {
    this.counters.grantChecks += 1;
    const result = this.grantStatus(token, stage, now);
    if (!result.ok) this.counters.grantDenials += 1;
    return result;
  }

  private grantStatus(
    token: unknown,
    stage: AuthorityStage,
    now: number
  ): AuthorityResult<GrantRecord> {
    if (!hasMintedForm('grant', token, this.limits.maxIdentityLength)) {
      return refuse('unknown-grant', stage);
    }
    const record = this.grants.get(token as GrantToken);
    if (record === undefined) return refuse('unknown-grant', stage);
    if (record.ended === 'revoked') return refuse('revoked', stage);
    if (record.ended === 'expired' || now >= record.expiresAt) {
      this.endGrant(record, 'expired', now);
      return refuse('expired', stage);
    }
    if (now < record.issuedAt) return refuse('not-yet-valid', stage);
    return accept(record);
  }

  /** Ends a grant once and releases every reference that its decisions hold. */
  endGrant(record: GrantRecord, reason: 'revoked' | 'expired', now: number): boolean {
    if (record.ended !== null) return false;
    record.ended = reason;
    record.endedAt = now;
    for (const decision of [...record.decisions]) this.releaseDecision(decision);
    return true;
  }

  createDecision(
    grant: GrantRecord,
    request: AccessRequest,
    pins: readonly SnapshotRecord[],
    job: JobRecord | null,
    stage: AuthorityStage
  ): AuthorityResult<AccessDecision> {
    if (grant.decisions.size >= this.limits.maxDecisionsPerGrant) {
      return refuse('limit-exceeded', stage);
    }
    const id = this.minter.mint<string>('decision', () => false);
    const snapshots: PinnedSnapshot[] = pins.map((pin) =>
      Object.freeze({
        source: pin.info.source,
        snapshot: pin.info.snapshot,
        version: pin.info.version,
        digest: pin.info.digest,
      })
    );
    const handle: AccessDecision = Object.freeze({
      id,
      tenant: grant.tenant,
      principal: grant.principal,
      document: request.document,
      operation: request.operation,
      snapshots: Object.freeze(snapshots),
      job: job?.id ?? null,
    });
    for (const pin of pins) this.snapshots.pin(pin);
    const state: DecisionState = {
      id,
      kind: job === null ? 'access' : 'delivery',
      grantToken: grant.token,
      tenant: grant.tenant,
      request,
      live: { grant, pins, job },
    };
    grant.decisions.add(state);
    if (job !== null) {
      let set = this.jobDecisions.get(job.id);
      if (set === undefined) {
        set = new Set();
        this.jobDecisions.set(job.id, set);
      }
      set.add(state);
    }
    this.decisions.set(handle, state);
    this.counters.activeDecisions += 1;
    return accept(handle);
  }

  /** Releases a decision once: unpins its versions and drops every heavy reference. */
  releaseDecision(state: DecisionState): void {
    const live = state.live;
    if (live === null) return;
    state.live = null;
    live.grant.decisions.delete(state);
    for (const pin of live.pins) {
      this.snapshots.unpin(pin);
      this.counters.referencesReleased += 1;
    }
    if (live.job !== null) {
      const set = this.jobDecisions.get(live.job.id);
      set?.delete(state);
      if (set?.size === 0) this.jobDecisions.delete(live.job.id);
    }
    this.counters.activeDecisions -= 1;
  }

  /** Releases the live delivery decisions of a job that stopped being live. */
  private releaseJobDecisions(job: JobId): void {
    for (const state of [...(this.jobDecisions.get(job) ?? [])]) this.releaseDecision(state);
  }

  /** Releases the decisions of a grant that its current scope no longer covers. */
  releaseUncovered(grant: GrantRecord): void {
    for (const decision of [...grant.decisions]) {
      if (uncoveredReason(grant.scope, decision.request) !== null) this.releaseDecision(decision);
    }
  }

  /** Forgets ended grants after the retention window. Expires grants past their expiry. */
  sweepGrants(now: number): { expired: number; forgotten: number } {
    let expired = 0;
    let forgotten = 0;
    for (const record of [...this.grants.values()]) {
      if (
        record.ended === null &&
        now >= record.expiresAt &&
        this.endGrant(record, 'expired', now)
      ) {
        expired += 1;
      }
      if (record.endedAt !== null && now - record.endedAt >= this.retention.endedGrantRetentionMs) {
        this.forgetGrant(record);
        forgotten += 1;
      }
    }
    return { expired, forgotten };
  }

  /** The job of the grant's tenant, or `job-expired` or `job-unknown` (see `jobs.ts`). */
  job(tenant: TenantId, id: unknown, stage: AuthorityStage): AuthorityResult<JobRecord> {
    return this.jobs.resolve(tenant, id, stage);
  }

  isTaken(kind: 'document' | 'source' | 'snapshot' | 'grant' | 'job', value: string): boolean {
    switch (kind) {
      case 'document':
        return this.documents.has(value as DocumentId);
      case 'source':
        return this.snapshots.hasSource(value);
      case 'snapshot':
        return this.snapshots.hasSnapshot(value);
      case 'grant':
        return this.grants.has(value as GrantToken);
      case 'job':
        return this.jobs.hasJob(value as JobId);
    }
  }

  registerDocument(tenant: TenantId): AuthorityResult<DocumentId> {
    const usage = this.usage(tenant);
    if (!usage.ok) return usage;
    if (usage.value.documents.size >= this.limits.maxDocumentsPerTenant) {
      return refuse('limit-exceeded', 'admission');
    }
    const document = this.minter.mint<DocumentId>('document', (v) => this.isTaken('document', v));
    this.documents.set(document, tenant);
    usage.value.documents.add(document);
    return accept(document);
  }

  registerSource(tenant: TenantId): AuthorityResult<SourceId> {
    const usage = this.usage(tenant);
    if (!usage.ok) return usage;
    if (usage.value.sources.size >= this.limits.maxSourcesPerTenant) {
      return refuse('limit-exceeded', 'admission');
    }
    const source = this.minter.mint<SourceId>('source', (v) => this.isTaken('source', v));
    this.snapshots.registerSource(tenant, source);
    usage.value.sources.add(source);
    return accept(source);
  }

  grantInfo(record: GrantRecord): GrantInfo {
    return Object.freeze({
      token: record.token,
      tenant: record.tenant,
      principal: record.principal,
      issuedAt: record.issuedAt,
      expiresAt: record.expiresAt,
      revision: record.revision,
    });
  }
}
