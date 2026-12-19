/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Explicit disposal of host registrations, so a long-lived host frees what it registered.
 *
 * Each step first ends or narrows the grants that name the record, which releases every decision
 * and snapshot reference under them. Only then does it remove the record. A disposed identity is
 * never minted again while any record names it, and a later request that names it is refused.
 *
 * - `disposeDocument` ends and forgets every grant for the document, and removes its jobs and
 *   expired job keys. The job identities then give `job-expired`.
 * - `disposeSource` removes the source from every grant scope of its tenant (a scope change:
 *   the grant revision increases), then removes every version of the source. It cancels each
 *   admitted job that reads the source, so the job expires on schedule and frees its slot.
 * - `disposeTenant` ends and forgets every grant of the tenant, and removes its documents,
 *   sources, versions, jobs, job keys and watermark. It frees the tenant's slot.
 */

import type { AuthorityCore, GrantRecord } from './core.ts';
import type { DocumentId, SourceId, TenantId } from './identity.ts';
import type { GrantScope } from './scope.ts';
import { accept, refuse, type AuthorityResult } from './types.ts';

export interface DisposalReport {
  /** Grants ended and forgotten. */
  readonly endedGrants: number;
  /** Grants whose scope lost a disposed source. */
  readonly narrowedGrants: number;
  readonly removedDocuments: number;
  readonly removedSources: number;
  readonly removedVersions: number;
  /** Live jobs and expired job keys removed. */
  readonly removedJobs: number;
  /** Admitted jobs cancelled because they read a disposed source. They expire on schedule. */
  readonly cancelledJobs: number;
}

function report(partial: Partial<DisposalReport>): DisposalReport {
  return Object.freeze({
    endedGrants: 0,
    narrowedGrants: 0,
    removedDocuments: 0,
    removedSources: 0,
    removedVersions: 0,
    removedJobs: 0,
    cancelledJobs: 0,
    ...partial,
  });
}

function endAndForget(core: AuthorityCore, grant: GrantRecord, now: number): void {
  core.endGrant(grant, 'revoked', now);
  core.forgetGrant(grant);
}

function withoutSource(scope: GrantScope, source: SourceId): GrantScope {
  const sources = new Map(scope.sources);
  sources.delete(source);
  return Object.freeze({ document: scope.document, operations: scope.operations, sources });
}

export function disposeDocument(
  core: AuthorityCore,
  tenant: TenantId,
  document: DocumentId,
  now: number
): AuthorityResult<DisposalReport> {
  const usage = core.tenants.get(tenant);
  if (usage === undefined || !usage.documents.has(document)) {
    return refuse('document-mismatch', 'admission');
  }
  let endedGrants = 0;
  for (const grant of [...usage.grants]) {
    if (grant.scope.document !== document) continue;
    endAndForget(core, grant, now);
    endedGrants += 1;
  }
  const removedJobs = core.jobs.disposeDocument(tenant, document);
  usage.documents.delete(document);
  core.documents.delete(document);
  core.counters.disposals += 1;
  return accept(report({ endedGrants, removedDocuments: 1, removedJobs }));
}

export function disposeSource(
  core: AuthorityCore,
  tenant: TenantId,
  source: SourceId,
  now: number
): AuthorityResult<DisposalReport> {
  const usage = core.tenants.get(tenant);
  if (usage === undefined || !usage.sources.has(source)) {
    return refuse('source-not-granted', 'admission');
  }
  let narrowedGrants = 0;
  for (const grant of usage.grants) {
    if (!grant.scope.sources.has(source)) continue;
    grant.scope = withoutSource(grant.scope, source);
    grant.revision += 1;
    core.counters.scopeChanges += 1;
    core.releaseUncovered(grant);
    narrowedGrants += 1;
  }
  const removedVersions = core.snapshots.disposeSource(source);
  const cancelledJobs = core.jobs.cancelForSource(tenant, source, now);
  usage.sources.delete(source);
  core.counters.disposals += 1;
  return accept(report({ narrowedGrants, removedSources: 1, removedVersions, cancelledJobs }));
}

export function disposeTenant(
  core: AuthorityCore,
  tenant: TenantId,
  now: number
): AuthorityResult<DisposalReport> {
  const usage = core.tenants.get(tenant);
  if (usage === undefined) return refuse('tenant-mismatch', 'admission');
  const endedGrants = usage.grants.size;
  for (const grant of [...usage.grants]) endAndForget(core, grant, now);
  let removedVersions = 0;
  for (const source of usage.sources) removedVersions += core.snapshots.disposeSource(source);
  for (const document of usage.documents) core.documents.delete(document);
  const removedJobs = core.jobs.disposeTenant(tenant);
  core.tenants.delete(tenant);
  core.counters.disposals += 1;
  return accept(
    report({
      endedGrants,
      removedDocuments: usage.documents.size,
      removedSources: usage.sources.size,
      removedVersions,
      removedJobs,
    })
  );
}
