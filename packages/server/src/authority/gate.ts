/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The gate: the only part of the authority that a server writer or a job runner holds.
 *
 * The gate admits requests, checks decisions again at each stage, admits jobs and authorizes
 * delivery. It cannot issue, widen, renew or revoke a grant, register a source or publish a
 * snapshot. Every argument is untrusted: a grant token is a lookup key, and tenant, scope,
 * document ownership and job state come from the authority's own records.
 */

import { confirmState } from './confirm.ts';
import type { AuthorityCore, GrantRecord } from './core.ts';
import type { JobId } from './identity.ts';
import {
  admitJob,
  authorizeDelivery,
  cancelJob,
  completeJob,
  type DeliveryRequest,
} from './job-gate.ts';
import type { JobAdmission, JobRequest } from './jobs.ts';
import type { AccessDecision, ConfirmedAccess } from './records.ts';
import { normalizeRequest, uncoveredReason, type AccessRequest } from './scope.ts';
import type { SnapshotRecord } from './snapshots.ts';
import {
  AUTHORITY_STAGES,
  RESYNC_REQUIRED,
  accept,
  isMember,
  refuse,
  type AuthorityResult,
  type AuthorityStage,
} from './types.ts';

export type { DeliveryRequest } from './job-gate.ts';

export interface AuthorityGate {
  /** Admits one request under a grant and pins the snapshot versions it reads. */
  admit(token: string, request: AccessRequest): AuthorityResult<AccessDecision>;
  /**
   * Checks a decision again against the live grant. Call it at every stage before acting. At
   * `publication` a superseded pinned version gives `snapshot-superseded`.
   */
  confirm(decision: AccessDecision, stage: AuthorityStage): AuthorityResult<ConfirmedAccess>;
  /** Releases the references of a decision. A released decision never confirms again. */
  release(decision: AccessDecision): void;
  /** Admits a job, or gives the earlier job for a retry. See the expiry contract in `jobs.ts`. */
  admitJob(token: string, request: JobRequest): AuthorityResult<JobAdmission>;
  /**
   * Completes a job. A job with sources needs `basis`: a decision that reads each source of the
   * job, which is checked at `publication`.
   */
  completeJob(
    token: string,
    job: JobId,
    outputDigest: string,
    basis?: AccessDecision
  ): AuthorityResult<JobAdmission>;
  cancelJob(token: string, job: JobId): AuthorityResult<JobAdmission>;
  /** Admits the delivery of a completed job's output. Confirm it at `delivery` before release. */
  authorizeDelivery(token: string, request: DeliveryRequest): AuthorityResult<AccessDecision>;
}

function resolvePins(
  core: AuthorityCore,
  grant: GrantRecord,
  request: AccessRequest
): AuthorityResult<SnapshotRecord[]> {
  const pins: SnapshotRecord[] = [];
  for (const access of request.sources ?? []) {
    if (access.operation === 'source.refresh') {
      if (access.snapshot !== undefined) return refuse('invalid-request', 'admission');
      continue;
    }
    const entry = core.snapshots.resolve(grant.tenant, access.source, access.snapshot);
    if (entry === null) return refuse('snapshot-unknown', 'admission');
    pins.push(entry);
  }
  return accept(pins);
}

function admit(
  core: AuthorityCore,
  token: string,
  request: unknown
): AuthorityResult<AccessDecision> {
  const now = core.now();
  if (now === null) return refuse('clock-invalid', 'admission');
  const grant = core.liveGrant(token, 'admission', now);
  if (!grant.ok) return grant;
  const normalized = normalizeRequest(request, core.limits.maxSourcesPerScope);
  if (normalized === null) return refuse('invalid-request', 'admission');
  const reason = uncoveredReason(grant.value.scope, normalized);
  if (reason !== null) return refuse(reason, 'admission');
  const pins = resolvePins(core, grant.value, normalized);
  if (!pins.ok) return pins;
  return core.createDecision(grant.value, normalized, pins.value, null, 'admission');
}

function stateOf(core: AuthorityCore, decision: unknown) {
  return typeof decision === 'object' && decision !== null
    ? core.decisions.get(decision as AccessDecision)
    : undefined;
}

export function createGate(core: AuthorityCore): AuthorityGate {
  /** Counts each refusal that requires a resynchronization. */
  const tracked = <T>(result: AuthorityResult<T>): AuthorityResult<T> => {
    if (!result.ok && RESYNC_REQUIRED.includes(result.refusal.code)) {
      core.counters.resyncRefusals += 1;
    }
    return result;
  };

  const gate: AuthorityGate = {
    admit: (token, request) => tracked(admit(core, token, request)),

    confirm(decision, stage) {
      if (!isMember(AUTHORITY_STAGES, stage)) return refuse('invalid-request', 'admission');
      const now = core.now();
      if (now === null) return refuse('clock-invalid', stage);
      const state = stateOf(core, decision);
      if (state === undefined) return refuse('decision-unknown', stage);
      return tracked(confirmState(core, state, stage, now));
    },

    release(decision) {
      const state = stateOf(core, decision);
      if (state !== undefined) core.releaseDecision(state);
    },

    admitJob(token, request) {
      const result = tracked(admitJob(core, token, request));
      // Every refused job request counts, whatever stage of the check refused it.
      if (!result.ok) core.counters.jobRefusals += 1;
      return result;
    },

    completeJob: (token, job, outputDigest, basis) =>
      tracked(completeJob(core, token, job, outputDigest, basis)),

    cancelJob: (token, job) => tracked(cancelJob(core, token, job)),

    authorizeDelivery(token, request) {
      core.counters.deliveryChecks += 1;
      const result = tracked(authorizeDelivery(core, token, request));
      if (!result.ok) core.counters.deliveryDenials += 1;
      return result;
    },
  };
  return Object.freeze(gate);
}
