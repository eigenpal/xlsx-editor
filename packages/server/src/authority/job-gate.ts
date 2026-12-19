/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The job and delivery checks of the gate.
 *
 * A job with sources completes only with a basis: a live decision of the same tenant and
 * document that reads every source of the job with the operation that its kind needs. The basis
 * is checked at `publication` (see `confirm.ts`), so a job never publishes output from a version
 * that a newer version already superseded, or under a grant that has ended since admission.
 */

import { confirmState } from './confirm.ts';
import type { AuthorityCore, GrantRecord } from './core.ts';
import { isDigest, type DocumentId, type JobId } from './identity.ts';
import {
  admissionOf,
  normalizeJobRequest,
  type JobAdmission,
  type JobRecord,
  type NormalizedJobRequest,
} from './jobs.ts';
import type { AccessDecision, PinnedSnapshot } from './records.ts';
import { uncoveredReason, type AccessRequest } from './scope.ts';
import {
  JOB_KIND_REQUIREMENTS,
  accept,
  refuse,
  type AuthorityResult,
  type AuthorityStage,
} from './types.ts';

export interface DeliveryRequest {
  readonly job: JobId;
  readonly document: DocumentId;
}

/** The access request that a job of this kind needs on its document and sources. */
export function jobAccess(request: NormalizedJobRequest): AccessRequest {
  const needs = JOB_KIND_REQUIREMENTS[request.kind];
  return Object.freeze({
    document: request.document,
    operation: needs.document,
    sources: Object.freeze(
      request.sources.map((source) => Object.freeze({ source, operation: needs.source }))
    ),
  });
}

/** The access a delivery needs: deliver on the document, and read on every source of the job. */
function deliveryAccess(job: JobRecord): AccessRequest {
  return Object.freeze({
    document: job.request.document,
    operation: 'output.deliver',
    sources: Object.freeze(
      job.request.sources.map((source) =>
        Object.freeze({ source, operation: 'source.read' as const })
      )
    ),
  });
}

/**
 * Finds the live grant and an owned job, or the refusal. `full` needs the job's document
 * operation and every source operation. `owner` needs the same, with one exception: the job's
 * owner, whose grant lost a source of the job after admission, needs only the document
 * operation. So the owner can still cancel the job, and no other principal with the same
 * document operation but other sources can.
 */
function grantAndJob(
  core: AuthorityCore,
  token: string,
  job: unknown,
  stage: AuthorityStage,
  coverage: 'full' | 'owner'
): AuthorityResult<{ grant: GrantRecord; job: JobRecord; now: number }> {
  const now = core.now();
  if (now === null) return refuse('clock-invalid', stage);
  const grant = core.liveGrant(token, stage, now);
  if (!grant.ok) return grant;
  const record = core.job(grant.value.tenant, job, stage);
  if (!record.ok) return record;
  const access = jobAccess(record.value.request);
  const reason = uncoveredReason(grant.value.scope, access);
  const ownerException =
    coverage === 'owner' &&
    grant.value.principal === record.value.owner &&
    uncoveredReason(grant.value.scope, {
      document: access.document,
      operation: access.operation,
    }) === null;
  if (reason !== null && !ownerException) return refuse(reason, stage);
  return accept({ grant: grant.value, job: record.value, now });
}

export function admitJob(
  core: AuthorityCore,
  token: string,
  request: unknown
): AuthorityResult<JobAdmission> {
  const now = core.now();
  if (now === null) return refuse('clock-invalid', 'admission');
  const grant = core.liveGrant(token, 'admission', now);
  if (!grant.ok) return grant;
  const normalized = normalizeJobRequest(request, core.limits);
  if (normalized === null) return refuse('invalid-request', 'admission');
  const reason = uncoveredReason(grant.value.scope, jobAccess(normalized));
  if (reason !== null) return refuse(reason, 'admission');
  const existing = core.jobs.findReplay(grant.value.tenant, normalized);
  if (!existing.ok) return existing;
  if (existing.value !== null) {
    core.counters.jobReplays += 1;
    return accept(admissionOf(existing.value, true));
  }
  const sequence = core.jobs.nextSequence();
  const id = core.minter.mintJob(sequence, (v) => core.isTaken('job', v));
  const added = core.jobs.add(
    grant.value.tenant,
    grant.value.principal,
    normalized,
    id,
    sequence,
    now
  );
  if (!added.ok) return added;
  core.counters.jobAdmissions += 1;
  return accept(admissionOf(added.value, false));
}

/**
 * Checks that a basis is exactly the read of this job, then checks it at `publication`. Gives the
 * pinned versions that the job publishes from. The basis must be:
 *
 * - an access decision, never a delivery handle;
 * - of the job's tenant and document, with the document operation that the job kind needs;
 * - for exactly the job's sources, each with the source operation that the job kind needs;
 * - pinned to exactly one current version of each source that the job reads (none for refresh).
 */
function checkBasis(
  core: AuthorityCore,
  job: JobRecord,
  basis: unknown,
  now: number
): AuthorityResult<readonly PinnedSnapshot[]> {
  const state =
    typeof basis === 'object' && basis !== null
      ? core.decisions.get(basis as AccessDecision)
      : undefined;
  const needs = JOB_KIND_REQUIREMENTS[job.request.kind];
  const sources = state?.request.sources ?? [];
  if (
    state === undefined ||
    state.kind !== 'access' ||
    state.tenant !== job.tenant ||
    state.request.document !== job.request.document ||
    state.request.operation !== needs.document ||
    sources.length !== job.request.sources.length ||
    !job.request.sources.every((source) =>
      sources.some((access) => access.source === source && access.operation === needs.source)
    )
  ) {
    return refuse('basis-mismatch', 'publication');
  }
  const confirmed = confirmState(core, state, 'publication', now);
  if (!confirmed.ok) return confirmed;
  const pins = state.live?.pins ?? [];
  const pinned = pins.map((pin) => pin.info.source).sort();
  const expected = needs.source === 'source.read' ? job.request.sources : [];
  if (pinned.length !== expected.length || !pinned.every((source, i) => source === expected[i])) {
    return refuse('basis-mismatch', 'publication');
  }
  return accept(
    Object.freeze(
      pins.map((pin) =>
        Object.freeze({
          source: pin.info.source,
          snapshot: pin.info.snapshot,
          version: pin.info.version,
          digest: pin.info.digest,
        })
      )
    )
  );
}

export function completeJob(
  core: AuthorityCore,
  token: string,
  job: JobId,
  outputDigest: string,
  basis: AccessDecision | undefined
): AuthorityResult<JobAdmission> {
  const found = grantAndJob(core, token, job, 'publication', 'full');
  if (!found.ok) return found;
  const record = found.value.job;
  if (record.state !== 'admitted') return refuse('job-finished', 'publication');
  if (!isDigest(outputDigest)) return refuse('invalid-request', 'publication');
  if (record.request.sources.length > 0 || basis !== undefined) {
    const checked = checkBasis(core, record, basis, found.value.now);
    if (!checked.ok) return checked;
    record.inputs = checked.value;
  }
  record.state = 'completed';
  record.outputDigest = outputDigest;
  record.finishedAt = found.value.now;
  return accept(admissionOf(record, false));
}

export function cancelJob(
  core: AuthorityCore,
  token: string,
  job: JobId
): AuthorityResult<JobAdmission> {
  const found = grantAndJob(core, token, job, 'execution', 'owner');
  if (!found.ok) return found;
  const record = found.value.job;
  if (record.state !== 'admitted') return refuse('job-finished', 'execution');
  record.state = 'cancelled';
  record.finishedAt = found.value.now;
  return accept(admissionOf(record, false));
}

export function authorizeDelivery(
  core: AuthorityCore,
  token: string,
  request: DeliveryRequest
): AuthorityResult<AccessDecision> {
  const now = core.now();
  if (now === null) return refuse('clock-invalid', 'delivery');
  const grant = core.liveGrant(token, 'delivery', now);
  if (!grant.ok) return grant;
  if (typeof request !== 'object' || request === null) return refuse('invalid-request', 'delivery');
  const job = core.job(grant.value.tenant, request.job, 'delivery');
  if (!job.ok) return job;
  if (job.value.request.document !== request.document) {
    return refuse('document-mismatch', 'delivery');
  }
  const access = deliveryAccess(job.value);
  const reason = uncoveredReason(grant.value.scope, access);
  if (reason !== null) return refuse(reason, 'delivery');
  if (job.value.state !== 'completed') return refuse('job-not-completed', 'delivery');
  return core.createDecision(grant.value, access, [], job.value, 'delivery');
}
