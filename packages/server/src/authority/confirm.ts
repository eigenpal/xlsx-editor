/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The check of one decision at one stage. It never reuses an earlier answer. In order:
 *
 * 1. The live grant: unknown, revoked, expired or not yet valid.
 * 2. The current scope covers the decision's request.
 * 3. The decision is not released.
 * 4. For a delivery decision, the job is still the tenant's, unexpired and completed.
 * 5. Every pinned snapshot version is still retained.
 * 6. At `publication` only, every input is still the latest version of its source. A
 *    version that a newer one already superseded gives `snapshot-superseded`. The caller must
 *    resynchronize: this check does not stage or switch a replacement.
 *
 * A refusal in steps 2 to 6 releases the decision, so its references never outlive it.
 */

import type { AuthorityCore, DecisionState } from './core.ts';
import type { ConfirmedAccess } from './records.ts';
import { uncoveredReason } from './scope.ts';
import { accept, refuse, type AuthorityResult, type AuthorityStage } from './types.ts';

function releaseAnd<T>(
  core: AuthorityCore,
  state: DecisionState,
  result: AuthorityResult<T>
): AuthorityResult<T> {
  core.releaseDecision(state);
  return result;
}

export function confirmState(
  core: AuthorityCore,
  state: DecisionState,
  stage: AuthorityStage,
  now: number
): AuthorityResult<ConfirmedAccess> {
  const grant = core.liveGrant(state.grantToken, stage, now);
  if (!grant.ok) return releaseAnd(core, state, grant);
  // A grant record that is not the decision's own is never read for a scope answer.
  if (state.live !== null && state.live.grant !== grant.value) {
    return releaseAnd(core, state, refuse('decision-released', stage));
  }
  const reason = uncoveredReason(grant.value.scope, state.request);
  if (reason !== null) return releaseAnd(core, state, refuse(reason, stage));
  const live = state.live;
  if (live === null) return refuse('decision-released', stage);
  if (live.job !== null) {
    const job = core.job(state.tenant, live.job.id, stage);
    if (!job.ok) return releaseAnd(core, state, job);
    if (job.value !== live.job) return releaseAnd(core, state, refuse('job-unknown', stage));
    if (job.value.state !== 'completed') {
      return releaseAnd(core, state, refuse('job-not-completed', stage));
    }
  }
  if (!live.pins.every((pin) => core.snapshots.isRetained(pin))) {
    return releaseAnd(core, state, refuse('snapshot-unknown', stage));
  }
  // Delivery holds an immutable output without retaining the source pages. Check its
  // publication inputs on every confirmation, including a retry after the source changed.
  const snapshotsCurrent = live.job
    ? live.job.inputs.every((input) => core.snapshots.latestVersion(input.source) === input.version)
    : live.pins.every((pin) => core.snapshots.latestVersion(pin.info.source) === pin.info.version);
  if (stage === 'publication' && !snapshotsCurrent) {
    return releaseAnd(core, state, refuse('snapshot-superseded', stage));
  }
  return accept(
    Object.freeze({
      stage,
      decision: state.id,
      grantRevision: live.grant.revision,
      snapshotsCurrent,
    })
  );
}
