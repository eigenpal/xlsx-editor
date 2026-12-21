/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Checks a checkpoint outcome before eviction relies on it (design section 6: "Verify the durable
// checkpoint, replay boundary and idle storage reservation before eviction"). The extent is read
// back from storage and hashed. The hook's claim alone proves nothing.
import type { CheckpointOutcome, CheckpointRecord } from './hooks.ts';
import type { Reservation, StorageLedger } from './storage-ledger.ts';
import { isCount, revisionId, type ResidencyReason } from './types.ts';

export async function verifyCheckpoint(
  ledger: StorageLedger,
  active: Reservation,
  limitBytes: number,
  outcome: CheckpointOutcome | null,
  stop?: () => boolean
): Promise<{ ok: true; value: CheckpointRecord } | { ok: false; reason: ResidencyReason }> {
  if (outcome === null || outcome.kind !== 'durable')
    return { ok: false, reason: 'checkpoint-failed' };
  const revision = revisionId(outcome.revision);
  const extent = outcome.extent;
  if (
    revision === null ||
    !isCount(outcome.replayBoundary) ||
    outcome.replayBoundary > revision ||
    typeof extent !== 'object' ||
    extent === null ||
    !isCount(extent.offset) ||
    !isCount(extent.length) ||
    typeof outcome.sha256 !== 'string' ||
    !/^[0-9a-f]{64}$/.test(outcome.sha256)
  ) {
    return { ok: false, reason: 'checkpoint-invalid' };
  }
  if (extent.length > limitBytes) return { ok: false, reason: 'checkpoint-too-large' };
  const digest = await ledger.digest(active, extent, stop);
  if (!digest.ok) {
    return {
      ok: false,
      reason: digest.reason === 'read-outside-region' ? 'checkpoint-invalid' : digest.reason,
    };
  }
  if (digest.value !== outcome.sha256) return { ok: false, reason: 'checkpoint-invalid' };
  return {
    ok: true,
    value: Object.freeze({
      revision,
      replayBoundary: outcome.replayBoundary,
      extent: Object.freeze({ offset: extent.offset, length: extent.length }),
      sha256: outcome.sha256,
    }),
  };
}
