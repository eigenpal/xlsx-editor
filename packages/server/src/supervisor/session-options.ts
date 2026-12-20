/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The supervisor must validate every limit before it reserves a memory or storage slot.
import { WRITE_REPLY_MAX_BYTES } from '../workbook-wire/write';
import { storageLimits } from '../journal/storage';
import { layoutFor } from '../residency/region-store';
import { revisionId } from '../residency/types';
import type { ResidencyHooks } from '../residency/hooks';
import type { Result, ComposeFault } from './codes';
import { type SupervisorLimits, resolveSupervisorLimits } from './limits';
import type { SupervisorOptions } from './supervisor-types';
import type { WriterStorage } from './writer-storage';
import { guardedHandoff } from './wiring';

export function checkOptions(options: SupervisorOptions): Result<SupervisorLimits, ComposeFault> {
  if (
    options === null ||
    typeof options !== 'object' ||
    typeof options.executor?.startResident !== 'function' ||
    typeof options.executor.forgetJob !== 'function' ||
    typeof options.executor.reap !== 'function' ||
    typeof options.clock?.now !== 'function' ||
    typeof options.store?.write !== 'function' ||
    ![undefined, 'opaque', 'workbook', 'editable'].includes(options.sessionFormat)
  ) {
    return { ok: false, reason: 'options-invalid' };
  }
  const limits = resolveSupervisorLimits(options.limits);
  if (!limits.ok) return limits;
  const profile = limits.value.residency;
  if (
    options.sessionFormat === 'editable' &&
    (storageLimits(profile.ioChunkBytes, profile.idleStorageBytes) === null ||
      limits.value.transport.channels.edit.maxBodyBytes < WRITE_REPLY_MAX_BYTES)
  )
    return { ok: false, reason: 'options-invalid' };
  const want = layoutFor(profile);
  const have = options.store.layout;
  if (
    have.totalBytes !== want.totalBytes ||
    have.regions.length !== want.regions.length ||
    have.regions.some(
      (r, i) => r.kind !== want.regions[i]?.kind || r.length !== want.regions[i]?.length
    )
  ) {
    return { ok: false, reason: 'options-invalid' };
  }
  return limits;
}

/** Never offer a host the initial checkpoint in place of a more recent durable edit. */
export function sessionHandoff(
  handoff: SupervisorOptions['handoff'],
  writers: WriterStorage | undefined
): ResidencyHooks['handoff'] {
  const deliver = guardedHandoff(handoff);
  if (!writers || !handoff) return deliver;
  return async (context) => {
    try {
      const current = await writers.handoff(context);
      if (current.kind !== 'durable') return { kind: 'refused' };
      const { extent, sha256, replayBoundary } = current;
      const revision = revisionId(current.revision);
      if (!revision) return { kind: 'refused' };
      return await deliver({
        ...context,
        checkpoint: { revision, replayBoundary, extent, sha256 },
      });
    } catch {
      return { kind: 'refused' };
    }
  };
}
