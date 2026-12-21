/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Host observations are independent of client credit. Keep at most maxQueue
// pending tasks even if a reader takes a long time. A completion of a write
// or calculation never goes through this queue.
import { isNewerResult, type Result } from './bridge-view';
import type { ConnectionBridge } from './ports';
import type { BridgeInvalidation } from './contract';

type Observation = Parameters<ConnectionBridge['observe']>[0];
interface Batch {
  revision: number;
  invalidation: BridgeInvalidation | undefined;
  beforeLoss: Result | null;
  lost: boolean;
  latest: Result | null;
}

function merge(batch: Batch, change: Observation) {
  if (change.revision < batch.revision) return;
  if (change.revision > batch.revision) {
    batch.revision = change.revision;
    batch.lost = false;
    batch.latest = batch.beforeLoss = null;
    // The final ranges alone do not describe the skipped revisions.
    batch.invalidation = undefined;
  }
  const { generation, writerToken } = change;
  if (generation === 0) {
    // Keep the high-water mark to reject delayed replies after a loss.
    if (batch.latest) batch.beforeLoss = batch.latest;
    batch.latest = null;
    batch.lost = true;
  } else if (
    generation !== undefined &&
    writerToken !== undefined &&
    Number.isSafeInteger(writerToken) &&
    writerToken > 0 &&
    isNewerResult(batch.latest ?? batch.beforeLoss, generation, writerToken)
  ) {
    batch.latest = { generation, writerToken };
  }
}

export class ObservationQueue {
  #tail: Batch | null = null;
  #size = 0;
  add(
    change: Observation,
    limit: number,
    deliver: (change: Observation) => void
  ): (() => void) | null {
    if (this.#size >= limit && this.#tail) {
      merge(this.#tail, change);
      return null;
    }
    const batch: Batch = {
      revision: change.revision,
      invalidation: change.invalidation,
      beforeLoss: null,
      lost: false,
      latest: null,
    };
    merge(batch, change);
    this.#tail = batch;
    this.#size++;
    return () => {
      this.#size--;
      if (this.#tail === batch) this.#tail = null;
      const { revision, invalidation, beforeLoss, lost, latest } = batch;
      const base = invalidation ? { revision, invalidation } : { revision };
      if (beforeLoss) deliver({ ...base, ...beforeLoss });
      if (lost) deliver({ ...base, generation: 0 });
      if (latest) deliver({ ...base, ...latest });
      else if (!lost) deliver(base);
    };
  }
}
