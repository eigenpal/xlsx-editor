/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Maintenance operations of a resident worker (design section 5, "Keep a bounded durable
 * checkpoint", and section 6, "Verify the durable checkpoint, replay boundary and idle storage
 * reservation before eviction"). Only residency hooks start them.
 *
 * - Checkpoint: the worker streams its checkpoint as reply pages. The supervisor appends each
 *   page to the session's scoped active region, in writes of at most the residency I/O size,
 *   hashes it, and releases it before it takes the next one, so it never holds more than one
 *   page. It refuses a body above the idle region
 *   size before the worker sends a page, and again on the first page past it.
 * - Restore: the supervisor reads the checkpoint extent from the scoped region in chunks of the
 *   residency I/O size and streams them as the request body under transport credit.
 *
 * Both run under fixed trusted CPU and elapsed budgets, through the one operation slot.
 */
import { createHash } from 'node:crypto';
import type { CheckpointContext, CheckpointOutcome, CheckpointRecord } from '../residency/hooks';
import type { RegionAccess } from '../residency/storage-ledger';
import { isPositiveId } from './codes';
import type { SupervisorLimits } from './limits';
import type { ReplyMetadata } from './metadata';
import type { OperationResult, OperationRunner } from './runner';

export interface MaintenanceDeps {
  readonly runner: OperationRunner;
  readonly limits: SupervisorLimits;
  readonly ioChunkBytes: number;
  /** Reports the end of a maintenance operation: telemetry, the ledger entry and loss. */
  readonly ended: (
    command: 'checkpoint' | 'restore' | 'open' | 'confirm',
    result: OperationResult
  ) => void;
}

/**
 * True when a completed maintenance operation stayed inside its budgets by its final readings.
 * The watchdog checks only on its ticks, so an operation can complete past a budget between two
 * of them. The rule of the watchdog applies: a budget is used up at the limit itself. A missing
 * final CPU reading counts as the whole budget, so it fails too. Applies to open, restore and
 * checkpoint, also in a recovery.
 */
export function withinBudget(result: OperationResult, limits: SupervisorLimits): boolean {
  return result.end === 'completed' && !maintenanceExhausted(result, limits);
}

/** A refused load used the same worker resources as a successful one. Count it before returning. */
export function maintenanceExhausted(result: OperationResult, limits: SupervisorLimits): boolean {
  if (result.end !== 'completed' && result.end !== 'refused') return false;
  const record = result.record;
  if (record === null || record.cpuMicros === null) return true;
  const cpu = Math.min(record.cpuBudgetMicros, limits.own.maintenanceCpuMicros);
  const elapsed = Math.min(record.elapsedBudgetMs, limits.own.maintenanceElapsedMs);
  return !(record.cpuMicros < cpu && record.elapsedMs < elapsed);
}

async function checkpoint(
  deps: MaintenanceDeps,
  context: CheckpointContext
): Promise<CheckpointOutcome> {
  const storage = context.storage;
  const hash = createHash('sha256');
  let first = -1;
  let length = 0;
  let intact = true;
  let reply: ReplyMetadata | null = null;
  const ticket = deps.runner.enqueue({
    command: 'checkpoint',
    job: 0,
    attempt: 1,
    revision: 0,
    replyMaxBytes: context.limitBytes,
    cpuRemainingMicros: deps.limits.own.maintenanceCpuMicros,
    elapsedRemainingMs: deps.limits.own.maintenanceElapsedMs,
    lane: 'job',
    onReply: async (meta, body) => {
      reply = meta;
      if (meta.status !== 'ok' || body.declaredMaxBytes > context.limitBytes) {
        intact = false;
        body.discard();
        return;
      }
      for (;;) {
        const read = await body.next();
        if (read.kind === 'end') return;
        if (read.kind === 'aborted') {
          intact = false;
          return;
        }
        const page = read.page;
        if (page.length > context.limitBytes - length) {
          intact = false;
          page.release();
          body.discard();
          return;
        }
        // A page larger than the storage chunk goes to storage in chunk-sized writes.
        for (let at = 0; at < page.length && intact; at += deps.ioChunkBytes) {
          const slice = page.bytes.subarray(at, Math.min(page.length, at + deps.ioChunkBytes));
          const appended = await storage.append(slice);
          if (!appended.ok || (first >= 0 && appended.value.offset !== first + length)) {
            intact = false;
            break;
          }
          if (first < 0) first = appended.value.offset;
          hash.update(slice);
          length += slice.length;
        }
        page.release();
        if (!intact) {
          body.discard();
          return;
        }
      }
    },
  });
  if (ticket === undefined) return { kind: 'failed' };
  const result = await ticket.done;
  deps.ended('checkpoint', result);
  const meta = reply as ReplyMetadata | null;
  if (!withinBudget(result, deps.limits) || !intact || meta === null || first < 0 || !length) {
    return { kind: 'failed' };
  }
  if (!isPositiveId(meta.revision)) return { kind: 'failed' };
  const synced = await storage.sync();
  if (!synced.ok) return { kind: 'failed' };
  return {
    kind: 'durable',
    revision: meta.revision,
    replayBoundary: meta.replayBoundary,
    extent: { offset: first, length },
    sha256: hash.digest('hex'),
  };
}

/** Restores a checkpoint in the worker. `over-budget`: it loaded past a maintenance budget. */
async function restore(
  deps: MaintenanceDeps,
  storage: RegionAccess,
  record: CheckpointRecord
): Promise<boolean | 'over-budget'> {
  const { offset, length } = record.extent;
  const chunk = deps.ioChunkBytes;
  async function* chunks(): AsyncIterable<Uint8Array> {
    for (let at = 0; at < length;) {
      const n = Math.min(chunk, length - at);
      const read = await storage.read(offset + at, n);
      if (!read.ok) throw new Error('read');
      yield read.value;
      at += n;
    }
  }
  let reply: ReplyMetadata | null = null;
  const ticket = deps.runner.enqueue({
    command: 'restore',
    job: 0,
    attempt: 1,
    revision: record.revision,
    replyMaxBytes: 0,
    body: { maxBytes: length, chunks: chunks() },
    cpuRemainingMicros: deps.limits.own.maintenanceCpuMicros,
    elapsedRemainingMs: deps.limits.own.maintenanceElapsedMs,
    lane: 'job',
    onReply: (meta, body) => {
      reply = meta;
      body.discard();
    },
  });
  if (ticket === undefined) return false;
  const result = await ticket.done;
  deps.ended('restore', result);
  const meta = reply as ReplyMetadata | null;
  if (maintenanceExhausted(result, deps.limits)) return 'over-budget';
  return result.end === 'completed' && meta !== null && meta.revision === record.revision;
}

export const maintenance = Object.freeze({ checkpoint, restore });
