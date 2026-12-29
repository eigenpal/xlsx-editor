/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The write path of an editable workbook session (server-workbook-calculation task 2.3).
 *
 * A write is one raw command, as the command decoder takes it. The facade never parses it: it
 * copies and bounds the bytes, queues the write, and checks the grant at every stage:
 *
 * - admission: `workbook.edit` and `workbook.read` on the session document, for the session owner.
 *   The answer carries the workbook summary and the selection, so it needs `workbook.read` too;
 * - staging: after the owned copy exists, when the write leaves the queue;
 * - execution: before the backend call and at each `checkExecution`;
 * - commit: `checkCommit`, a `publication` check right before the durable commit;
 * - publication and delivery: after the backend await, before the answer leaves the facade.
 *
 * Each check confirms both decisions. Writes of one session run one at a time, in arrival order,
 * and never while a read of the session is in flight. A session with a queued write refuses new
 * reads with `busy`. A full queue refuses at admission. The facade never drops a write that it
 * queued: each one ends with an answer or a typed refusal.
 *
 * After a commit check passes, the facade cannot tell whether the edit is durable until it
 * delivers an answer. Every other end is then `uncertain`, and the session refuses reads with
 * `uncertain` until a later write delivers an answer with a revision that the worker vouches for.
 * A `write-capacity` refusal also settles it, but only when the worker found no receipt of the
 * command at the revision that the facade delivered last.
 * The host retries the same command bytes: a committed command comes back as a duplicate. The
 * facade never delivers an answer, and never replays a receipt, without the full set of checks.
 *
 * The facade never asks for a calculation. Scheduling and queues are project decisions:
 * ECMA-376 does not cover them.
 */

import type { DocumentId } from '../authority/identity.ts';
import type { AccessDecision } from '../authority/records.ts';
import type { AuthorityStage, DocumentOperation } from '../authority/types.ts';
import { tracker, writeReply } from './checks.ts';
import type { MutableEditCounters, WorkbookEditLimits } from './limits.ts';
import type {
  AccessFailure,
  AccessResult,
  BackendKey,
  DeliveredWrite,
  WorkbookEditBackend,
} from './types.ts';
import type { UploadRefusal } from './upload.ts';

/** The decisions of one call, in admission order. Each stage check confirms every one. */
export type Grant = readonly AccessDecision[];

/** The operations of one write: the edit, and the read of the answer. */
export const WRITE_OPERATIONS: readonly DocumentOperation[] = Object.freeze([
  'workbook.edit',
  'workbook.read',
]);

/** The session fields that the write path uses. */
export interface WriteSession {
  readonly key: BackendKey;
  readonly tenant: string;
  readonly principal: string;
  readonly document: DocumentId;
  readonly controller: AbortController;
  /** The open, the reads and the writes in flight or queued. */
  readonly work: Set<Promise<void>>;
  /** The handle generation: the writer generation of the open. */
  readonly generation: string;
  readonly epoch: number;
  revision: number;
  /** Writes queued or in flight. A read is refused while it is not zero. */
  pending: number;
  /** A write ended `uncertain`, and no write delivered an answer since. */
  uncertain: boolean;
}

/** What the facade lends the write path. Every member is the one the reads use. */
export interface WriteKernel<State extends WriteSession, Summary, Answer> {
  readonly limits: WorkbookEditLimits;
  readonly counters: MutableEditCounters;
  readonly backend: WorkbookEditBackend<Summary, unknown, unknown, Answer>;
  sweep(): void;
  lookup(handle: unknown): State | AccessFailure;
  live(state: State): boolean;
  admit(
    token: string,
    document: DocumentId,
    operations: readonly DocumentOperation[]
  ): Grant | UploadRefusal;
  release(grant: Grant): void;
  ownerMismatch(grant: Grant, owner: State): AccessFailure | null;
  checkpoint(state: State, grant: Grant, stage: AuthorityStage): UploadRefusal | null;
  refused<T>(failure: AccessFailure, stage: AuthorityStage): AccessResult<T>;
  /**
   * Optional: work that a write does not wait for. A calculation is such work: the backend
   * preempts it for the write (`calculations.ts`).
   */
  preempted?(work: Promise<void>): boolean;
}

export type WriteCall<Summary, Answer> = (
  handle: unknown,
  token: string,
  input: unknown
) => Promise<AccessResult<DeliveredWrite<Answer, Summary>>>;

/** The getter of `%TypedArray%.prototype.length`: an intrinsic, so no host accessor runs. */
const typedLength = Reflect.getOwnPropertyDescriptor(
  Object.getPrototypeOf(Uint8Array.prototype) as object,
  'length'
)?.get as () => number;

/** The owned copy of one command, or why it is refused. Reads no host accessor. */
function ownedCommand(input: unknown, max: number): Uint8Array | AccessFailure {
  if (!(input instanceof Uint8Array)) return 'invalid-request';
  try {
    const length = Reflect.apply(typedLength, input, []);
    // A detached buffer has length 0 too.
    if (length === 0) return 'invalid-request';
    if (length > max) return 'limit-exceeded';
    return new Uint8Array(input);
  } catch {
    return 'invalid-request';
  }
}

export function createWritePath<State extends WriteSession, Summary, Answer>(
  kernel: WriteKernel<State, Summary, Answer>
): { readonly write: WriteCall<Summary, Answer>; pending(): number } {
  const { limits, counters } = kernel;
  /** Writes queued or in flight in the facade. */
  let pending = 0;

  const uncertain = <T>(state: State, stage: AuthorityStage): AccessResult<T> => {
    state.uncertain = true;
    counters.writesUncertain += 1;
    return kernel.refused('uncertain', stage);
  };

  async function writeChecked(
    state: State,
    token: string,
    bytes: Uint8Array
  ): Promise<AccessResult<DeliveredWrite<Answer, Summary>>> {
    // A close or a dispose while the write waited in the queue.
    if (!kernel.live(state)) {
      counters.writesAborted += 1;
      return kernel.refused('session-closed', 'admission');
    }
    const admitted = kernel.admit(token, state.document, WRITE_OPERATIONS);
    if ('failure' in admitted) return kernel.refused(admitted.failure, admitted.stage);
    const grant = admitted;
    try {
      // Admission ran host callbacks. A close inside them stops the write before backend work.
      if (!kernel.live(state)) return kernel.refused('session-closed', 'admission');
      const mismatch = kernel.ownerMismatch(grant, state);
      if (mismatch !== null) return kernel.refused(mismatch, 'admission');
      for (const stage of ['staging', 'execution'] as const) {
        const denied = kernel.checkpoint(state, grant, stage);
        if (denied !== null) return kernel.refused(denied.failure, denied.stage);
      }
      counters.backendWrites += 1;
      // Each check is valid only while this write is in flight. The first refusal wins, and it
      // is the one the host gets.
      let inFlight = true;
      let stopped: UploadRefusal | null = null;
      // Whether a durable commit can have happened. Set by the first passing commit check.
      let committed = false;
      const checkExecution = (): boolean => {
        if (!inFlight || stopped !== null) return false;
        stopped = kernel.checkpoint(state, grant, 'execution');
        return stopped === null;
      };
      const checkCommit = (): boolean => {
        if (!inFlight || stopped !== null) return false;
        stopped = kernel.checkpoint(state, grant, 'publication');
        if (stopped !== null) return false;
        committed = true;
        counters.commitChecks += 1;
        return true;
      };
      const request = Object.freeze({
        generation: state.generation,
        revision: state.revision,
        bytes,
      });
      let reply: unknown;
      try {
        reply = await kernel.backend.write(
          state.key,
          request,
          state.controller.signal,
          checkExecution,
          checkCommit
        );
      } catch {
        reply = undefined;
      } finally {
        inFlight = false;
      }
      const result = writeReply<Answer, Summary>(reply);
      // After a passing commit check, or when the backend says so, the edit can be durable.
      const unsettled = <T>(failure: AccessFailure, stage: AuthorityStage): AccessResult<T> =>
        committed || (!result.ok && result.failure === 'uncertain')
          ? uncertain(state, stage)
          : kernel.refused(failure, stage);
      if (!kernel.live(state)) {
        counters.writesAborted += 1;
        return unsettled('session-closed', 'publication');
      }
      const stop = stopped as UploadRefusal | null;
      if (stop !== null) return unsettled(stop.failure, stop.stage);
      if (!result.ok) {
        if (!committed && result.failure === 'write-capacity') {
          // The worker found no receipt at the revision that the host knows, and this call reached
          // no commit. So an earlier uncertain write changed nothing.
          if (result.revision === state.revision) state.uncertain = false;
          // Without that proof an earlier write can be durable. Then the refusal is not definite:
          // the host keeps the bytes until a delivered answer names the revision.
          else if (state.uncertain || result.revision !== undefined)
            return uncertain(state, 'execution');
        }
        return unsettled(result.failure, 'execution');
      }
      // A revision behind the last delivered one is not the session that the host edits.
      if (
        result.epoch !== state.epoch ||
        (result.revision !== null && result.revision < state.revision)
      ) {
        return unsettled('session-reloaded', 'publication');
      }
      for (const stage of ['publication', 'delivery'] as const) {
        const denied = kernel.checkpoint(state, grant, stage);
        if (denied !== null) return unsettled(denied.failure, denied.stage);
      }
      // Only a revision that the worker vouches for settles the session.
      if (result.revision !== null) {
        state.revision = result.revision;
        state.uncertain = false;
      }
      counters.writesDelivered += 1;
      return {
        ok: true,
        value: Object.freeze({
          revision: state.revision,
          answer: result.answer,
          summary: result.summary,
        }),
      };
    } finally {
      kernel.release(grant);
    }
  }

  async function queued(
    handle: unknown,
    token: string,
    input: unknown
  ): Promise<AccessResult<DeliveredWrite<Answer, Summary>>> {
    kernel.sweep();
    const state = kernel.lookup(handle);
    if (typeof state === 'string') return kernel.refused(state, 'admission');
    const bytes = ownedCommand(input, limits.maxWriteBytes);
    if (typeof bytes === 'string') return kernel.refused(bytes, 'admission');
    if (state.pending >= limits.maxWritesPerSession || pending >= limits.maxWritesTotal) {
      return kernel.refused('busy', 'admission');
    }
    // Recorded before the first await: a later read sees the queue, a later write waits for this
    // one, and a close waits for it. The work before it is the reads in flight and the earlier
    // writes, so the writes of a session leave the queue in arrival order.
    const ahead = [...state.work].filter((work) => kernel.preempted?.(work) !== true);
    const work = tracker();
    state.work.add(work.promise);
    state.pending += 1;
    pending += 1;
    // Neither step rejects: each backend and host callback is contained in `writeChecked`.
    try {
      await Promise.allSettled(ahead);
      return await writeChecked(state, token, bytes);
    } finally {
      state.work.delete(work.promise);
      state.pending -= 1;
      pending -= 1;
      work.settle();
    }
  }

  async function write(
    handle: unknown,
    token: string,
    input: unknown
  ): Promise<AccessResult<DeliveredWrite<Answer, Summary>>> {
    counters.writes += 1;
    const result = await queued(handle, token, input);
    if (!result.ok) counters.writesRefused += 1;
    return result;
  }

  return Object.freeze({ write, pending: () => pending });
}
