/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The calculation path of a supervised editable session (server task 3.7; design section 4,
 * "Calculation controls and feedback"). A host asks for one explicit calculation of the revision
 * that the session delivered last. The facade never evaluates and never reads a result: it
 * validates a copy of the request, checks the grant at every stage, and delivers only the fixed
 * answer of the backend with revisions, the private writer token, codes and aggregate counts.
 *
 * - admission: `workbook.calculate` and `workbook.read` on the session document, for the session
 *   owner. Only `explicit` work: automatic work has no approval (server task 6.4), so it gives
 *   `calculation-refused` with `automatic-not-approved`, and a save calculation belongs to
 *   `calculate-and-save`, so it gives `invalid-request`;
 * - execution: before the backend call and at each `checkExecution`;
 * - publication and delivery: after the backend await, before the answer leaves the facade.
 *
 * Calculations of a session run beside its reads, never while a write or a save is queued or in
 * flight, and only at the delivered revision. A calculation holds one of the read slots that it
 * shares with the reads (`read-slots.ts`), so `maxReadsTotal` bounds both kinds together. A host
 * signal and a close stop it at every stage, after the backend await too, and a write that ended
 * `uncertain` meanwhile refuses its answer. A write that arrives later does not wait for them:
 * the backend preempts the calculation, which gives `preempted`. A close waits for them. Identical
 * requests in flight share one run in the backend, and the answer says so (`joined`).
 *
 * Scheduling is a project decision: ECMA-376 does not cover it.
 */

import type { DocumentId } from '../authority/identity.ts';
import type { AuthorityStage, DocumentOperation } from '../authority/types.ts';
import type { CalculationRequest } from '../workbook-calculation/request/types.ts';
import { validateCalculationRequest } from '../workbook-calculation/request/validate.ts';
import {
  CALCULATION_FAILURES,
  type CalculationFailureCode,
  decodeCalculationReply,
  encodeCalculationReply,
} from '../workbook-wire/calculation-reply.ts';
import { backendFailure, tracker } from './checks.ts';
import type { WorkbookAccessLimits } from './limits.ts';
import type { ReadSlots } from './read-slots.ts';
import type {
  AccessFailure,
  BackendCalculateResult,
  CalculationAccessResult,
  WorkbookSaveBackend,
} from './types.ts';
import { CALCULATE_BACKEND_FAILURES } from './types.ts';
import type { UploadRefusal } from './upload.ts';
import type { Grant, WriteKernel } from './writes.ts';
import type { SaveSession } from './saves.ts';

/** The operations of a calculation: the calculation, and the read of its answer. */
export const CALCULATE_OPERATIONS: readonly DocumentOperation[] = Object.freeze([
  'workbook.calculate',
  'workbook.read',
]);

/** What the facade lends the calculation path. Every member but the limits is the one writes use. */
export interface CalculationKernel<State extends SaveSession> extends Omit<
  WriteKernel<State, unknown, unknown>,
  'limits' | 'counters' | 'backend'
> {
  /** In-flight bounds: the read bounds, which calculations share with reads. */
  readonly limits: Pick<WorkbookAccessLimits, 'maxReadsPerSession' | 'maxReadsTotal'>;
  /** The `maxReadsTotal` slots of the facade, which the reads take too. */
  readonly slots: ReadSlots;
  readonly backend: WorkbookSaveBackend<unknown, unknown, unknown, unknown>;
}

export type CalculateCall = (
  handle: unknown,
  token: string,
  input: unknown
) => Promise<CalculationAccessResult>;

interface ParsedCalculation {
  readonly request: CalculationRequest;
  readonly signal: AbortSignal | null;
}

/** A validated copy of the host input, or why it is refused. Reads each field once. */
function parse(input: unknown): ParsedCalculation | AccessFailure | 'automatic' {
  try {
    if (typeof input !== 'object' || input === null) return 'invalid-request';
    const { revision, job, mode, scope, signal } = input as Record<string, unknown>;
    if (signal !== undefined && !(signal instanceof AbortSignal)) return 'invalid-request';
    const read = validateCalculationRequest({ revision, job, mode, scope });
    if (!read.ok) return 'invalid-request';
    if (read.request.job === 'automatic') return 'automatic';
    if (read.request.job !== 'explicit') return 'invalid-request';
    return { request: read.request, signal: signal ?? null };
  } catch {
    return 'invalid-request';
  }
}

const isCalculationCode = (value: unknown): value is CalculationFailureCode =>
  CALCULATION_FAILURES.some((code) => code === value);

/** The checked backend reply. Anything else is `backend-failed`. */
function calculateReply(
  raw: unknown
):
  | Extract<BackendCalculateResult, { ok: true }>
  | { ok: false; failure: AccessFailure; calculation?: CalculationFailureCode } {
  try {
    if (typeof raw !== 'object' || raw === null) return { ok: false, failure: 'backend-failed' };
    const { ok, epoch, reply, joined, failure, calculation } = raw as Record<string, unknown>;
    if (ok === false) {
      // The calculation codes pass through. Every other failure maps as for a read.
      const access = CALCULATE_BACKEND_FAILURES.some((code) => code === failure)
        ? (failure as AccessFailure)
        : backendFailure(failure);
      return isCalculationCode(calculation)
        ? { ok: false, failure: access, calculation }
        : { ok: false, failure: access };
    }
    // The codec checks every field, bound and relation, and the decoded value is an own copy.
    const bytes = ok === true ? encodeCalculationReply(reply) : null;
    const copy = bytes === null ? null : decodeCalculationReply(bytes);
    if (copy?.ok !== true || !Number.isSafeInteger(epoch) || typeof joined !== 'boolean')
      return { ok: false, failure: 'backend-failed' };
    return { ok: true, epoch: epoch as number, reply: copy, joined };
  } catch {
    return { ok: false, failure: 'backend-failed' };
  }
}

export function createCalculationPath<State extends SaveSession>(
  kernel: CalculationKernel<State>
): {
  readonly calculate: CalculateCall;
  /** Work of a calculation: a write does not wait for it, because the backend preempts it. */
  isCalculation(work: Promise<void>): boolean;
  /** Stable until a different result of this session reaches the host. */
  publication(state: State): object | undefined;
} {
  const { limits, slots } = kernel;
  /** The last answer that each session delivered, by its open: private to this path. */
  const delivered = new WeakMap<
    State,
    { readonly generation: string; readonly token: number; readonly sequence: number }
  >();
  const works = new WeakSet<Promise<void>>();

  const refused = (
    failure: AccessFailure,
    stage: AuthorityStage,
    calculation?: CalculationFailureCode
  ): CalculationAccessResult => {
    const base = kernel.refused<never>(failure, stage);
    if (base.ok || calculation === undefined) return base;
    return Object.freeze({ ...base, calculation });
  };

  async function admitted(
    state: State,
    token: string,
    parsed: ParsedCalculation,
    calculate: NonNullable<WorkbookSaveBackend<unknown, unknown, unknown, unknown>['calculate']>
  ): Promise<CalculationAccessResult> {
    const admitted = kernel.admit(token, state.document as DocumentId, CALCULATE_OPERATIONS);
    if ('failure' in admitted) return refused(admitted.failure, admitted.stage);
    const grant: Grant = admitted;
    // The calculation signal: the session close and the host signal both stop the backend work.
    const controller = new AbortController();
    const stop = () => controller.abort();
    const session = state.controller.signal;
    session.addEventListener('abort', stop, { once: true });
    parsed.signal?.addEventListener('abort', stop, { once: true });
    try {
      if (session.aborted || parsed.signal?.aborted) stop();
      // Admission ran host callbacks. A close inside them stops the run before backend work.
      if (!kernel.live(state)) return refused('session-closed', 'admission');
      const mismatch = kernel.ownerMismatch(grant, state);
      if (mismatch !== null) return refused(mismatch, 'admission');
      if (parsed.signal?.aborted) return refused('cancelled', 'admission');
      const execution = kernel.checkpoint(state, grant, 'execution');
      if (execution !== null) return refused(execution.failure, execution.stage);
      if (parsed.signal?.aborted) return refused('cancelled', 'execution');
      // Each check is valid only while the backend call runs. The first refusal wins, and a host
      // signal that the check sees aborted is `cancelled`, as for a save.
      let running = true;
      let stopped: UploadRefusal | null = null;
      const checkExecution = (): boolean => {
        if (!running || stopped !== null) return false;
        stopped = kernel.checkpoint(state, grant, 'execution');
        if (stopped === null && kernel.live(state) && parsed.signal?.aborted)
          stopped = { failure: 'cancelled', stage: 'execution' };
        return stopped === null;
      };
      const request = Object.freeze({
        generation: state.generation,
        revision: state.revision,
        calculation: parsed.request,
      });
      let raw: unknown;
      try {
        raw = await calculate.call(
          kernel.backend,
          state.key,
          request,
          controller.signal,
          checkExecution,
          session
        );
      } catch {
        raw = undefined;
      } finally {
        running = false;
      }
      const reply = calculateReply(raw);
      if (!kernel.live(state)) return refused('session-closed', 'publication');
      const denied = stopped as UploadRefusal | null;
      if (denied !== null) return refused(denied.failure, denied.stage);
      if (parsed.signal?.aborted) return refused('cancelled', 'publication');
      // Each stage check runs host callbacks. The checkpoint itself sees a close that they cause;
      // a host signal that they abort stops the delivery here, as for a save, so nothing of the
      // worker leaves after an abort. They run synchronously: no write ends inside them.
      const cleared = (): CalculationAccessResult | null => {
        for (const stage of ['publication', 'delivery'] as const) {
          const check = kernel.checkpoint(state, grant, stage);
          if (check !== null) return refused(check.failure, check.stage);
          if (parsed.signal?.aborted) return refused('cancelled', stage);
        }
        return null;
      };
      if (!reply.ok) {
        // A calculation code is a worker diagnostic: it leaves only past publication and delivery.
        const held = reply.calculation === undefined ? null : cleared();
        return held ?? refused(reply.failure, 'execution', reply.calculation);
      }
      // A write that ended `uncertain` during the await leaves no revision to vouch for. A failed
      // reply keeps its own code, such as `preempted`.
      if (state.uncertain) return refused('uncertain', 'publication');
      const answer = reply.reply;
      // Only the open, at the revision and writer that the host named, makes it current.
      if (reply.epoch !== state.epoch || answer.generation !== state.generation)
        return refused('session-reloaded', 'publication');
      if (answer.revision !== request.revision || state.revision !== request.revision)
        return refused('stale-revision', 'publication');
      const held = cleared();
      if (held !== null) return held;
      // A delayed answer never follows a newer one of the same open: the writer token and, for one
      // token, the result sequence only rise. Joined requests share one answer, so an equal one
      // passes.
      if (kernel.backend.calculationCurrent?.(state.key, answer) === false)
        return refused('stale-revision', 'publication');
      const last = delivered.get(state);
      if (
        last !== undefined &&
        last.generation === answer.generation &&
        (answer.writerToken < last.token ||
          (answer.writerToken === last.token && answer.resultSequence < last.sequence))
      )
        return refused('stale-revision', 'publication');
      // A joined or repeated reply must not invalidate an in-flight page of the same result.
      if (
        last?.generation !== answer.generation ||
        last.token !== answer.writerToken ||
        last.sequence !== answer.resultSequence
      )
        delivered.set(state, {
          generation: answer.generation,
          token: answer.writerToken,
          sequence: answer.resultSequence,
        });
      return {
        ok: true,
        value: Object.freeze({
          revision: answer.revision,
          resultSequence: answer.resultSequence,
          generation: answer.generation,
          // Host only: the writer token orders the answers of one open. No browser sees it.
          writerToken: answer.writerToken,
          run: answer.run,
          counts: answer.counts,
          diagnostic: answer.diagnostic,
          joined: reply.joined,
        }),
      };
    } finally {
      session.removeEventListener('abort', stop);
      parsed.signal?.removeEventListener('abort', stop);
      kernel.release(grant);
    }
  }

  async function checked(
    handle: unknown,
    token: string,
    input: unknown
  ): Promise<CalculationAccessResult> {
    kernel.sweep();
    const state = kernel.lookup(handle);
    if (typeof state === 'string') return refused(state, 'admission');
    const parsed = parse(input);
    if (parsed === 'automatic')
      return refused('calculation-refused', 'admission', 'automatic-not-approved');
    if (typeof parsed === 'string') return refused(parsed, 'admission');
    // Parsing runs host accessors of the input. A close from inside them stops the run.
    if (!kernel.live(state)) return refused('session-closed', 'admission');
    if (state.uncertain) return refused('uncertain', 'admission');
    if (parsed.request.revision !== state.revision) return refused('stale-revision', 'admission');
    const busy = () =>
      state.saving ||
      state.pending > 0 ||
      state.work.size >= limits.maxReadsPerSession ||
      slots.full;
    if (busy()) return refused('busy', 'admission');
    if (parsed.signal?.aborted) return refused('cancelled', 'admission');
    let calculate: WorkbookSaveBackend<unknown, unknown, unknown, unknown>['calculate'];
    try {
      calculate = kernel.backend.calculate;
    } catch {
      calculate = undefined;
    }
    if (typeof calculate !== 'function') return refused('calculation-unavailable', 'admission');
    // The backend getter is a host callback: a close, a write, a read or a calculation inside it
    // changes the state, so the checks run again before the slot is taken.
    if (!kernel.live(state)) return refused('session-closed', 'admission');
    if (state.uncertain) return refused('uncertain', 'admission');
    if (busy() || !slots.take()) return refused('busy', 'admission');
    // Recorded before any callback: a nested call sees the slot taken, and a close waits.
    const work = tracker();
    works.add(work.promise);
    state.work.add(work.promise);
    try {
      return await admitted(state, token, parsed, calculate);
    } catch {
      return refused('host-failed', 'execution');
    } finally {
      state.work.delete(work.promise);
      slots.give();
      work.settle();
    }
  }

  async function calculate(
    handle: unknown,
    token: string,
    input: unknown
  ): Promise<CalculationAccessResult> {
    try {
      return await checked(handle, token, input);
    } catch {
      return refused('host-failed', 'admission');
    }
  }

  return Object.freeze({
    calculate,
    publication: (state: State) => delivered.get(state),
    isCalculation: (work: Promise<void>) => works.has(work),
  });
}
