/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The save path of a supervised editable session (server-workbook-calculation task 2.4; design
 * section 5, "Save and recovery"; sections 7 and 8 for delivery).
 *
 * A save asks the backend for a copy of the file at the revision that the host names, which must
 * be the session revision that the facade delivered last. The facade never reads the file: it
 * checks the saved header, counts the delivered bytes against it, and checks the grant at every
 * stage:
 *
 * - admission: `workbook.read` and `output.deliver` on the session document, for the session
 *   owner, and also `workbook.calculate` for `calculate-and-save`. An unattended stale save is
 *   refused before admission;
 * - execution: before the backend call and at each `checks.execution`;
 * - publication: at `checks.publication`, which the backend calls right before it publishes the
 *   complete and fenced copy, and again after the backend await;
 * - delivery: after the backend await, before the copy reaches the host, and before and after each
 *   read of a chunk (`delivered-copy.ts`), also through `checks.delivery`.
 *
 * A save runs alone through publication. A queued or active read or write, or any unfinished
 * save of this session, gives `busy`. Once delivery starts, the copy is immutable and the session
 * can accept new edits. The grant decisions live until the delivery ends, and are released on
 * every exit. A refusal can carry offers, such as `calculate-and-save` for
 * `calculation-required`. The facade never asks for a calculation on its own: the host must ask
 * for `calculate-and-save`.
 */

import type { DocumentId } from '../authority/identity.ts';
import type { AuthorityStage, DocumentOperation } from '../authority/types.ts';
import { tracker } from './checks.ts';
import { parseSave, saveOffers, saveReply, savedStatus, type ParsedSave } from './copy-checks.ts';
import type { DeliveryRefusal, SaveAccessResult } from './copy-types.ts';
import { deliverCopy } from './delivered-copy.ts';
import type { MutableSaveCounters, WorkbookSaveLimits } from './limits.ts';
import type { AccessFailure, SaveOffer, WorkbookSaveBackend } from './types.ts';
import type { UploadRefusal } from './upload.ts';
import type { Grant, WriteKernel, WriteSession } from './writes.ts';

/** The operations of a save without a calculation: the read of the workbook and its delivery. */
export const SAVE_OPERATIONS: readonly DocumentOperation[] = Object.freeze([
  'workbook.read',
  'output.deliver',
]);

/** The operations of `calculate-and-save`. */
export const CALCULATE_SAVE_OPERATIONS: readonly DocumentOperation[] = Object.freeze([
  'workbook.read',
  'output.deliver',
  'workbook.calculate',
]);

/** The session fields that the save path uses. */
export interface SaveSession extends WriteSession {
  /** A save of the session is in flight or in delivery. */
  saving: boolean;
}

/** What the facade lends the save path. Every member but the limits is the one writes use. */
export interface SaveKernel<State extends SaveSession, Summary, Answer> extends Omit<
  WriteKernel<State, Summary, Answer>,
  'limits' | 'counters' | 'backend'
> {
  readonly limits: WorkbookSaveLimits;
  readonly counters: MutableSaveCounters;
  readonly backend: WorkbookSaveBackend<Summary, unknown, unknown, Answer>;
}

export type SaveCall = (
  handle: unknown,
  token: string,
  input: unknown
) => Promise<SaveAccessResult>;

export function createSavePath<State extends SaveSession, Summary, Answer>(
  kernel: SaveKernel<State, Summary, Answer>
): { readonly save: SaveCall; active(): number } {
  const { limits, counters } = kernel;
  /** Saves in flight or in delivery in the facade. */
  let active = 0;
  /**
   * Copy releases in flight, by session. Each is in the session work too, so a close waits for
   * it, but it is not a read or a write: it does not hold back the next save.
   */
  const releasing = new WeakMap<State, number>();

  const refused = (
    failure: AccessFailure,
    stage: AuthorityStage,
    offers: readonly SaveOffer[] = []
  ): SaveAccessResult => {
    const base = kernel.refused<never>(failure, stage);
    if (base.ok) return base;
    return offers.length === 0 ? base : Object.freeze({ ...base, offers });
  };

  /**
   * Runs one admitted save. `finish` ends the save: it releases the grant and the session slot.
   * It is called once, by this call on a refusal, or by the delivery at its end.
   */
  async function saveAdmitted(
    state: State,
    parsed: ParsedSave,
    grant: Grant,
    finish: () => void
  ): Promise<SaveAccessResult> {
    let handedOff = false;
    // The save signal: the session close and the host signal both stop the backend work.
    const controller = new AbortController();
    const stopWork = () => controller.abort();
    const session = state.controller.signal;
    session.addEventListener('abort', stopWork, { once: true });
    parsed.signal.addEventListener('abort', stopWork, { once: true });
    if (session.aborted || parsed.signal.aborted) stopWork();
    try {
      // Admission ran host callbacks. A close inside them stops the save before backend work.
      if (!kernel.live(state)) return refused('session-closed', 'admission');
      const mismatch = kernel.ownerMismatch(grant, state);
      if (mismatch !== null) return refused(mismatch, 'admission');
      if (parsed.signal.aborted) return refused('cancelled', 'admission');
      const execution = kernel.checkpoint(state, grant, 'execution');
      if (execution !== null) return refused(execution.failure, execution.stage);
      if (parsed.signal.aborted) return refused('cancelled', 'execution');
      counters.backendSaves += 1;
      // The first refusal of a check wins, and it is the one the host gets. Execution and
      // publication are valid only while the backend call runs, delivery until the delivery ends.
      let inFlight = true;
      let delivering = true;
      let stopped: UploadRefusal | null = null;
      const stage = (valid: () => boolean, name: AuthorityStage) => (): boolean => {
        if (!valid() || stopped !== null) return false;
        stopped = kernel.checkpoint(state, grant, name);
        if (!stopped && kernel.live(state) && parsed.signal.aborted)
          stopped = { failure: 'cancelled', stage: name };
        return stopped === null;
      };
      const checks = Object.freeze({
        session,
        execution: stage(() => inFlight, 'execution'),
        publication: stage(() => inFlight, 'publication'),
        delivery: stage(() => delivering, 'delivery'),
      });
      const request = Object.freeze({
        generation: state.generation,
        revision: state.revision,
        kind: parsed.kind,
        unattended: parsed.unattended,
        maxOutputBytes: parsed.maxOutputBytes,
      });
      let raw: unknown;
      try {
        raw = await kernel.backend.save(state.key, request, controller.signal, checks);
      } catch {
        raw = undefined;
      } finally {
        inFlight = false;
      }
      const reply = saveReply(raw);
      /** A refusal after a copy arrived releases the copy first. */
      const drop = async (
        failure: AccessFailure,
        at: AuthorityStage
      ): Promise<SaveAccessResult> => {
        delivering = false;
        if (reply.ok) await releaseCopy(reply.release, reply.copy, state);
        return refused(failure, at);
      };
      if (!kernel.live(state)) return await drop('session-closed', 'publication');
      const stop = stopped as UploadRefusal | null;
      if (stop !== null) return await drop(stop.failure, stop.stage);
      if (!reply.ok) {
        return refused(reply.failure, 'execution', saveOffers(reply.offers, parsed.unattended));
      }
      if (reply.epoch !== state.epoch) return await drop('session-reloaded', 'publication');
      const status = savedStatus(reply.header, request.revision, parsed.maxOutputBytes);
      if (status === null) return await drop('backend-failed', 'publication');
      if (parsed.signal.aborted) return await drop('cancelled', 'publication');
      for (const at of ['publication', 'delivery'] as const) {
        const denied = kernel.checkpoint(state, grant, at);
        if (denied !== null) return await drop(denied.failure, denied.stage);
        if (parsed.signal.aborted) return await drop('cancelled', at);
      }
      const check = (): DeliveryRefusal | null => {
        if (checks.delivery()) return null;
        return (
          (stopped as UploadRefusal | null) ?? { failure: 'session-closed', stage: 'delivery' }
        );
      };
      handedOff = true;
      counters.copiesDelivered += 1;
      const copy = deliverCopy({
        status,
        chunks: reply.chunks,
        release: () => reply.release.call(reply.copy),
        deadlineMs: limits.maxDeliveryMs,
        check,
        session,
        signal: parsed.signal,
        delivered(bytes) {
          counters.chunksDelivered += 1;
          counters.bytesDelivered += bytes;
        },
        ended(complete, release) {
          delivering = false;
          if (complete) counters.copiesCompleted += 1;
          else counters.copiesStopped += 1;
          counters.copiesReleased += 1;
          // A close waits for the release of the copy, then closes the backend session.
          track(state, release);
          session.removeEventListener('abort', stopWork);
          parsed.signal.removeEventListener('abort', stopWork);
          finish();
        },
      });
      return { ok: true, value: copy };
    } finally {
      if (!handedOff) {
        session.removeEventListener('abort', stopWork);
        parsed.signal.removeEventListener('abort', stopWork);
        finish();
      }
    }
  }

  /** Releases a copy that never reached the host. A close waits for the release. */
  function releaseCopy(release: () => unknown, copy: object, state: State): Promise<void> {
    counters.copiesReleased += 1;
    let releasing: Promise<unknown>;
    try {
      releasing = Promise.resolve(release.call(copy));
    } catch (error) {
      releasing = Promise.reject(error);
    }
    const settled = releasing.then(
      () => undefined,
      () => undefined
    );
    track(state, settled);
    return settled;
  }

  /** Keeps a copy release in the session work set until it settles, so a close waits for it. */
  function track(state: State, work: Promise<void>): void {
    state.work.add(work);
    releasing.set(state, (releasing.get(state) ?? 0) + 1);
    void work.then(() => {
      state.work.delete(work);
      releasing.set(state, releasing.get(state)! - 1);
    });
  }

  async function admitted(
    state: State,
    token: string,
    parsed: ParsedSave
  ): Promise<SaveAccessResult> {
    const operations =
      parsed.kind === 'calculate-and-save' ? CALCULATE_SAVE_OPERATIONS : SAVE_OPERATIONS;
    // Admission can call the host synchronously. Reserve the session and the
    // global slot first, so a save from that callback observes both limits.
    let held: Grant | undefined;
    state.saving = true;
    state.pending += 1;
    active += 1;
    const work = tracker();
    state.work.add(work.promise);
    let finished = false;
    const finish = (): void => {
      if (finished) return;
      finished = true;
      state.saving = false;
      active -= 1;
      if (held) kernel.release(held);
    };
    try {
      const grant = kernel.admit(token, state.document as DocumentId, operations);
      if ('failure' in grant) {
        finish();
        return refused(grant.failure, grant.stage);
      }
      held = grant;
      return await saveAdmitted(state, parsed, grant, finish);
    } catch {
      finish();
      return refused('host-failed', held ? 'execution' : 'admission');
    } finally {
      state.work.delete(work.promise);
      state.pending -= 1;
      work.settle();
    }
  }

  async function checked(
    handle: unknown,
    token: string,
    input: unknown
  ): Promise<SaveAccessResult> {
    kernel.sweep();
    const state = kernel.lookup(handle);
    if (typeof state === 'string') return refused(state, 'admission');
    const parsed = parseSave(input);
    if (typeof parsed === 'string') return refused(parsed, 'admission');
    // Parsing runs host accessors of the input. A close from inside them stops the save.
    if (!kernel.live(state)) return refused('session-closed', 'admission');
    // Mirrors the save policy: no person can confirm a stale file for an unattended caller.
    if (parsed.kind === 'stale-save' && parsed.unattended) {
      return refused('unattended-stale', 'admission');
    }
    if (state.uncertain) return refused('uncertain', 'admission');
    if (parsed.revision !== state.revision) return refused('stale-revision', 'admission');
    const inFlight = state.work.size - (releasing.get(state) ?? 0);
    if (state.saving || state.pending > 0 || inFlight > 0 || active >= limits.maxSavesTotal) {
      return refused('busy', 'admission');
    }
    if (parsed.signal.aborted) return refused('cancelled', 'admission');
    return admitted(state, token, parsed);
  }

  async function save(handle: unknown, token: string, input: unknown): Promise<SaveAccessResult> {
    counters.saves += 1;
    let result: SaveAccessResult;
    try {
      result = await checked(handle, token, input);
    } catch {
      result = refused('host-failed', 'admission');
    }
    if (!result.ok) counters.savesRefused += 1;
    return result;
  }

  return Object.freeze({ save, active: () => active });
}
