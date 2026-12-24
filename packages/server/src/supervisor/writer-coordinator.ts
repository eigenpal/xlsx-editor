/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * One supervisor lease from the first edit check through durable storage and worker
 * confirmation. The worker applies a typed transaction to a private view. Before the
 * journal sync, its result belongs to no reader. After sync a retry finds its receipt,
 * including after a lost confirmation. The supervisor never opens XML or interprets a
 * command record (server design, sections 2 and 6).
 */
import type { ResidencyManager } from '../residency/manager';
import { isRevision } from '../workbook/protocol';
import { WRITE_INPUT_MAX_BYTES } from '../workbook-wire/write';
import { CalculationCoordinator, type CalculationPort } from './calculation-coordinator';
import type { CalculateRequest, CalculateResult } from './calculation-types';
import { isPositiveId } from './codes';
import type { MaintenanceDeps } from './maintenance';
import { SaveCoordinator, type SaveServices } from './save-coordinator';
import type { SaveRequest, SaveResult } from './save-types';
import type { Resident } from './supervisor-types';
import type { SupervisorEvent, WriterScope } from './telemetry';
import type { DeliveryObservation } from './save-delivery';
import type { WriteObservation } from './writer-observations';
import { gateAllows, releaseLease, type Transitions } from './wiring';
import { copyChunk } from './workbook-io';
import { confirmJournalWrite } from './writer-confirm';
import { writerReplayRoom } from './writer-open';
import { type PreparePort, prepareWrite } from './writer-prepare';
import type { WriterStorage } from './writer-storage';
import type { WriteRequest, WriteResult } from './writer-types';

export interface WriterPort extends PreparePort, SaveServices, CalculationPort {
  readonly residency: ResidencyManager;
  readonly transitions: Transitions;
  readonly storage: WriterStorage;
  sealed(): boolean;
  busy(session: number): boolean;
  closing(session: number): boolean;
  resident(session: number): Resident | undefined;
  /** Records a published result of `revision`, also for the next workers of the session. */
  sawResult(session: number, revision: number): void;
  retire(resident: Resident): void;
  /** A planned stop of a sound worker that holds a prepared edit that will not be committed. */
  discard(resident: Resident): void;
  maintenance(resident: Resident): MaintenanceDeps;
  /**
   * Gives one diagnostic event to the supervisor telemetry. It never throws and never waits, and
   * nothing here reads its effect: an observer cannot change an answer or a cleanup.
   */
  observing(): boolean;
  observe(event: SupervisorEvent, fromObserver?: boolean): void;
}

const failed = { ok: false, reason: 'write-failed' } as const;
const uncertain = { ok: false, reason: 'uncertain' } as const;
const aborted = { ok: false, reason: 'aborted' } as const;
const invalid = { ok: false, reason: 'invalid-command' } as const;

export class WriterCoordinator {
  readonly #p: WriterPort;
  #action = 0;
  readonly #saves: SaveCoordinator;
  readonly #running = new Map<number, Promise<WriteResult>>();
  readonly #calcs: CalculationCoordinator;

  constructor(port: WriterPort) {
    this.#saves = new SaveCoordinator(port);
    this.#p = port;
    this.#calcs = new CalculationCoordinator(
      port,
      (session) => this.#running.has(session) || this.#saves.busy(session)
    );
  }

  /** One calculation run of the session (`calculation-coordinator.ts`). */
  calculate(input: CalculateRequest): Promise<CalculateResult> {
    return this.#calcs.calculate(input);
  }

  servesResult(session: number, revision: number, sequence: number, writerToken?: number): boolean {
    return this.#calcs.servesResult(session, revision, sequence, writerToken);
  }

  busy(session: number): boolean {
    return this.#running.has(session) || this.#saves.busy(session);
  }

  blocksRead(session: number): boolean {
    return this.busy(session) || this.#calcs.busy(session);
  }

  /** The save of `supervisor.save`, with one `save-ended` event when it ends. */
  async save(input: SaveRequest): Promise<SaveResult> {
    const action = ++this.#action;
    const fromObserver = this.#p.observing();
    // A close can release an unpublished delivery before save() returns.
    let early: DeliveryObservation | undefined;
    let published = false;
    const observation = {
      writer: null as number | null,
      observe: (result: DeliveryObservation) => {
        if (!published) {
          early = result;
          return;
        }
        this.#p.observe(
          {
            kind: 'delivery-ended',
            atMs: this.#p.clock.now(),
            action,
            writer: observation.writer,
            ...result,
          },
          fromObserver
        );
      },
    };
    // A calculation run holds the worker: a save of the session waits for its end.
    const result = await this.#saves.save(
      input,
      (session) => this.#running.has(session) || this.#calcs.busy(session),
      observation
    );
    published = result.ok;
    this.#saveEnded(result, { writer: observation.writer, action }, fromObserver);
    if (result.ok && early) observation.observe(early);
    return result;
  }

  /** One `save-ended` event: the fenced header of a copy, or the fixed refusal. */
  #saveEnded(result: SaveResult, scope: WriterScope, fromObserver: boolean): void {
    try {
      const atMs = this.#p.clock.now();
      if (result.ok) {
        const { revision, bytes, caches } = result.header;
        this.#p.observe(
          { kind: 'save-ended', ...scope, atMs, outcome: 'saved', revision, bytes, caches },
          fromObserver
        );
      } else
        this.#p.observe(
          {
            kind: 'save-ended',
            ...scope,
            atMs,
            outcome: result.reason,
            revision: null,
            bytes: null,
            caches: null,
          },
          fromObserver
        );
    } catch {
      // A diagnostic never changes a result.
    }
  }

  cancelSaves(session?: number): void {
    this.#saves.cancel(session);
  }

  async idle(session?: number): Promise<void> {
    if (session === undefined) await Promise.all(this.#running.values());
    else await this.#running.get(session);
    await this.#calcs.idle(session);
    await this.#saves.idle(session);
  }

  async write(requestInput: WriteRequest): Promise<WriteResult> {
    const trace: WriteObservation = {
      action: ++this.#action,
      fromObserver: this.#p.observing(),
      writer: null,
      worker: null,
      job: null,
      origin: null,
    };
    const result = await this.#run(requestInput, trace);
    this.#answered(trace, result);
    return result;
  }

  async #run(requestInput: WriteRequest, trace: WriteObservation): Promise<WriteResult> {
    let input: WriteRequest;
    try {
      // Snapshot host fields before looking up a worker. Getter code can close it.
      const {
        tenant,
        workbook,
        session,
        request,
        generation,
        signal,
        checkExecution,
        checkCommit,
      } = requestInput;
      if (
        ![tenant, workbook, session, request].every(isPositiveId) ||
        typeof generation !== 'string' ||
        !/^[0-9a-f]{32}$/.test(generation) ||
        !(signal instanceof AbortSignal) ||
        typeof checkExecution !== 'function' ||
        typeof checkCommit !== 'function'
      )
        return invalid;
      const bytes = copyChunk(requestInput.bytes, WRITE_INPUT_MAX_BYTES);
      if (bytes === 'too-large') return { ok: false, reason: 'body-too-large' };
      if (!bytes?.length) return invalid;
      if (signal.aborted) return aborted;
      input = {
        tenant,
        workbook,
        session,
        request,
        generation,
        signal,
        checkExecution,
        checkCommit,
        bytes,
      };
    } catch {
      return invalid;
    }
    const { session } = input;
    // A write for an obsolete open cannot interrupt the current calculation.
    // The locked path checks once more after any suspension.
    const current = this.#p.resident(session);
    if (
      current?.state === 'live' &&
      (current.tenant !== input.tenant ||
        current.workbook !== input.workbook ||
        current.writerGeneration !== input.generation)
    )
      return { ok: false, reason: 'key-mismatch' };
    // An edit preempts the calculation run of its session, and keeps new runs out until it ends.
    const release = this.#calcs.hold(session);
    try {
      // Without a run the write takes the writer in this turn, as before.
      if (this.#calcs.busy(session)) await this.#calcs.preempt(session);
      return await this.#locked(input, trace);
    } finally {
      release();
    }
  }

  async #locked(input: WriteRequest, trace: WriteObservation): Promise<WriteResult> {
    const { session } = input;
    const port = this.#p;
    trace.writer = port.storage.observations(session);
    if (port.sealed()) return { ok: false, reason: 'closed' };
    if (this.busy(session) || port.closing(session) || port.busy(session))
      return { ok: false, reason: 'session-busy' };
    const resident = port.resident(session);
    if (!resident || resident.state !== 'live') return { ok: false, reason: 'not-resident' };
    if (
      resident.tenant !== input.tenant ||
      resident.workbook !== input.workbook ||
      resident.writerGeneration !== input.generation
    )
      return { ok: false, reason: 'key-mismatch' };
    const lease = port.residency.beginWork(session);
    if (!lease.ok) return { ok: false, reason: 'work-limit' };
    // Install the lock before a callback, even a synchronous refusal or a close.
    const action = Promise.resolve()
      .then(() => {
        trace.worker = resident.worker;
        this.#started(trace);
        return this.#execute(input, resident, trace);
      })
      .finally(() => {
        releaseLease(lease.value, port.transitions);
        this.#running.delete(session);
      });
    this.#running.set(session, action);
    // The answer event runs after the lock and the lease are released: an observer that calls
    // back in sees the session as the host does.
    return action;
  }

  #started(trace: WriteObservation): void {
    this.#p.observe(
      {
        kind: 'writer-attempt',
        atMs: this.#p.clock.now(),
        worker: trace.worker,
        action: trace.action,
        writer: trace.writer?.ordinal ?? null,
      },
      trace.fromObserver
    );
  }

  /**
   * One `writer-answered` event for an `ok` result: fixed codes and revisions only. The request
   * id, the digest, the record and the selection stay here.
   */
  #answered(trace: WriteObservation, result: WriteResult): void {
    try {
      const { worker, job, origin, action } = trace;
      const writer = trace.writer?.ordinal ?? null;
      // A call refused before it took the writer lock still has a distinct attempt.
      if (worker === null) this.#started(trace);
      if (!result.ok) {
        this.#p.observe(
          {
            kind: 'writer-stopped',
            atMs: this.#p.clock.now(),
            writer,
            action,
            job,
            reason: result.reason,
          },
          trace.fromObserver
        );
        return;
      }
      if (worker === null) return;
      const a = result.answer;
      const atMs = this.#p.clock.now();
      if (a.kind === 'refused') {
        this.#p.observe(
          {
            kind: 'writer-answered',
            action,
            writer,
            job,
            origin,
            atMs,
            worker,
            command: 'none',
            answer: 'refused',
            outcome: 'none',
            revision: a.revision,
            history: 'none',
            code: a.code,
          },
          trace.fromObserver
        );
        return;
      }
      const committed = a.kind === 'committed';
      this.#p.observe(
        {
          kind: 'writer-answered',
          action,
          writer,
          job,
          origin,
          atMs,
          worker,
          command: a.receipt.kind,
          answer: committed ? 'committed' : 'duplicate',
          outcome: committed ? a.receipt.outcome : 'none',
          revision: a.receipt.revision,
          history: committed ? a.change.history : 'none',
          code: 'none',
        },
        trace.fromObserver
      );
    } catch {
      // A diagnostic never changes a result.
    }
  }

  async #execute(
    input: WriteRequest,
    resident: Resident,
    trace: WriteObservation
  ): Promise<WriteResult> {
    const port = this.#p;
    const { session } = input;
    const summary = resident.summary;
    const live = () => resident.state === 'live' && port.resident(session) === resident;
    const active = () =>
      !input.signal.aborted && !port.sealed() && !port.closing(session) && live();
    let retire = false;
    // A cooperative cancellation or a denied commit leaves no durable write. A
    // clean stop discards any private preparation without counting a worker loss.
    let discard = false;
    let committing = false;
    try {
      if (!summary || !active()) return aborted;
      const storage = await port.storage.active(session, resident.launch, () => {
        const opened = port.residency.openStorage(session);
        return opened.ok ? opened.value : null;
      });
      if (!active()) return aborted;
      if (!storage) {
        retire = true;
        return failed;
      }
      const journal = storage.journal;
      const before = journal.state;
      if (
        before.closed ||
        (!storage.replayOnly && before.writerToken !== resident.launch) ||
        before.revision !== summary.revision ||
        storage.replayInfo().generation !== input.generation
      ) {
        retire = true;
        return failed;
      }
      // A prepared edit lives on the worker until confirmed. Discard that worker on any
      // uncertain answer. Even a failed transport can have left a private edit pending.
      retire = true;
      const result = await prepareWrite(port, input, summary.revision, active, trace);
      if (!result.ok) {
        retire = result.started;
        discard = result.reason === 'aborted';
        const { started: _started, ...failure } = result;
        return failure;
      }
      const answer = result.reply;
      if (answer.kind === 'refused') {
        retire =
          answer.code === 'closed' || answer.code === 'disposed' || answer.code === 'diverged';
        if (!retire && answer.revision !== summary.revision) {
          retire = true;
          return failed;
        }
        return active() ? { ok: true, answer, summary } : aborted;
      }
      const { receipt } = answer;
      const contentDigest = Buffer.from(receipt.contentDigest, 'hex');
      if (answer.kind === 'duplicate') {
        const seen = journal.lookup(receipt.requestId, contentDigest);
        // The journal and worker use the same receipt limit. Once
        // the durable window expires an ID the client must resynchronize.
        if (seen.kind === 'expired' && receipt.revision <= summary.revision) {
          retire = false;
          return active()
            ? {
                ok: true,
                answer: {
                  kind: 'refused',
                  code: 'request-expired',
                  field: null,
                  storeCode: null,
                  revision: summary.revision,
                },
                summary,
              }
            : aborted;
        }
        if (
          seen.kind !== 'duplicate' ||
          seen.revision !== receipt.revision ||
          receipt.revision > summary.revision
        )
          return failed;
        retire = false;
        trace.origin = trace.writer?.origin(receipt.requestId) ?? null;
        return active() ? { ok: true, answer, summary } : aborted;
      }
      if (receipt.baseRevision !== summary.revision) return failed;
      // The command codec also carries large sequence numbers. Workbook
      // summaries can represent only positive 32-bit revisions.
      if (storage.replayOnly || !isRevision(receipt.revision)) {
        discard = true;
        return { ok: false, reason: 'write-capacity' };
      }
      if (!storage.writable()) return failed;
      // The host treats a failure after checkCommit as a possible durable write. A
      // known capacity refusal must leave reads available at the old revision.
      const bytes = answer.record.byteLength;
      const admission = journal.admit(bytes);
      if (admission === 'closed') return failed;
      if (admission !== 'ok' || !writerReplayRoom(port.maintenance(resident), storage, bytes)) {
        discard = true;
        return { ok: false, reason: 'write-capacity' };
      }
      if (!active() || !gateAllows(input.checkCommit) || !active()) {
        discard = true;
        return aborted;
      }
      // The writer token and the command digest are checked again by the journal.
      committing = true;
      // If the worker exits during sync, residency must count the loss against
      // the result of this append before it revokes the region or starts recovery.
      let finish!: () => void;
      resident.pendingSync = new Promise<void>((resolve) => {
        finish = resolve;
      });
      let commit;
      try {
        commit = await journal.commit({
          requestId: receipt.requestId,
          contentDigest,
          revision: receipt.revision,
          writerToken: resident.launch,
          payload: answer.record,
        });
        if (commit.kind === 'durable') resident.lastRevision = commit.revision;
      } finally {
        delete resident.pendingSync;
        finish();
      }
      // The frame is durable whatever follows: a lost confirm leaves a frame with no answer.
      if (commit.kind === 'durable') {
        trace.origin = trace.writer?.append(receipt.requestId, trace.action) ?? null;
        port.observe(
          {
            kind: 'journal-appended',
            writer: trace.writer?.ordinal ?? null,
            action: trace.action,
            origin: trace.origin,
            job: trace.job,
            command: receipt.kind,
            outcome: receipt.outcome,
            history: answer.change.history,
            atMs: port.clock.now(),
            worker: resident.worker,
            revision: commit.revision,
            sequence: commit.sequence,
            bytes,
          },
          trace.fromObserver
        );
      }
      if (commit.kind === 'refused') {
        // The journal refuses capacity before the first byte: nothing was written.
        discard = commit.reason === 'capacity' || commit.reason === 'too-large';
        return discard ? { ok: false, reason: 'write-capacity' } : failed;
      }
      if (commit.kind !== 'durable' || commit.revision !== receipt.revision || !live())
        return uncertain;
      // Publish the host summary only after the worker confirms its receipt.
      const confirmation = await confirmJournalWrite(
        port.maintenance(resident),
        receipt,
        commit.sequence
      );
      if (!confirmation || !live()) return uncertain;
      // The open counts stay with the supervisor: the host sees only `OpenSummary`.
      const { work: _work, ...summaryOnly } = confirmation.summary;
      const next = Object.freeze(summaryOnly);
      resident.summary = next;
      resident.lastRevision = next.revision;
      retire = false;
      if (!active()) return uncertain;
      return {
        ok: true,
        summary: next,
        answer: {
          kind: 'committed',
          receipt,
          change: answer.change,
          selection: answer.selection,
        },
      };
    } catch {
      return committing ? uncertain : failed;
    } finally {
      if (retire) {
        if (live()) {
          if (discard) port.discard(resident);
          else port.retire(resident);
        }
        // The exit listener starts the storage transition before this continuation runs.
        // A retry after a failed sync or confirmation must also wait for that transition.
        await resident.handle.outcome;
        await resident.detached;
      }
    }
  }
}
