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
import { isPositiveId } from './codes';
import type { MaintenanceDeps } from './maintenance';
import { SaveCoordinator, type SaveServices } from './save-coordinator';
import type { SaveRequest, SaveResult } from './save-types';
import type { Resident } from './supervisor-types';
import { gateAllows, releaseLease, type Transitions } from './wiring';
import { copyChunk } from './workbook-io';
import { confirmJournalWrite } from './writer-confirm';
import { writerReplayRoom } from './writer-open';
import { type PreparePort, prepareWrite } from './writer-prepare';
import type { WriterStorage } from './writer-storage';
import type { WriteRequest, WriteResult } from './writer-types';

export interface WriterPort extends PreparePort, SaveServices {
  readonly residency: ResidencyManager;
  readonly transitions: Transitions;
  readonly storage: WriterStorage;
  sealed(): boolean;
  busy(session: number): boolean;
  closing(session: number): boolean;
  resident(session: number): Resident | undefined;
  retire(resident: Resident): void;
  /** A planned stop of a sound worker that holds a prepared edit that will not be committed. */
  discard(resident: Resident): void;
  maintenance(resident: Resident): MaintenanceDeps;
}

const failed = { ok: false, reason: 'write-failed' } as const;
const uncertain = { ok: false, reason: 'uncertain' } as const;
const aborted = { ok: false, reason: 'aborted' } as const;
const invalid = { ok: false, reason: 'invalid-command' } as const;

export class WriterCoordinator {
  readonly #p: WriterPort;
  readonly #saves: SaveCoordinator;
  readonly #running = new Map<number, Promise<WriteResult>>();

  constructor(port: WriterPort) {
    this.#saves = new SaveCoordinator(port);
    this.#p = port;
  }

  busy(session: number): boolean {
    return this.#running.has(session) || this.#saves.busy(session);
  }

  save(input: SaveRequest): Promise<SaveResult> {
    return this.#saves.save(input, (session) => this.#running.has(session));
  }

  cancelSaves(session?: number): void {
    this.#saves.cancel(session);
  }

  async idle(session?: number): Promise<void> {
    if (session === undefined) await Promise.all(this.#running.values());
    else await this.#running.get(session);
    await this.#saves.idle(session);
  }

  async write(requestInput: WriteRequest): Promise<WriteResult> {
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
    const port = this.#p;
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
      .then(() => this.#execute(input, resident))
      .finally(() => {
        releaseLease(lease.value, port.transitions);
        this.#running.delete(session);
      });
    this.#running.set(session, action);
    return action;
  }

  async #execute(input: WriteRequest, resident: Resident): Promise<WriteResult> {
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
      const result = await prepareWrite(port, input, summary.revision, active);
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
