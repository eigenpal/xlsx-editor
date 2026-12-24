/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Save a single pinned edit revision (server design, section 5). Only the worker
 * can inspect x:calcPr (CT_CalcPr, ECMA-376 Part 1, 18.2.2) or x:sheetCalcPr
 * (CT_SheetCalcPr, 18.3.1.79). The supervisor checks the writer lease and the
 * completed file before the host can read any bytes.
 */
import type { AdmissionController } from '../admission/controller';
import type { SaveLease } from '../residency/manager-types';
import type { TransportClock } from '../transport/clock';
import { isRevision } from '../workbook/protocol';
import { SAVE_HEADER_BYTES } from '../workbook-wire/save';
import { isPositiveId } from './codes';
import { deliverCopy, type DeliveryObservation } from './save-delivery';

export interface SaveObservation {
  writer: number | null;
  observe(result: DeliveryObservation): void;
}
import { saveOperation, type SavePort } from './save-operation';
import type { SaveRequest, SaveResult } from './save-types';
import type { Resident } from './supervisor-types';
import { gateAllows, releaseLease } from './wiring';
import type { WriterPort } from './writer-coordinator';

export interface SaveServices extends SavePort {
  readonly admission: AdmissionController;
  readonly clock: TransportClock;
}

interface Pending {
  readonly abort: AbortController;
  readonly stopped: Promise<void>;
  publishing: boolean;
}

const invalid = { ok: false, reason: 'invalid-command' } as const;
const aborted = { ok: false, reason: 'aborted' } as const;
const failed = { ok: false, reason: 'save-failed' } as const;
const lost = { ok: false, reason: 'lease-lost' } as const;
const busy = { ok: false, reason: 'session-busy' } as const;

// Read each field once. In particular a host callback or a getter could close
// the session while the request is being built.
function snapshot(input: SaveRequest, shutdown: AbortSignal): SaveRequest | null {
  try {
    const {
      tenant,
      workbook,
      session,
      generation,
      request,
      signal,
      revision,
      kind,
      unattended,
      maxOutputBytes,
      checkExecution,
      checkPublication,
      checkDelivery,
    } = input;
    if (
      ![tenant, workbook, session, request, maxOutputBytes].every(isPositiveId) ||
      !isRevision(revision) ||
      typeof generation !== 'string' ||
      !/^[0-9a-f]{32}$/.test(generation) ||
      !(signal instanceof AbortSignal) ||
      typeof unattended !== 'boolean' ||
      (kind !== 'plain' && kind !== 'stale-save' && kind !== 'calculate-and-save') ||
      typeof checkExecution !== 'function' ||
      typeof checkPublication !== 'function' ||
      typeof checkDelivery !== 'function'
    )
      return null;
    // Keep cancellation observable through the final delivery check. Releasing
    // the slot can unregister the pending job before its last chunk leaves.
    const lifetime = AbortSignal.any([signal, shutdown]);
    return {
      tenant,
      workbook,
      session,
      generation,
      request,
      signal: lifetime,
      revision,
      kind,
      unattended,
      maxOutputBytes,
      checkExecution,
      checkPublication,
      checkDelivery,
    };
  } catch {
    return null;
  }
}

export class SaveCoordinator {
  readonly #p: WriterPort;
  readonly #pending = new Map<number, Pending>();

  constructor(port: WriterPort) {
    this.#p = port;
  }

  busy(session: number): boolean {
    // Delivery holds immutable bytes, not the writer. New edits can proceed.
    return this.#pending.get(session)?.publishing ?? false;
  }

  cancel(session?: number): void {
    for (const [id, job] of this.#pending) {
      if (session === undefined || session === id) job.abort.abort();
    }
  }

  async idle(session?: number): Promise<void> {
    if (session !== undefined) await this.#pending.get(session)?.stopped;
    else await Promise.all(Array.from(this.#pending.values(), (j) => j.stopped));
  }

  async save(
    raw: SaveRequest,
    editing: (session: number) => boolean,
    observation?: SaveObservation
  ): Promise<SaveResult> {
    const abort = new AbortController();
    const input = snapshot(raw, abort.signal);
    if (!input) return invalid;
    const port = this.#p;
    const { session, kind, unattended, maxOutputBytes, signal } = input;
    if (observation) observation.writer = port.storage.observations(session)?.ordinal ?? null;
    if (port.sealed()) return { ok: false, reason: 'closed' };
    if (signal.aborted) return aborted;
    if (
      this.#pending.has(session) ||
      editing(session) ||
      port.closing(session) ||
      port.busy(session)
    )
      return busy;
    const resident = port.resident(session);
    if (resident?.state !== 'live') return { ok: false, reason: 'not-resident' };
    if (
      resident.tenant !== input.tenant ||
      resident.workbook !== input.workbook ||
      resident.writerGeneration !== input.generation
    )
      return { ok: false, reason: 'key-mismatch' };
    if (resident.summary?.revision !== input.revision)
      return { ok: false, reason: 'stale-revision' };
    if (kind === 'stale-save' && unattended) return { ok: false, reason: 'unattended-stale' };
    const { limits } = port.maintenance(resident);
    if (
      maxOutputBytes > limits.residency.saveSlotBytes ||
      maxOutputBytes > limits.transport.channels.job.maxBodyBytes - SAVE_HEADER_BYTES
    )
      return { ok: false, reason: 'too-large' };
    const work = port.residency.beginWork(session);
    if (!work.ok) return { ok: false, reason: 'work-limit' };
    let finish!: () => void;
    const stopped = new Promise<void>((resolve) => {
      finish = resolve;
    });
    const pending = { abort, stopped, publishing: true };
    this.#pending.set(session, pending);
    const ended = async () => {
      // Delivery no longer holds the work lease. If the writer stopped,
      // wait for its storage before allowing another save or a handoff.
      try {
        if (!pending.publishing && resident.detached) await resident.detached;
      } finally {
        if (this.#pending.get(session) === pending) this.#pending.delete(session);
        finish();
      }
    };
    try {
      const result = await this.#execute(input, resident, ended, observation);
      if (!result.ok) return result;
      if (signal.aborted || port.closing(session) || port.sealed()) {
        await result.delivery.release();
        return aborted;
      }
      pending.publishing = false;
      return result;
    } catch {
      return failed;
    } finally {
      releaseLease(work.value, port.transitions);
      if (pending.publishing) {
        // A worker loss starts an independent transition that clears the file
        // slot. Release our work lease first, then let an immediate retry run.
        if (resident.detached) await resident.detached;
        await ended();
      }
    }
  }

  async #execute(
    input: SaveRequest,
    resident: Resident,
    ended: () => Promise<void>,
    observation?: SaveObservation
  ): Promise<SaveResult> {
    const port = this.#p;
    const { session, revision, signal } = input;
    const summary = resident.summary;
    const live = () =>
      !signal.aborted &&
      !port.sealed() &&
      !port.closing(session) &&
      resident.state === 'live' &&
      port.resident(session) === resident;
    if (!summary || !live()) return aborted;
    const { limits, ioChunkBytes } = port.maintenance(resident);
    const storage = await port.storage.active(session, resident.launch, () => {
      const open = port.residency.openStorage(session);
      return open.ok ? open.value : null;
    });
    if (!live()) return aborted;
    if (!storage || storage.replayInfo().generation !== input.generation) return lost;
    if (storage.replayOnly) return { ok: false, reason: 'save-capacity' };
    const current = () => {
      if (!live() || resident.summary !== summary || !storage.writable()) return false;
      const state = storage.journal.state;
      return !state.closed && state.writerToken === resident.launch && state.revision === revision;
    };
    if (!current()) return lost;
    const grant = await this.#acquire(input, limits.admission.queueExpiryMs);
    if (!grant.ok) return grant;
    const lease = grant.lease;
    let published = false;
    try {
      if (signal.aborted) return aborted;
      if (!current() || lease.access.revoked) return lost;
      const held = port.residency.pin(session, revision);
      if (!held.ok) return { ok: false, reason: 'work-limit' };
      try {
        // The wire reserves zero for a workbook without calculated results.
        // Admission uses positive layer IDs, including the imported layer.
        const layer = { session, revision, generation: summary.generation + 1 };
        const pin = port.admission.pin(resident.worker, layer, 'save');
        if (!pin.ok) return { ok: false, reason: 'work-limit' };
        try {
          const result = await saveOperation(
            port,
            input,
            lease,
            resident.launch,
            summary.sheets,
            ioChunkBytes,
            current
          );
          if (!result.ok) return result;
          if (!current() || lease.access.revoked) return lost;
          if (!gateAllows(input.checkPublication) || !current() || lease.access.revoked)
            return aborted;
          const { header } = result;
          // A file with results was made: a later save of the revision must not lose them.
          if (header.ok && header.caches === 'current') port.sawResult(session, revision);
          if (!header.ok) return { ok: false, reason: header.failure, offers: header.offers };
          const delivery = deliverCopy({
            lease,
            header,
            ioChunkBytes,
            signal,
            clock: port.clock,
            timeoutMs: limits.admission.jobElapsedMs,
            allowed: () => live() && gateAllows(input.checkDelivery) && live(),
            ended,
            ...(observation && { observed: observation.observe }),
          });
          published = true;
          return { ok: true, header, delivery };
        } finally {
          port.admission.unpin(resident.worker, pin.pin);
        }
      } finally {
        releaseLease(held.value, port.transitions);
      }
    } finally {
      if (!published) await lease.release();
    }
  }

  async #acquire(
    input: SaveRequest,
    waitMs: number
  ): Promise<{ ok: true; lease: SaveLease } | Extract<SaveResult, { ok: false }>> {
    const { session, signal, maxOutputBytes } = input;
    const port = this.#p;
    if (signal.aborted) return aborted;
    // The slot queue is global. Closing one session must never wait for
    // another host to consume a copy. Queue notification can itself abort.
    const cancel = () => port.residency.cancelQueuedSave(session);
    const pending = port.residency.acquireSave(session, maxOutputBytes);
    signal.addEventListener('abort', cancel, { once: true });
    const stop = port.clock.schedule(waitMs, cancel);
    try {
      if (signal.aborted) cancel();
      const grant = await pending;
      if (grant.ok) return { ok: true, lease: grant.value };
      if (signal.aborted) return aborted;
      if (grant.reason === 'worker-lost' || grant.reason === 'not-resident') return lost;
      return { ok: false, reason: 'save-capacity' };
    } finally {
      stop();
      signal.removeEventListener('abort', cancel);
    }
  }
}
