/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Worker residency and session storage (server-workbook-calculation task 1.3, design section 6,
// "Storage", "Lifetime" and the worker slot rules; spec "Bounded resource use", scenarios "No free
// worker slot" and "Admission with idle workbooks"; validation correctness case 9).
//
// Each phase holds a fixed set of resources. A transition reserves the new resource before it
// releases the old one, so both sides stay charged until ownership transfers.
//
// | Phase        | Worker slot | Active region | Idle region |
// | ------------ | ----------- | ------------- | ----------- |
// | `activating` | held        | held          | -           |
// | `resident`   | held        | held          | -           |
// | `evicting`   | held        | held          | held        |
// | `stored`     | -           | -             | held        |
// | `restoring`  | held        | held          | held        |
// | `detached`   | -           | held          | -           |
// | `reclaiming` | held        | kept          | kept        |
// | `closing`    | kept        | kept          | kept        |
//
// Every resident worker holds a slot, including a launching, idle or terminating worker. The slot is
// released only after the exit hook confirms reclamation. Activation never waits for a slot: it
// evicts the least recently used eligible idle worker or refuses with `capacity`. Eviction verifies
// the durable checkpoint and its copy in the idle region before it asks the worker to exit.
//
// Enforcement uses the ledger and slot state only. Counters and events are observations. An event
// sink that throws is counted and ignored, so diagnostics cannot delay a release.
import type { CheckpointOutcome, ExitOutcome, LaunchContext, ResidencyHooks } from './hooks.ts';
import type { ResidencyProfile } from './limits.ts';
import { verifyCheckpoint } from './checkpoint.ts';
import { EventGate } from './event-gate.ts';
import type {
  Lease,
  ResidencyCounters,
  ResidencyOptions,
  SaveLease,
  SessionKey,
  SessionView,
  SweepReport,
} from './manager-types.ts';
import { SaveSlot } from './save-slot.ts';
import {
  PHASES,
  countLoss,
  lostOf,
  newSessionRecord,
  ownedBy,
  quarantined,
  sizeOf,
  type ReclaimTarget,
  type SessionRecord,
} from './session-record.ts';
import type { RegionAccess, Reservation, StorageLedger } from './storage-ledger.ts';
import {
  isCount,
  revisionId,
  sessionId,
  tenantId,
  workbookId,
  type ResidencyReason,
  type ResidencyResult,
  type ResidencyStep,
  type SessionId,
  type SessionPhase,
} from './types.ts';

export type {
  Lease,
  ResidencyCounters,
  ResidencyEvent,
  ResidencyOptions,
  SaveLease,
  SessionKey,
  SessionView,
  SweepReport,
} from './manager-types.ts';

export class ResidencyManager {
  readonly profile: ResidencyProfile;
  readonly #ledger: StorageLedger;
  readonly #hooks: ResidencyHooks;
  readonly #now: () => number;
  /** Delivers events. While its sink runs, every state change is refused as `reentrant`. */
  readonly #events: EventGate;
  readonly #saves: SaveSlot;
  readonly #sessions = new Map<SessionId, SessionRecord>();
  #action = 0;
  #launchSeq = 0;
  #resident = 0;
  #peakResident = 0;
  #incarnation = 0;
  readonly #c = {
    activationsNew: 0,
    activationsRestore: 0,
    activationsRecover: 0,
    launches: 0,
    launchFailures: 0,
    evictionsStarted: 0,
    evictionsCompleted: 0,
    evictionsFailed: 0,
    expirations: 0,
    closes: 0,
    workerLosses: 0,
    workerDiscards: 0,
    savesGranted: 0,
    savesQueued: 0,
    savesReleased: 0,
    hookFailures: 0,
  };
  readonly #refusals: Partial<Record<ResidencyReason, number>> = {};

  constructor(options: ResidencyOptions) {
    const { profile, ledger } = options;
    const regions = ledger.store.layout.regions;
    const count = (kind: string) => regions.filter((r) => r.kind === kind).length;
    if (
      count('save') !== 1 ||
      count('active') !== profile.activeSessions ||
      count('idle') !== profile.idleSessions ||
      ledger.store.layout.totalBytes > profile.totalStorageBytes ||
      ledger.chunkBytes !== profile.ioChunkBytes ||
      regions.some((r) => r.length !== sizeOf(profile, r.kind))
    ) {
      throw new RangeError('storage layout does not match the residency profile');
    }
    this.profile = profile;
    this.#ledger = ledger;
    this.#hooks = options.hooks;
    this.#now = options.now;
    this.#events = new EventGate(options.onEvent);
    this.#saves = new SaveSlot(ledger, profile.maxQueuedSaves);
  }

  // ---------------------------------------------------------------- activation

  /**
   * Makes the session resident. A new session reserves an active region and a slot, then launches.
   * A stored session is restored from its idle region. A detached session (after worker loss) is
   * relaunched over its retained active region. A resident session is only touched.
   */
  async activate(input: {
    tenant: unknown;
    workbook: unknown;
    session: unknown;
  }): Promise<ResidencyResult<{ mode: LaunchContext['mode'] | 'resident' }>> {
    const action = this.#begin();
    if (this.#events.active) return this.#refuse(action, 'reentrant');
    const tenant = tenantId(input.tenant);
    const workbook = workbookId(input.workbook);
    const session = sessionId(input.session);
    if (tenant === null || workbook === null || session === null)
      return this.#refuse(action, 'invalid-argument');
    this.#emit(action, 'activate-begin');
    const existing = this.#sessions.get(session);
    if (existing !== undefined) {
      if (existing.key.tenant !== tenant || existing.key.workbook !== workbook) {
        return this.#refuse(action, 'duplicate-session');
      }
      if (existing.phase === 'resident') {
        existing.lastUsedMs = this.#now();
        return this.#done(action, existing, { mode: 'resident' as const });
      }
      if (existing.phase === 'stored') return this.#restore(action, existing);
      if (existing.phase === 'detached') return this.#recover(action, existing);
      return this.#refuse(action, 'session-busy', existing);
    }
    // At most one record per active and idle region, so concurrent requests cannot pile up records.
    if (this.#sessions.size >= this.profile.activeSessions + this.profile.idleSessions) {
      return this.#refuse(action, 'capacity');
    }
    // The record exists from here, so a second activation of the same session is `session-busy`.
    const rec = this.#newRecord({ tenant, workbook, session });
    const make = await this.#makeRoom(action, { needActive: true, needSlot: true });
    // Recheck both resources synchronously after the await: another flow may have taken them.
    if (make !== null || !this.#reserveRoom(action, rec, true)) {
      this.#drop(rec);
      return this.#refuse(action, make ?? 'capacity');
    }
    const failure = await this.#launch(action, rec, 'new');
    if (failure !== null) return this.#refuse(action, failure);
    this.#c.activationsNew++;
    return this.#done(action, rec, { mode: 'new' as const });
  }

  async #restore(
    action: number,
    rec: SessionRecord
  ): Promise<ResidencyResult<{ mode: 'restore' }>> {
    const checkpoint = rec.checkpoint;
    if (rec.idle === null || checkpoint === null)
      return this.#refuse(action, 'checkpoint-invalid', rec);
    // Losses while a worker loads this checkpoint count, as in `#recover`.
    if (quarantined(rec, checkpoint.revision, this.profile.maxLossesPerRevision))
      return this.#refuse(action, 'quarantined', rec);
    rec.phase = 'restoring';
    const make = await this.#makeRoom(action, { needActive: true, needSlot: true });
    if (make !== null) {
      rec.phase = 'stored';
      return this.#refuse(action, make, rec);
    }
    if (!this.#reserveRoom(action, rec, true)) {
      rec.phase = 'stored';
      return this.#refuse(action, 'capacity', rec);
    }
    const copied = await this.#ledger.transfer(
      rec.idle,
      rec.active as Reservation,
      checkpoint.extent
    );
    if (!copied.ok || copied.value !== checkpoint.sha256) {
      await this.#releaseActive(action, rec);
      this.#releaseSlot(action, rec);
      rec.phase = 'stored';
      return this.#refuse(action, copied.ok ? 'transfer-verify-failed' : copied.reason, rec);
    }
    this.#emit(action, 'restore-verified', rec);
    rec.checkpoint = { ...checkpoint, extent: { offset: 0, length: checkpoint.extent.length } };
    const failure = await this.#launch(action, rec, 'restore');
    if (failure !== null) {
      // The idle region still holds the durable state. `#launch` returned the session to `stored`.
      rec.checkpoint = checkpoint;
      return this.#refuse(action, failure, rec);
    }
    await this.#releaseIdle(action, rec);
    this.#c.activationsRestore++;
    return this.#done(action, rec, { mode: 'restore' as const });
  }

  async #recover(
    action: number,
    rec: SessionRecord
  ): Promise<ResidencyResult<{ mode: 'recover' }>> {
    if (rec.lossCount >= this.profile.maxLossesPerRevision)
      return this.#refuse(action, 'quarantined', rec);
    rec.phase = 'activating';
    const make = await this.#makeRoom(action, { needActive: false, needSlot: true });
    if (make !== null || !this.#reserveRoom(action, rec, false)) {
      rec.phase = 'detached';
      return this.#refuse(action, make ?? 'capacity', rec);
    }
    const failure = await this.#launch(action, rec, 'recover');
    if (failure !== null) return this.#refuse(action, failure, rec);
    this.#c.activationsRecover++;
    return this.#done(action, rec, { mode: 'recover' as const });
  }

  /**
   * Calls the launch hook. On success the session is resident. On failure the session returns to the
   * phase that keeps its durable state, and the slot is released only after reclamation.
   */
  async #launch(
    action: number,
    rec: SessionRecord,
    mode: LaunchContext['mode']
  ): Promise<ResidencyReason | null> {
    rec.phase = mode === 'restore' ? 'restoring' : 'activating';
    rec.lost = null;
    rec.incarnation = ++this.#incarnation;
    rec.work = 0;
    rec.pins.clear();
    this.#revokeHandles(rec);
    rec.worker = true;
    rec.launch = ++this.#launchSeq;
    this.#emit(action, 'launch-begin', rec);
    this.#c.launches++;
    // A new session may adopt its streamed input as its first checkpoint, once, inside the hook.
    let adoptable = mode === 'new' && rec.checkpoint === null;
    const adoptInput = async (record: CheckpointOutcome, stop?: () => boolean) => {
      if (!adoptable || rec.active === null) return 'checkpoint-invalid';
      adoptable = false;
      const verified = await verifyCheckpoint(
        this.#ledger,
        rec.active,
        this.profile.activeStorageBytes,
        record,
        stop
      );
      if (!verified.ok) return verified.reason;
      rec.checkpoint = verified.value;
      return null;
    };
    const outcome = await this.#withAccess(rec.active, rec, (storage) =>
      this.#hooks.launch({
        ...this.#context(action, rec),
        mode,
        storage,
        checkpoint: rec.checkpoint,
        ...(mode === 'new' ? { adoptInput } : {}),
      })
    );
    adoptable = false;
    const fallback: ReclaimTarget =
      mode === 'new' ? 'removed' : mode === 'restore' ? 'stored' : 'detached';
    const lost = lostOf(rec);
    if (outcome?.kind === 'launched' && outcome.isolationVerified === true && lost === null) {
      rec.phase = 'resident';
      rec.lastUsedMs = this.#now();
      this.#emit(action, 'launched', rec);
      return null;
    }
    this.#c.launchFailures++;
    if (outcome?.kind === 'launched' && lost === null) {
      // Running but not proven isolated: stop it before refusing.
      this.#emit(action, 'exit-requested', rec);
      const exit = await this.#exit(action, rec, 'isolation-unverified');
      await this.#afterWorker(action, rec, exit.kind === 'reclaimed', fallback);
      return 'isolation-unverified';
    }
    // A hook that threw leaves the process state unknown, so the slot stays until reclamation.
    const reclaimed =
      lost !== null ? lost.reclaimed : outcome?.kind === 'failed' && outcome.reclaimed === true;
    // A load past its budgets fails each time at the same revision: count it, or each read starts
    // one more worker. A restore counts at its checkpoint revision, a recovery with the loss before
    // it. A new session has no record after the failure (the supervisor counts its input bytes),
    // and a reported loss counted already.
    const overBudget = outcome?.kind === 'failed' && outcome.overBudget === true;
    if (lost === null && mode !== 'new' && overBudget)
      countLoss(rec, mode === 'restore' ? rec.checkpoint?.revision : rec.lossRevision);
    await this.#afterWorker(action, rec, reclaimed, fallback);
    return lost !== null ? 'worker-lost' : 'launch-failed';
  }

  /**
   * Frees a slot and an active region when needed by evicting one eligible idle worker. Refuses
   * when no eviction is safe. Never waits for a slot, so a third worker never starts.
   */
  async #makeRoom(
    action: number,
    need: { needActive: boolean; needSlot: boolean }
  ): Promise<ResidencyReason | null> {
    const missing = () =>
      (need.needSlot && this.#resident >= this.profile.workerSlots) ||
      (need.needActive && this.#ledger.free('active') === 0);
    if (!missing()) return null;
    const victim = this.#victim();
    if (victim === null) return 'capacity';
    if (this.#ledger.free('idle') === 0) return 'idle-storage-capacity';
    const evicted = await this.#evict(action, victim);
    if (!evicted.ok) return 'capacity';
    return missing() ? 'capacity' : null;
  }

  #victim(): SessionRecord | null {
    let best: SessionRecord | null = null;
    for (const rec of this.#sessions.values()) {
      if (!this.#eligible(rec)) continue;
      if (best === null || rec.lastUsedMs < best.lastUsedMs) best = rec;
    }
    return best;
  }

  /** Idle resident worker: no pending work, no save, no pinned reader. */
  #eligible(rec: SessionRecord): boolean {
    return (
      rec.phase === 'resident' &&
      rec.work === 0 &&
      rec.pins.size === 0 &&
      rec.save === null &&
      !this.#saves.involves(rec.key.session)
    );
  }

  // ---------------------------------------------------------------- eviction

  /** Evicts one idle resident worker with a durable handoff to an idle region. */
  async evict(session: unknown): Promise<ResidencyResult<void>> {
    const action = this.#begin();
    if (this.#events.active) return this.#refuse(action, 'reentrant');
    const rec = this.#find(session);
    if (rec === null) return this.#refuse(action, 'unknown-session');
    const result = await this.#evict(action, rec);
    return result.ok
      ? this.#done(action, rec, undefined)
      : this.#refuse(action, result.reason, rec);
  }

  async #evict(
    action: number,
    rec: SessionRecord
  ): Promise<{ ok: true } | { ok: false; reason: ResidencyReason }> {
    if (rec.phase !== 'resident') return { ok: false, reason: 'not-resident' };
    if (!this.#eligible(rec)) return { ok: false, reason: 'session-busy' };
    const idle = this.#ledger.reserve('idle', rec.key.session);
    if (idle === null) return { ok: false, reason: 'idle-storage-capacity' };
    this.#c.evictionsStarted++;
    rec.phase = 'evicting';
    this.#revokeHandles(rec);
    rec.idle = idle;
    this.#emit(action, 'evict-begin', rec);
    this.#emit(action, 'idle-reserved', rec);
    // A failed eviction rolls the active region back to this mark, so a failed checkpoint, sync or
    // transfer consumes no space and leaves no partial bytes. An append that started earlier has
    // already moved the cursor, so the mark never cuts it, and the rewind waits for it to finish.
    const active = rec.active as Reservation;
    const mark = this.#ledger.used(active);
    const fail = async (reason: ResidencyReason) => {
      this.#c.evictionsFailed++;
      // Compaction failed: keep the active region and the slot with its full reservation.
      if (this.#ledger.live(active) && this.#ledger.used(active) > mark) {
        const rolled = await this.#ledger.rewind(active, mark);
        if (rolled.ok) this.#emit(action, 'checkpoint-rolled-back', rec);
      }
      await this.#releaseIdle(action, rec);
      const lost = lostOf(rec);
      if (lost !== null) await this.#afterWorker(action, rec, lost.reclaimed, 'detached');
      else rec.phase = 'resident';
      return { ok: false as const, reason };
    };
    if (lostOf(rec) !== null) return fail('worker-lost');
    const outcome = await this.#withAccess(rec.active, rec, (storage) =>
      this.#hooks.checkpoint({
        ...this.#context(action, rec),
        storage,
        limitBytes: this.profile.idleStorageBytes,
      })
    );
    if (lostOf(rec) !== null) return fail('worker-lost');
    const record = await verifyCheckpoint(
      this.#ledger,
      rec.active as Reservation,
      this.profile.idleStorageBytes,
      outcome
    );
    if (!record.ok) return fail(record.reason);
    this.#emit(action, 'checkpoint-durable', rec);
    const copied = await this.#ledger.transfer(
      rec.active as Reservation,
      idle,
      record.value.extent
    );
    if (!copied.ok) return fail(copied.reason);
    if (copied.value !== record.value.sha256) return fail('transfer-verify-failed');
    rec.checkpoint = { ...record.value, extent: { offset: 0, length: record.value.extent.length } };
    this.#emit(action, 'transfer-verified', rec);
    // The idle region now holds a verified durable copy. Stop the worker, then release.
    let reclaimed: boolean;
    if (lostOf(rec)?.reclaimed === true) {
      reclaimed = true;
    } else {
      this.#emit(action, 'exit-requested', rec);
      reclaimed = (await this.#exit(action, rec, 'evict')).kind === 'reclaimed';
    }
    await this.#afterWorker(action, rec, reclaimed, 'stored');
    if (!reclaimed) {
      this.#c.evictionsFailed++;
      return { ok: false, reason: 'exit-unconfirmed' };
    }
    this.#c.evictionsCompleted++;
    rec.lastUsedMs = this.#now();
    return { ok: true };
  }

  // ---------------------------------------------------------------- sweep, close and expiry

  /**
   * Evicts resident workers idle for `idleWorkerTimeoutMs` and expires stored sessions idle for
   * `idleRetentionMs`. Handles each session once, in a fixed order. The parent calls it from its timer.
   */
  async sweep(): Promise<SweepReport> {
    if (this.#events.active) {
      this.#refuse(this.#begin(), 'reentrant');
      return { evicted: 0, expired: 0, failed: 0 };
    }
    const now = this.#now();
    let evicted = 0;
    let expired = 0;
    let failed = 0;
    for (const rec of [...this.#sessions.values()]) {
      if (
        rec.phase === 'resident' &&
        this.#eligible(rec) &&
        now - rec.lastUsedMs >= this.profile.idleWorkerTimeoutMs
      ) {
        const action = this.#begin();
        const result = await this.#evict(action, rec);
        if (result.ok) {
          evicted++;
          this.#emit(action, 'completed', rec);
        } else {
          failed++;
          this.#refuse(action, result.reason, rec);
        }
      } else if (rec.phase === 'stored' && now - rec.lastUsedMs >= this.profile.idleRetentionMs) {
        const result = await this.#close(this.#begin(), rec, 'expire');
        if (result.ok) expired++;
        else failed++;
      }
    }
    return { evicted, expired, failed };
  }

  /** Ends the session after a confirmed durable handoff. Refused while work, a save or a pin is open. */
  async close(session: unknown): Promise<ResidencyResult<void>> {
    const action = this.#begin();
    if (this.#events.active) return this.#refuse(action, 'reentrant');
    const rec = this.#find(session);
    if (rec === null) return this.#refuse(action, 'unknown-session');
    return this.#close(action, rec, 'close');
  }

  async #close(
    action: number,
    rec: SessionRecord,
    reason: 'close' | 'expire'
  ): Promise<ResidencyResult<void>> {
    const from = rec.phase;
    if (from === 'resident' ? !this.#eligible(rec) : from !== 'stored' && from !== 'detached') {
      return this.#refuse(action, 'session-busy', rec);
    }
    rec.phase = 'closing';
    this.#revokeHandles(rec);
    const region = from === 'stored' ? rec.idle : rec.active;
    const handed = await this.#withAccess(region, rec, (storage) =>
      this.#hooks.handoff({
        ...this.#context(action, rec),
        reason,
        storage,
        checkpoint: rec.checkpoint,
      })
    );
    if (handed?.kind !== 'handed-off') {
      const lost = lostOf(rec);
      if (lost !== null) await this.#afterWorker(action, rec, lost.reclaimed, 'detached');
      else rec.phase = from;
      return this.#refuse(action, 'handoff-failed', rec);
    }
    this.#emit(action, 'handoff-confirmed', rec);
    let reclaimed = true;
    if (rec.slot) {
      if (lostOf(rec)?.reclaimed === true) {
        reclaimed = true;
      } else {
        this.#emit(action, 'exit-requested', rec);
        reclaimed = (await this.#exit(action, rec, 'close')).kind === 'reclaimed';
      }
    }
    await this.#afterWorker(action, rec, reclaimed, 'removed');
    if (!reclaimed) return this.#refuse(action, 'exit-unconfirmed', rec);
    if (reason === 'expire') this.#c.expirations++;
    else this.#c.closes++;
    return this.#done(action, rec, undefined);
  }

  // ---------------------------------------------------------------- worker loss and reclamation

  /**
   * The isolation owner reports that the worker stopped without a requested exit. Open work, pins and
   * the save are invalidated. The active region stays, so recovery can replay the journal. The slot
   * is released only when `reclaimed` is true, or later through `confirmReclaimed`. `planned`: the
   * owner stopped a sound resident worker on purpose. It counts as a discard, never as a loss.
   */
  async reportWorkerLost(
    session: unknown,
    report: { launch: unknown; reclaimed: boolean; revision?: unknown; planned?: boolean }
  ): Promise<ResidencyResult<void>> {
    const action = this.#begin();
    if (this.#events.active) return this.#refuse(action, 'reentrant');
    const rec = this.#find(session);
    if (rec === null) return this.#refuse(action, 'unknown-session');
    const launch = report?.launch;
    if (typeof launch !== 'number' || !Number.isSafeInteger(launch) || launch <= 0) {
      return this.#refuse(action, 'invalid-argument', rec);
    }
    // A report from another launch, or a repeated report, changes nothing.
    if (!rec.worker || rec.launch !== launch || rec.phase === 'reclaiming') {
      return this.#refuse(action, 'stale-lease');
    }
    const reclaimed = report.reclaimed === true;
    // Revoke every access before any observer runs.
    const resident = rec.phase === 'resident';
    // Only a resident worker can be discarded: a stop during a flow is always a loss.
    const planned = resident && report.planned === true;
    if (resident) this.#invalidate(rec, 'worker-lost');
    else {
      this.#revokeHandles(rec);
      rec.incarnation = ++this.#incarnation;
    }
    if (planned) this.#c.workerDiscards++;
    else {
      this.#c.workerLosses++;
      countLoss(rec, report.revision);
    }
    this.#emit(action, planned ? 'worker-discarded' : 'worker-lost', rec);
    if (!resident) {
      // A flow is waiting on a hook. It observes the loss when the hook settles.
      rec.lost = { reclaimed };
      return this.#done(action, rec, undefined);
    }
    await this.#afterWorker(action, rec, reclaimed, 'detached');
    return this.#done(action, rec, undefined);
  }

  /** The isolation owner confirms a reclamation that an earlier outcome left unconfirmed. */
  async confirmReclaimed(session: unknown, launch: unknown): Promise<ResidencyResult<void>> {
    const action = this.#begin();
    if (this.#events.active) return this.#refuse(action, 'reentrant');
    const rec = this.#find(session);
    if (rec === null) return this.#refuse(action, 'unknown-session');
    if (typeof launch !== 'number' || !Number.isSafeInteger(launch) || launch <= 0) {
      return this.#refuse(action, 'invalid-argument', rec);
    }
    if (rec.phase !== 'reclaiming' || rec.reclaimTarget === null || rec.reclaimLaunch !== launch) {
      return this.#refuse(action, 'stale-lease');
    }
    await this.#afterWorker(action, rec, true, rec.reclaimTarget);
    return this.#done(action, rec, undefined);
  }

  /**
   * Ends the worker part of a session. Invalidates leases, pins and the save. Releases the slot only
   * when reclaimed, then moves to the target phase and releases what the target does not keep.
   */
  async #afterWorker(
    action: number,
    rec: SessionRecord,
    reclaimed: boolean,
    target: ReclaimTarget
  ): Promise<void> {
    // Leave `resident` before the first await, so no new work, pin, save or handle can start.
    this.#invalidate(rec, target === 'removed' ? 'closed' : 'worker-lost');
    // `#invalidate` kept the launch of the worker that is being reclaimed, even when a loss report
    // already invalidated the session.
    const launch = rec.reclaimLaunch;
    const grant = rec.releasingSave;
    rec.releasingSave = null;
    if (grant !== null && (await this.#saves.release(grant)).ok) this.#c.savesReleased++;
    rec.lost = null;
    if (!reclaimed) {
      rec.phase = 'reclaiming';
      rec.reclaimTarget = target;
      rec.reclaimLaunch = launch;
      return;
    }
    rec.reclaimLaunch = 0;
    if (rec.slot) {
      this.#emit(action, 'worker-reclaimed', rec);
    }
    rec.reclaimTarget = null;
    if (target !== 'detached') await this.#releaseActive(action, rec);
    if (target === 'removed') await this.#releaseIdle(action, rec);
    this.#releaseSlot(action, rec);
    if (target === 'removed') {
      rec.phase = 'closing';
      this.#drop(rec);
      return;
    }
    rec.phase = target;
  }

  /**
   * Synchronous: leaves `resident`, invalidates leases and pins, revokes every handle and the save
   * access, and refuses queued saves. The save slot release itself follows in `#afterWorker`.
   */
  #invalidate(rec: SessionRecord, reason: 'worker-lost' | 'closed'): void {
    rec.phase = 'reclaiming';
    rec.reclaimTarget = null;
    // Keep the launch that must be reclaimed before the worker flag is cleared.
    if (rec.worker) rec.reclaimLaunch = rec.launch;
    rec.worker = false;
    rec.incarnation = ++this.#incarnation;
    rec.work = 0;
    rec.pins.clear();
    this.#revokeHandles(rec);
    this.#saves.cancelQueued(rec.key.session, reason);
    if (rec.save !== null) {
      this.#saves.revokeAccess(rec.save);
      rec.releasingSave = rec.save;
      rec.save = null;
    }
  }

  /** Removes the record only if it is still the one registered for its session. */
  #drop(rec: SessionRecord): void {
    if (this.#sessions.get(rec.key.session) === rec) this.#sessions.delete(rec.key.session);
  }

  // ---------------------------------------------------------------- work, pins, saves and storage

  /** Opens pending work (an edit batch or a calculation). The session cannot be evicted meanwhile. */
  beginWork(session: unknown): ResidencyResult<Lease> {
    const action = this.#begin();
    if (this.#events.active) return this.#refuse(action, 'reentrant');
    const rec = this.#find(session);
    if (rec === null) return this.#refuse(action, 'unknown-session');
    if (rec.phase !== 'resident') return this.#refuse(action, 'not-resident', rec);
    if (rec.work >= this.profile.maxPendingWork) return this.#refuse(action, 'work-limit', rec);
    rec.work++;
    return { ok: true, action, value: this.#lease(rec, () => rec.work--) };
  }

  /** Pins a revision for a reader or a pending publication. At most two revisions per worker. */
  pin(session: unknown, revision: unknown): ResidencyResult<Lease> {
    const action = this.#begin();
    if (this.#events.active) return this.#refuse(action, 'reentrant');
    const rec = this.#find(session);
    const rev = revisionId(revision);
    if (rec === null) return this.#refuse(action, 'unknown-session');
    if (rev === null) return this.#refuse(action, 'invalid-argument', rec);
    if (rec.phase !== 'resident') return this.#refuse(action, 'not-resident', rec);
    const readers = rec.pins.get(rev) ?? 0;
    if (readers === 0 && rec.pins.size >= this.profile.maxPinnedRevisions)
      return this.#refuse(action, 'pin-limit', rec);
    if (readers >= this.profile.maxReadersPerPin) return this.#refuse(action, 'pin-limit', rec);
    rec.pins.set(rev, readers + 1);
    const unpin = () => {
      const n = (rec.pins.get(rev) ?? 1) - 1;
      if (n === 0) rec.pins.delete(rev);
      else rec.pins.set(rev, n);
    };
    return { ok: true, action, value: this.#lease(rec, unpin) };
  }

  /** A single-use lease of the current incarnation. Stale after loss, close or a second release. */
  #lease(rec: SessionRecord, onRelease: () => void): Lease {
    rec.lastUsedMs = this.#now();
    const incarnation = rec.incarnation;
    let used = false;
    return {
      release: () => {
        const action = this.#begin();
        if (this.#events.active) return this.#refuse(action, 'reentrant');
        const live =
          !used && rec.incarnation === incarnation && this.#sessions.get(rec.key.session) === rec;
        used = true;
        if (!live) return this.#refuse(action, 'stale-lease');
        onRelease();
        rec.lastUsedMs = this.#now();
        return { ok: true, action, value: undefined };
      },
    };
  }

  /** Cancel a waiting request without affecting an active copy. */
  cancelQueuedSave(session: number): void {
    this.#saves.cancelQueued(session, 'closed');
  }

  /**
   * Reserves the one save slot for a resident session. Refuses an output bound above the slot before
   * queuing. Waits in a bounded queue while another save holds the slot.
   */
  async acquireSave(
    session: unknown,
    outputBoundBytes: unknown
  ): Promise<ResidencyResult<SaveLease>> {
    const action = this.#begin();
    if (this.#events.active) return this.#refuse(action, 'reentrant');
    const rec = this.#find(session);
    if (rec === null) return this.#refuse(action, 'unknown-session');
    if (rec.phase !== 'resident') return this.#refuse(action, 'not-resident', rec);
    if (!isCount(outputBoundBytes)) return this.#refuse(action, 'invalid-argument', rec);
    const incarnation = rec.incarnation;
    const granted = await this.#saves.acquire(rec.key.session, outputBoundBytes, () => {
      this.#c.savesQueued++;
      this.#emit(action, 'save-queued', rec);
    });
    if (!granted.ok) return this.#refuse(action, granted.reason, rec);
    const grant = granted.value;
    if (
      rec.incarnation !== incarnation ||
      rec.phase !== 'resident' ||
      this.#sessions.get(rec.key.session) !== rec
    ) {
      await this.#saves.release(grant);
      return this.#refuse(action, 'worker-lost', rec);
    }
    rec.save = grant;
    rec.lastUsedMs = this.#now();
    this.#c.savesGranted++;
    this.#emit(action, 'save-acquired', rec);
    let used = false;
    const lease: SaveLease = {
      access: grant.access,
      outputBoundBytes: grant.outputBoundBytes,
      release: async () => {
        const releaseAction = this.#begin();
        if (this.#events.active) return this.#refuse(releaseAction, 'reentrant');
        if (used || rec.save !== grant) {
          used = true;
          return this.#refuse(releaseAction, 'stale-lease');
        }
        used = true;
        rec.save = null;
        rec.lastUsedMs = this.#now();
        const released = await this.#saves.release(grant);
        if (!released.ok) return this.#refuse(releaseAction, released.reason, rec);
        this.#c.savesReleased++;
        this.#emit(releaseAction, 'save-released', rec);
        return { ok: true, action: releaseAction, value: undefined };
      },
    };
    return { ok: true, action, value: lease };
  }

  /**
   * Scoped access to the active region of a resident session: input upload, journal and checkpoint.
   * Revoked when the session leaves `resident`.
   */
  openStorage(session: unknown): ResidencyResult<RegionAccess> {
    const action = this.#begin();
    if (this.#events.active) return this.#refuse(action, 'reentrant');
    const rec = this.#find(session);
    if (rec === null) return this.#refuse(action, 'unknown-session');
    if (rec.phase !== 'resident' || rec.active === null)
      return this.#refuse(action, 'not-resident', rec);
    if (rec.handles.size >= this.profile.maxStorageHandles) {
      return this.#refuse(action, 'work-limit', rec);
    }
    const access = this.#ledger.access(rec.active);
    if (access === null) return this.#refuse(action, 'stale-lease', rec);
    rec.handles.add(access);
    return { ok: true, action, value: access };
  }

  // ---------------------------------------------------------------- observation

  /** True while a record of the owner remains, in any phase: it can hold storage or losses. */
  holdsOwner(owner: { readonly tenant: number; readonly workbook?: number }): boolean {
    for (const rec of this.#sessions.values()) if (ownedBy(rec, owner)) return true;
    return false;
  }

  inspect(session: unknown): SessionView | null {
    const rec = this.#find(session);
    if (rec === null) return null;
    return {
      phase: rec.phase,
      holdsWorkerSlot: rec.slot,
      holdsActiveRegion: rec.active !== null,
      holdsIdleRegion: rec.idle !== null,
      openWork: rec.work,
      pinnedRevisions: rec.pins.size,
      saving: rec.save !== null || this.#saves.involves(rec.key.session),
      hasCheckpoint: rec.checkpoint !== null,
      lastStep: rec.lastStep,
    };
  }

  counters(): ResidencyCounters {
    const sessions = Object.fromEntries(PHASES.map((p) => [p, 0])) as Record<SessionPhase, number>;
    for (const rec of this.#sessions.values()) sessions[rec.phase]++;
    return {
      actions: this.#action,
      residentWorkers: this.#resident,
      peakResidentWorkers: this.#peakResident,
      sessions,
      ...this.#c,
      diagnosticEvents: this.#events.dispatched,
      diagnosticFailures: this.#events.failures,
      refusals: { ...this.#refusals },
      storage: this.#ledger.counters(),
    };
  }

  // ---------------------------------------------------------------- internals

  #newRecord(key: SessionKey): SessionRecord {
    const rec = newSessionRecord(key, ++this.#incarnation, this.#now());
    this.#sessions.set(key.session, rec);
    return rec;
  }

  #find(session: unknown): SessionRecord | null {
    const id = sessionId(session);
    return id === null ? null : (this.#sessions.get(id) ?? null);
  }

  /**
   * Reserves a worker slot and, when asked, an active region, in one synchronous step. Takes nothing
   * unless both are available, so a lost race refuses cleanly and leaks nothing.
   */
  #reserveRoom(action: number, rec: SessionRecord, needActive: boolean): boolean {
    if (rec.slot || this.#resident >= this.profile.workerSlots) return false;
    if (needActive && (rec.active !== null || this.#ledger.free('active') === 0)) return false;
    if (needActive) {
      const active = this.#ledger.reserve('active', rec.key.session);
      if (active === null) return false;
      rec.active = active;
      this.#emit(action, 'active-reserved', rec);
    }
    this.#resident++;
    this.#peakResident = Math.max(this.#peakResident, this.#resident);
    rec.slot = true;
    this.#emit(action, 'slot-reserved', rec);
    return true;
  }

  #releaseSlot(action: number, rec: SessionRecord): void {
    if (!rec.slot) return;
    rec.slot = false;
    this.#resident--;
    this.#emit(action, 'slot-released', rec);
  }

  async #releaseActive(action: number, rec: SessionRecord): Promise<void> {
    if (rec.active === null) return;
    const region = rec.active;
    rec.active = null;
    // A region that cannot be zeroed stays charged as failed in the ledger and is never reused.
    await this.#ledger.release(region);
    this.#emit(action, 'active-released', rec);
  }

  async #releaseIdle(action: number, rec: SessionRecord): Promise<void> {
    if (rec.idle === null) return;
    const region = rec.idle;
    rec.idle = null;
    await this.#ledger.release(region);
    this.#emit(action, 'idle-released', rec);
  }

  #revokeHandles(rec: SessionRecord): void {
    for (const h of rec.handles) this.#ledger.revoke(h);
    rec.handles.clear();
  }

  async #exit(
    action: number,
    rec: SessionRecord,
    reason: 'evict' | 'close' | 'isolation-unverified'
  ): Promise<ExitOutcome> {
    try {
      const outcome = await this.#hooks.exit({ ...this.#context(action, rec), reason });
      if (outcome?.kind === 'reclaimed') return outcome;
    } catch {
      this.#c.hookFailures++;
    }
    return { kind: 'unconfirmed' };
  }

  /** Runs a hook with a scoped handle that is revoked when the hook settles. A throw yields `null`. */
  async #withAccess<T>(
    region: Reservation | null,
    rec: SessionRecord,
    run: (storage: RegionAccess) => Promise<T>
  ): Promise<T | null> {
    const access = region === null ? null : this.#ledger.access(region);
    if (access === null) return null;
    // A loss report revokes this handle too, while the hook still runs.
    rec.handles.add(access);
    try {
      return await run(access);
    } catch {
      this.#c.hookFailures++;
      return null;
    } finally {
      this.#ledger.revoke(access);
      rec.handles.delete(access);
    }
  }

  #context(action: number, rec: SessionRecord) {
    return {
      action,
      tenant: rec.key.tenant,
      workbook: rec.key.workbook,
      session: rec.key.session,
      launch: rec.launch,
    };
  }

  #begin(): number {
    return ++this.#action;
  }

  #done<T>(action: number, rec: SessionRecord, value: T): ResidencyResult<T> {
    this.#emit(action, 'completed', rec);
    return { ok: true, action, value };
  }

  #refuse(
    action: number,
    reason: ResidencyReason,
    rec?: SessionRecord
  ): { ok: false; action: number; reason: ResidencyReason } {
    this.#refusals[reason] = (this.#refusals[reason] ?? 0) + 1;
    this.#emit(action, 'refused', rec, reason);
    return { ok: false, action, reason };
  }

  #emit(
    action: number,
    step: ResidencyStep,
    rec?: SessionRecord,
    reason: ResidencyReason | null = null
  ): void {
    if (rec !== undefined) rec.lastStep = step;
    this.#events.deliver(() => ({
      action,
      step,
      reason,
      residentWorkers: this.#resident,
      chargedBytes: this.#ledger.chargedBytes(),
    }));
  }
}
