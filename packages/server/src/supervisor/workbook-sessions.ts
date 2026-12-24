/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Workbook sessions of the supervisor (server task 2.2). The supervisor calls these steps at fixed
 * points; it keeps the order, the slot and the admission state.
 *
 * - `park` checks an open request before activation: a new session of the `workbook` format needs
 *   its input, a known session refuses one, and an `opaque` supervisor refuses every input. The
 *   input waits here until the launch hook takes it; one per session.
 * - `stage` runs in the launch hook before the worker starts. For `new` it streams the input into
 *   the empty active region and asks residency to adopt it as checkpoint revision 1. For `restore`
 *   and `recover` it takes the checkpoint that residency gives. No worker waits on the upload.
 * - `open` streams that stored extent to the new worker, which opens it without evaluation.
 * - `checkpoint`: in 2.2 no edit exists, so the durable state is still the stored revision-1
 *   extent. It is returned as it is, without a worker trip and without reserialization.
 * - `view` checks a read and builds its fixed body; `check` decodes the held page against its
 *   query before admission decides, and a page that fails ends the job `failed`.
 */
import type {
  CheckpointContext,
  CheckpointOutcome,
  CheckpointRecord,
  LaunchContext,
} from '../residency/hooks';
import type { ResidencyReason } from '../residency/types';
import type { JournalStorage } from '../journal/storage';
import type { WriterStorage } from './writer-storage';
import { openJournalWorkbook } from './writer-open';
import { uploadWriter } from './writer-upload';
import type { TransportClock } from '../transport/clock';
import type { OutgoingBody } from '../transport/outgoing';
import {
  OPEN_FRAME_BYTES,
  type OpenSummary,
  type ViewPage,
  type ViewQuery,
  decodeViewQuery,
  encodeViewQuery,
  isViewQuery,
} from '../workbook/protocol';
import type { SupervisorRefusal } from './codes';
import type { SupervisorLimits } from './limits';
import { maintenance, type MaintenanceDeps } from './maintenance';
import type { OperationResult } from './runner';
import type {
  JobEntry,
  OpenRequest,
  SessionResult,
  Resident,
  SessionKeyInput,
  ScheduledCommand,
  SupervisorOptions,
} from './supervisor-types';
import type { SupervisorTelemetry } from './telemetry';
import { gateAllows } from './wiring';
import {
  type InputDescriptor,
  type InputRefusal,
  UploadDeadline,
  closeSource,
  decodeHeldView,
  describeInput,
  openSource,
  openStored,
  stageInput,
} from './workbook-io';

/** The largest page that the supervisor holds for one view: one design page. */
export const VIEW_REPLY_MAX_BYTES = 256 * 1024;

interface Parked {
  readonly input: InputDescriptor;
  readonly iterator: AsyncIterator<unknown>;
  /** A session close or a shutdown stops the upload. */
  readonly abort: AbortController;
  /** The launch hook took the source: staging releases it from then on. */
  taken: boolean;
  failure: InputRefusal | null;
  /** After a stored upload: still checked until the worker starts (`admit`). */
  deadline: UploadDeadline | null;
}

/** One open, from the start of `park` until its `finish`. */
interface OpenEntry {
  /** A close of the session or a shutdown came meanwhile. */
  closed: boolean;
  /** The host gate denied the launch. */
  denied: boolean;
  /** The launch loaded the stored state past a maintenance budget (`maintenance-budget`). */
  overBudget: boolean;
  /** The host gate (`OpenRequest.checkExecution`), if any. */
  check: (() => boolean) | undefined;
  /** True once the host signal of the open aborted. */
  aborted: () => boolean;
}

interface WorkbookSessionDeps {
  readonly format: 'opaque' | 'workbook';
  readonly limits: SupervisorLimits;
  readonly clock: TransportClock;
  readonly telemetry: SupervisorTelemetry;
  /** Whether residency knows the session already. */
  readonly known: (session: number) => boolean;
}

type StagedWorkbook = CheckpointRecord & { readonly writer?: JournalStorage };
export type Staged = StagedWorkbook | 'opaque';

/** An accepted open request. `finish` once after the activation, then `aborted` once. */
export interface Parking {
  readonly ok: true;
  /**
   * Residency took the session's activation inside this open's call. Only this open's gate and
   * state then guard the launch: a concurrent open that residency refused affects nothing.
   */
  own(): void;
  /** `resident`: the activation made the session resident, so a first load of its input passed. */
  finish(resident?: boolean): InputRefusal | 'execution-denied' | 'maintenance-budget' | null;
  aborted(
    result:
      | { readonly ok: true; readonly value: { readonly mode: string } }
      | { readonly ok: false; readonly reason: ResidencyReason },
    close: () => Promise<SessionResult<void>>
  ): Promise<{
    readonly reason: SupervisorRefusal;
    readonly residency: ResidencyReason | 'none';
  } | null>;
}

// The `aborted` getter of every signal, from its prototype: a subclass or a plain object cannot
// replace it, and a value that is not a signal throws.
const ABORTED = Object.getOwnPropertyDescriptor(AbortSignal.prototype, 'aborted')?.get as (
  this: AbortSignal
) => boolean;

/** Whether a real signal is aborted, or `undefined` for any other value. */
function signalState(signal: unknown): boolean | undefined {
  try {
    return Reflect.apply(ABORTED, signal, []) === true;
  } catch {
    return undefined;
  }
}

// Platform functions, read once when the module loads: a later replacement changes nothing.
const FOLLOW = AbortSignal.any;
const LISTEN = EventTarget.prototype.addEventListener;
const UNLISTEN = EventTarget.prototype.removeEventListener;

/**
 * Watches the host signal of one open, from the call until `open` answers. It listens on a
 * private follower signal (`AbortSignal.any`), never on the host signal: the platform aborts the
 * follower inside the host abort, so another listener of the host signal cannot stop it (for
 * example with `stopImmediatePropagation`). `aborted` also reads the real state.
 */
class SignalWatch {
  #fired = false;
  #listener: (() => void) | null = null;
  readonly #own: AbortSignal | undefined;
  onAbort: () => void = () => undefined;

  /** Throws for a signal that the platform cannot follow. */
  constructor(signal: AbortSignal | undefined) {
    if (signal === undefined) return;
    const own = Reflect.apply(FOLLOW, AbortSignal, [[signal]]) as AbortSignal;
    this.#own = own;
    const listener = (): void => {
      this.#fired = true;
      this.onAbort();
    };
    this.#listener = listener;
    Reflect.apply(LISTEN, own, ['abort', listener, { once: true }]);
  }

  /** True once the host aborted, by the event or by the real state of the follower. */
  get aborted(): boolean {
    return this.#fired || (this.#own !== undefined && signalState(this.#own) === true);
  }

  /** Removes the listener. */
  stop(): void {
    const listener = this.#listener;
    this.#listener = null;
    if (listener !== null && this.#own !== undefined)
      Reflect.apply(UNLISTEN, this.#own, ['abort', listener]);
  }

  /**
   * The answer for an abort, or `null`. A session that this activation made resident (`new`,
   * `restore`, `recover`) closes first; one that was resident already stays, for its holder.
   */
  async settle(
    result: Parameters<Parking['aborted']>[0],
    close: () => Promise<SessionResult<void>>
  ): Promise<{
    readonly reason: SupervisorRefusal;
    readonly residency: ResidencyReason | 'none';
  } | null> {
    this.stop();
    if (!this.aborted) return null;
    if (!result.ok) return { reason: 'aborted', residency: result.reason };
    if (result.value.mode === 'resident') return { reason: 'aborted', residency: 'none' };
    const closed = await close();
    if (closed.ok) return { reason: 'aborted', residency: 'none' };
    return {
      reason: closed.reason === 'closed' ? 'closed' : 'aborted',
      residency: closed.residency,
    };
  }
}

/**
 * True when a successful page contradicts the open summary; it is refused, never delivered. A
 * workbook marked for full calculation on load (`x:calcPr/@fullCalcOnLoad`, `CT_CalcPr`, ECMA-376
 * Part 1, 18.2.2), or one with every sheet marked (`x:sheetCalcPr/@fullCalcOnLoad`,
 * `CT_SheetCalcPr`, 18.3.1.79), has no fresh formula value. A sheet past the sheet count has no
 * page, and a workbook with no formula has no formula cell. A partial stale count does not name
 * its sheets, so it proves nothing for one page.
 */
function contradicts(summary: OpenSummary | null, query: ViewQuery, page: ViewPage): boolean {
  if (!page.ok) return false;
  if (summary === null || query.sheet >= summary.sheets) return true;
  // A page shows at most the formula count of the workbook (when the reader knows it).
  if (summary.formulaCells !== null) {
    let formulas = 0;
    for (const cell of page.cells)
      if (cell.formula && ++formulas > summary.formulaCells) return true;
  }
  const allStale = summary.workbookStale || summary.staleSheets === summary.sheets;
  return (
    allStale &&
    page.cells.some(
      (c) => c.origin !== 'proven' && (c.formula || c.derived === 'array') && !c.stale
    )
  );
}

/** Distinct verified inputs whose failed first loads stay counted (`#firstLoads`). */
const FIRST_LOAD_ENTRIES = 256;

export class WorkbookSessions {
  readonly #d: WorkbookSessionDeps;
  readonly #parked = new Map<number, Parked>();
  /** Every open in flight, by session, from `park` until `finish`. */
  readonly #opens = new Map<number, Set<OpenEntry>>();
  /** Sessions whose `park` runs now: the caller's code (getters, factories) runs only there. */
  readonly #inPark = new Set<number>();
  /** The open that owns the activation of each launching session (see `Parking.own`). */
  readonly #owners = new Map<number, OpenEntry>();
  /**
   * Failed first loads of verified input bytes, by tenant, workbook and digest: a worker lost
   * while it loaded them for a new session, or a load past its budgets. Residency drops the record
   * of a new session that failed, so these counts outlive it. At the residency loss limit a new
   * open of the bytes is `input-quarantined` before any worker starts; an activation that makes
   * the session resident clears the entry. At most `FIRST_LOAD_ENTRIES`: when full, the oldest
   * entry below the limit goes, else the oldest quarantined one. Never in telemetry.
   */
  readonly #firstLoads = new Map<string, number>();
  /** The first-load key of the new session that each launching session loads now. */
  readonly #loading = new Map<number, string>();
  readonly #writers: WriterStorage | undefined;
  /** Verified upload digests only. Never key a retry on a randomly generated journal header. */
  readonly #inputs = new Map<number, string>();
  /**
   * The last revision of each session with a published result that left its worker. One number per
   * known session, never a value. It outlives an idle eviction and a worker loss: the results do
   * not, and a save of that revision must not pass for an unchanged round trip.
   */
  readonly #results = new Map<number, number>();
  readonly maxInputBytes: number;
  readonly viewReplyBytes: number;

  constructor(
    options: Pick<SupervisorOptions, 'sessionFormat' | 'clock'>,
    limits: SupervisorLimits,
    telemetry: SupervisorTelemetry,
    known: (session: number) => boolean,
    writers?: WriterStorage
  ) {
    this.#writers = writers;
    const format = writers || options.sessionFormat === 'workbook' ? 'workbook' : 'opaque';
    this.#d = { format, limits, clock: options.clock, telemetry, known };
    const l = limits;
    // Revision 1 is its own checkpoint: it must also fit the idle region, or no eviction of the
    // session can ever succeed.
    this.maxInputBytes = Math.min(
      l.residency.activeStorageBytes,
      l.residency.idleStorageBytes,
      l.transport.channels.job.maxBodyBytes - OPEN_FRAME_BYTES
    );
    this.viewReplyBytes = Math.min(l.transport.channels.edit.maxBodyBytes, VIEW_REPLY_MAX_BYTES);
  }

  get format(): 'opaque' | 'workbook' {
    return this.#d.format;
  }

  /**
   * Checks an open request. `finish` must run once after the activation settled, then `aborted`
   * once: it answers for a host abort through `OpenRequest.signal`, and closes the session that
   * this activation made resident.
   */
  park(
    request: OpenRequest,
    session: number
  ): Parking | { readonly ok: false; readonly reason: SupervisorRefusal } {
    // An open of the same session from inside the caller's code of another open is busy.
    if (this.#inPark.has(session)) return { ok: false, reason: 'session-busy' };
    const entry: OpenEntry = {
      closed: false,
      denied: false,
      overBudget: false,
      check: undefined,
      aborted: () => false,
    };
    let entries = this.#opens.get(session);
    if (entries === undefined) this.#opens.set(session, (entries = new Set()));
    entries.add(entry);
    this.#inPark.add(session);
    let result: Parking | { readonly ok: false; readonly reason: SupervisorRefusal };
    try {
      result = this.#park(request, session, entry);
    } catch {
      result = { ok: false, reason: 'invalid-command' };
    } finally {
      this.#inPark.delete(session);
    }
    if (!result.ok) this.#forget(session, entry);
    return result;
  }

  #forget(session: number, entry: OpenEntry): void {
    const entries = this.#opens.get(session);
    entries?.delete(entry);
    if (entries?.size === 0) this.#opens.delete(session);
  }

  /** True while an open of the session is in flight: checks, upload, launch. */
  holds(session: number): boolean {
    return this.#opens.has(session) || this.#parked.has(session);
  }

  #park(
    request: OpenRequest,
    session: number,
    entry: OpenEntry
  ): Parking | { readonly ok: false; readonly reason: SupervisorRefusal } {
    let input: unknown;
    let signal: unknown;
    let check: unknown;
    try {
      if (request !== null && typeof request === 'object') {
        input = request.input;
        signal = request.signal;
        check = request.checkExecution;
      }
    } catch {
      return { ok: false, reason: 'invalid-command' };
    }
    if (check !== undefined && typeof check !== 'function')
      return { ok: false, reason: 'invalid-command' };
    entry.check = check as (() => boolean) | undefined;
    const state = signal === undefined ? false : signalState(signal);
    if (state === undefined) return { ok: false, reason: 'invalid-command' };
    if (state) return { ok: false, reason: 'aborted' };
    let watch: SignalWatch;
    try {
      watch = new SignalWatch(signal as AbortSignal | undefined);
    } catch {
      return { ok: false, reason: 'invalid-command' };
    }
    entry.aborted = () => watch.aborted;
    const parking = (finish: () => InputRefusal | null): Parking => ({
      ok: true,
      own: () => void this.#owners.set(session, entry),
      finish: (resident = false) => {
        watch.stop();
        this.#forget(session, entry);
        if (this.#owners.get(session) === entry) {
          this.#owners.delete(session);
          if (!resident && !this.#d.known(session)) this.release(session);
          // Input bytes pass their first load only once the session is resident: a loss until
          // then counts, also one after the launch ended (`Resident.inLaunch` false).
          const first = this.#loading.get(session);
          if (resident && first !== undefined) this.#firstLoads.delete(first);
          this.#loading.delete(session);
        }
        const failure = finish() ?? (entry.denied ? 'execution-denied' : null);
        return failure ?? (entry.overBudget ? 'maintenance-budget' : null);
      },
      aborted: (result, close) => watch.settle(result, close),
    });
    const refused = (reason: SupervisorRefusal) => (watch.stop(), { ok: false as const, reason });
    // The getters above ran caller code: a close or an abort meanwhile ends the open here.
    const early = entry.closed ? 'closed' : watch.aborted ? 'aborted' : null;
    if (early !== null) return refused(early);
    const none = parking(() => null);
    if (this.#d.format === 'opaque')
      return input === undefined ? none : refused('input-not-allowed');
    if (this.#d.known(session)) return input === undefined ? none : refused('input-not-allowed');
    if (input === undefined) return refused('input-required');
    if (this.#parked.has(session)) return refused('session-busy');
    // One read of each field: a later change of the caller's object reaches nothing. The
    // iterator is made now, before residency acts: a source that refuses (a locked stream) costs
    // no slot and no region.
    const described = describeInput(input);
    if (described === undefined) return refused('invalid-command');
    if (described.declaredBytes > this.maxInputBytes) return refused('input-too-large');
    const iterator = openSource(described);
    if (iterator === undefined) return refused('invalid-command');
    // A close or an abort during the caller's code: release the source without a pull.
    const late = entry.closed ? 'closed' : watch.aborted ? 'aborted' : null;
    if (late !== null) {
      closeSource(iterator);
      return refused(late);
    }
    const parked: Parked = {
      input: described,
      iterator,
      abort: new AbortController(),
      taken: false,
      failure: null,
      deadline: null,
    };
    this.#parked.set(session, parked);
    // A host abort stops the upload at once; the open answers `aborted`.
    watch.onAbort = () => {
      parked.failure ??= 'aborted';
      parked.abort.abort();
    };
    return parking(() => {
      this.#release(session, parked);
      // An activation that never reached the hook leaves the source to release here.
      if (!parked.taken) closeSource(parked.iterator);
      return parked.failure === 'aborted' ? null : parked.failure;
    });
  }

  #release(session: number, parked: Parked): void {
    parked.deadline?.dispose();
    parked.deadline = null;
    if (this.#parked.get(session) === parked) this.#parked.delete(session);
  }

  /** Stops the open and the upload of a session that closes. */
  cancel(session: number): void {
    for (const entry of this.#opens.get(session) ?? []) entry.closed = true;
    const parked = this.#parked.get(session);
    if (parked === undefined) return;
    parked.failure ??= 'closed';
    parked.abort.abort();
  }

  /** Stops every open and upload: the supervisor shuts down. */
  cancelAll(): void {
    for (const session of new Set([...this.#parked.keys(), ...this.#opens.keys()]))
      this.cancel(session);
  }

  /**
   * The last check before a worker starts for the session, after any wait. Only the open that owns
   * the activation counts: its host gate (see `gateAllows`), then its state again, because a gate
   * may close or abort: a close, a host abort, and the stored upload's deadline and abort. No
   * owner, or false: no worker starts.
   */
  admit(session: number): boolean {
    const owner = this.#owners.get(session);
    let allowed = owner !== undefined;
    if (owner?.check !== undefined && !gateAllows(owner.check)) {
      owner.denied = true;
      allowed = false;
    }
    if (owner === undefined || owner.closed || owner.aborted()) allowed = false;
    const parked = this.#parked.get(session);
    if (parked !== undefined) {
      const refusal = parked.deadline?.refusal ?? null;
      if (refusal !== null) parked.failure ??= refusal;
      if (parked.failure !== null) allowed = false;
      this.#release(session, parked);
    }
    return allowed;
  }

  /** In the launch hook, before a worker starts. `null`: the launch fails without a worker. */
  async stage(context: LaunchContext): Promise<Staged | null> {
    if (this.#d.format === 'opaque') return 'opaque';
    if (context.mode !== 'new') {
      if (!this.#writers) return context.checkpoint;
      try {
        const restored = await this.#writers.restore(context);
        if (!restored || !this.#inputs.has(context.session)) return null;
        const { revision, replayBoundary, extent, sha256 } = restored.record;
        return {
          revision,
          replayBoundary,
          extent,
          sha256,
          writer: restored.storage,
        } as StagedWorkbook;
      } catch {
        return null;
      }
    }
    const parked = this.#parked.get(context.session);
    if (parked === undefined || parked.taken) return null;
    parked.taken = true;
    // No failure escapes: a hook that throws would keep the slot until reclamation, although no
    // worker started. Every failure here is a clean `failed` with everything reclaimed.
    const deadline = new UploadDeadline(
      this.#d.clock,
      this.#d.limits.own.maintenanceElapsedMs,
      parked.abort.signal
    );
    parked.deadline = deadline;
    let stored = false;
    try {
      if (context.adoptInput === undefined) {
        closeSource(parked.iterator);
        return null;
      }
      const bounds = {
        maxBytes: this.maxInputBytes,
        chunkBytes: this.#d.limits.residency.ioChunkBytes,
        deadline,
      };
      const staged: Awaited<ReturnType<typeof stageInput>> & {
        storage?: JournalStorage;
        inputDigest?: string;
      } = this.#writers
        ? await uploadWriter(
            this.#writers,
            context,
            parked.input.declaredBytes,
            parked.iterator,
            bounds
          )
        : await stageInput(context.storage, parked.input, parked.iterator, bounds);
      if (!staged.ok) {
        parked.failure ??= staged.reason;
        return null;
      }
      this.#d.telemetry.add('inputBytes', parked.input.declaredBytes);
      const digest = staged.inputDigest ?? staged.record.sha256;
      // Bytes whose first loads failed too often start no worker (before the adoption reads).
      const key = `${context.tenant}:${context.workbook}:${digest}`;
      if ((this.#firstLoads.get(key) ?? 0) >= this.#d.limits.residency.maxLossesPerRevision) {
        parked.failure ??= 'input-quarantined';
        return null;
      }
      this.#loading.set(context.session, key);
      // The adoption reads the stored bytes back through the ledger. It stops before its next
      // read once the deadline passed or the upload was aborted.
      const stop = (): boolean => deadline.refusal !== null;
      if (stop() || (await context.adoptInput(staged.record, stop)) !== null || stop()) {
        parked.failure ??= deadline.refusal ?? 'input-storage';
        return null;
      }
      stored = true;
      const { revision, replayBoundary, extent, sha256 } = staged.record;
      if (staged.storage) {
        this.#inputs.set(context.session, digest);
        return Object.freeze({
          revision,
          replayBoundary,
          extent,
          sha256,
          writer: staged.storage,
        }) as StagedWorkbook;
      }
      return Object.freeze({ revision, replayBoundary, extent, sha256 }) as CheckpointRecord;
    } catch {
      closeSource(parked.iterator);
      parked.failure ??= 'input-incomplete';
      return null;
    } finally {
      // A stored upload stays checked (deadline, abort, close) until `admit`.
      if (!stored) this.#release(context.session, parked);
    }
  }

  /**
   * Loads the stored state in the worker of `resident`, inside the launch hook while the storage
   * handle is valid: the stored extent of a workbook session, or the checkpoint of an opaque
   * restore. `none`: an opaque new session loads nothing. `over-budget`: the load reached a
   * maintenance budget; it counts as a failed first load, and the open answers
   * `maintenance-budget`.
   */
  async load(
    resident: Resident,
    stored: Staged,
    deps: MaintenanceDeps,
    context: LaunchContext
  ): Promise<'loaded' | 'none' | 'failed' | 'over-budget'> {
    let reply: boolean | 'over-budget';
    if (stored !== 'opaque') reply = await this.#open(resident, stored, deps, context);
    else if (context.mode === 'new' || context.checkpoint === null) return 'none';
    else {
      reply = await maintenance.restore(deps, context.storage, context.checkpoint);
      this.#d.telemetry.add(reply === true ? 'restores' : 'restoresFailed');
    }
    if (reply === true) return 'loaded';
    if (reply === false) return 'failed';
    this.firstLoadFailed(resident.session);
    const owner = this.#owners.get(resident.session);
    if (owner !== undefined) owner.overBudget = true;
    return 'over-budget';
  }

  /** Opens the stored extent in the worker of `resident`. */
  async #open(
    resident: Resident,
    stored: StagedWorkbook,
    deps: MaintenanceDeps,
    { storage, mode }: LaunchContext
  ): Promise<boolean | 'over-budget'> {
    const reply = stored.writer
      ? await openJournalWorkbook(deps, stored.writer)
      : await openStored(deps, storage, stored);
    this.#d.telemetry.add(typeof reply !== 'object' || reply === null ? 'opensFailed' : 'opens');
    if (typeof reply !== 'object' || reply === null) return reply ?? false;
    // Keep the measurements off the host response. Their ownership ends at the
    // supervisor, even for a recovery that opens the same stored checkpoint.
    const { work, ...summary } = reply;
    const { writer, ...checkpoint } = stored;
    if (writer) {
      const digest = this.#inputs.get(resident.session);
      if (!digest) return false;
      resident.writerGeneration = writer.replayInfo().generation;
      resident.inputTag = digest;
    }
    resident.snapshot = Object.freeze(checkpoint);
    resident.summary = Object.freeze(summary);
    // A loss reports the revision that the worker holds, so losses on it count toward quarantine.
    resident.lastRevision = summary.revision;
    this.#d.telemetry.emit({
      kind: 'workbook-opened',
      ...(writer && {
        writer: this.#writers?.observations(resident.session)?.ordinal,
        revision: summary.revision,
      }),
      atMs: this.#d.clock.now(),
      worker: resident.worker,
      mode,
      work: Object.freeze({
        ...work,
        temporaryBytes:
          OPEN_FRAME_BYTES + work.compressedBytes + work.expandedBytes + work.peakXmlDecodeBytes,
      }),
    });
    // A writer that restored or recovered replayed its journal to this revision.
    if (writer && mode !== 'new')
      this.#d.telemetry.emit({
        kind: 'writer-replayed',
        writer: this.#writers?.observations(resident.session)?.ordinal ?? null,
        atMs: this.#d.clock.now(),
        worker: resident.worker,
        mode,
        revision: summary.revision,
        commands: writer.replayInfo().replay.commands,
      });
    return true;
  }

  /** Counts a failed first load of the new session that `session` loads now, if any. */
  firstLoadFailed(session: number): void {
    const key = this.#loading.get(session);
    if (key === undefined) return;
    this.#loading.delete(session);
    const max = this.#d.limits.residency.maxLossesPerRevision;
    const count = Math.min(max, (this.#firstLoads.get(key) ?? 0) + 1);
    this.#firstLoads.delete(key); // Insertion order is age order: the entry is now the newest.
    if (this.#firstLoads.size >= FIRST_LOAD_ENTRIES) {
      let quarantined: string | undefined;
      let victim: string | undefined;
      for (const [k, n] of this.#firstLoads) {
        if (n < max) {
          victim = k;
          break;
        }
        quarantined ??= k;
      }
      const drop = victim ?? quarantined;
      if (drop !== undefined) this.#firstLoads.delete(drop);
    }
    this.#firstLoads.set(key, count);
  }

  /** True while a first-load count of the owner remains (`workbook` absent: any of the tenant). */
  holdsOwner(owner: { readonly tenant: number; readonly workbook?: number }): boolean {
    const prefix = `${owner.tenant}:${owner.workbook === undefined ? '' : `${owner.workbook}:`}`;
    for (const key of this.#firstLoads.keys()) if (key.startsWith(prefix)) return true;
    return false;
  }

  /** One checkpoint outcome, paired with the storage owner and the current writer. */
  async checkpointSession(
    context: CheckpointContext,
    resident: Resident | undefined,
    deps: (resident: Resident) => MaintenanceDeps
  ): Promise<CheckpointOutcome> {
    let outcome: CheckpointOutcome = { kind: 'failed' };
    if (resident?.state === 'live' && resident.runner !== null) {
      outcome =
        (this.#writers ? await this.#writers.checkpoint(context) : this.checkpoint(resident)) ??
        (await maintenance.checkpoint(deps(resident), context));
    }
    const durable = outcome.kind === 'durable';
    this.#d.telemetry.add(durable ? 'checkpointsDurable' : 'checkpointsFailed');
    this.#d.telemetry.emit({
      kind: 'checkpoint-ended',
      atMs: this.#d.clock.now(),
      writer: this.#writers?.observations(context.session)?.ordinal ?? null,
      worker: resident?.worker ?? null,
      outcome: durable ? 'durable' : 'failed',
      revision: durable ? (resident?.summary?.revision ?? null) : null,
    });
    return outcome;
  }

  /** The durable state of a workbook session, or `null` for an `opaque` one. */
  checkpoint(resident: Resident): CheckpointOutcome | null {
    if (this.#d.format === 'opaque') return null;
    const stored = resident.snapshot;
    if (stored === null || resident.summary?.revision !== stored.revision)
      return { kind: 'failed' };
    return { kind: 'durable', ...stored };
  }

  /** A closed session and an unsuccessful first open keep no journal lease. */
  release(session: number): void {
    this.#inputs.delete(session);
    this.#results.delete(session);
    this.#writers?.forget(session);
  }

  sawResult(session: number, revision: number): void {
    this.#results.set(session, revision);
  }

  hasResult(session: number, revision: number): boolean {
    return this.#results.get(session) === revision;
  }

  /** Checks a view command and builds its body. */
  view(command: ScheduledCommand):
    | {
        readonly ok: true;
        readonly query: ViewQuery;
        readonly body: OutgoingBody;
        /** The canonical query, for request identity in admission (`request-reused`). */
        readonly content: string;
      }
    | { readonly ok: false; readonly reason: SupervisorRefusal } {
    const raw: unknown = command.query;
    if (this.#d.format !== 'workbook' || command.body !== undefined || !isViewQuery(raw))
      return { ok: false, reason: 'invalid-command' };
    if (raw.revision !== command.revision) return { ok: false, reason: 'revision-mismatch' };
    // Encode once and keep the decoded copy: a later change to the caller's object reaches nothing.
    const bytes = encodeViewQuery(raw);
    const query = bytes === undefined ? undefined : decodeViewQuery(bytes);
    if (bytes === undefined || query === undefined) return { ok: false, reason: 'invalid-command' };
    const content = Buffer.from(bytes).toString('hex');
    return { ok: true, query, body: { maxBytes: bytes.length, chunks: [bytes] }, content };
  }

  /**
   * What a successful open reports. A workbook session needs its live worker, for the same key,
   * with its summary: a worker lost after the activation gives `null`, never a summary-less success.
   */
  opened(
    resident: Resident | undefined,
    key: SessionKeyInput | null
  ): { readonly workbook?: OpenSummary; readonly writerGeneration?: string } | null {
    if (this.#d.format === 'opaque') return {};
    const summary = resident?.state === 'live' ? resident.summary : null;
    if (summary === null || resident === undefined || key === null) return null;
    const same =
      resident.tenant === key.tenant &&
      resident.workbook === key.workbook &&
      resident.session === key.session;
    if (!same) return null;
    if (!this.#writers) return { workbook: summary };
    const writerGeneration = resident.writerGeneration;
    return writerGeneration ? { workbook: summary, writerGeneration } : null;
  }

  /** Checks the held page of a view before admission decides. */
  check(entry: JobEntry, result: OperationResult): OperationResult {
    const query = entry.query;
    const held = result.held;
    if (query === null || held === null || result.end !== 'completed') return result;
    const page = decodeHeldView(held.pages, query, entry.replyMaxBytes);
    if (page === undefined || contradicts(entry.resident.summary, query, page)) {
      this.#d.telemetry.add('repliesInvalid');
      held.body.discard();
      return { ...result, end: 'failed', held: null };
    }
    entry.page = page;
    this.#d.telemetry.add('views');
    if (page.ok) this.#d.telemetry.add('viewCells', page.cells.length);
    // A page of a result whose calculation reply was lost still shows it to the host.
    if (page.ok && page.generation > 0) this.sawResult(entry.session, page.revision);
    return result;
  }
}
