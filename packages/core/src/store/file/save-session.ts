// The save of one opened workbook to a destination that the host owns, with recovery copies and
// an autosave that the host turns on. DOM-free: the host supplies the destination, the recovery
// store, and the timer.
//
// Rules, from the file safety rules of the change `workbook-everyday-editing`:
// - Each save is staged from one revision: the bytes of the revision at the call. An edit made
//   while the save runs belongs to the next save.
// - The staged bytes are read again (`checkOutput`) before any write. Bytes that do not read as a
//   workbook with a visible worksheet, which the editor opens, are never written
//   (`output-unreadable`). An autosave copy is read the same way before it is kept.
// - Each write names the destination version that the session last accepted. A destination that
//   another writer changed refuses the write (`save-conflict`), and the session writes nothing.
//   Only an explicit `save({ overwrite: version })` replaces a changed destination, and only the
//   exact version that a conflict of this session reported (`conflictVersion`). The write names
//   that version, so the destination's own compare refuses it when a later writer changed it
//   again. An overwrite of any other version gives `overwrite-refused`.
// - A failed or conflicting save keeps the old destination bytes and every edit. With a recovery
//   store, the staged bytes become a recovery copy. The session never writes them anywhere else.
// - Recovery copies are separate from the destination. The session restores none by itself. The
//   retention policy bounds their count and their bytes; the oldest copies go first.
// - Recovery ownership: each session allocates its own owner, unique in the store, at its first
//   recovery write: a fresh random token that no record in the store holds, stale records of an
//   earlier page included. Each copy takes an id that the store does not hold. A session removes
//   only the copies that it wrote itself, by id; a label (`session`) never decides what is
//   removed, and a record of another owner, or of no owner, is never removed or overwritten.
// - Autosave is off unless the host turns it on. After a conflict or a failed write, it pauses
//   until `resumeAutosave()`. It never forks a disconnected session into a local file.
// - A signed package (`inspectWorkbookFile`, `saveRefusal`) refuses a save over its destination
//   with `signed-package`, because a save breaks the signature. A save of a copy is allowed.
//
// Work: `work()` counts the staged saves, validated parts, written bytes, and the staged buffers
// that the session still holds, with the copy that a running write gave the destination. A
// settled session holds none. Each size is read before the host gets the bytes, because the host
// can transfer them: the destination and the recovery store own what they get.

import { checkOutput } from './openable-output.ts';
import { readSource, type SaveRequest, type SourceBytes, type SourceRead } from './source-bytes.ts';
import type { RecoveryCopy, RecoveryReason, RecoveryStore } from './recovery-store.ts';
import type { WorkbookByteCapture, WorkbookSourceBytes } from './source-bytes.ts';
import {
  allocateOwner,
  inTurn,
  nextSequence,
  pruneCopies,
  recordsOf,
  type OwnedCopies,
} from './recovery-store.ts';
import {
  copySavePolicy,
  destinationOf,
  guarded,
  hostListener,
  MAX_WAITING_SAVES,
} from './save-policy.ts';

export { memoryRecoveryStore } from './recovery-store.ts';
export type { RecoveryCopy, RecoveryReason, RecoveryStore } from './recovery-store.ts';

/**
 * The outcome of a destination write.
 *
 * @public
 */
export type DestinationWrite =
  | { readonly ok: true; readonly version: string }
  | { readonly ok: false; readonly reason: 'conflict' | 'failed'; readonly detail?: string };

/**
 * A place that holds workbook bytes, such as a file or a server document. The host implements
 * it. `write` must replace the bytes only when the destination still holds `expected` (null: no
 * bytes yet), and must leave the old bytes when the write fails.
 *
 * @public
 */
export interface WorkbookDestination {
  /** The version that the destination holds now, or null when it holds no bytes. */
  version(): Promise<string | null>;
  /**
   * Replace the bytes only when the destination still holds `expected`. The destination owns
   * `bytes`: it can keep or transfer them.
   */
  write(bytes: Uint8Array, expected: string | null): Promise<DestinationWrite>;
}

/**
 * What a session saves: the opened workbook. The editor binding implements it over an editor.
 *
 * @public
 */
export interface WorkbookSaveSource {
  /** The content revision now. */
  revision(): number;
  /**
   * The bytes of the revision at the call, or the reason the source refuses them. The source
   * takes the revision synchronously, at the call: the session pins each request to the revision
   * that the caller saw. It gives the bytes of its own document only, and changes nothing that
   * the user sees: it never commits an open cell edit or clears a shown message. `automatic` is
   * true for autosave and recovery copies. A throw gives `save-failed`.
   *
   * The session copies the bytes when it gets them: in a synchronous result, or in a call of
   * `capture`. The source can reuse, change, or transfer its array as soon as that returns, also
   * in the same turn. Give the bytes one way only. A deferred result gives them through
   * `capture`, called before the source resolves: bytes in a deferred result, or in a result
   * after a capture, give `save-failed`. The session takes no capture once it processes the
   * result, or once it drops the request, such as at `close()`; it cannot see the exact moment
   * that a promise settles.
   */
  bytes(
    automatic: boolean,
    capture: WorkbookByteCapture
  ): WorkbookSourceBytes | Promise<WorkbookSourceBytes>;
  /** True while an automatic save must wait, such as during an open cell edit. */
  busy(): boolean;
  /** Called after each content change. Returns the unsubscribe function. */
  subscribe(listener: () => void): () => void;
}

/**
 * Why a source gives no bytes.
 *
 * - `edit-open`: a cell edit is open. Commit or cancel it, then save. A save never commits it.
 * - `document-changed`: the source no longer shows the document of the session.
 * - `file-opening`: an open runs, so the document of the session is not settled.
 * - `not-ready`: no document is ready.
 *
 * @public
 */
export type WorkbookSourceRefusal = 'edit-open' | 'document-changed' | 'file-opening' | 'not-ready';

/**
 * The bounded retention of recovery copies: at most `maxCopies` copies and `maxBytes` bytes that
 * one session wrote. A copy larger than `maxBytes` is not kept. A session never removes a copy
 * that another session wrote. When the store fails to remove a copy, the session can hold one
 * copy more than these limits: it counts a failure, pauses autosave, and adds no copy until a
 * removal succeeds.
 *
 * @public
 */
export interface RecoveryPolicy {
  readonly store: RecoveryStore;
  readonly maxCopies: number;
  readonly maxBytes: number;
}

export { MAX_RECOVERY_COPIES, MAX_WAITING_SAVES, saveWorkProblems } from './save-policy.ts';

/**
 * Autosave, which the host turns on. `recovery` writes recovery copies only. `destination` saves
 * to the destination too, with the same conflict check as `save()`. `schedule` runs `run` after
 * `delayMs` and returns the cancel function.
 *
 * @public
 */
export interface AutosavePolicy {
  readonly mode: 'recovery' | 'destination';
  readonly delayMs: number;
  readonly schedule: (run: () => void, delayMs: number) => () => void;
}

/**
 * The options of a save session.
 *
 * @public
 */
export interface WorkbookSaveSessionOptions {
  /** Names the recovery copies of this session. Unique among the sessions of a recovery store. */
  readonly id: string;
  readonly source: WorkbookSaveSource;
  /** Where `save()` writes. Without one, only `saveCopy` writes. */
  readonly destination?: WorkbookDestination;
  /** The destination version when the workbook opened. Null for a new destination. */
  readonly version?: string | null;
  /** The revision that the destination holds: the opened revision, 0 by default. */
  readonly savedRevision?: number | null;
  /**
   * A new document: until its first save, the destination must hold no bytes, and an overwrite
   * is refused with `overwrite-refused`. `version` is then ignored.
   */
  readonly fresh?: boolean;
  /**
   * The revision of the document as it opened. When the source is past it at the start, such as
   * after an edit from a load listener, autosave starts its delay at once. Without it, autosave
   * waits for the next change.
   */
  readonly baseRevision?: number;
  readonly recovery?: RecoveryPolicy;
  readonly autosave?: AutosavePolicy;
  /** `signed-package` refuses each save over the destination (`WorkbookFileInventory`). */
  readonly saveRefusal?: 'signed-package' | null;
}

/**
 * Why a save wrote nothing.
 *
 * - The codes of `WorkbookSourceRefusal`, when the source gives no bytes.
 * - `overwrite-refused`: an overwrite of a version that no conflict of the session reported, or
 *   of a destination that a new document never saved to.
 * - `no-destination`: the session has no destination.
 * - `signed-package`: the save would break the signature of the destination.
 * - `save-refused`: the workbook refused the save, such as an open cell edit that does not commit.
 * - `output-unreadable`: the saved bytes do not read as a workbook that the editor opens, with a
 *   visible worksheet.
 * - `save-conflict`: another writer changed the destination.
 * - `save-failed`: the destination did not take the bytes.
 * - `session-closed`: the session was closed.
 * - `save-busy`: `MAX_WAITING_SAVES` requests already wait, each with the bytes of its revision.
 * - `bad-destination`: the destination has no `version` and `write` functions.
 *
 * @public
 */
export type WorkbookSaveRefusalCode =
  | WorkbookSourceRefusal
  | 'overwrite-refused'
  | 'no-destination'
  | 'signed-package'
  | 'save-refused'
  | 'output-unreadable'
  | 'save-conflict'
  | 'save-failed'
  | 'session-closed'
  | 'save-busy'
  | 'bad-destination';

/** @public */
export type WorkbookSaveResult =
  | {
      readonly ok: true;
      readonly revision: number;
      readonly version: string;
      readonly bytes: number;
    }
  | {
      readonly ok: false;
      readonly code: WorkbookSaveRefusalCode;
      readonly detail?: string;
      /** The recovery copy that holds the staged bytes, when one was written. */
      readonly recovery?: string;
      /**
       * For `save-conflict`: the version that the destination holds, when the session could read
       * it. Pass it as `overwrite` only after the user chose to replace that version.
       */
      readonly version?: string;
    };

/**
 * The options of a save.
 *
 * @public
 */
export interface WorkbookSaveOptions {
  /**
   * Replace the destination version that a conflict of this session reported: the `version` of
   * the `save-conflict` result, or `conflictVersion` of the state. Pass it only after the user
   * chose to replace that version. Any other value gives `overwrite-refused`. The write names the
   * version, so a destination that another writer changed again refuses it as a conflict.
   */
  readonly overwrite?: string;
}

/**
 * The state of a save session.
 *
 * @public
 */
export interface WorkbookSaveState {
  /** The revision that the destination holds, or null when no save holds the open revision. */
  readonly savedRevision: number | null;
  /** The destination version that the session last accepted. */
  readonly version: string | null;
  readonly saving: boolean;
  /** True after a conflict, until a save succeeds. */
  readonly conflict: boolean;
  /**
   * The destination version that the last conflict found, or null when no conflict is open or
   * the version could not be read. `save({ overwrite })` replaces only this version.
   */
  readonly conflictVersion: string | null;
  /** `off` unless the host turned it on; `paused` after a conflict or a failed write. */
  readonly autosave: 'off' | 'on' | 'paused';
  readonly closed: boolean;
}

/**
 * The work of a session, for the work checks of the file step (`file.reopen`).
 *
 * @public
 */
export interface WorkbookSaveWork {
  /** Saves that staged bytes. */
  readonly staged: number;
  /** Package parts that a staged save read again before a write. */
  readonly validatedParts: number;
  /** Bytes that the destination took. */
  readonly outputBytes: number;
  readonly writes: number;
  readonly conflicts: number;
  readonly failures: number;
  /**
   * Buffers that the session holds now: the running save's, those that waiting calls pinned or
   * captured, and those of the recovery copies that run (`recoveryHandles`). 0 when no save and
   * no recovery copy runs or waits.
   */
  readonly openHandles: number;
  /** The part of `openHandles` that the recovery copies that run hold, at most `MAX_WAITING_SAVES`. */
  readonly recoveryHandles: number;
  readonly retainedBytes: number;
  readonly recoveryCopies: number;
  readonly recoveryBytes: number;
  /** Recovery copies that the store failed to keep, or that were larger than `maxBytes`. */
  readonly recoveryFailures: number;
  readonly prunedCopies: number;
}

/**
 * A save session.
 *
 * @public
 */
export interface WorkbookSaveSession {
  state(): WorkbookSaveState;
  work(): WorkbookSaveWork;
  /** Called after each state change. Returns the unsubscribe function. */
  subscribe(listener: () => void): () => void;
  /**
   * Save the revision at the call to the destination. A call while a save of the same revision
   * runs joins it; any other call waits its turn and still writes the revision of its call.
   * See `WorkbookSaveOptions` for `overwrite`.
   */
  save(options?: WorkbookSaveOptions): Promise<WorkbookSaveResult>;
  /**
   * Save the revision at the call to `destination`, which must hold no bytes. A call while a
   * save runs waits its turn and still writes the revision of its call. The session keeps its
   * destination.
   */
  saveCopy(destination: WorkbookDestination): Promise<WorkbookSaveResult>;
  /**
   * Write a recovery copy of the revision now. Null when no recovery store is set or the copy is
   * not kept. At most `MAX_WAITING_SAVES` copies run at once, each with its bytes: a later call
   * keeps no copy and gives null, with no failure. Saves do not count against this bound.
   */
  recordRecovery(): Promise<string | null>;
  /** Turn a paused autosave on again. */
  resumeAutosave(): void;
  /**
   * Stop autosave and the change listener. A running save still settles. A request that waits
   * gives `session-closed` and writes nothing.
   */
  close(): void;
}

/** Start a save session over `options.source`. Throws a `TypeError` on a bad policy. */
export function createWorkbookSaveSession(
  options: WorkbookSaveSessionOptions
): WorkbookSaveSession {
  const { source } = options;
  if (typeof options.id !== 'string' || options.id.length === 0)
    throw new TypeError('a save session needs an id');
  const label = options.id;
  // Every option is read once, here: a later change of the host's objects changes nothing.
  const destination =
    options.destination === undefined ? undefined : destinationOf(options.destination);
  if (destination === null) throw new TypeError('a destination needs version and write functions');
  const saveRefusal = options.saveRefusal === 'signed-package' ? 'signed-package' : null;
  const { recovery, autosave } = copySavePolicy(options.recovery, options.autosave);

  const listeners = new Set<() => void>();
  /** True until the first save of a new document: its destination must hold no bytes. */
  let fresh = options.fresh === true;
  let state: WorkbookSaveState = {
    savedRevision: fresh ? null : options.savedRevision === undefined ? 0 : options.savedRevision,
    version: fresh ? null : (options.version ?? null),
    saving: false,
    conflict: false,
    conflictVersion: null,
    autosave: autosave ? 'on' : 'off',
    closed: false,
  };
  const work = {
    staged: 0,
    validatedParts: 0,
    outputBytes: 0,
    writes: 0,
    conflicts: 0,
    failures: 0,
    recoveryCopies: 0,
    recoveryBytes: 0,
    recoveryFailures: 0,
    prunedCopies: 0,
  };
  /** The staged bytes of the running save. Released when the save settles. */
  let staged: Uint8Array | null = null;
  /** The size of `staged`, read when it was staged: a host can transfer the bytes later. */
  let stagedSize = 0;
  /** The size of the copy that a running write gave the destination, while the session holds it. */
  let lentSize = 0;
  let stagedRevision = 0;
  /**
   * The bytes that each request pinned and that wait their turn. A request releases them when it
   * stages them, when it is dropped, and when it ends, whatever its outcome.
   */
  const held = new Map<object, Uint8Array>();
  /** The recovery owner of this session, allocated at its first recovery write. */
  let owner: string | null = null;
  /**
   * The copies that this session wrote and has not removed, with the ticket of the call that
   * pinned their bytes. Only these are ever removed by this session.
   */
  const mine: OwnedCopies = new Map();
  let copies = 0;
  let lastRecovered: number | null = null;
  /**
   * Every request that pins bytes takes a ticket at its call, before any wait: the order of the
   * calls, which is the order of the source revisions (the revision grows on every commit, undo
   * and redo included). A recovery copy is written only when no newer request was kept: a newer
   * copy, or a save that holds a newer state. A stale copy is skipped, and its id never given.
   */
  let tickets = 0;
  let newestKept = 0;
  /** True while a cleanup failed: no new copy is written until a cleanup succeeds. */
  let overBudget = false;
  /**
   * The newest ticket that a successful save holds. Each cleanup removes the own copies at or
   * before it, so a removal that failed is tried again by the next cleanup, never forgotten.
   */
  let savedThrough = 0;

  /** A cleanup that failed: count it, pause autosave, and block new copies until one succeeds. */
  const cleanupFailed = () => {
    work.recoveryFailures += 1;
    overBudget = true;
    if (!state.closed && state.autosave === 'on') set({ autosave: 'paused' });
  };
  let cancelTimer: (() => void) | null = null;

  const set = (patch: Partial<WorkbookSaveState>) => {
    state = { ...state, ...patch };
    for (const l of [...listeners])
      try {
        l();
      } catch {
        // A listener that throws does not stop the others or the save.
      }
  };

  /** The outcome of a recovery write: the id of the kept copy, a skip, or a failure. */
  type Kept = { readonly id: string } | { readonly skipped: true } | { readonly failed: true };

  /**
   * Keep `bytes`, pinned by the call with `ticket`, as a recovery copy, in the turn of the store.
   * A copy older than one already kept is skipped. A copy that the store fails to keep, that is
   * larger than `maxBytes`, or that a failed cleanup blocks counts in `recoveryFailures`: a
   * failed recovery write never changes the outcome of a save.
   */
  async function keepRecovery(
    bytes: Uint8Array,
    revision: number,
    reason: RecoveryReason,
    ticket: number
  ): Promise<Kept> {
    if (!recovery) return { failed: true };
    const kept = await inTurn(recovery.store, () =>
      writeRecovery(bytes, revision, reason, ticket).catch((): Kept => ({ failed: true }))
    );
    // A copy that was not kept pauses autosave, whichever write failed, so the host can show it.
    if ('failed' in kept) {
      work.recoveryFailures += 1;
      if (!state.closed && state.autosave === 'on') set({ autosave: 'paused' });
    }
    return kept;
  }

  const idOf = (kept: Kept) => ('id' in kept ? kept.id : null);

  async function writeRecovery(
    bytes: Uint8Array,
    revision: number,
    reason: RecoveryReason,
    ticket: number
  ): Promise<Kept> {
    if (!recovery) return { failed: true };
    // The size is read before any call to the store, which can transfer the bytes.
    const size = bytes.length;
    // Checked in the turn of the store: an older call that arrives late writes nothing.
    if (ticket <= newestKept) return { skipped: true };
    if (size > recovery.maxBytes) return { failed: true };
    // A cleanup that failed before is tried again first; while it fails, no copy is added.
    if (overBudget) await prune();
    const records = recordsOf(await recovery.store.list());
    const ids = new Set(records.map((c) => c.id));
    // The owner is allocated once, against every record of the store, stale ones included.
    if (owner === null) owner = allocateOwner(recovery.store, label, records);
    if (owner === null) return { failed: true };
    // An id that the store holds is never written over.
    let id = '';
    do {
      copies += 1;
      id = `${owner}:${copies}`;
    } while (ids.has(id));
    const copy: RecoveryCopy = Object.freeze({
      id,
      session: label,
      owner,
      sequence: nextSequence(recovery.store, records),
      revision,
      bytes: size,
      reason,
    });
    await recovery.store.put(copy, bytes);
    mine.set(id, { ticket, copy });
    newestKept = ticket;
    work.recoveryCopies += 1;
    work.recoveryBytes += size;
    lastRecovered = revision;
    // The copy is kept and its id is given. A cleanup that fails now counts a failure and blocks
    // the next copy until a cleanup succeeds, so the copies never keep growing past the policy.
    await prune().catch(cleanupFailed);
    return { id };
  }

  /**
   * Remove the oldest copies that this session wrote past the policy, and those that a successful
   * save holds (`savedThrough`). A copy of another owner, of an earlier page, or of no owner is
   * never removed. Throws when the store fails, and the session stays over budget.
   */
  async function prune(): Promise<void> {
    if (!recovery) return;
    overBudget = true;
    await pruneCopies(recovery, mine, savedThrough, work);
    overBudget = false;
  }

  /** The requests that wait, in call order. */
  const queue: SaveRequest[] = [];
  /** The request that writes now. */
  let active: SaveRequest | null = null;
  const busyResult: WorkbookSaveResult = { ok: false, code: 'save-busy' };
  const closedResult: WorkbookSaveResult = { ok: false, code: 'session-closed' };

  /**
   * Queue a request in call order, or join an identical one that has not settled: the same
   * revision and the same consent write the same bytes over the same version, and the joined
   * caller gets the same promise. Refused with `save-busy` when `MAX_WAITING_SAVES` wait.
   * A call while the source is busy, such as with an open cell edit, joins nothing: it takes its
   * own place, and its own pin gives the refusal. A request that the source refused is never
   * joined, so a call after the cell edit closed is not given that refusal.
   */
  function enqueue(
    key: string | null,
    automatic: boolean,
    task: (req: SaveRequest) => Promise<WorkbookSaveResult>
  ): Promise<WorkbookSaveResult> {
    // A request made while the source is busy is never joined, also before its pin settles.
    const busy = sourceBusy();
    // The source can close the session from `revision()` or `busy()`: no request starts then.
    if (state.closed) return Promise.resolve(closedResult);
    if (key !== null && !busy) {
      const joins = (r: SaveRequest | null): r is SaveRequest => r?.key === key && r.joinable;
      const same = joins(active) ? active : queue.find(joins);
      if (same) return same.result;
    }
    if (queue.length >= MAX_WAITING_SAVES) return Promise.resolve(busyResult);
    let settle: (result: WorkbookSaveResult) => void = () => {};
    const result = new Promise<WorkbookSaveResult>((r) => (settle = r));
    const req: SaveRequest = {
      key,
      task,
      ticket: ++tickets,
      pinned: null,
      read: null,
      live: true,
      joinable: !busy,
      result,
      settle,
    };
    // The place is taken first: a call from the source or a listener comes after this one.
    queue.push(req);
    req.pinned = pin(automatic, req);
    // The source can close the session during the pin: the request then ended already.
    if (req.live) pump();
    return result;
  }

  /**
   * Start the next request when none writes. The next request takes the slot before the result
   * of the last one is given, and `saving` is false only when no request waits, so no caller and
   * no listener can start a save ahead of a request that waits.
   */
  function pump(): void {
    const next = queue[0];
    // A request whose bytes are still being pinned starts when its pin is taken.
    if (active || !next || next.pinned === null) return;
    queue.shift();
    active = next;
    if (!state.saving) set({ saving: true });
    const finish = (result: WorkbookSaveResult) => {
      release(next);
      active = null;
      if (queue.length > 0) pump();
      else set({ saving: false });
      next.settle(result);
    };
    next
      .task(next)
      .then(finish, (cause: unknown) =>
        finish({ ok: false, code: 'save-failed', detail: String(cause) })
      );
  }

  /** Give `session-closed` to the requests that wait, and release the bytes that they pinned. */
  function dropWaiting(): void {
    for (const req of queue.splice(0)) {
      release(req);
      req.settle(closedResult);
    }
  }

  /** End the hold of a request on its pinned bytes. Every terminal path calls it. */
  function release(req: SaveRequest): void {
    req.live = false;
    held.delete(req);
    // A read that has not settled drops the bytes that it captured, and any later capture.
    req.read?.drop();
    req.read = null;
  }

  /** Whether the source is busy. A source that cannot answer is busy: nothing joins or ticks. */
  function sourceBusy(): boolean {
    try {
      return source.busy();
    } catch {
      return true;
    }
  }

  function pin(automatic: boolean, req: SaveRequest): Promise<SourceBytes> {
    // The source takes its revision at this call, and the session owns its bytes from the moment
    // that the source gives them (`readSource`).
    const read = readSource(source, automatic);
    req.read = read;
    // A close or a drop during the source call came before the read was known: drop it now.
    if (!req.live) release(req);
    const pinned = guarded(() => read.result);
    pinned.then(
      (saved) => {
        // The request counts the bytes from here, in the same turn that the read stops.
        read.take();
        req.read = null;
        // A request that ended before its bytes arrived never holds them.
        if ('refused' in saved) req.joinable = false;
        else if (req.live) held.set(req, saved.bytes);
      },
      () => {
        read.drop();
        req.read = null;
      }
    );
    return pinned;
  }

  async function stage(req: SaveRequest): Promise<
    | {
        readonly ok: true;
        readonly bytes: Uint8Array;
        readonly size: number;
        readonly revision: number;
      }
    | {
        readonly ok: false;
        readonly code: WorkbookSourceRefusal | 'output-unreadable';
        readonly detail?: string;
      }
  > {
    const saved = await req.pinned!;
    release(req);
    if ('refused' in saved) return { ok: false, code: saved.refused };
    work.staged += 1;
    staged = saved.bytes;
    stagedSize = saved.bytes.length;
    stagedRevision = saved.revision;
    const reopened = checkOutput(saved.bytes);
    if (!reopened.ok) return { ok: false, code: 'output-unreadable', detail: reopened.reason };
    work.validatedParts += reopened.parts;
    return { ok: true, bytes: saved.bytes, size: stagedSize, revision: saved.revision };
  }

  async function run(
    target: WorkbookDestination,
    expected: () => Promise<string | null>,
    own: boolean,
    req: SaveRequest
  ): Promise<WorkbookSaveResult> {
    try {
      const s = await stage(req);
      if (!s.ok) return s;
      const want = await expected();
      const now = await guarded(() => target.version());
      if (now !== want) return await conflicted(s, now, own, req.ticket);
      // The destination compares `want` when it commits: a later writer makes this a conflict.
      // With recovery copies, the destination gets its own copy, which it may transfer: the
      // staged bytes stay whole for the copy after a failure. Without, it gets the staged bytes.
      const out = recovery ? new Uint8Array(s.bytes) : s.bytes;
      lentSize = recovery ? s.size : 0;
      const written = await guarded(() => target.write(out, want)).finally(() => (lentSize = 0));
      if (!written.ok && written.reason === 'conflict') {
        const found = await guarded(() => target.version()).catch(() => null);
        return await conflicted(s, found, own, req.ticket, written.detail);
      }
      if (!written.ok) {
        work.failures += 1;
        const id = idOf(await keepRecovery(s.bytes, s.revision, 'failed-save', req.ticket));
        if (own && state.autosave === 'on') set({ autosave: 'paused' });
        return {
          ok: false,
          code: 'save-failed',
          ...(written.detail ? { detail: written.detail } : {}),
          ...(id ? { recovery: id } : {}),
        };
      }
      work.writes += 1;
      work.outputBytes += s.size;
      if (own) {
        fresh = false;
        set({
          // Requests run in call order, so the saved revision only grows.
          savedRevision: Math.max(s.revision, state.savedRevision ?? s.revision),
          version: written.version,
          conflict: false,
          conflictVersion: null,
        });
        // The write is done: a recovery store that fails now keeps extra copies, never fails it.
        if (recovery)
          void inTurn(recovery.store, async () => {
            // The save holds this state: an older copy that arrives later is stale, and the own
            // copies up to it go, now or at the next cleanup when this one fails.
            newestKept = Math.max(newestKept, req.ticket);
            savedThrough = Math.max(savedThrough, req.ticket);
            await prune().catch(cleanupFailed);
          });
      }
      return { ok: true, revision: s.revision, version: written.version, bytes: s.size };
    } catch (cause) {
      work.failures += 1;
      // The staged bytes still become a recovery copy; a store that fails too keeps none.
      const id = staged
        ? idOf(await keepRecovery(staged, stagedRevision, 'failed-save', req.ticket))
        : null;
      if (own && state.autosave === 'on') set({ autosave: 'paused' });
      return {
        ok: false,
        code: 'save-failed',
        detail: String(cause),
        ...(id ? { recovery: id } : {}),
      };
    } finally {
      // The staged bytes go with the save, whatever its outcome.
      staged = null;
      stagedSize = 0;
    }
  }

  /** A conflict: keep a recovery copy, and for the own destination record the version found. */
  async function conflicted(
    s: { readonly bytes: Uint8Array; readonly revision: number },
    found: string | null,
    own: boolean,
    ticket: number,
    detail?: string
  ): Promise<WorkbookSaveResult> {
    work.conflicts += 1;
    const id = idOf(await keepRecovery(s.bytes, s.revision, 'conflict', ticket));
    if (own)
      set({
        conflict: true,
        conflictVersion: typeof found === 'string' ? found : null,
        ...(state.autosave === 'on' ? { autosave: 'paused' } : {}),
      });
    return {
      ok: false,
      code: 'save-conflict',
      ...(detail ? { detail } : {}),
      ...(id ? { recovery: id } : {}),
      ...(typeof found === 'string' ? { version: found } : {}),
    };
  }

  function save(opts: WorkbookSaveOptions = {}, automatic = false): Promise<WorkbookSaveResult> {
    if (state.closed) return Promise.resolve({ ok: false, code: 'session-closed' });
    const target = destination;
    if (!target) return Promise.resolve({ ok: false, code: 'no-destination' });
    if (saveRefusal === 'signed-package')
      return Promise.resolve({ ok: false, code: 'signed-package' });
    const asked: unknown = opts.overwrite;
    const overwrite = asked !== undefined && asked !== null && asked !== false;
    // An overwrite names the exact version that a conflict of this session reported. A new
    // document never replaces bytes that it did not write.
    if (overwrite && (fresh || typeof asked !== 'string' || asked !== state.conflictVersion))
      return Promise.resolve({ ok: false, code: 'overwrite-refused' });
    const consent = overwrite ? (asked as string) : null;
    const revision = currentRevision();
    if (revision === null) return Promise.resolve({ ok: false, code: 'save-failed' });
    const key = JSON.stringify([revision, consent]);
    // The bytes are pinned at the call: an edit after it belongs to the next save.
    // The consent holds while its conflict is open. A save of this session that resolved the
    // conflict first leaves the plain check: only the version that the session wrote.
    const expected = async () =>
      consent !== null && state.conflictVersion === consent
        ? consent
        : fresh
          ? null
          : state.version;
    return enqueue(key, automatic, (req) => run(target, expected, true, req));
  }

  function saveCopy(given: WorkbookDestination): Promise<WorkbookSaveResult> {
    if (state.closed) return Promise.resolve(closedResult);
    // The functions of the destination are taken at the call.
    const target = destinationOf(given);
    if (!target) return Promise.resolve({ ok: false, code: 'bad-destination' });
    return enqueue(null, false, (req) => run(target, async () => null, false, req));
  }

  /** The recovery copies that run: the read of the source, then the size of the bytes taken. */
  const recovering = new Map<number, { read: SourceRead | null; size: number }>();

  async function recordRecovery(): Promise<string | null> {
    if (!recovery || state.closed || recovering.size >= MAX_WAITING_SAVES) return null;
    // The ticket is taken at the call, before the bytes: a later call wins, whenever this ends.
    const ticket = ++tickets;
    recovering.set(ticket, { read: null, size: 0 });
    try {
      return await recordAt(ticket);
    } finally {
      recovering.delete(ticket);
    }
  }

  async function recordAt(ticket: number): Promise<string | null> {
    // A recovery copy is a draft, never a save: the automatic path changes nothing on screen.
    let saved: SourceBytes;
    const entry = recovering.get(ticket)!;
    const read = readSource(source, true);
    entry.read = read;
    // A close during the source call came before the read was known: drop it now.
    if (state.closed) read.drop();
    try {
      saved = await guarded(() => read.result);
    } catch {
      read.drop();
      entry.read = null;
      // A source that throws keeps no copy: a failure, like a store that fails.
      work.recoveryFailures += 1;
      if (!state.closed && state.autosave === 'on') set({ autosave: 'paused' });
      return null;
    }
    // The entry counts the bytes from here, in the same turn that the read stops counting them.
    entry.size = 'bytes' in saved ? saved.bytes.length : 0;
    read.take();
    entry.read = null;
    // A source that refuses, such as during an open cell edit, waits: no failure. A session that
    // closed while the bytes came writes no copy.
    if ('refused' in saved || state.closed) return null;
    // A copy is kept only when the editor can open it again, as the bytes of a save are.
    if (!checkOutput(saved.bytes).ok) {
      work.recoveryFailures += 1;
      if (!state.closed && state.autosave === 'on') set({ autosave: 'paused' });
      return null;
    }
    // A copy that was not kept pauses autosave (`keepRecovery`). A skipped copy is no failure: a
    // newer copy or save holds a newer state.
    return idOf(await keepRecovery(saved.bytes, saved.revision, 'autosave', ticket));
  }

  function currentRevision(): number | null {
    try {
      const revision = source.revision();
      if (Number.isSafeInteger(revision) && revision >= 0) return revision;
    } catch {
      // A detached source cannot authorize a save.
    }
    work.failures += 1;
    if (state.autosave === 'on') set({ autosave: 'paused' });
    return null;
  }

  function autosaveTick(): void {
    cancelTimer = null;
    if (!autosave || state.closed || state.autosave !== 'on') return;
    // While a save or a recovery copy runs, the tick waits, and then takes the latest revision.
    if (sourceBusy() || active || queue.length > 0 || recovering.size > 0) {
      arm();
      return;
    }
    const revision = currentRevision();
    if (revision === null || state.closed) return;
    if (autosave.mode === 'destination') {
      if (revision === state.savedRevision) return;
      void save({}, true).then((r) => {
        if (r.ok || state.closed) return;
        // A document that is opening or has an open edit waits; any other refusal pauses.
        if (r.code === 'edit-open' || r.code === 'file-opening') arm();
        else if (state.autosave === 'on') set({ autosave: 'paused' });
      });
    } else if (revision !== lastRecovered && revision !== state.savedRevision)
      void recordRecovery().catch(() => null);
  }

  function arm(): void {
    if (!autosave || state.closed || state.autosave !== 'on') return;
    try {
      cancelTimer?.();
      cancelTimer = null;
      if (state.closed) return;
      const cancel = hostListener((run) => autosave.schedule(run, autosave.delayMs), autosaveTick);
      if (state.closed) cancel();
      else cancelTimer = cancel;
    } catch {
      // A schedule that throws cannot keep autosave running: it pauses, and edits go on.
      cancelTimer = null;
      if (state.autosave === 'on') set({ autosave: 'paused' });
    }
  }

  let unsubscribe: (() => void) | null = null;
  function listen() {
    if (state.closed || unsubscribe) return;
    try {
      const off = hostListener((run) => source.subscribe(run), arm);
      if (state.closed) off();
      else unsubscribe = off;
    } catch {
      if (state.autosave === 'on') set({ autosave: 'paused' });
    }
  }
  listen();
  // An edit before the session started, after the document opened, is still unsaved.
  if (
    state.autosave === 'on' &&
    options.baseRevision !== undefined &&
    currentRevision() !== options.baseRevision
  )
    arm();

  return {
    state: () => state,
    work: () => {
      // The sizes read when the bytes were taken: a host that transferred them changes nothing.
      let retained = (staged ? stagedSize : 0) + lentSize;
      let handles = (staged ? 1 : 0) + (lentSize > 0 ? 1 : 0) + held.size;
      for (const bytes of held.values()) retained += bytes.length;
      // Bytes that a source gave through `capture` count before its result settles.
      let recoveryHandles = 0;
      for (const r of recovering.values()) {
        const size = r.size + (r.read?.held() ?? 0);
        retained += size;
        if (size > 0) recoveryHandles += 1;
      }
      for (const req of active ? [active, ...queue] : queue) {
        const size = req.read?.held() ?? 0;
        retained += size;
        if (size > 0) handles += 1;
      }
      handles += recoveryHandles;
      return { ...work, openHandles: handles, recoveryHandles, retainedBytes: retained };
    },
    subscribe(listener) {
      listeners.add(listener);
      return () => listeners.delete(listener);
    },
    save: (opts) => save(opts),
    saveCopy,
    recordRecovery,
    resumeAutosave() {
      if (!autosave || state.closed || state.autosave !== 'paused') return;
      set({ autosave: 'on' });
      listen();
      arm();
    },
    close() {
      if (state.closed) return;
      // Publish the terminal state before calling the host. A callback can reenter the session.
      set({ closed: true, autosave: autosave ? 'paused' : 'off' });
      try {
        unsubscribe?.();
      } catch {
        // A retained change listener checks the closed state before it arms a timer.
      }
      unsubscribe = null;
      try {
        cancelTimer?.();
      } catch {
        // The timer of a host that throws on cancel finds the session closed.
      }
      cancelTimer = null;
      // The running request settles; the requests that wait never write, and the recovery copies
      // whose bytes have not arrived drop them.
      dropWaiting();
      for (const entry of recovering.values()) entry.read?.drop();
    },
  };
}
