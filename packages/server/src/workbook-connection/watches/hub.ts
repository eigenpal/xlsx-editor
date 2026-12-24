/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The watch hub of one authorized audit channel of one session (a candidate for server task 5.1;
 * server design sections 2 and 4). A watch is a bounded range of one sheet whose values the hub
 * delivers again after each change that can reach them. It reads only through the supervised
 * access facade (`BridgeAccess.read`, the version 3 view query), opens nothing, holds no
 * credential, evaluates nothing and starts no calculation.
 *
 * - Authority. Each request, each facade read and each delivery checks two things fresh: the
 *   host's separate decision about the audit caller (`audit`), and the live `workbook.read` grant
 *   of the session owner (`grant`), which the facade also checks at each stage of each read. A
 *   message that carries workbook data or a change (`watch-page`, `watch-stale`) is sent only after
 *   both checks pass at that moment. A lost decision or grant denies the channel: one
 *   `watch-denied`, then nothing more. A refusal, a removal and a close carry no data.
 * - Bounds. A watch range holds at most `maxWatchCells` positions, the channel at most
 *   `maxWatches` watches and `maxTotalCells` positions, a delivery at most `maxReads` facade reads.
 *   Each page holds at most `pageBytes` and `pageCells`; the default page fits one cell of the
 *   longest text. A watch takes at most its credit of pages, and the channel at most
 *   `inflightBytes`, before acknowledgements. A refused bound is a typed refusal, never a cut.
 * - Deliveries. A delivery is the whole range at one revision and one result generation, in
 *   pages 0 to `last`, with existing cells only. A new delivery of a watch has a higher `version`
 *   and replaces every page of a lower one. One facade read runs at a time for the channel, and
 *   the watches take turns.
 * - Changes. The host reports each committed edit with its invalidation (`invalidate`) and each
 *   published result (`result`). A watch that an invalidation reaches gets `watch-stale` at once,
 *   then a new delivery. A watch that it does not reach keeps its delivery and gets no message;
 *   a delivery in progress restarts at the new revision, because pages of two revisions never
 *   mix. A result redelivers every watch: a run can change any formula value. A result that is
 *   gone marks every watch stale. A read that reveals a newer revision or result acts as the same
 *   report, and goes to the host (`reveal`). A report that the hub already knows does no work.
 * - Order. Revisions only rise. Results are ordered by writer token, then generation, as the
 *   calculation facade orders them; each new or lost result is a new run. After each await the
 *   hub checks the channel, the watch, its version, revision and generation, and before each page
 *   it checks the delivery against the hub's revision and result again: a reply or a page of older
 *   work is dropped, so no page of an older revision or run is sent after a newer one is known.
 * - Recovery. A transient read failure is retried a bounded number of times on the host's
 *   timer. An `uncertain` session or a facade that is ahead of the hub parks the watch until the
 *   next change. A watch that restarts more than `restarts` times before a delivery completes is
 *   refused (`busy`). A shutdown or a new session epoch (`close`), a lost channel and a disposal
 *   cancel every read, timer and page.
 * - Diagnostics. `counters()` holds counts of fixed names only.
 *
 * The writer token of a result generation stays in the hub and the facade query: it never reaches
 * the client.
 */
import { Wakeup } from '../wakeup';
import type { CellArea } from '../../workbook/protocol';
import {
  sheetOrdinal,
  isToken,
  isU32,
  U32_MAX,
  isNewerResult,
  isSameResult,
  type Result,
} from '../bridge-view';
import { cellBytes, connectionCell, PAGE_HEADER_BYTES } from '../cells';
import { deniedOf, isTransient, viewRefusalOf } from '../codes';
import type { BridgeCell, BridgeInvalidation } from '../contract';
import type { BridgeAccess, BridgeCursor, BridgeViewPage, BridgeViewQuery } from '../ports';
import { watchReach } from './invalidation';
import { readWatchMessage } from './requests';
import {
  MAX_WATCH_CREDIT,
  WATCH_COUNTERS,
  watchLimits,
  type AuditDecision,
  type AuditStage,
  type UnwatchRequest,
  type WatchAck,
  type WatchCounter,
  type WatchCounters,
  type WatchHostMessage,
  type WatchHub,
  type WatchHubOptions,
  type WatchLimits,
  type WatchRefusalCode,
  type WatchRequest,
  type WatchResult,
  type WatchResyncRequest,
} from './types';

/** Steps of one turn of the worker before it yields to the host timer. */
const MAX_TURN_STEPS = 4_096;

type Denial = 'unauthorized' | 'revoked' | 'expired';

interface Watch {
  readonly id: number;
  readonly sheet: number;
  readonly area: CellArea;
  readonly cells: number;
  readonly credit: number;
  /** `dirty`: a new delivery is due. `parked`: waits for the next change. */
  phase: 'dirty' | 'delivering' | 'complete' | 'parked';
  removed: boolean;
  version: number;
  revision: number;
  generation: number;
  writerToken: number | undefined;
  /** The run of the delivery: the hub's run when it started. */
  run: number;
  /** The last version whose first page the client got, 0 for none: what it holds. */
  shown: number;
  cursor: BridgeCursor | null;
  exhausted: boolean;
  buffer: BridgeCell[];
  bufferBytes: number;
  /** The last listed position of the delivery, row-major, to check the next page. */
  lastRow: number;
  lastCol: number;
  sequence: number;
  sent: { readonly sequence: number; readonly bytes: number }[];
  lastSent: boolean;
  reads: number;
  retries: number;
  /** Deliveries started since the last one that completed. */
  starts: number;
  readonly timer: Wakeup;
}

interface Ticket {
  readonly channel: number;
  readonly version: number;
  readonly revision: number;
  readonly generation: number;
}

class Hub implements WatchHub {
  readonly #o: WatchHubOptions;
  readonly #limits: WatchLimits;
  readonly #c: Record<WatchCounter, number>;
  readonly #watches = new Map<number, Watch>();
  #state: 'open' | 'denied' | 'closed' | 'disposed' = 'open';
  #up = false;
  #terminal: Extract<WatchHostMessage, { kind: 'watch-closed' | 'watch-denied' }> | undefined;
  #channel = 0;
  #lastWatchId = 0;
  #revision: number;
  #generation: number;
  #writerToken: number | undefined;
  /** The newest result seen at the revision, also after it is gone: an older one never returns. */
  #newest: Result | null;
  /** Rises with each result that the hub learns or loses: the `runId` of pages. */
  #runId = 0;
  #inflight = 0;
  #turn = 0;
  #working: Promise<void> | null = null;
  #again = false;
  readonly #yield = new Wakeup();

  constructor(options: WatchHubOptions) {
    this.#o = options;
    this.#limits = watchLimits(options.limits);
    const s = options.session;
    if (!s || typeof s !== 'object' || !s.handle || typeof s.handle !== 'object')
      throw new TypeError('watch session');
    if (!isU32(s.revision) || s.revision < 1) throw new TypeError('watch session');
    const generation = s.generation ?? 0;
    if (!isU32(generation) || (generation > 0 && !isToken(s.writerToken)))
      throw new TypeError('watch session');
    for (const port of ['grant', 'audit', 'sheetOrdinal', 'send'] as const)
      if (typeof options[port] !== 'function') throw new TypeError('watch ports');
    if (typeof options.access?.read !== 'function') throw new TypeError('watch ports');
    this.#revision = s.revision;
    this.#generation = generation;
    this.#writerToken = generation > 0 ? s.writerToken : undefined;
    this.#newest = generation > 0 ? { generation, writerToken: s.writerToken! } : null;
    for (const port of ['disconnect', 'reveal'] as const)
      if (options[port] !== undefined && typeof options[port] !== 'function')
        throw new TypeError('watch ports');
    this.#c = Object.fromEntries(WATCH_COUNTERS.map((k) => [k, 0])) as Record<WatchCounter, number>;
  }

  // ---- Host calls -----------------------------------------------------------------------------

  receive(raw: unknown): void {
    this.#c.received += 1;
    if (this.#state !== 'open' || !this.#up) {
      this.#c.lateMessages += 1;
      return;
    }
    const m = readWatchMessage(raw);
    if (m === null) {
      this.#c.badMessages += 1;
      return;
    }
    if (m.kind === 'watch') this.#subscribe(m);
    else if (m.kind === 'unwatch') this.#unwatch(m);
    else if (m.kind === 'watch-resync') this.#resync(m);
    else this.#ack(m);
    this.#kick();
  }

  channelUp(): void {
    if (this.#state !== 'open') {
      // The session could have ended while its channel was down. No previous
      // channel receives the reason, and no new channel waits for a greeting.
      if (!this.#up && this.#state !== 'disposed' && this.#terminal) {
        this.#up = true;
        this.#emit({ ...this.#terminal, channel: ++this.#channel });
      }
      return;
    }
    this.#dropAll();
    this.#channel += 1;
    this.#lastWatchId = 0;
    this.#up = true;
    const l = this.#limits;
    this.#send(
      {
        kind: 'watch-ready',
        channel: this.#channel,
        maxWatches: l.maxWatches,
        maxWatchCells: l.maxWatchCells,
        maxTotalCells: l.maxTotalCells,
        maxCredit: MAX_WATCH_CREDIT,
      },
      null
    );
  }

  channelDown(): void {
    this.#up = false;
    this.#dropAll();
  }

  invalidate(revision: number, invalidation: BridgeInvalidation): void {
    if (this.#state !== 'open') return;
    // Each commit has its own revision: a report of the current one or an older one is late.
    if (!isU32(revision) || revision <= this.#revision) {
      this.#c.lateMessages += 1;
      return;
    }
    // A range only describes the last edit. An intervening revision can
    // have changed any cell, including one in a completed watch.
    const gap = revision !== this.#revision + 1;
    this.#advance(revision);
    const reach = gap ? 'all' : watchReach(invalidation, this.#o);
    for (const w of [...this.#watches.values()]) {
      if (reach === 'all' || reach(w)) this.#stale(w);
      else this.#rebase(w);
    }
    this.#kick();
  }

  result(change: WatchResult): void {
    if (this.#state !== 'open') return;
    const { revision, generation, writerToken, runId } = change ?? ({} as WatchResult);
    if (
      !isU32(revision) ||
      !isU32(generation) ||
      (generation > 0 && !isToken(writerToken)) ||
      (runId !== undefined && !isU32(runId))
    ) {
      this.#c.faults += 1;
      return;
    }
    if (revision < this.#revision) {
      this.#c.lateMessages += 1;
      return;
    }
    // A result of a later revision means an edit that the hub did not hear: the whole workbook.
    if (revision > this.#revision) this.invalidate(revision, { scope: 'workbook' });
    if (generation === 0) {
      // A watch can already have read a replacement while the editor's last read was pending.
      if (
        change.lost &&
        this.#newest &&
        isNewerResult(change.lost, this.#newest.generation, this.#newest.writerToken)
      ) {
        this.#c.lateMessages += 1;
        return;
      }
      return this.#lose(runId);
    }
    if (this.#generation === generation && this.#writerToken === writerToken) {
      if (runId !== undefined && runId > this.#runId)
        return this.#learn(generation, writerToken!, runId);
      this.#c.duplicates += 1;
      return;
    }
    const restored = change.restored && isSameResult(this.#newest, generation, writerToken!);
    if (!restored && !this.#isNewer(generation, writerToken!)) {
      this.#c.lateMessages += 1;
      return;
    }
    this.#learn(generation, writerToken!, runId);
  }

  resume(): void {
    if (this.#state !== 'open') return;
    for (const w of this.#watches.values()) if (w.phase === 'parked') this.#due(w);
    this.#kick();
  }

  revoke(code: Denial): void {
    this.#deny(code === 'revoked' || code === 'expired' ? code : 'unauthorized');
  }

  close(code: 'shutdown' | 'epoch' | 'closed'): void {
    this.#close(code === 'epoch' || code === 'closed' ? code : 'shutdown');
  }

  dispose(): void {
    if (this.#state === 'disposed') return;
    this.#stop('disposed');
  }

  async settled(): Promise<void> {
    for (let round = 0; round < 1_000; round += 1) {
      for (let tick = 0; tick < 4; tick += 1) await null;
      if (!this.#working) return;
      await this.#working;
    }
  }

  counters(): WatchCounters {
    return Object.freeze({ ...this.#c });
  }

  // ---- Client messages ------------------------------------------------------------------------

  #onChannel(channel: number): boolean {
    return this.#state === 'open' && this.#up && this.#channel === channel;
  }

  #subscribe(m: WatchRequest): void {
    if (m.watchId <= this.#lastWatchId) {
      this.#c.lateMessages += 1;
      return;
    }
    this.#lastWatchId = m.watchId;
    const channel = this.#channel;
    const decision = this.#audit('request', m.watchId);
    if (!this.#onChannel(channel)) return;
    if (decision !== 'allow') {
      this.#c.auditDenied += 1;
      if (decision === 'deny') return this.#refuse(m.watchId, 'forbidden');
      return this.#deny(decision);
    }
    if (this.#grant() === null || !this.#onChannel(channel)) return;
    const sheet = sheetOrdinal(this.#o, m.sheet);
    if (!this.#onChannel(channel)) return;
    if (!isU32(sheet)) return this.#refuse(m.watchId, 'unknown-sheet');
    const r = m.range;
    const cells = (r.bottom - r.top + 1) * (r.right - r.left + 1);
    if (cells > this.#limits.maxWatchCells) return this.#refuse(m.watchId, 'too-large');
    const old = m.replaces === undefined ? undefined : this.#watches.get(m.replaces);
    let count = 0;
    let total = cells;
    for (const w of this.#watches.values()) {
      if (w === old) continue;
      count += 1;
      total += w.cells;
    }
    // A refused replacement keeps the old watch: both change, or neither does.
    if (count >= this.#limits.maxWatches || total > this.#limits.maxTotalCells)
      return this.#refuse(m.watchId, 'too-many');
    if (old) {
      this.#remove(old);
      this.#c.replaced += 1;
    }
    this.#c.watches += 1;
    this.#watches.set(m.watchId, {
      id: m.watchId,
      sheet,
      area: Object.freeze({ r0: r.top, c0: r.left, r1: r.bottom, c1: r.right }),
      cells,
      credit: m.credit,
      phase: 'dirty',
      removed: false,
      version: 0,
      revision: this.#revision,
      generation: this.#generation,
      writerToken: this.#writerToken,
      run: this.#runId,
      shown: 0,
      cursor: null,
      exhausted: false,
      buffer: [],
      bufferBytes: 0,
      lastRow: -1,
      lastCol: -1,
      sequence: 0,
      sent: [],
      lastSent: false,
      reads: 0,
      retries: 0,
      starts: 0,
      timer: new Wakeup(),
    });
    // Replacement is atomic even when the host immediately subscribes again.
    if (old) this.#send({ kind: 'watch-removed', channel: this.#channel, watchId: old.id }, null);
  }

  #unwatch(m: UnwatchRequest): void {
    const w = this.#watches.get(m.watchId);
    if (!w) {
      this.#c.lateMessages += 1;
      return;
    }
    this.#remove(w);
    this.#c.removed += 1;
    this.#send({ kind: 'watch-removed', channel: this.#channel, watchId: w.id }, null);
  }

  #resync(m: WatchResyncRequest): void {
    const w = this.#watches.get(m.watchId);
    if (!w || m.version !== w.version) {
      this.#c.lateMessages += 1;
      return;
    }
    // A delivery that is due, or has sent nothing yet, is already new: no duplicate work.
    if (w.phase === 'dirty' || (w.phase === 'delivering' && w.sequence === 0)) {
      this.#c.duplicates += 1;
      return;
    }
    this.#c.resyncs += 1;
    this.#due(w);
  }

  #ack(m: WatchAck): void {
    const w = this.#watches.get(m.watchId);
    if (!w || m.version !== w.version || w.sent[0]?.sequence !== m.sequence) {
      // An acknowledgement of a replaced delivery: its credit came back at the restart.
      if (w && m.version < w.version) this.#c.lateMessages += 1;
      else this.#c.badAcks += 1;
      return;
    }
    this.#c.acks += 1;
    this.#inflight -= w.sent.shift()!.bytes;
  }

  // ---- Changes --------------------------------------------------------------------------------

  /** Moves to a later revision: its result is not known yet. */
  #advance(revision: number): void {
    this.#revision = revision;
    this.#generation = 0;
    this.#writerToken = undefined;
    this.#newest = null;
  }

  /** Whether a result is newer than every result seen at the revision, as the bridge orders them. */
  #isNewer(generation: number, writerToken: number): boolean {
    return isNewerResult(this.#newest, generation, writerToken);
  }

  /** The result of the revision is gone: stored values again, and every watch is stale. */
  #lose(runId?: number): void {
    if (this.#generation === 0 && (runId === undefined || runId <= this.#runId)) {
      this.#c.duplicates += 1;
      return;
    }
    this.#generation = 0;
    this.#writerToken = undefined;
    this.#runId =
      runId ?? this.#o.reserve?.({ revision: this.#revision, generation: 0 }) ?? this.#runId + 1;
    for (const w of [...this.#watches.values()]) this.#stale(w);
    this.#kick();
  }

  /**
   * The watch's values may have changed: say so now, for the delivery that the client holds, and
   * deliver again. A client that holds no page of the watch yet needs no notice.
   */
  #stale(w: Watch): void {
    if (w.removed) return;
    if (w.shown > 0) {
      const revision = this.#revision;
      this.#c.stale += 1;
      const sent = this.#send(
        {
          kind: 'watch-stale',
          channel: this.#channel,
          watchId: w.id,
          version: w.shown,
          revision: this.#revision,
        },
        w.id,
        () => !w.removed && this.#revision === revision
      );
      if (!sent || w.removed || this.#revision !== revision) return;
    }
    this.#due(w);
  }

  /** An edit that does not reach the watch: a complete delivery holds at the new revision. */
  #rebase(w: Watch): void {
    if (w.phase === 'complete') w.revision = this.#revision;
    else if (w.revision !== this.#revision) this.#due(w);
  }

  /** A newer result for the revision: every watch is delivered again. */
  #learn(generation: number, writerToken: number, runId?: number): void {
    this.#generation = generation;
    this.#writerToken = writerToken;
    this.#newest = { generation, writerToken };
    this.#runId =
      runId ??
      this.#o.reserve?.({ revision: this.#revision, generation, writerToken }) ??
      this.#runId + 1;
    for (const w of this.#watches.values()) this.#due(w);
    this.#kick();
  }

  #due(w: Watch): void {
    w.timer.cancel();
    w.phase = 'dirty';
  }

  // ---- Worker ---------------------------------------------------------------------------------

  #kick(): void {
    if (this.#state !== 'open' || !this.#up) return;
    if (this.#working) {
      this.#again = true;
      return;
    }
    this.#working = this.#run()
      .catch(() => {
        // A fault of the hub itself: stop, keep the host safe.
        this.#c.faults += 1;
        this.#stop('closed');
      })
      .finally(() => {
        this.#working = null;
        if (this.#again) {
          this.#again = false;
          this.#kick();
        }
      });
  }

  async #run(): Promise<void> {
    for (let steps = 0; this.#state === 'open' && this.#up; steps += 1) {
      if (steps >= MAX_TURN_STEPS) {
        // Yield to the host: the next turn runs on its timer.
        if (!this.#yield.pending) this.#yield.arm(this.#o.scheduler, 0, () => this.#kick());
        return;
      }
      const step = this.#next();
      if (!step) return;
      this.#turn = step.watch.id;
      if (step.kind === 'start') this.#start(step.watch);
      else if (step.kind === 'send') this.#sendPage(step.watch);
      else await this.#read(step.watch);
    }
  }

  /** The next step, the watches in turn after the last one served. */
  #next(): { kind: 'start' | 'send' | 'read'; watch: Watch } | null {
    const all = [...this.#watches.values()];
    const at = all.findIndex((w) => w.id > this.#turn);
    const order = at < 0 ? all : [...all.slice(at), ...all.slice(0, at)];
    for (const w of order) {
      if (w.timer.pending || w.phase === 'parked' || w.phase === 'complete') continue;
      if (w.phase === 'dirty') return { kind: 'start', watch: w };
      const plan = this.#plan(w);
      const full = plan.rest > 0 || plan.cells >= this.#limits.pageCells;
      const ready = w.exhausted ? !w.lastSent : full;
      if (ready && w.sent.length < w.credit) {
        if (this.#inflight === 0 || this.#inflight + plan.bytes <= this.#limits.inflightBytes)
          return { kind: 'send', watch: w };
        continue;
      }
      if (!w.exhausted && !full) return { kind: 'read', watch: w };
    }
    return null;
  }

  /** The cells and bytes of the next page from the buffer, and the cells left after it. */
  #plan(w: Watch): { cells: number; bytes: number; rest: number } {
    let cells = 0;
    let bytes = PAGE_HEADER_BYTES;
    while (cells < w.buffer.length && cells < this.#limits.pageCells) {
      const size = cellBytes(w.buffer[cells]!);
      if (bytes + size > this.#limits.pageBytes) break;
      bytes += size;
      cells += 1;
    }
    return { cells, bytes, rest: w.buffer.length - cells };
  }

  #start(w: Watch): void {
    w.starts += 1;
    if (w.starts > this.#limits.restarts + 1 || w.version >= U32_MAX)
      return this.#refuseWatch(w, 'busy');
    if (w.version > 0) this.#c.restarts += 1;
    this.#c.deliveries += 1;
    // The client drops the pages of the older delivery unacknowledged: their bytes come back.
    for (const page of w.sent) this.#inflight -= page.bytes;
    w.sent = [];
    w.version += 1;
    w.revision = this.#revision;
    w.generation = this.#generation;
    w.writerToken = this.#writerToken;
    w.run = this.#runId;
    w.cursor = null;
    w.exhausted = false;
    w.buffer = [];
    w.bufferBytes = 0;
    w.lastRow = -1;
    w.lastCol = -1;
    w.sequence = 0;
    w.lastSent = false;
    w.reads = 0;
    w.retries = 0;
    w.phase = 'delivering';
  }

  #sendPage(w: Watch): void {
    // Checked again at publication: the delivery must still be of the hub's revision and result.
    if (
      w.revision !== this.#revision ||
      w.generation !== this.#generation ||
      w.writerToken !== this.#writerToken ||
      w.run !== this.#runId
    ) {
      this.#c.dropped += 1;
      return this.#due(w);
    }
    const plan = this.#plan(w);
    if (plan.bytes > this.#limits.pageBytes || (plan.cells === 0 && w.buffer.length > 0))
      return this.#refuseWatch(w, 'too-large');
    const cells = w.buffer.splice(0, plan.cells);
    w.bufferBytes -= plan.bytes - PAGE_HEADER_BYTES;
    const last = w.exhausted && w.buffer.length === 0;
    const sequence = w.sequence;
    // The host can acknowledge, remove, replace or resync this watch inside
    // send(). Publish the credit and final status first. Never write back
    // to the watch after delivery.
    this.#send(
      {
        kind: 'watch-page',
        channel: this.#channel,
        watchId: w.id,
        version: w.version,
        revision: w.revision,
        runId: w.run,
        sequence,
        last,
        bytes: plan.bytes,
        cells: Object.freeze(cells),
      },
      w.id,
      () => {
        if (
          w.removed ||
          w.phase !== 'delivering' ||
          w.revision !== this.#revision ||
          w.generation !== this.#generation ||
          w.run !== this.#runId
        )
          return false;
        if (sequence === 0) w.shown = w.version;
        w.sequence += 1;
        w.sent.push({ sequence, bytes: plan.bytes });
        this.#inflight += plan.bytes;
        this.#c.pages += 1;
        this.#c.cells += cells.length;
        this.#c.pageBytes += plan.bytes;
        if (last) {
          w.lastSent = true;
          w.phase = 'complete';
          w.starts = 0;
        }
        return true;
      }
    );
  }

  /** One facade read of a delivery. */
  async #read(w: Watch): Promise<void> {
    if (w.reads >= this.#limits.maxReads) return this.#refuseWatch(w, 'too-large');
    const ticket: Ticket = {
      channel: this.#channel,
      version: w.version,
      revision: w.revision,
      generation: w.generation,
    };
    const decision = this.#audit('read', w.id);
    if (!this.#current(w, ticket)) return;
    if (decision !== 'allow') {
      this.#c.auditDenied += 1;
      return this.#deny(decision === 'deny' ? 'unauthorized' : decision);
    }
    const token = this.#grant();
    if (token === null || !this.#current(w, ticket)) return;
    const query: BridgeViewQuery = {
      revision: w.revision,
      generation: w.generation,
      ...(w.generation > 0 && w.writerToken !== undefined ? { writerToken: w.writerToken } : {}),
      sheet: w.sheet,
      area: w.area,
      maxCells: Math.min(this.#limits.readCells, this.#limits.pageCells),
      after: w.cursor,
    };
    w.reads += 1;
    this.#c.reads += 1;
    let result: Awaited<ReturnType<BridgeAccess['read']>>;
    try {
      result = await this.#o.access.read(this.#o.session.handle, token, query);
    } catch {
      result = { ok: false, failure: 'backend-failed' };
    }
    if (!this.#current(w, ticket)) {
      this.#c.dropped += 1;
      return;
    }
    if (!result || typeof result !== 'object') return this.#fault(w);
    if (!result.ok) return this.#readFailed(w, String(result.failure));
    const page = result.value?.page;
    if (!page || typeof page !== 'object') return this.#fault(w);
    if (!page.ok) return this.#pageRefused(w, page);
    if (
      page.revision !== ticket.revision ||
      page.generation !== ticket.generation ||
      page.sheet !== w.sheet ||
      (ticket.generation > 0 && page.writerToken !== w.writerToken) ||
      !Array.isArray(page.cells) ||
      page.cells.length > query.maxCells
    )
      return this.#fault(w);
    const next = page.next;
    if (
      next !== null &&
      (typeof next !== 'object' ||
        next.revision !== ticket.revision ||
        next.generation !== ticket.generation ||
        next.sheet !== w.sheet)
    )
      return this.#fault(w);
    const cells: BridgeCell[] = [];
    let bytes = 0;
    let { lastRow, lastCol } = w;
    for (const cell of page.cells) {
      const row: unknown = cell?.row;
      const col: unknown = cell?.col;
      const inside =
        isU32(row) &&
        isU32(col) &&
        row >= w.area.r0 &&
        row <= w.area.r1 &&
        col >= w.area.c0 &&
        col <= w.area.c1;
      // Strictly row-major across the pages of the delivery: no repeat, no step back.
      if (!inside || row < lastRow || (row === lastRow && col <= lastCol)) return this.#fault(w);
      lastRow = row;
      lastCol = col;
      const c = connectionCell(cell, this.#o.text);
      cells.push(c);
      bytes += cellBytes(c);
    }
    w.buffer.push(...cells);
    w.bufferBytes += bytes;
    w.lastRow = lastRow;
    w.lastCol = lastCol;
    w.cursor = next;
    w.exhausted = next === null;
    w.retries = 0;
  }

  /** Whether a reply still belongs to the delivery that asked for it. */
  #current(w: Watch, t: Ticket): boolean {
    return (
      this.#state === 'open' &&
      this.#up &&
      this.#channel === t.channel &&
      !w.removed &&
      this.#watches.get(w.id) === w &&
      w.phase === 'delivering' &&
      w.version === t.version &&
      w.revision === t.revision &&
      w.generation === t.generation &&
      this.#revision === t.revision &&
      this.#generation === t.generation
    );
  }

  #park(w: Watch): void {
    this.#c.parked += 1;
    w.phase = 'parked';
    w.reads -= 1;
  }

  #readFailed(w: Watch, failure: string): void {
    if (failure === 'uncertain' || failure === 'stale-revision') {
      // The session refuses reads until a write is delivered, or is ahead of the hub: wait for
      // the host's next report.
      return this.#park(w);
    }
    const denied = deniedOf(failure);
    if (denied) return this.#deny(denied);
    if (isTransient(failure) && w.retries < this.#limits.readRetries) {
      const delay = this.#limits.retryMs * 2 ** w.retries;
      w.retries += 1;
      w.reads -= 1;
      this.#c.readRetries += 1;
      // The next turn reads from the same cursor.
      w.timer.arm(this.#o.scheduler, delay, () => this.#kick());
      return;
    }
    if (isTransient(failure)) return this.#refuseWatch(w, 'unavailable');
    const code = viewRefusalOf(failure);
    if (code === 'forbidden') return this.#deny('unauthorized');
    if (code === 'closed') return this.#close('closed');
    this.#refuseWatch(w, 'unavailable');
  }

  #pageRefused(w: Watch, page: Extract<BridgeViewPage, { ok: false }>): void {
    switch (page.refusal) {
      case 'stale-generation': {
        // Another result serves the revision: a newer one, or the result is gone.
        const { generation, writerToken } = page;
        const revision = this.#revision;
        if (isU32(generation) && generation === 0 && this.#generation > 0) {
          this.#lose();
          return this.#reveal({ revision, generation: 0 });
        }
        if (isU32(generation) && generation > 0 && isToken(writerToken)) {
          if (this.#isNewer(generation, writerToken)) {
            this.#learn(generation, writerToken);
            return this.#reveal({ revision, generation, writerToken });
          }
          // A loss report was late: the watch is stale until a new run names the result again.
          if (this.#generation === 0 && isSameResult(this.#newest, generation, writerToken))
            return this.#park(w);
        }
        return this.#fault(w);
      }
      case 'stale-revision':
        if (isU32(page.revision) && page.revision > this.#revision) {
          this.invalidate(page.revision, { scope: 'workbook' });
          return this.#reveal({ revision: page.revision, generation: 0 });
        }
        return this.#fault(w);
      case 'unknown-sheet':
      case 'unavailable-sheet':
        return this.#refuseWatch(w, 'unknown-sheet');
      case 'page-too-small':
        return this.#refuseWatch(w, 'too-large');
      case 'no-workbook':
        return this.#close('closed');
      default:
        return this.#fault(w);
    }
  }

  /** Tells the host what a read revealed. A fault of the host's callback is counted, not raised. */
  #reveal(change: WatchResult): void {
    try {
      this.#o.reveal?.(change);
    } catch {
      this.#c.faults += 1;
    }
  }

  #fault(w: Watch): void {
    this.#c.faults += 1;
    this.#refuseWatch(w, 'unavailable');
  }

  // ---- Endings --------------------------------------------------------------------------------

  #refuse(watchId: number, code: WatchRefusalCode): void {
    this.#c.refused += 1;
    this.#send({ kind: 'watch-refused', channel: this.#channel, watchId, code }, null);
  }

  #refuseWatch(w: Watch, code: WatchRefusalCode): void {
    this.#remove(w);
    this.#refuse(w.id, code);
  }

  #remove(w: Watch): void {
    w.timer.cancel();
    for (const page of w.sent) this.#inflight -= page.bytes;
    w.sent = [];
    w.buffer = [];
    w.removed = true;
    this.#watches.delete(w.id);
  }

  #dropAll(): void {
    for (const w of [...this.#watches.values()]) this.#remove(w);
    this.#inflight = 0;
  }

  #stop(state: 'denied' | 'closed' | 'disposed'): void {
    this.#state = state;
    this.#dropAll();
    this.#yield.cancel();
  }

  /** Tells the client why the hub stops, then stops. */
  #close(code: 'shutdown' | 'epoch' | 'closed'): void {
    if (this.#state !== 'open') return;
    this.#terminal = { kind: 'watch-closed', channel: this.#channel, code };
    this.#stop('closed');
    if (this.#up) this.#emit(this.#terminal);
  }

  #deny(code: Denial): void {
    if (this.#state !== 'open') return;
    this.#c.denied += 1;
    this.#terminal = { kind: 'watch-denied', channel: this.#channel, code };
    this.#stop('denied');
    if (this.#up) this.#emit(this.#terminal);
  }

  // ---- Authority and channel ------------------------------------------------------------------

  #audit(stage: AuditStage, watchId: number): AuditDecision {
    let decision: unknown;
    try {
      decision = this.#o.audit({ stage, watchId });
    } catch {
      decision = 'deny';
    }
    return decision === 'allow' || decision === 'revoked' || decision === 'expired'
      ? decision
      : 'deny';
  }

  /** The live grant, or `null` after a denial. Never kept. */
  #grant(): string | null {
    const channel = this.#channel;
    let token: unknown;
    try {
      token = this.#o.grant();
    } catch {
      token = null;
    }
    if (!this.#onChannel(channel)) return null;
    if (typeof token === 'string' && token.length > 0) return token;
    this.#deny('unauthorized');
    return null;
  }

  /**
   * Sends one message. `watchId` names the watch of a message that carries data or a change: both
   * authorities are checked first, at this moment. `null`: a message with no data.
   */
  #send(m: WatchHostMessage, watchId: number | null, reserve?: () => boolean): boolean {
    if (this.#state !== 'open' || !this.#up) return false;
    if (watchId !== null) {
      const decision = this.#audit('delivery', watchId);
      if (!this.#onChannel(m.channel)) return false;
      if (decision !== 'allow') {
        this.#c.auditDenied += 1;
        this.#deny(decision === 'deny' ? 'unauthorized' : decision);
        return false;
      }
      if (this.#grant() === null) return false;
    }
    if (
      this.#state !== 'open' ||
      !this.#up ||
      m.channel !== this.#channel ||
      (reserve && !reserve())
    )
      return false;
    return this.#emit(m);
  }

  #emit(m: WatchHostMessage): boolean {
    try {
      this.#o.send(m);
      return true;
    } catch {
      this.#c.sendFaults += 1;
      if (m.channel !== this.#channel) return false;
      this.channelDown();
      try {
        this.#o.disconnect?.();
      } catch {
        this.#c.faults += 1;
      }
      return false;
    }
  }
}

/** A watch hub for one authorized audit channel of one session. */
export function createWatchHub(options: WatchHubOptions): WatchHub {
  return new Hub(options);
}
