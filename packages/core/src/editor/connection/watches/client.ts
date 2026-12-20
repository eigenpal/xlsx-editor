// The client of connected watches (server task 5.1, opt-in): a few bounded ranges whose values an
// authorized audit page sees again after each change that can reach them, such as a total in D4
// while the grid shows other rows. DOM-free: the host gives the send side of its audit endpoint
// (`WatchTransport`) and passes each host message to `receive`. No timer, no network of its own,
// and no permission: nothing is sent before the caller names the session and the authorization,
// and before the host's `watch-ready`.
//
// - Order. Each channel starts with `watch-ready`; watch ids rise from 1 on it. A message of an
//   earlier channel is late. A page must continue its delivery: the next sequence of the same
//   version, revision and run, with cells inside the range in strict row-major order. A higher
//   version starts a new delivery at sequence 0, and its revision and run never go back.
// - Acknowledgements. Each page that the client takes is acknowledged at once, oldest first, so
//   the host's credit never runs out on the client.
// - Loss. A page after a gap, a page that breaks the order, or the first page of a delivery that
//   is not sequence 0 asks the host for a new delivery (`watch-resync`); pages of that version are
//   then dropped. A message that fails its checks is dropped whole.
// - Values. A delivery shows only when its last page arrived, never a part of one. It is `current`
//   until a `watch-stale`, a new delivery or a lost channel; then `stale` until the next complete
//   delivery. A position that the delivery does not list is `empty`; without a delivery it is
//   `missing`. The cell's own state still says whether its value is a result.
// - Endings. A refusal ends one watch and keeps its last values as stale. A replacement that the
//   host refuses keeps the old watch. A denial, a close, another session or a disposal ends every
//   watch and drops every value; nothing is sent again.
// - Bounds. The host's `watch-ready` bounds, and the client's own: at most `MAX_WATCHES` watches,
//   `MAX_VIEW_CELLS` cell positions in all, `MAX_OUTSTANDING_PAGES` pages of credit, and
//   `MAX_VIEW_BYTES` bytes of one delivery (`../views.ts`).

import type { ConnectionCell, ConnectionRange } from '../types.ts';
import { MAX_OUTSTANDING_PAGES, MAX_VIEW_BYTES, MAX_VIEW_CELLS } from '../views.ts';
import type {
  WatchCallRefusal,
  WatchCallResult,
  WatchClientCounters,
  WatchClientMessage,
  WatchClientOptions,
  WatchClientStatus,
  WatchedCell,
  WatchHostMessage,
  WatchPageMessage,
  WatchRefusalCode,
  WatchSnapshot,
  WatchState,
  WatchTarget,
  WatchTransport,
} from './types.ts';
import { checkedTarget, isGeneration, watchHostMessage } from './validate.ts';

/** The most watches of one client, whatever the host allows. */
export const MAX_WATCHES = 16;

const U32_MAX = 0xffff_ffff;
/** Columns of the grid (16,384): a row-major key of a position. */
const COLUMNS = 16_384;

const cellsOf = (r: ConnectionRange) => (r.bottom - r.top + 1) * (r.right - r.left + 1);

interface Delivery {
  readonly version: number;
  readonly revision: number;
  readonly runId: number;
  next: number;
  bytes: number;
  lastRow: number;
  lastCol: number;
  readonly cells: ConnectionCell[];
}

interface Held {
  readonly revision: number;
  readonly runId: number;
  readonly version: number;
  readonly cells: ReadonlyMap<number, ConnectionCell>;
}

interface Watch {
  readonly key: number;
  target: WatchTarget;
  /** The wire id on the current channel, or null before a subscription. */
  wireId: number | null;
  /** A replacement that was sent and not yet answered, or a target to subscribe next. */
  replacement: { wireId: number | null; readonly target: WatchTarget } | null;
  final: 'refused' | 'ended' | null;
  refusal: WatchRefusalCode | null;
  /** The newest version of the subscription, and the version whose pages a resync dropped. */
  version: number;
  resync: number;
  /** The revision and run of the newest delivery started on the subscription. */
  order: { revision: number; runId: number } | null;
  delivery: Delivery | null;
  held: Held | null;
  stale: boolean;
}

type Role = 'active' | 'replacement' | 'removing';

class WatchClientImpl {
  readonly #transport: WatchTransport;
  readonly #generation: string;
  readonly #credit: number;
  readonly #watches = new Map<number, Watch>();
  readonly #wire = new Map<number, { readonly watch: Watch; role: Role }>();
  readonly #listeners = new Set<() => void>();
  #phase: WatchClientStatus['phase'] = 'waiting';
  #code: WatchClientStatus['code'] = null;
  #channel = 0;
  #lastWireId = 0;
  #nextKey = 0;
  #bounds = { watches: MAX_WATCHES, watchCells: MAX_VIEW_CELLS, totalCells: MAX_VIEW_CELLS };
  #channelCredit = MAX_OUTSTANDING_PAGES;
  #c = { received: 0, bad: 0, late: 0, pages: 0, acks: 0, resyncs: 0, sendFailures: 0 };

  constructor(o: WatchClientOptions) {
    if (!o || typeof o !== 'object') throw new TypeError('watch options');
    if (typeof o.transport?.watch !== 'function') throw new TypeError('watch transport');
    if (!isGeneration(o.session?.generation)) throw new TypeError('watch session');
    if (o.authorization !== 'audit') throw new TypeError('watch authorization');
    const credit = o.credit ?? MAX_OUTSTANDING_PAGES;
    if (!Number.isSafeInteger(credit) || credit < 1 || credit > MAX_OUTSTANDING_PAGES)
      throw new RangeError('watch credit');
    this.#transport = o.transport;
    this.#generation = o.session.generation;
    this.#credit = credit;
  }

  // ---- Host calls -------------------------------------------------------------------------------

  receive(raw: unknown): void {
    this.#c.received += 1;
    if (this.#isFinal()) {
      this.#c.late += 1;
      return;
    }
    const m = watchHostMessage(raw, this.#generation);
    if (m === null) {
      this.#c.bad += 1;
      return;
    }
    // A session that ended during a disconnect can no longer greet this
    // channel. Accept only the terminal answer of a newer channel.
    if ((m.kind === 'watch-denied' || m.kind === 'watch-closed') && m.channel > this.#channel) {
      this.#channel = m.channel;
      this.#dispatch(m);
      return this.#changed();
    }
    if (m.kind === 'watch-ready') {
      // Channels only rise: an older or repeated ready is late.
      if (m.channel <= this.#channel) this.#c.late += 1;
      else this.#open(m);
      return this.#changed();
    }
    if (m.channel !== this.#channel || this.#phase !== 'ready') {
      // A later channel never speaks before its ready.
      if (m.channel > this.#channel) this.#c.bad += 1;
      else this.#c.late += 1;
      return;
    }
    this.#dispatch(m);
    this.#changed();
  }

  channelDown(): void {
    if (this.#phase !== 'ready') return;
    this.#offline();
    this.#changed();
  }

  observeSession(generation: string): boolean {
    if (generation === this.#generation) return true;
    if (!this.#isFinal()) {
      this.#end('closed', 'session');
      this.#changed();
    }
    return false;
  }

  // ---- Caller calls -----------------------------------------------------------------------------

  watch(target: WatchTarget): WatchCallResult {
    const refused = this.#callRefusal();
    if (refused) return { ok: false, code: refused };
    const t = checkedTarget(target, this.#generation);
    if (!t) return { ok: false, code: 'target' };
    const bound = this.#boundRefusal(t, null);
    if (bound) return { ok: false, code: bound };
    this.#nextKey += 1;
    const w: Watch = {
      key: this.#nextKey,
      target: t,
      wireId: null,
      replacement: null,
      final: null,
      refusal: null,
      version: 0,
      resync: 0,
      order: null,
      delivery: null,
      held: null,
      stale: false,
    };
    this.#watches.set(w.key, w);
    if (this.#phase === 'ready') this.#subscribe(w, w.target);
    this.#changed();
    return { ok: true, key: w.key };
  }

  replace(key: number, target: WatchTarget): WatchCallResult {
    const refused = this.#callRefusal();
    if (refused) return { ok: false, code: refused };
    const w = this.#watches.get(key);
    if (!w) return { ok: false, code: 'unknown' };
    if (w.replacement?.wireId != null) return { ok: false, code: 'busy' };
    const t = checkedTarget(target, this.#generation);
    if (!t) return { ok: false, code: 'target' };
    const bound = this.#boundRefusal(t, w);
    if (bound) return { ok: false, code: bound };
    if (this.#phase === 'ready' && w.wireId !== null) {
      // Both change on the host, or neither does: the old watch stays until `watch-removed`.
      this.#subscribe(w, t, w.wireId);
    } else {
      // No subscription on the host: the new target applies at once.
      w.replacement = null;
      this.#retarget(w, t);
      w.final = null;
      w.refusal = null;
      if (this.#phase === 'ready') this.#subscribe(w, t);
    }
    this.#changed();
    return { ok: true, key };
  }

  remove(key: number): boolean {
    const w = this.#watches.get(key);
    if (!w) return false;
    this.#watches.delete(key);
    for (const id of [w.wireId, w.replacement?.wireId]) {
      if (id == null) continue;
      const entry = this.#wire.get(id);
      if (entry) entry.role = 'removing';
      if (this.#phase === 'ready') this.#send({ kind: 'unwatch', watchId: id });
    }
    this.#changed();
    return true;
  }

  read(key: number): WatchSnapshot | null {
    const w = this.#watches.get(key);
    return w ? this.#snapshot(w) : null;
  }

  list(): readonly WatchSnapshot[] {
    return [...this.#watches.values()].map((w) => this.#snapshot(w));
  }

  cell(key: number, row: number, col: number): WatchedCell {
    const w = this.#watches.get(key);
    const r = w?.target.range;
    if (!w?.held || !r || row < r.top || row > r.bottom || col < r.left || col > r.right)
      return { kind: 'missing' };
    const fresh = this.#state(w) === 'current' ? 'current' : 'stale';
    const cell = w.held.cells.get(row * COLUMNS + col);
    return cell ? { kind: 'cell', fresh, cell } : { kind: 'empty', fresh };
  }

  status(): WatchClientStatus {
    return Object.freeze({ phase: this.#phase, channel: this.#channel, code: this.#code });
  }

  counters(): WatchClientCounters {
    return Object.freeze({ ...this.#c });
  }

  subscribe(listener: () => void): () => void {
    if (this.#phase === 'disposed') return () => {};
    this.#listeners.add(listener);
    return () => void this.#listeners.delete(listener);
  }

  dispose(): void {
    if (this.#phase === 'disposed') return;
    this.#end('disposed', null);
    this.#changed();
    this.#listeners.clear();
  }

  // ---- Host messages ----------------------------------------------------------------------------

  #dispatch(m: Exclude<WatchHostMessage, { kind: 'watch-ready' }>): void {
    switch (m.kind) {
      case 'watch-page':
        return this.#page(m);
      case 'watch-stale':
        return this.#stale(m.watchId, m.version);
      case 'watch-refused':
        return this.#refused(m.watchId, m.code);
      case 'watch-removed':
        return this.#removed(m.watchId);
      case 'watch-denied':
        return this.#end('denied', m.code);
      case 'watch-closed':
        return this.#end('closed', m.code);
    }
  }

  #open(m: Extract<WatchHostMessage, { kind: 'watch-ready' }>): void {
    // A greeting replaces the previous channel, even without a disconnect notice.
    this.#offline();
    this.#phase = 'ready';
    this.#channel = m.channel;
    this.#lastWireId = 0;
    this.#bounds = {
      watches: Math.min(m.maxWatches, MAX_WATCHES),
      watchCells: Math.min(m.maxWatchCells, MAX_VIEW_CELLS),
      totalCells: Math.min(m.maxTotalCells, MAX_VIEW_CELLS),
    };
    this.#channelCredit = Math.min(this.#credit, m.maxCredit);
    // A reply can add, remove or replace a target before subscribe returns.
    for (const w of [...this.#watches.values()]) {
      if (this.#phase !== 'ready' || this.#channel !== m.channel) return;
      if (w.final !== null || this.#watches.get(w.key) !== w || w.wireId !== null) continue;
      // The latest target of the caller: a replacement that had no answer applies now.
      if (w.replacement) {
        this.#retarget(w, w.replacement.target);
        w.replacement = null;
      }
      if (!this.#subscribe(w, w.target)) return;
    }
  }

  /** The entry of a wire id of the channel, or null with the message counted. */
  #entry(watchId: number) {
    const entry = this.#wire.get(watchId);
    if (!entry) {
      if (watchId <= this.#lastWireId) this.#c.late += 1;
      else this.#c.bad += 1;
      return null;
    }
    return entry;
  }

  #page(m: WatchPageMessage): void {
    const entry = this.#entry(m.watchId);
    if (!entry) return;
    if (entry.role !== 'active') {
      this.#c.late += 1;
      return;
    }
    const w = entry.watch;
    if (m.version <= w.resync || m.version < w.version) {
      this.#c.late += 1;
      return;
    }
    if (m.version > w.version) {
      w.version = m.version;
      w.delivery = null;
      // A new delivery: the values held may have changed.
      if (w.held) w.stale = true;
      const older =
        w.order !== null &&
        (m.revision < w.order.revision ||
          (m.revision === w.order.revision && m.runId < w.order.runId));
      if (m.sequence !== 0 || older) return this.#resync(w, m.sequence !== 0);
      w.order = { revision: m.revision, runId: m.runId };
      w.delivery = {
        version: m.version,
        revision: m.revision,
        runId: m.runId,
        next: 0,
        bytes: 0,
        lastRow: -1,
        lastCol: -1,
        cells: [],
      };
    }
    const d = w.delivery;
    if (!d) {
      // A page of a complete delivery: a repeat.
      this.#c.late += 1;
      return;
    }
    if (m.sequence < d.next) {
      this.#c.late += 1;
      return;
    }
    if (m.sequence > d.next) return this.#resync(w, true);
    if (m.revision !== d.revision || m.runId !== d.runId) return this.#resync(w, false);
    // Only the last page of a delivery can be empty: pages are bounded by the cells of the range.
    if (!m.last && m.cells.length === 0) return this.#resync(w, false);
    if (d.bytes + m.bytes > MAX_VIEW_BYTES) return this.#resync(w, false);
    const r = w.target.range;
    let { lastRow, lastCol } = d;
    for (const c of m.cells) {
      const inside = c.row >= r.top && c.row <= r.bottom && c.col >= r.left && c.col <= r.right;
      if (!inside || c.row < lastRow || (c.row === lastRow && c.col <= lastCol))
        return this.#resync(w, false);
      lastRow = c.row;
      lastCol = c.col;
    }
    d.lastRow = lastRow;
    d.lastCol = lastCol;
    d.bytes += m.bytes;
    d.cells.push(...m.cells);
    d.next += 1;
    this.#c.pages += 1;
    if (m.last) {
      w.held = {
        version: d.version,
        revision: d.revision,
        runId: d.runId,
        cells: new Map(d.cells.map((c) => [c.row * COLUMNS + c.col, Object.freeze({ ...c })])),
      };
      w.stale = false;
      w.delivery = null;
    }
    if (
      this.#send({
        kind: 'watch-ack',
        watchId: m.watchId,
        version: m.version,
        sequence: m.sequence,
      })
    )
      this.#c.acks += 1;
  }

  /** Asks for a new delivery of the newest version; its pages are dropped from now on. */
  #resync(w: Watch, lost: boolean): void {
    if (!lost) this.#c.bad += 1;
    w.delivery = null;
    w.resync = w.version;
    if (w.held) w.stale = true;
    if (w.wireId === null) return;
    this.#c.resyncs += 1;
    this.#send({ kind: 'watch-resync', watchId: w.wireId, version: w.version });
  }

  #stale(watchId: number, version: number): void {
    const entry = this.#entry(watchId);
    if (!entry) return;
    const w = entry.watch;
    if (entry.role !== 'active') {
      this.#c.late += 1;
      return;
    }
    if (version > w.version) {
      this.#c.bad += 1;
      return;
    }
    if (version < (w.held?.version ?? 0)) {
      this.#c.late += 1;
      return;
    }
    if (w.held) w.stale = true;
    // The delivery of that version ends: a new one follows.
    if (w.delivery && w.delivery.version <= version) w.delivery = null;
  }

  #refused(watchId: number, code: WatchRefusalCode): void {
    const entry = this.#entry(watchId);
    if (!entry) return;
    this.#wire.delete(watchId);
    const w = entry.watch;
    if (entry.role === 'removing') {
      this.#c.late += 1;
      return;
    }
    w.refusal = code;
    if (entry.role === 'replacement') {
      // The host kept the old watch.
      w.replacement = null;
      return;
    }
    const next = w.replacement;
    if (next?.wireId != null) {
      // The old watch ended while its replacement waits: the replacement is the watch now.
      this.#promote(w, next.wireId, next.target);
      return;
    }
    w.wireId = null;
    w.final = 'refused';
    w.delivery = null;
    if (w.held) w.stale = true;
  }

  #removed(watchId: number): void {
    const entry = this.#entry(watchId);
    if (!entry) return;
    const w = entry.watch;
    if (entry.role === 'removing') {
      this.#wire.delete(watchId);
      return;
    }
    const next = w.replacement;
    if (entry.role === 'active' && next?.wireId != null) {
      this.#wire.delete(watchId);
      this.#promote(w, next.wireId, next.target);
      return;
    }
    // The host removes a watch only on request or for a replacement.
    this.#c.bad += 1;
    if (entry.role === 'active') this.#refused(watchId, 'unavailable');
  }

  #promote(w: Watch, wireId: number, target: WatchTarget): void {
    const entry = this.#wire.get(wireId);
    if (entry) entry.role = 'active';
    w.replacement = null;
    this.#retarget(w, target);
    w.wireId = wireId;
    w.final = null;
  }

  // ---- State ------------------------------------------------------------------------------------

  /** A new range: the values of the old one never show for it. */
  #retarget(w: Watch, target: WatchTarget): void {
    w.target = target;
    w.held = null;
    w.stale = false;
    this.#reset(w);
  }

  /** A new subscription: versions and order start again. */
  #reset(w: Watch): void {
    w.wireId = null;
    w.version = 0;
    w.resync = 0;
    w.order = null;
    w.delivery = null;
    if (w.held) w.stale = true;
  }

  #subscribe(w: Watch, target: WatchTarget, replaces?: number): boolean {
    if (this.#lastWireId >= U32_MAX) {
      this.#end('closed', 'closed');
      return false;
    }
    const watchId = this.#lastWireId + 1;
    this.#lastWireId = watchId;
    const message: WatchClientMessage = {
      kind: 'watch',
      watchId,
      sheet: target.sheet,
      range: { ...target.range },
      credit: this.#channelCredit,
      ...(replaces === undefined ? {} : { replaces }),
    };
    if (replaces === undefined) {
      w.wireId = watchId;
      this.#wire.set(watchId, { watch: w, role: 'active' });
    } else {
      w.replacement = { wireId: watchId, target };
      this.#wire.set(watchId, { watch: w, role: 'replacement' });
    }
    return this.#send(message);
  }

  #send(message: WatchClientMessage): boolean {
    let sent = false;
    try {
      sent = this.#transport.watch(message) === true;
    } catch {
      sent = false;
    }
    if (sent) return true;
    this.#c.sendFailures += 1;
    if (this.#phase === 'ready') this.#offline();
    return false;
  }

  /** The channel is lost: every subscription is gone, and held values are stale. */
  #offline(): void {
    this.#phase = 'offline';
    this.#wire.clear();
    for (const w of this.#watches.values()) {
      if (w.final !== null) continue;
      this.#reset(w);
      if (w.replacement) w.replacement.wireId = null;
    }
  }

  #end(phase: 'denied' | 'closed' | 'disposed', code: WatchClientStatus['code']): void {
    this.#phase = phase;
    this.#code = code;
    this.#wire.clear();
    for (const w of this.#watches.values()) {
      w.final = 'ended';
      w.wireId = null;
      w.replacement = null;
      w.delivery = null;
      w.held = null;
      w.stale = false;
    }
  }

  #isFinal(): boolean {
    return this.#phase === 'denied' || this.#phase === 'closed' || this.#phase === 'disposed';
  }

  #callRefusal(): WatchCallRefusal | null {
    return this.#phase === 'denied' || this.#phase === 'closed' || this.#phase === 'disposed'
      ? this.#phase
      : null;
  }

  /** A bound that the target breaks, counting every watch but `except`. */
  #boundRefusal(t: WatchTarget, except: Watch | null): WatchCallRefusal | null {
    const cells = cellsOf(t.range);
    if (cells > this.#bounds.watchCells) return 'too-large';
    let count = 0;
    let total = cells;
    for (const w of this.#watches.values()) {
      if (w === except) continue;
      count += 1;
      total += cellsOf(w.target.range);
    }
    if (count >= this.#bounds.watches || total > this.#bounds.totalCells) return 'too-many';
    return null;
  }

  #state(w: Watch): WatchState {
    if (w.final !== null) return w.final;
    if (w.held) return w.stale ? 'stale' : 'current';
    return w.wireId === null ? 'waiting' : 'loading';
  }

  #snapshot(w: Watch): WatchSnapshot {
    return Object.freeze({
      key: w.key,
      target: w.target,
      state: this.#state(w),
      refusal: w.refusal,
      revision: w.held?.revision ?? null,
      runId: w.held?.runId ?? null,
      cells: w.held?.cells.size ?? 0,
    });
  }

  #changed(): void {
    for (const listener of [...this.#listeners]) {
      // A listener can dispose the client and deliver the final state itself.
      if (!this.#listeners.has(listener)) continue;
      try {
        listener();
      } catch {
        // A failing listener of the page does not stop the client.
      }
    }
  }
}

/** The public surface of the watch client: see `createWatchClient`. */
export interface WatchClient {
  /** One message from the host's audit endpoint, as the host decoded it. Untrusted. */
  receive(raw: unknown): void;
  /** The host lost the audit channel: values turn stale until the next `watch-ready`. */
  channelDown(): void;
  /**
   * The generation of the connection now. Another one ends every watch (`closed`, `session`) and
   * returns false: the values belong to another session.
   */
  observeSession(generation: string): boolean;
  /** Adds a watch. It is subscribed at the next `watch-ready`, or now on a ready channel. */
  watch(target: WatchTarget): WatchCallResult;
  /** Moves a watch to another range: the host changes both or neither (`refusal` on a refusal). */
  replace(key: number, target: WatchTarget): WatchCallResult;
  /** Removes a watch; its values are gone at once. */
  remove(key: number): boolean;
  read(key: number): WatchSnapshot | null;
  list(): readonly WatchSnapshot[];
  /** One position of a watch: missing, empty or a cell, with the freshness of its delivery. */
  cell(key: number, row: number, col: number): WatchedCell;
  status(): WatchClientStatus;
  counters(): WatchClientCounters;
  /** Calls `listener` after each change. Returns the unsubscribe function. */
  subscribe(listener: () => void): () => void;
  /** Ends every watch and drops every value, silently. */
  dispose(): void;
}

/**
 * A watch client of one session for one authorized audit page. Throws without a transport, a
 * session generation or the `audit` authorization.
 */
export function createWatchClient(options: WatchClientOptions): WatchClient {
  return new WatchClientImpl(options);
}
