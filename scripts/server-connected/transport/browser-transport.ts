/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The browser side of the loopback example (server task 5.1): a `ConnectionTransport` of the core
 * connection contract over `fetch` to the loopback host (`host-server.ts`). It holds no grant:
 * only the connection secret of its single attach, which it never shows.
 *
 * - `send` is synchronous, as the contract asks. Messages go out one at a time, in order, each
 *   with the next sequence number of the channel. A send whose answer is lost goes again with the
 *   same number, once; the host takes it once. Any other failure drops the channel.
 * - A long poll takes the host messages in order and hands each to the client once. A repeat of
 *   a message that the client holds is skipped. A gap, a bad sequence or an answer with nothing
 *   new drops the channel: a later message never reaches the client before a missing one.
 * - A dropped channel tells the client (`channelDown`), discards queued sends (the client's next
 *   hello settles them), and opens a new channel after a growing delay (`channelUp`). One budget
 *   covers every new channel until the host confirms the session with an `opened` message, so a
 *   channel that opens and fails again cannot restart it. A spent budget gives `down`; the page
 *   hears it through `subscribe` and offers `retry`.
 * - A capacity drop is a bound of the wire that a new channel meets again: a send that the host
 *   refuses with 413, a channel that the host dropped for an overflow (code `overflow`), or a
 *   poll answer over `maxReplyBytes`. The client sends the same input again after its hello, and
 *   the host the same view, so an `opened` message does not end the run: past `reopenAttempts`
 *   capacity drops in a row the state is `down` with the reason `capacity`. Only a poll with
 *   nothing to deliver on a confirmed channel, or `retry`, ends the run. The client keeps its
 *   input in each case.
 * - Listeners hear each status in order. A listener that changes the status (such as `close` in
 *   a callback) ends the delivery of the older status: no listener hears it after the newer one.
 * - `close` stops local work first (timers, polls, sends, saves, pending attach and channel
 *   requests) and only then sends a detach, which waits at most `detachMs`.
 * - `workbook()` gives the pristine bytes only when their SHA-256 digest is the attach digest,
 *   and never after `close`.
 *   `save()` gives the saved file only when its length and digest match the host's header. Every
 *   answer is read with a byte bound.
 * - It reads no clock and no document: timers and `fetch` are injected; `downloadSaved` takes the
 *   document that the editor owns.
 * - Watches, only with the option `watches`: a separate watch channel of the same attach
 *   (`watch-lane.ts`), opened when the editor channel first opens. `watch` submits one watch
 *   message and `subscribeWatches` hears the host's watch messages. A watch message never goes
 *   to or comes from the editor channel: the editor poll drops a channel that carries one, and
 *   `send` refuses one. Without the option the transport makes no watch request at all.
 */
import type {
  ClientMessage,
  ConnectionTransport,
} from '../../../packages/core/src/editor/connection/types';
import {
  CALCULATION_HEADER,
  type CopyCalculation,
  DEFAULT_LOOPBACK_LIMITS,
  DIGEST_HEADER,
  ROUTES,
  SECRET_HEADER,
  XLSX_TYPE,
  isDigest,
  isWatchKind,
  kindOf,
  type AttachReply,
  type ChannelReply,
  type Delivery,
  type LoopbackSaveKind,
  type ReceiveReply,
} from './protocol';
import { createWatchLane, type WatchLaneState } from './watch-lane';

/** The client side that the transport drives: the core `ConnectionController`. */
export interface TransportClient {
  receive(message: unknown): void;
  channelUp(): void;
  channelDown(): void;
  /** A user started a new retry budget for the same input. */
  resync?(): void;
}

export interface LoopbackTransportOptions {
  /** The host URL, `http://127.0.0.1:<port>`. */
  readonly base: string;
  readonly fetch?: typeof fetch;
  readonly timers?: {
    setTimeout(run: () => void, ms: number): unknown;
    clearTimeout(handle: unknown): void;
  };
  /**
   * New channels after a drop before the host confirms the session again with an `opened`
   * message, and the first delay (doubled each time). Only that message restores the budget.
   */
  readonly reopenAttempts?: number;
  readonly reopenMs?: number;
  /** How long `close` waits for the host to take the detach, in milliseconds. */
  readonly detachMs?: number;
  /** Bytes of one poll answer and of one saved file. Larger answers are refused. */
  readonly maxReplyBytes?: number;
  readonly maxSaveBytes?: number;
  /**
   * Opt-in: the separate watch channel, for a page whose host enabled watches and grants it audit
   * access. Default `false`: no watch request.
   */
  readonly watches?: boolean;
}

export type SaveResult =
  | {
      readonly ok: true;
      readonly blob: Blob;
      readonly calculation: CopyCalculation;
      readonly sha256: string;
      readonly bytes: number;
    }
  | { readonly ok: false; readonly code: string; readonly offers: readonly string[] };

/**
 * - `detached`: before `attach`. `attached`: before `open`.
 * - `open`: a channel is up. `reopening`: a new channel is on its way.
 * - `down`: the reopen budget is spent; only `retry` or `close` moves on.
 * - `closed`: final.
 */
export type TransportState = 'detached' | 'attached' | 'open' | 'reopening' | 'down' | 'closed';

/**
 * Why the transport is `down`:
 * - `capacity`: each new channel met a bound of the wire again (see the capacity drops above). A
 *   `retry` sends the same input again, so it fails again unless the input or a bound changes.
 * - `unavailable`: no channel stayed up until the host confirmed the session.
 */
export type TransportDownReason = 'capacity' | 'unavailable';

export interface TransportStatus {
  readonly state: TransportState;
  /** The current channel delivered the host's `opened` message. */
  readonly welcomed: boolean;
  /** New channels left before `down`. */
  readonly reopensLeft: number;
  /** In `down` only. */
  readonly reason?: TransportDownReason;
}

/** Why a channel dropped: a bound of the wire that a new channel meets again, or anything else. */
type DropKind = 'capacity' | 'lost';

export interface LoopbackTransport extends ConnectionTransport {
  /** The single attach of the page: the digest of the pristine workbook. */
  attach(): Promise<{ readonly sha256: string; readonly bytes: number }>;
  /** The pristine workbook, checked against the attach digest. */
  workbook(): Promise<Uint8Array>;
  /** Opens the first channel and starts the poll; the client hears `channelUp`. */
  open(client: TransportClient): Promise<void>;
  /** One save at a time. A save that `close` or `signal` stops gives `closed` or `cancelled`. */
  save(
    revision: number,
    kind?: LoopbackSaveKind,
    options?: { readonly signal?: AbortSignal }
  ): Promise<SaveResult>;
  state(): TransportState;
  status(): TransportStatus;
  /** Calls `listener` after each change of the status. Returns the unsubscribe function. */
  subscribe(listener: (status: TransportStatus) => void): () => void;
  /**
   * In `down` only: restores the reopen budget and opens a new channel now. Returns false in any
   * other state. Queued input stays with the client, which sends its hello on `channelUp`.
   */
  retry(): boolean;
  /** Stops every request and timer first, then detaches from the host within `detachMs`. */
  close(): Promise<void>;
  /**
   * Submits one watch message (`watch`, `unwatch`, `watch-ack`, `watch-resync`) on the watch
   * channel. `false`: not taken, because watches are off, no watch channel is open, the queue is
   * full, or the message is not a watch message of the client. Nothing waits for a later channel.
   */
  watch(message: unknown): boolean;
  watchState(): WatchLaneState;
  /**
   * Calls `listener` with each watch message of the host (`watch-*`), once and in order. A
   * `watch-ready` starts each new watch channel: the page subscribes its watches again. Returns
   * the unsubscribe function. Never called without the option `watches`.
   */
  subscribeWatches(listener: (message: unknown) => void): () => void;
}

const MAX_SEND_QUEUE = 64;

async function digestOf(bytes: Uint8Array): Promise<string> {
  const hash = await crypto.subtle.digest('SHA-256', bytes as Uint8Array<ArrayBuffer>);
  return [...new Uint8Array(hash)].map((b) => b.toString(16).padStart(2, '0')).join('');
}

/** The body of `res`, at most `max` bytes; null when it is longer. */
async function readBounded(res: Response, max: number): Promise<Uint8Array | null> {
  const declared = res.headers.get('content-length');
  if (declared !== null && !(Number(declared) <= max)) {
    await res.body?.cancel().catch(() => {});
    return null;
  }
  if (!res.body) return new Uint8Array(0);
  const reader = res.body.getReader();
  const parts: Uint8Array[] = [];
  let size = 0;
  for (;;) {
    const step = await reader.read();
    if (step.done) break;
    size += step.value.byteLength;
    if (size > max) {
      await reader.cancel().catch(() => {});
      return null;
    }
    parts.push(step.value);
  }
  const out = new Uint8Array(size);
  let at = 0;
  for (const p of parts) {
    out.set(p, at);
    at += p.byteLength;
  }
  return out;
}

/** The host's `opened` message: the client's hello reached a live session. */
function isWelcome(m: unknown): boolean {
  if (typeof m !== 'object' || m === null) return false;
  const o = m as { kind?: unknown; generation?: unknown; revision?: unknown };
  return (
    o.kind === 'opened' &&
    typeof o.generation === 'string' &&
    Number.isSafeInteger(o.revision) &&
    (o.revision as number) >= 0
  );
}

const positive = (v: number | undefined, fallback: number, name: string) => {
  const n = v ?? fallback;
  if (!Number.isSafeInteger(n) || n < 0) throw new RangeError(name);
  return n;
};

export function createLoopbackTransport(o: LoopbackTransportOptions): LoopbackTransport {
  const base = new URL(o.base);
  if (base.hostname !== '127.0.0.1' || base.protocol !== 'http:' || base.pathname !== '/')
    throw new TypeError('loopback base');
  const doFetch = o.fetch ?? ((...a: Parameters<typeof fetch>) => fetch(...a));
  const timers = o.timers ?? {
    setTimeout: (run: () => void, ms: number) => setTimeout(run, ms),
    clearTimeout: (h: unknown) => clearTimeout(h as ReturnType<typeof setTimeout>),
  };
  const reopenAttempts = positive(o.reopenAttempts, 3, 'reopenAttempts');
  const reopenMs = positive(o.reopenMs, 250, 'reopenMs');
  const detachMs = positive(o.detachMs, 2000, 'detachMs');
  const maxReplyBytes = positive(
    o.maxReplyBytes,
    DEFAULT_LOOPBACK_LIMITS.maxReplyBytes,
    'maxReplyBytes'
  );
  const maxSaveBytes = positive(
    o.maxSaveBytes,
    DEFAULT_LOOPBACK_LIMITS.maxSaveBytes,
    'maxSaveBytes'
  );
  let secret: string | null = null;
  let expected: { sha256: string; bytes: number } | null = null;
  let client: TransportClient | null = null;
  let state: TransportState = 'detached';
  let channel = 0;
  let sendSeq = 0;
  let received = 0;
  let welcomed = false;
  /** New channels left before `down`; only an `opened` message restores it. */
  let reopensLeft = reopenAttempts;
  /** Capacity drops in a row; an `opened` message does not end the run (see the header). */
  let capacityDrops = 0;
  let downReason: TransportDownReason = 'unavailable';
  /** The number of the last status delivery, so that a newer one ends an older one. */
  let announced = 0;
  let reopenTimer: { handle: unknown } | null = null;
  let saving = false;
  let attaching = false;
  const queue: string[] = [];
  let sending = false;
  /** Aborts every request of the current channel when it drops. */
  let channelAbort = new AbortController();
  /** Aborts every request of the transport on close. */
  const all = new AbortController();
  const listeners = new Set<(status: TransportStatus) => void>();
  /** The watch channel, only with the option. It shares the attach, never a queue or a poll. */
  const watches =
    o.watches === true
      ? createWatchLane({
          changed,
          request: (path, query, init) =>
            doFetch(url(path, query), {
              ...(init.method ? { method: init.method } : {}),
              headers: authed(
                init.body === undefined ? {} : { 'content-type': 'application/json' }
              ),
              ...(init.body === undefined ? {} : { body: init.body }),
              signal: AbortSignal.any([all.signal, init.signal]),
              credentials: 'omit',
              cache: 'no-store',
            }),
          readBounded,
          timers,
          reopenAttempts,
          reopenMs,
          maxReplyBytes,
        })
      : null;

  /** The state now: an `await` can change it, which narrowing does not see. */
  const now = (): TransportState => state;
  const status = (): TransportStatus =>
    Object.freeze(
      state === 'down'
        ? { state, welcomed, reopensLeft, reason: downReason }
        : { state, welcomed, reopensLeft }
    );
  function changed(): void {
    const delivery = ++announced;
    const current = status();
    for (const listener of [...listeners]) {
      // A listener changed the status again: every listener heard the newer one already.
      if (delivery !== announced) return;
      if (!listeners.has(listener)) continue;
      try {
        listener(current);
      } catch {
        // A failing listener of the page does not stop the transport.
      }
    }
  }
  function setState(next: TransportState): void {
    if (state === 'closed' || state === next) return;
    state = next;
    changed();
  }
  function goDown(reason: TransportDownReason): void {
    downReason = reason;
    setState('down');
  }

  const url = (path: string, query: Record<string, number> = {}) => {
    const u = new URL(path, base);
    for (const [k, v] of Object.entries(query)) u.searchParams.set(k, String(v));
    return u.toString();
  };
  const authed = (extra: Record<string, string> = {}, key = secret) => ({
    ...(key === null ? {} : { [SECRET_HEADER]: key }),
    ...extra,
  });

  function post(
    path: string,
    body: unknown,
    signal: AbortSignal = all.signal,
    key: string | null = secret
  ) {
    return doFetch(url(path), {
      method: 'POST',
      headers: authed({ 'content-type': 'application/json' }, key),
      body: JSON.stringify(body ?? {}),
      signal,
      credentials: 'omit',
      cache: 'no-store',
    });
  }

  /** A detach that waits at most `detachMs`. The host also drops an idle channel. */
  async function detach(key: string): Promise<void> {
    const stop = new AbortController();
    const timer = timers.setTimeout(() => stop.abort(), detachMs);
    try {
      const res = await post(ROUTES.detach, {}, stop.signal, key);
      await res.body?.cancel().catch(() => {});
    } catch {
      // A detach that does not arrive ends with the host's idle close.
    } finally {
      timers.clearTimeout(timer);
    }
  }

  const live = (id: number, signal: AbortSignal) =>
    state === 'open' && channel === id && !signal.aborted;

  function drop(kind: DropKind = 'lost'): void {
    if (state !== 'open') return;
    channelAbort.abort();
    queue.length = 0;
    welcomed = false;
    if (kind === 'capacity') capacityDrops += 1;
    state = 'reopening';
    client?.channelDown();
    schedule();
    changed();
  }

  /** The next channel after a delay, while the budget lasts; else `down`. */
  function schedule(): void {
    if (state !== 'reopening' || reopenTimer) return;
    if (capacityDrops > reopenAttempts) return goDown('capacity');
    if (reopensLeft <= 0) return goDown('unavailable');
    const attempt = reopenAttempts - reopensLeft;
    reopensLeft -= 1;
    const timer = { handle: undefined as unknown };
    reopenTimer = timer;
    timer.handle = timers.setTimeout(
      () => {
        if (reopenTimer !== timer) return;
        reopenTimer = null;
        void attemptOpen();
      },
      reopenMs * 2 ** attempt
    );
  }

  async function attemptOpen(): Promise<void> {
    if (state !== 'reopening') return;
    if (!(await openChannel())) schedule();
  }

  /** A new channel: fresh sequences, a fresh poll, and `channelUp` for the client. */
  async function openChannel(): Promise<boolean> {
    let reply: ChannelReply;
    try {
      const res = await post(ROUTES.channel, {});
      if (!res.ok) {
        await res.body?.cancel().catch(() => {});
        return false;
      }
      const raw = await readBounded(res, 1024);
      reply = (raw ? JSON.parse(new TextDecoder().decode(raw)) : null) as ChannelReply;
    } catch {
      return false;
    }
    // A close or a retry while the request waited wins over its answer.
    if (state !== 'reopening' || !Number.isSafeInteger(reply?.channel) || reply.channel < 1)
      return false;
    channel = reply.channel;
    sendSeq = 0;
    received = 0;
    welcomed = false;
    channelAbort = new AbortController();
    state = 'open';
    void poll(channel, channelAbort.signal);
    client?.channelUp();
    changed();
    // The first editor channel starts the watch channel; later editor drops do not touch it.
    watches?.start();
    return true;
  }

  /** A refusal that a new channel meets again: 413, or a channel dropped for an overflow. */
  async function refusedKind(res: Response): Promise<DropKind> {
    if (res.status === 413) {
      await res.body?.cancel().catch(() => {});
      return 'capacity';
    }
    try {
      const raw = await readBounded(res, 1024);
      const reply = raw ? (JSON.parse(new TextDecoder().decode(raw)) as unknown) : null;
      return (reply as { code?: unknown } | null)?.code === 'overflow' ? 'capacity' : 'lost';
    } catch {
      return 'lost';
    }
  }

  async function poll(id: number, signal: AbortSignal): Promise<void> {
    while (live(id, signal)) {
      let messages: unknown;
      let kind: DropKind = 'lost';
      try {
        const res = await doFetch(url(ROUTES.receive, { channel: id, after: received }), {
          headers: authed(),
          signal,
          credentials: 'omit',
          cache: 'no-store',
        });
        if (!res.ok) {
          kind = await refusedKind(res);
          throw new Error('poll');
        }
        const raw = await readBounded(res, maxReplyBytes);
        if (!raw) {
          kind = 'capacity';
          throw new Error('poll size');
        }
        messages = (JSON.parse(new TextDecoder().decode(raw)) as ReceiveReply | null)?.messages;
      } catch {
        if (live(id, signal)) drop(kind);
        return;
      }
      if (!live(id, signal)) return;
      if (!Array.isArray(messages)) return drop();
      // The host had nothing to send for a whole poll: no bound of the wire is in the way.
      if (messages.length === 0 && welcomed) capacityDrops = 0;
      let fresh = 0;
      for (const d of messages as unknown[]) {
        // The client can close or drop the channel inside `receive`.
        if (!live(id, signal)) return;
        const seq = (d as { seq?: unknown } | null)?.seq;
        if (!Number.isSafeInteger(seq) || (seq as number) < 1) return drop();
        // A repeat of a message that the client holds: it was taken once.
        if ((seq as number) <= received) continue;
        // A gap: a message is missing. Never hand on a later one; a new channel resynchronizes.
        if (seq !== received + 1) return drop();
        received = seq as number;
        fresh += 1;
        const message = (d as Delivery).message;
        // A watch message is never an editor message: this channel is not what it claims.
        if (isWatchKind(kindOf(message))) return drop();
        if (!welcomed && isWelcome(message)) {
          welcomed = true;
          reopensLeft = reopenAttempts;
          changed();
        }
        client?.receive(message);
      }
      // A non-empty answer with nothing new cannot move on: polling again would repeat it.
      if (messages.length > 0 && fresh === 0 && live(id, signal)) return drop();
    }
  }

  async function pump(): Promise<void> {
    if (sending) return;
    sending = true;
    try {
      while (queue.length > 0 && state === 'open') {
        const id = channel;
        const signal = channelAbort.signal;
        const seq = sendSeq + 1;
        const text = queue[0]!;
        let ok = false;
        let kind: DropKind = 'lost';
        // A send whose answer is lost goes again once with the same number.
        for (let attempt = 0; attempt < 2 && !ok && !signal.aborted; attempt += 1) {
          try {
            const res = await doFetch(url(ROUTES.send, { channel: id, seq }), {
              method: 'POST',
              headers: authed({ 'content-type': 'application/json' }),
              body: text,
              signal,
              credentials: 'omit',
              cache: 'no-store',
            });
            if (res.ok) {
              await res.body?.cancel().catch(() => {});
              ok = true;
            } else {
              kind = await refusedKind(res);
              break;
            }
          } catch {
            // Lost answer or aborted channel: the loop condition decides.
          }
        }
        if (!live(id, signal)) continue;
        if (!ok) return drop(kind);
        sendSeq = seq;
        queue.shift();
      }
    } finally {
      sending = false;
    }
  }

  function refusal(code: string, offers: readonly string[] = []): SaveResult {
    return { ok: false, code, offers };
  }

  return {
    send(message: ClientMessage): void {
      if (state !== 'open' || isWatchKind(kindOf(message))) return;
      if (queue.length >= MAX_SEND_QUEUE) return drop();
      queue.push(JSON.stringify(message));
      void pump();
    },

    async attach() {
      if (state !== 'detached' || attaching) throw new Error('attached');
      attaching = true;
      let reply: AttachReply;
      try {
        const res = await post(ROUTES.attach, {});
        if (!res.ok) throw new Error('attach refused');
        const raw = await readBounded(res, 1024);
        reply = (raw ? JSON.parse(new TextDecoder().decode(raw)) : null) as AttachReply;
      } catch (error) {
        attaching = false;
        if (now() === 'closed') throw new Error('closed');
        throw error instanceof Error && error.message === 'attach refused'
          ? error
          : new Error('attach failed');
      }
      const valid =
        typeof reply?.secret === 'string' &&
        /^[0-9a-f]{64}$/.test(reply.secret) &&
        isDigest(reply.sha256) &&
        Number.isSafeInteger(reply.bytes) &&
        reply.bytes > 0;
      attaching = false;
      if (now() === 'closed') {
        // The host took the attach after the page closed: give the session back.
        if (valid) await detach(reply.secret);
        throw new Error('closed');
      }
      if (!valid) throw new Error('attach reply');
      secret = reply.secret;
      expected = { sha256: reply.sha256, bytes: reply.bytes };
      setState('attached');
      return { ...expected };
    },

    async workbook() {
      if (!expected || state === 'closed') throw new Error('not attached');
      const want = expected;
      // A close wins at each step: a closed page never gets the bytes.
      const open = <T>(value: T): T => {
        if (now() === 'closed') throw new Error('closed');
        return value;
      };
      let bytes: Uint8Array | null;
      try {
        const res = await doFetch(url(ROUTES.workbook), {
          headers: authed(),
          signal: all.signal,
          credentials: 'omit',
          cache: 'no-store',
        });
        if (!res.ok || now() === 'closed') {
          await res.body?.cancel().catch(() => {});
          open(null);
          throw new Error('workbook refused');
        }
        bytes = await readBounded(res, want.bytes);
      } catch (error) {
        open(null);
        throw error;
      }
      if (!bytes || bytes.byteLength !== want.bytes || open(await digestOf(bytes)) !== want.sha256)
        throw new Error('workbook digest');
      return bytes;
    },

    async open(c: TransportClient) {
      if (state !== 'attached' || secret === null) throw new Error('not attached');
      client = c;
      // connectEditor has already requested its initial hello. The transport
      // had no channel then. Resume from offline so channelUp sends it once.
      client.channelDown();
      if (state !== 'attached') throw new Error('closed');
      state = 'reopening';
      changed();
      if (await openChannel()) return;
      if (now() === 'closed') throw new Error('closed');
      if (now() === 'reopening') goDown('unavailable');
      throw new Error('channel refused');
    },

    async save(revision, kind = 'plain', options = {}) {
      if (state === 'closed') return refusal('closed');
      if (secret === null) throw new Error('not attached');
      if (saving) return refusal('busy');
      const callerSignal = options.signal;
      if (callerSignal?.aborted) return refusal('cancelled');
      saving = true;
      const signal = callerSignal ? AbortSignal.any([all.signal, callerSignal]) : all.signal;
      const stopped = () =>
        all.signal.aborted || state === 'closed'
          ? refusal('closed')
          : callerSignal?.aborted
            ? refusal('cancelled')
            : null;
      try {
        const res = await post(ROUTES.save, { revision, kind }, signal);
        if (!res.ok) {
          let reply: { code?: unknown; offers?: unknown } = {};
          try {
            const raw = await readBounded(res, 4096);
            if (raw) reply = JSON.parse(new TextDecoder().decode(raw)) as typeof reply;
          } catch {
            // A refusal without a readable body: its status names it.
          }
          return (
            stopped() ??
            refusal(
              typeof reply?.code === 'string' ? reply.code : 'save-failed',
              Array.isArray(reply?.offers)
                ? reply.offers.filter((x): x is string => typeof x === 'string')
                : []
            )
          );
        }
        const calculation = res.headers.get(CALCULATION_HEADER);
        const sha256 = res.headers.get(DIGEST_HEADER);
        const length = Number(res.headers.get('content-length'));
        if (
          (calculation !== 'unchanged' &&
            calculation !== 'incomplete' &&
            calculation !== 'complete') ||
          !isDigest(sha256)
        ) {
          await res.body?.cancel().catch(() => {});
          return stopped() ?? refusal('save-status');
        }
        if (!Number.isSafeInteger(length) || length < 1 || length > maxSaveBytes) {
          await res.body?.cancel().catch(() => {});
          return stopped() ?? refusal('save-size');
        }
        const bytes = await readBounded(res, length);
        const early = stopped();
        if (early) return early;
        if (!bytes || bytes.byteLength !== length || (await digestOf(bytes)) !== sha256)
          return refusal('save-digest');
        return (
          stopped() ?? {
            ok: true,
            calculation,
            blob: new Blob([bytes as Uint8Array<ArrayBuffer>], { type: XLSX_TYPE }),
            sha256,
            bytes: bytes.byteLength,
          }
        );
      } catch {
        return stopped() ?? refusal('save-failed');
      } finally {
        saving = false;
      }
    },

    state: () => state,
    status,

    subscribe(listener) {
      listeners.add(listener);
      return () => void listeners.delete(listener);
    },

    watch: (message) => watches?.submit(message) ?? false,
    watchState: () => watches?.state() ?? 'disabled',

    subscribeWatches: (listener) => watches?.subscribe(listener) ?? (() => {}),

    retry() {
      // A watch channel that spent its budget opens again too.
      const revived = watches?.revive() ?? false;
      if (state !== 'down') return revived;
      client?.resync?.();
      reopensLeft = reopenAttempts;
      capacityDrops = 0;
      state = 'reopening';
      changed();
      void attemptOpen();
      return true;
    },

    async close() {
      if (state === 'closed') return;
      const key = secret;
      const hadClient = client;
      // Local work stops first: timers, polls, sends, saves, attach and channel requests.
      state = 'closed';
      if (reopenTimer) timers.clearTimeout(reopenTimer.handle);
      reopenTimer = null;
      channelAbort.abort();
      all.abort();
      queue.length = 0;
      welcomed = false;
      client = null;
      secret = null;
      watches?.close();
      hadClient?.channelDown();
      changed();
      listeners.clear();
      if (key !== null) await detach(key);
    },
  };
}

/** Starts a browser download of a saved file, in the document that the editor owns. */
export function downloadSaved(doc: Document, blob: Blob, name = 'workbook.xlsx'): void {
  const view = doc.defaultView;
  if (!view) throw new Error('no window');
  const href = view.URL.createObjectURL(blob);
  const a = doc.createElement('a');
  a.href = href;
  a.download = name;
  a.rel = 'noopener';
  a.style.display = 'none';
  doc.body.append(a);
  a.click();
  a.remove();
  view.setTimeout(() => view.URL.revokeObjectURL(href), 0);
}
