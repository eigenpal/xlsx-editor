/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The watch channel of the browser transport (server task 5.1): an opt-in, separate channel of
 * the same attach (`/watch-channel`, `/watch-send`, `/watch-receive`) for the watch messages of
 * the host's audit endpoint. The browser transport (`browser-transport.ts`) makes it with its
 * own requests, timers and bounds; it never shares a queue, a sequence or a poll with the editor
 * channel, and its messages never reach the editor client.
 *
 * - `submit` takes one watch client message (`watch`, `unwatch`, `watch-ack`, `watch-resync`) of
 *   at most `MAX_WATCH_MESSAGE_BYTES` as JSON text, while the channel is open and its queue has
 *   room. It answers `false` for anything else: nothing is queued for a later channel.
 * - The poll hands each host watch message (`watch-*`) once and in order to every listener. A
 *   gap, a bad sequence, another kind or an answer with nothing new drops the channel.
 * - A drop discards queued messages and opens a new channel after a growing delay. The host's
 *   `watch-ready` on a new channel restores the budget; the page then subscribes again. Past
 *   the budget, or past `reopenAttempts` capacity drops in a row, the state is `down` until
 *   `revive`. A host without watches answers 404: the state is `disabled`, with no retry.
 * - `close` stops every request and timer and forgets every listener.
 */
import {
  ROUTES,
  WATCH_CLIENT_KINDS,
  WATCH_HOST_KINDS,
  kindOf,
  type ChannelReply,
  type ReceiveReply,
} from './protocol';

/** The JSON text of one watch client message: a sheet name of 32,767 characters fits. */
export const MAX_WATCH_MESSAGE_BYTES = 128 * 1024;
/** Watch messages waiting for their send. More are refused, not queued. */
export const MAX_WATCH_QUEUE = 64;

/**
 * - `idle`: before the editor channel first opens. `open`: a watch channel is up.
 * - `reopening`: a new watch channel is on its way. `down`: the budget is spent; `revive` moves on.
 * - `disabled`: the host has no watch channel. `closed`: final.
 */
export type WatchLaneState = 'idle' | 'open' | 'reopening' | 'down' | 'disabled' | 'closed';

export interface WatchLaneDeps {
  readonly changed?: () => void;
  /** One request of the attach, with its secret, to `path` with `query`. */
  readonly request: (
    path: string,
    query: Record<string, number>,
    init: { readonly method?: 'POST'; readonly body?: string; readonly signal: AbortSignal }
  ) => Promise<Response>;
  readonly readBounded: (res: Response, max: number) => Promise<Uint8Array | null>;
  readonly timers: {
    setTimeout(run: () => void, ms: number): unknown;
    clearTimeout(handle: unknown): void;
  };
  readonly reopenAttempts: number;
  readonly reopenMs: number;
  readonly maxReplyBytes: number;
}

export interface WatchLane {
  /** Opens the first watch channel, once. */
  start(): void;
  submit(message: unknown): boolean;
  subscribe(listener: (message: unknown) => void): () => void;
  /** In `down` only: restores the budget and opens a new channel now. */
  revive(): boolean;
  close(): void;
  state(): WatchLaneState;
}

type DropKind = 'capacity' | 'lost';

const CLIENT_KINDS: readonly string[] = WATCH_CLIENT_KINDS;
const HOST_KINDS: readonly string[] = WATCH_HOST_KINDS;

export function createWatchLane(d: WatchLaneDeps): WatchLane {
  let state: WatchLaneState = 'idle';
  let channel = 0;
  let sendSeq = 0;
  let received = 0;
  /** The current channel delivered the host's `watch-ready`. */
  let ready = false;
  let reopensLeft = d.reopenAttempts;
  let capacityDrops = 0;
  let reopenTimer: { handle: unknown } | null = null;
  /** Aborts every request of the current channel when it drops. */
  let abort = new AbortController();
  /** Aborts every request of the lane, channel requests included, on close. */
  const all = new AbortController();
  const queue: string[] = [];
  let sending = false;
  const listeners = new Set<(message: unknown) => void>();
  const live = (id: number, signal: AbortSignal) =>
    state === 'open' && channel === id && !signal.aborted;

  function drop(kind: DropKind = 'lost'): void {
    if (state !== 'open') return;
    abort.abort();
    queue.length = 0;
    ready = false;
    if (kind === 'capacity') capacityDrops += 1;
    state = 'reopening';
    d.changed?.();
    schedule();
  }

  function schedule(): void {
    if (state !== 'reopening' || reopenTimer) return;
    if (capacityDrops > d.reopenAttempts || reopensLeft <= 0) {
      state = 'down';
      d.changed?.();
      return;
    }
    const attempt = d.reopenAttempts - reopensLeft;
    reopensLeft -= 1;
    const timer = { handle: undefined as unknown };
    reopenTimer = timer;
    timer.handle = d.timers.setTimeout(
      () => {
        if (reopenTimer !== timer) return;
        reopenTimer = null;
        void attemptOpen();
      },
      d.reopenMs * 2 ** attempt
    );
  }

  async function attemptOpen(): Promise<void> {
    if (state !== 'reopening') return;
    if (!(await openChannel())) schedule();
  }

  /** `true` when the channel is open, or when the host has no watch channel. */
  async function openChannel(): Promise<boolean> {
    let reply: ChannelReply;
    try {
      const res = await d.request(
        ROUTES.watchChannel,
        {},
        {
          method: 'POST',
          body: '{}',
          signal: all.signal,
        }
      );
      if (res.status === 404) {
        await res.body?.cancel().catch(() => {});
        if (state === 'reopening') {
          state = 'disabled';
          d.changed?.();
        }
        return true;
      }
      if (!res.ok) {
        await res.body?.cancel().catch(() => {});
        return false;
      }
      const raw = await d.readBounded(res, 1024);
      reply = (raw ? JSON.parse(new TextDecoder().decode(raw)) : null) as ChannelReply;
    } catch {
      return false;
    }
    if (state !== 'reopening' || !Number.isSafeInteger(reply?.channel) || reply.channel < 1)
      return false;
    channel = reply.channel;
    sendSeq = 0;
    received = 0;
    ready = false;
    abort = new AbortController();
    state = 'open';
    d.changed?.();
    void poll(channel, abort.signal);
    return true;
  }

  /** A refusal that a new channel meets again: 413, or a channel dropped for an overflow. */
  async function refusedKind(res: Response): Promise<DropKind> {
    if (res.status === 413) {
      await res.body?.cancel().catch(() => {});
      return 'capacity';
    }
    try {
      const raw = await d.readBounded(res, 1024);
      const reply = raw ? (JSON.parse(new TextDecoder().decode(raw)) as unknown) : null;
      return (reply as { code?: unknown } | null)?.code === 'overflow' ? 'capacity' : 'lost';
    } catch {
      return 'lost';
    }
  }

  function hand(message: unknown): void {
    for (const listener of [...listeners]) {
      if (!listeners.has(listener)) continue;
      try {
        listener(message);
      } catch {
        // A failing listener of the page does not stop the channel.
      }
    }
  }

  async function poll(id: number, signal: AbortSignal): Promise<void> {
    while (live(id, signal)) {
      let messages: unknown;
      let kind: DropKind = 'lost';
      try {
        const res = await d.request(
          ROUTES.watchReceive,
          { channel: id, after: received },
          {
            signal,
          }
        );
        if (!res.ok) {
          kind = await refusedKind(res);
          throw new Error('poll');
        }
        const raw = await d.readBounded(res, d.maxReplyBytes);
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
      // Nothing to send for a whole poll: no bound of the wire is in the way.
      if (messages.length === 0 && ready) capacityDrops = 0;
      let fresh = 0;
      for (const item of messages as unknown[]) {
        if (!live(id, signal)) return;
        const seq = (item as { seq?: unknown } | null)?.seq;
        if (!Number.isSafeInteger(seq) || (seq as number) < 1) return drop();
        if ((seq as number) <= received) continue;
        if (seq !== received + 1) return drop();
        const message = (item as { message?: unknown }).message;
        const k = kindOf(message);
        // Only watch messages of the host: anything else is not for this channel.
        if (k === null || !HOST_KINDS.includes(k)) return drop();
        received = seq as number;
        fresh += 1;
        if (k === 'watch-ready' && !ready) {
          ready = true;
          reopensLeft = d.reopenAttempts;
        }
        hand(message);
      }
      if (messages.length > 0 && fresh === 0 && live(id, signal)) return drop();
    }
  }

  async function pump(): Promise<void> {
    if (sending) return;
    sending = true;
    try {
      while (queue.length > 0 && state === 'open') {
        const id = channel;
        const signal = abort.signal;
        const seq = sendSeq + 1;
        let ok = false;
        let kind: DropKind = 'lost';
        // A send whose answer is lost goes again once with the same number.
        for (let attempt = 0; attempt < 2 && !ok && !signal.aborted; attempt += 1) {
          try {
            const res = await d.request(
              ROUTES.watchSend,
              { channel: id, seq },
              {
                method: 'POST',
                body: queue[0]!,
                signal,
              }
            );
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

  return {
    start() {
      if (state !== 'idle') return;
      state = 'reopening';
      void attemptOpen();
    },

    submit(message) {
      if (state !== 'open') return false;
      const kind = kindOf(message);
      if (kind === null || !CLIENT_KINDS.includes(kind)) return false;
      let text: string;
      try {
        text = JSON.stringify(message);
      } catch {
        return false;
      }
      if (new TextEncoder().encode(text).byteLength > MAX_WATCH_MESSAGE_BYTES) return false;
      // A refused send leaves the client offline. Start a fresh channel for its replay.
      if (queue.length >= MAX_WATCH_QUEUE) {
        drop('capacity');
        return false;
      }
      queue.push(text);
      void pump();
      return true;
    },

    subscribe(listener) {
      if (state === 'closed') return () => {};
      listeners.add(listener);
      return () => void listeners.delete(listener);
    },

    revive() {
      if (state !== 'down') return false;
      reopensLeft = d.reopenAttempts;
      capacityDrops = 0;
      state = 'reopening';
      void attemptOpen();
      return true;
    },

    close() {
      if (state === 'closed') return;
      state = 'closed';
      if (reopenTimer) d.timers.clearTimeout(reopenTimer.handle);
      reopenTimer = null;
      abort.abort();
      all.abort();
      queue.length = 0;
      listeners.clear();
    },

    state: () => state,
  };
}
