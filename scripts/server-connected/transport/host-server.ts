/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The loopback host of the connected example (server task 5.1): one local demo session of the
 * supervised edit facade, served to one browser page over `node:http` on 127.0.0.1 with an
 * ephemeral port. The caller builds the supervisor and its runner, opens the session from
 * pre-selected synthetic bytes, and passes the opened session here with its real grant source.
 *
 * - Exposure: 127.0.0.1 only; every request needs the exact allowed `Origin` and the exact
 *   `Host`, so another page or a renamed host cannot reach it. CORS answers name only the
 *   allowed origin. No upload route and no path: the only file is the caller's pristine bytes,
 *   whose digest must equal the digest that the session was opened from.
 * - Attach: single use; it gives a random connection secret that every later request carries.
 *   The secret is a loopback capability. The authority grant never leaves the host: the bridge
 *   asks the caller for it at each call (`bindWorkbookConnection`).
 * - Channels: one at a time, sequenced in both directions, with a bounded body, a bounded outbox
 *   and a bounded poll answer. An overflow, a blocked or absent reader, a new channel, a detach
 *   or a close drops the channel in the bridge, which keeps unconfirmed input with the client.
 *   A request for a channel that an overflow dropped gets the code `overflow` (status 410), so
 *   the page can tell a bound of the wire from a lost channel (`browser-transport.ts`).
 * - Saves: `edits.save` with the caller's grant, one at a time, streamed with backpressure. The
 *   last byte waits until the copy ends, and the stream is checked against the saved length and
 *   digest: a mismatch, a late refusal, a client disconnect, a detach or a close ends it without a
 *   complete file. The copy is always released.
 * - Watches: off unless the caller passes `watches` with its own audit decision. Then a separate
 *   watch channel of the same attach (`/watch-channel`, `/watch-send`, `/watch-receive`) carries
 *   the bridge's watch endpoint, with the same secret, sequences, poll and limits as the editor
 *   channel, its own bounded outbox, and its own close and reopen. The bridge checks the caller's
 *   audit decision and the live grant at each watch request, read and delivery. The watch bounds
 *   are fitted to the outbox and the poll answer (`fitWatchLimits`). Each channel refuses the
 *   other's messages (code `lane`); without `watches` the watch routes are unknown routes.
 * - `createConnectedHost` is the request handling alone, with no listener, for a caller that owns
 *   its own server and for in-memory tests; `startConnectedServer` serves it on 127.0.0.1.
 * - Diagnostics are counts of fixed names only.
 */
import { createHash, randomBytes, timingSafeEqual } from 'node:crypto';
import { once } from 'node:events';
import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http';
import type { Socket } from 'node:net';
import type { WorkbookEdits } from '../../../packages/server/src/workbook-access/supervised-edits';
import type { ReadSessionHandle } from '../../../packages/server/src/workbook-access/types';
import type { CalcMode } from '../../../packages/server/src/workbook-calculation/request/types';
import {
  bindWorkbookConnection,
  type WorkbookConnection,
} from '../../../packages/server/src/workbook-connection/binding/binding';
import type { BridgeHostMessage } from '../../../packages/server/src/workbook-connection/contract';
import {
  DEFAULT_WATCH_LIMITS,
  MAX_WATCH_CREDIT,
  type AuditCheck,
  type AuditDecision,
  type WatchHostMessage,
  type WatchLimits,
} from '../../../packages/server/src/workbook-connection/watches/types';
import type { OpenSummary } from '../../../packages/server/src/workbook/protocol';
import {
  POLL_BASE_BYTES,
  CALCULATION_HEADER,
  WATCH_CLIENT_KINDS,
  isWatchKind,
  kindOf,
  DIGEST_HEADER,
  ROUTES,
  SAVE_KINDS,
  SECRET_HEADER,
  XLSX_TYPE,
  isDigest,
  loopbackLimits,
  type LoopbackLimits,
  type LoopbackSaveKind,
} from './protocol';

/** The opened, approved session that the caller hands to the loopback host. */
export interface ConnectedHostSession {
  /** The facade that opened the session (`attachWorkbookEdits`). */
  readonly edits: Pick<WorkbookEdits, 'read' | 'write' | 'calculate' | 'save'>;
  readonly handle: ReadSessionHandle;
  /** The revision of the open. */
  readonly revision: number;
  readonly summary: OpenSummary;
  /** The worksheet names in `x:sheet` order (`CT_Sheet`, ECMA-376 Part 1, 18.2.19). */
  readonly sheets: readonly string[];
  /** `x:calcPr/@calcMode` of the workbook (`ST_CalcMode`, 18.18.4). */
  readonly mode: CalcMode;
  /** The real grant of the session owner, asked at each call. Never sent to the browser. */
  readonly grant: () => string | null;
  /** The SHA-256 digest of the bytes that the session was opened from. */
  readonly sourceSha256: string;
}

export interface Timers {
  setTimeout(run: () => void, ms: number): unknown;
  clearTimeout(handle: unknown): void;
}

/**
 * The opt-in watch channel. `audit` is the host's own decision about the audit caller of the page,
 * made fresh at each watch request, facade read and delivery, in addition to the session grant:
 * `allow` grants, any other answer withholds. There is no default decision.
 */
export interface ConnectedWatchOptions {
  readonly audit: (check: AuditCheck) => AuditDecision;
  /** Lower watch bounds; they are fitted to the wire bounds as well (`fitWatchLimits`). */
  readonly limits?: Partial<WatchLimits>;
}

export interface ConnectedServerOptions {
  readonly host: ConnectedHostSession;
  /** Opt-in: the separate watch channel for the page's audit view. Absent: no watch routes. */
  readonly watches?: ConnectedWatchOptions;
  /** The pre-selected synthetic bytes of the session, served to the page unchanged. */
  readonly pristine: Uint8Array;
  /** The one page origin that may connect, such as `http://127.0.0.1:5173`. */
  readonly allowedOrigin: string;
  readonly limits?: Partial<LoopbackLimits>;
  readonly timers?: Timers;
  /** A known port for the local example only. Test servers choose a free port. */
  readonly port?: number;
  /** A detach ends this single-session example. */
  readonly onDetach?: () => void;
}

export const SERVER_COUNTERS = [
  'requests',
  'refused',
  'attaches',
  'channels',
  'channelsClosed',
  'overflows',
  'idleCloses',
  'sends',
  'duplicateSends',
  'polls',
  'delivered',
  'saves',
  'saveRefusals',
  'saveFaults',
  'savedBytes',
  'watchChannels',
  'watchChannelsClosed',
  'watchOverflows',
  'watchIdleCloses',
  'watchSends',
  'watchDuplicateSends',
  'watchPolls',
  'watchDelivered',
] as const;
export type ServerCounter = (typeof SERVER_COUNTERS)[number];

export interface ConnectedServer {
  /** `http://127.0.0.1:<port>`. */
  readonly url: string;
  readonly port: number;
  counters(): Readonly<Record<ServerCounter, number>>;
  /** Ends the bridge, every channel and every connection, and stops listening. */
  close(): Promise<void>;
}

interface Channel {
  readonly id: number;
  /** The last client sequence taken, and whether a send is reading its body. */
  lastSend: number;
  sending: boolean;
  outSeq: number;
  outbox: { seq: number; text: string; bytes: number }[];
  outBytes: number;
  waiter: { res: ServerResponse; timer: unknown } | null;
  idle: unknown;
}

/** The counters of one channel kind: the editor channel or the watch channel. */
type LaneCounts = Readonly<
  Record<
    'channels' | 'closed' | 'overflows' | 'idle' | 'sends' | 'duplicates' | 'polls' | 'delivered',
    ServerCounter
  >
>;
const EDITOR_COUNTS: LaneCounts = Object.freeze({
  channels: 'channels',
  closed: 'channelsClosed',
  overflows: 'overflows',
  idle: 'idleCloses',
  sends: 'sends',
  duplicates: 'duplicateSends',
  polls: 'polls',
  delivered: 'delivered',
});
const WATCH_COUNTS: LaneCounts = Object.freeze({
  channels: 'watchChannels',
  closed: 'watchChannelsClosed',
  overflows: 'watchOverflows',
  idle: 'watchIdleCloses',
  sends: 'watchSends',
  duplicates: 'watchDuplicateSends',
  polls: 'watchPolls',
  delivered: 'watchDelivered',
});

/** One kind of channel: at most one channel of it at a time, with its own outbox and poll. */
interface Lane {
  readonly watch: boolean;
  readonly count: LaneCounts;
  channel: Channel | null;
  ids: number;
  /** The last dropped channel and the code that its later requests get. */
  dropped: { readonly id: number; readonly code: string } | null;
  /** The bridge side of the channel. */
  readonly up: () => void;
  readonly down: () => void;
  readonly receive: (message: unknown) => void;
}

/** JSON punctuation of one poll delivery, `{"seq":<n>,"message":}`, with room for any `seq`. */
const DELIVERY_BYTES = 64;

/**
 * The watch bounds that the wire carries without an overflow of a reader that keeps up: per watch
 * its credit of pages, a stale notice and an end, and the channel's first and last message, in
 * `maxOutboxMessages`; half the outbox bytes in flight; a page in half a poll answer, because JSON
 * escapes can make a text longer. A page that still overflows drops the watch channel, a capacity
 * drop. Each bound is the lowest of the hub's default, the caller's and the fitted one.
 */
export function fitWatchLimits(
  wire: LoopbackLimits,
  overrides: Partial<WatchLimits> = {}
): Partial<WatchLimits> {
  const fitted = {
    maxWatches: Math.floor((wire.maxOutboxMessages - 2) / (MAX_WATCH_CREDIT + 2)),
    inflightBytes: Math.floor(wire.maxOutboxBytes / 2),
    pageBytes: Math.floor((wire.maxReplyBytes - POLL_BASE_BYTES - DELIVERY_BYTES) / 2),
  };
  const out: Record<string, number> = { ...overrides };
  for (const [key, bound] of Object.entries(fitted) as [keyof typeof fitted, number][]) {
    const value = Math.min(DEFAULT_WATCH_LIMITS[key], overrides[key] ?? Infinity, bound);
    if (!(value >= 1)) throw new RangeError('connected watch limits');
    out[key] = value;
  }
  out.pageBytes = Math.min(out.pageBytes!, out.inflightBytes!);
  return out as Partial<WatchLimits>;
}

class Refusal extends Error {
  constructor(
    readonly status: number,
    readonly code: string
  ) {
    super(code);
  }
}

const sha256 = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex');

/** The request handling of the loopback host, with no listener: `startConnectedServer` serves it. */
export interface ConnectedHost {
  /** Answers one request. Requests must name `authority` in `Host`. */
  handle(req: IncomingMessage, res: ServerResponse): void;
  counters(): Readonly<Record<ServerCounter, number>>;
  /** Ends the bridge, every channel and every save. Later requests get 503. */
  close(): Promise<void>;
}

export interface ConnectedHostOptions extends Omit<ConnectedServerOptions, 'port'> {
  /** The exact `Host` header of every request: `127.0.0.1:<port>` of the listener. */
  readonly authority: string;
}

/** Starts the loopback host on 127.0.0.1 with an ephemeral port. */
export function startConnectedServer(o: ConnectedServerOptions): Promise<ConnectedServer> {
  return serveConnectedHost(o, (handler) =>
    createServer({ requestTimeout: 60_000, headersTimeout: 10_000 }, handler)
  );
}

/** The parts of a `node:http` server that `serveConnectedHost` uses. */
export type ConnectedListener = Pick<Server, 'listen' | 'address' | 'close' | 'on' | 'once'>;

/**
 * @internal `startConnectedServer` with the server of the caller, for tests in memory. The
 * options are checked before `listen`; a refusal after it (such as a summary that the bridge
 * refuses) closes the server before it rejects.
 */
export async function serveConnectedHost(
  o: ConnectedServerOptions,
  makeServer: (handler: (req: IncomingMessage, res: ServerResponse) => void) => ConnectedListener
): Promise<ConnectedServer> {
  const { port: requested, ...rest } = o;
  checkOptions(rest);
  loopbackLimits(rest.limits);
  let host: ConnectedHost | null = null;
  const sockets = new Set<Socket>();
  const server = makeServer((req, res) => {
    if (host) host.handle(req, res);
    else res.destroy();
  });
  server.on('connection', (socket: Socket) => {
    sockets.add(socket);
    socket.on('close', () => sockets.delete(socket));
  });
  await new Promise<void>((resolve, reject) => {
    server.once('error', reject);
    server.listen({ host: '127.0.0.1', port: requested ?? 0, exclusive: true }, () => resolve());
  });
  /** Stops listening and ends every connection. */
  const stop = () => {
    const stopped = new Promise<void>((resolve) => server.close(() => resolve()));
    for (const socket of sockets) socket.destroy();
    return stopped;
  };
  let live: ConnectedHost;
  let port: number;
  let authority: string;
  try {
    const address = server.address();
    if (address === null || typeof address === 'string') throw new Error('connected address');
    port = address.port;
    authority = `127.0.0.1:${port}`;
    live = createConnectedHost({ ...rest, authority });
  } catch (error) {
    await stop();
    throw error;
  }
  host = live;
  let closed = false;
  return {
    url: `http://${authority}`,
    port,
    counters: () => live.counters(),
    async close() {
      if (closed) return;
      closed = true;
      const stopped = stop();
      await live.close();
      await stopped;
    },
  };
}

/** The pristine bytes, their digest and the origin, checked before any socket opens. */
function checkOptions(o: Omit<ConnectedServerOptions, 'port'>): {
  pristine: Uint8Array;
  digest: string;
  origin: string;
} {
  if (!(o.pristine instanceof Uint8Array) || o.pristine.byteLength < 1)
    throw new TypeError('connected pristine');
  const pristine = o.pristine.slice();
  const digest = sha256(pristine);
  if (!isDigest(o.host.sourceSha256) || o.host.sourceSha256 !== digest)
    throw new TypeError('connected digest');
  try {
    const u = new URL(o.allowedOrigin);
    if ((u.protocol !== 'http:' && u.protocol !== 'https:') || u.origin !== o.allowedOrigin)
      throw new Error('origin');
    return { pristine, digest, origin: u.origin };
  } catch {
    throw new TypeError('connected origin');
  }
}

/** The loopback host of one opened session, without a listener (see `startConnectedServer`). */
export function createConnectedHost(o: ConnectedHostOptions): ConnectedHost {
  const { host } = o;
  const limits = loopbackLimits(o.limits);
  const timers: Timers = o.timers ?? {
    setTimeout: (run, ms) => setTimeout(run, ms),
    clearTimeout: (h) => clearTimeout(h as ReturnType<typeof setTimeout>),
  };
  const { pristine, digest, origin } = checkOptions(o);
  const expectedHost = o.authority;
  if (!/^127\.0\.0\.1:[1-9][0-9]{0,4}$/.test(expectedHost)) throw new TypeError('connected host');

  const c = Object.fromEntries(SERVER_COUNTERS.map((k) => [k, 0])) as Record<ServerCounter, number>;
  let secret: Buffer | null = null;
  let attached = false;
  let detached = false;
  let closed = false;
  const saves = new Set<AbortController>();
  const deliveries = new Set<Promise<void>>();
  const w = o.watches;
  if (w !== undefined && (w === null || typeof w !== 'object' || typeof w.audit !== 'function'))
    throw new TypeError('connected watches');
  const watchLimits = w ? fitWatchLimits(limits, w.limits) : undefined;

  // ---- The bridge -----------------------------------------------------------------------------

  const editor: Lane = {
    watch: false,
    count: EDITOR_COUNTS,
    channel: null,
    ids: 0,
    dropped: null,
    up: () => connection.bridge.channelUp(),
    down: () => connection.bridge.channelDown(),
    receive: (m) => connection.bridge.receive(m),
  };
  /** The watch channel, only when the caller enabled watches. */
  const watch: Lane | null = w
    ? {
        watch: true,
        count: WATCH_COUNTS,
        channel: null,
        ids: 0,
        dropped: null,
        up: () => connection.bridge.watches?.channelUp(),
        down: () => connection.bridge.watches?.channelDown(),
        receive: (m) => connection.bridge.watches?.receive(m),
      }
    : null;

  const connection: WorkbookConnection = bindWorkbookConnection({
    edits: host.edits,
    handle: host.handle,
    generation: host.handle.generation,
    revision: host.revision,
    summary: host.summary,
    sheets: host.sheets,
    mode: host.mode,
    grant: host.grant,
    send: (m) => enqueue(editor, m),
    disconnect: () => closeChannel(editor, 'disconnect'),
    scheduler: timers,
    ...(w && watch
      ? {
          watches: {
            audit: w.audit,
            send: (m: WatchHostMessage) => enqueue(watch, m),
            disconnect: () => closeChannel(watch, 'disconnect'),
            limits: watchLimits,
          },
        }
      : {}),
  });
  // No channel before the first `POST /channel`: the bridge sends nothing until then. The watch
  // endpoint starts without a channel.
  connection.bridge.channelDown();

  function enqueue(lane: Lane, m: BridgeHostMessage | WatchHostMessage): void {
    const ch = lane.channel;
    if (!ch) return;
    const text = JSON.stringify({ seq: ch.outSeq + 1, message: m });
    const bytes = Buffer.byteLength(text);
    if (
      POLL_BASE_BYTES + bytes > limits.maxReplyBytes ||
      ch.outbox.length >= limits.maxOutboxMessages ||
      ch.outBytes + bytes > limits.maxOutboxBytes
    ) {
      // A reader that does not keep up: drop the channel; the client opens a new one.
      c[lane.count.overflows] += 1;
      closeChannel(lane, 'overflow');
      return;
    }
    ch.outSeq += 1;
    ch.outbox.push({ seq: ch.outSeq, text, bytes });
    ch.outBytes += bytes;
    if (ch.waiter) answerPoll(lane, ch);
  }

  function closeChannel(lane: Lane, why: string): void {
    const ch = lane.channel;
    if (!ch) return;
    lane.channel = null;
    c[lane.count.closed] += 1;
    const code = why === 'overflow' ? 'overflow' : 'channel-closed';
    lane.dropped = { id: ch.id, code };
    if (ch.idle !== undefined) timers.clearTimeout(ch.idle);
    ch.idle = undefined;
    // The waiter goes before its answer: the answer can close the response at once, and its
    // close handler must find no waiter to watch again.
    const waiter = ch.waiter;
    ch.waiter = null;
    if (waiter) {
      timers.clearTimeout(waiter.timer);
      reply(waiter.res, 410, { ok: false, code });
    }
    if (!detached && !closed) lane.down();
  }

  function watchIdle(lane: Lane, ch: Channel): void {
    if (ch.idle !== undefined) timers.clearTimeout(ch.idle);
    ch.idle = timers.setTimeout(() => {
      if (lane.channel !== ch || ch.waiter) return;
      c[lane.count.idle] += 1;
      closeChannel(lane, 'idle');
    }, limits.idleMs);
  }

  /** Answers the waiting poll with the outbox, within the reply bound. */
  function answerPoll(lane: Lane, ch: Channel): void {
    const waiter = ch.waiter;
    if (!waiter) return;
    ch.waiter = null;
    timers.clearTimeout(waiter.timer);
    const parts: string[] = [];
    let size = POLL_BASE_BYTES;
    for (const item of ch.outbox) {
      const bytes = item.bytes + (parts.length ? 1 : 0);
      if (size + bytes > limits.maxReplyBytes) break;
      parts.push(item.text);
      size += bytes;
    }
    c[lane.count.delivered] += parts.length;
    send(waiter.res, 200, 'application/json', `{"ok":true,"messages":[${parts.join(',')}]}`);
    watchIdle(lane, ch);
  }

  // ---- HTTP -----------------------------------------------------------------------------------

  function handle(req: IncomingMessage, res: ServerResponse): void {
    c.requests += 1;
    void route(req, res).catch((error: unknown) => {
      const status = error instanceof Refusal ? error.status : 500;
      const code = error instanceof Refusal ? error.code : 'host-failed';
      c.refused += 1;
      if (!res.headersSent) reply(res, status, { ok: false, code });
      else res.destroy();
    });
  }

  function headers(extra: Record<string, string | number> = {}): Record<string, string | number> {
    return {
      'access-control-allow-origin': origin,
      'access-control-expose-headers': `${DIGEST_HEADER}, ${CALCULATION_HEADER}, content-length`,
      vary: 'Origin',
      'cache-control': 'no-store',
      'x-content-type-options': 'nosniff',
      ...extra,
    };
  }

  function send(res: ServerResponse, status: number, type: string, body: string | Uint8Array) {
    if (res.headersSent || res.destroyed) return;
    const data = typeof body === 'string' ? Buffer.from(body) : body;
    res.writeHead(status, headers({ 'content-type': type, 'content-length': data.byteLength }));
    res.end(data);
  }

  function reply(res: ServerResponse, status: number, body: object): void {
    send(res, status, 'application/json', JSON.stringify(body));
  }

  /** The request body, at most `max` bytes; more refuses the request. */
  function body(req: IncomingMessage, max: number): Promise<Buffer> {
    const declared = Number(req.headers['content-length'] ?? 0);
    if (!Number.isSafeInteger(declared) || declared > max)
      return Promise.reject(new Refusal(413, 'too-large'));
    return new Promise((resolve, reject) => {
      const parts: Buffer[] = [];
      let size = 0;
      req.on('data', (chunk: Buffer) => {
        size += chunk.byteLength;
        if (size > max) {
          req.removeAllListeners('data');
          req.resume();
          reject(new Refusal(413, 'too-large'));
          return;
        }
        parts.push(chunk);
      });
      req.on('end', () => resolve(Buffer.concat(parts, size)));
      req.on('error', () => reject(new Refusal(400, 'body-failed')));
    });
  }

  async function json(req: IncomingMessage, max: number): Promise<unknown> {
    if (!String(req.headers['content-type'] ?? '').startsWith('application/json'))
      throw new Refusal(415, 'content-type');
    const raw = await body(req, max);
    try {
      return JSON.parse(raw.toString('utf8')) as unknown;
    } catch {
      throw new Refusal(400, 'malformed');
    }
  }

  function checkSecret(req: IncomingMessage): void {
    const given = req.headers[SECRET_HEADER];
    if (secret === null || typeof given !== 'string' || given.length !== secret.length * 2)
      throw new Refusal(401, 'unattached');
    const g = Buffer.from(given, 'hex');
    if (g.length !== secret.length || !timingSafeEqual(g, secret))
      throw new Refusal(401, 'unattached');
    if (detached) throw new Refusal(410, 'detached');
  }

  function channelOf(lane: Lane, url: URL): Channel {
    const id = Number(url.searchParams.get('channel'));
    const ch = lane.channel;
    if (!ch || ch.id !== id)
      throw new Refusal(410, lane.dropped?.id === id ? lane.dropped.code : 'channel-closed');
    return ch;
  }

  /** The watch channel kind, or an unknown route when the caller did not enable watches. */
  function watchLane(): Lane {
    if (!watch) throw new Refusal(404, 'route');
    return watch;
  }

  /** A new channel of `lane`: the older one closes first, and its poll is answered. */
  function openChannel(lane: Lane, req: IncomingMessage, res: ServerResponse): void {
    if (req.method !== 'POST') throw new Refusal(405, 'method');
    checkSecret(req);
    closeChannel(lane, 'replaced');
    lane.ids += 1;
    c[lane.count.channels] += 1;
    const ch: Channel = {
      id: lane.ids,
      lastSend: 0,
      sending: false,
      outSeq: 0,
      outbox: [],
      outBytes: 0,
      waiter: null,
      idle: undefined,
    };
    lane.channel = ch;
    lane.up();
    // The greeting can exceed the remaining queue space and close this
    // channel synchronously. A replaced channel owns no timer.
    if (lane.channel === ch) watchIdle(lane, ch);
    reply(res, 200, { ok: true, channel: ch.id });
  }

  /** One client message on `lane`, in sequence. A message of the other channel kind is refused. */
  async function sendOn(lane: Lane, req: IncomingMessage, res: ServerResponse, url: URL) {
    if (req.method !== 'POST') throw new Refusal(405, 'method');
    checkSecret(req);
    const ch = channelOf(lane, url);
    const seq = seqOf(url, 'seq');
    if (seq === ch.lastSend && seq > 0) {
      // The same send again, after a lost answer: it was taken once.
      await body(req, limits.maxBodyBytes);
      c[lane.count.duplicates] += 1;
      return reply(res, 200, { ok: true, duplicate: true });
    }
    if (ch.sending || seq !== ch.lastSend + 1) throw new Refusal(409, 'sequence');
    ch.sending = true;
    try {
      const message = await json(req, limits.maxBodyBytes);
      const kind = kindOf(message);
      const watchKind = (WATCH_CLIENT_KINDS as readonly string[]).includes(kind ?? '');
      // A watch frame is never an editor message, and the watch channel takes watch frames only.
      if (lane.watch ? !watchKind : isWatchKind(kind)) throw new Refusal(400, 'lane');
      if (lane.channel !== ch) throw new Refusal(410, 'channel-closed');
      ch.lastSend = seq;
      c[lane.count.sends] += 1;
      lane.receive(message);
    } finally {
      ch.sending = false;
    }
    return reply(res, 200, { ok: true });
  }

  /** The long poll of `lane`: `after` acknowledges every earlier message. */
  function receiveOn(lane: Lane, req: IncomingMessage, res: ServerResponse, url: URL): void {
    if (req.method === 'POST') throw new Refusal(405, 'method');
    checkSecret(req);
    const ch = channelOf(lane, url);
    const after = seqOf(url, 'after');
    if (after > ch.outSeq) throw new Refusal(409, 'sequence');
    c[lane.count.polls] += 1;
    // Everything up to `after` reached the client.
    while (ch.outbox.length > 0 && ch.outbox[0]!.seq <= after)
      ch.outBytes -= ch.outbox.shift()!.bytes;
    // A newer poll answers the older one, which goes first (see `closeChannel`).
    const older = ch.waiter;
    ch.waiter = null;
    if (older) {
      timers.clearTimeout(older.timer);
      reply(older.res, 200, { ok: true, messages: [] });
    }
    if (ch.idle !== undefined) timers.clearTimeout(ch.idle);
    ch.idle = undefined;
    const timer = timers.setTimeout(() => {
      if (ch.waiter?.res !== res) return;
      ch.waiter = null;
      reply(res, 200, { ok: true, messages: [] });
      watchIdle(lane, ch);
    }, limits.pollMs);
    ch.waiter = { res, timer };
    res.on('close', () => {
      if (ch.waiter?.res !== res) return;
      timers.clearTimeout(timer);
      ch.waiter = null;
      watchIdle(lane, ch);
    });
    if (ch.outbox.length > 0) answerPoll(lane, ch);
  }

  function seqOf(url: URL, name: string): number {
    const n = Number(url.searchParams.get(name));
    if (!Number.isSafeInteger(n) || n < 0) throw new Refusal(400, 'malformed');
    return n;
  }

  async function route(req: IncomingMessage, res: ServerResponse): Promise<void> {
    if (closed) throw new Refusal(503, 'closed');
    // DNS rebinding and other pages: the exact host and the exact origin, on every request.
    if (req.headers.host !== expectedHost) throw new Refusal(421, 'host');
    if (req.headers.origin !== origin) throw new Refusal(403, 'origin');
    const url = new URL(req.url ?? '/', `http://${expectedHost}`);
    if (req.method === 'OPTIONS') {
      res.writeHead(
        204,
        headers({
          'access-control-allow-methods': 'GET, POST',
          'access-control-allow-headers': `content-type, ${SECRET_HEADER}`,
          'access-control-max-age': 60,
          'content-length': 0,
        })
      );
      res.end();
      return;
    }
    const post = req.method === 'POST';
    if (!post && req.method !== 'GET') throw new Refusal(405, 'method');
    switch (url.pathname) {
      case ROUTES.attach: {
        if (!post) throw new Refusal(405, 'method');
        if (attached) throw new Refusal(409, 'attached');
        attached = true;
        c.attaches += 1;
        secret = randomBytes(32);
        return reply(res, 200, {
          ok: true,
          secret: secret.toString('hex'),
          sha256: digest,
          bytes: pristine.byteLength,
        });
      }
      case ROUTES.workbook:
        if (post) throw new Refusal(405, 'method');
        checkSecret(req);
        res.writeHead(
          200,
          headers({
            'content-type': XLSX_TYPE,
            'content-length': pristine.byteLength,
            [DIGEST_HEADER]: digest,
          })
        );
        res.end(Buffer.from(pristine));
        return;
      case ROUTES.channel:
        return openChannel(editor, req, res);
      case ROUTES.send:
        return sendOn(editor, req, res, url);
      case ROUTES.receive:
        return receiveOn(editor, req, res, url);
      case ROUTES.watchChannel:
        return openChannel(watchLane(), req, res);
      case ROUTES.watchSend:
        return sendOn(watchLane(), req, res, url);
      case ROUTES.watchReceive:
        return receiveOn(watchLane(), req, res, url);
      case ROUTES.save:
        if (!post) throw new Refusal(405, 'method');
        checkSecret(req);
        return deliver(req, res);
      case ROUTES.detach:
        if (!post) throw new Refusal(405, 'method');
        checkSecret(req);
        detached = true;
        res.once('finish', () => o.onDetach?.());
        closeChannel(editor, 'detach');
        if (watch) closeChannel(watch, 'detach');
        connection.dispose();
        // A save in progress ends with the session: its response stays short.
        for (const abort of saves) abort.abort();
        return reply(res, 200, { ok: true });
      default:
        throw new Refusal(404, 'route');
    }
  }

  async function deliver(req: IncomingMessage, res: ServerResponse) {
    if (deliveries.size) throw new Refusal(409, 'busy');
    const pending = save(req, res);
    deliveries.add(pending);
    try {
      await pending;
    } finally {
      deliveries.delete(pending);
    }
  }

  async function save(req: IncomingMessage, res: ServerResponse): Promise<void> {
    const raw = await json(req, 1024);
    const { revision, kind } = (raw ?? {}) as { revision?: unknown; kind?: unknown };
    if (!Number.isSafeInteger(revision) || (revision as number) < 1)
      throw new Refusal(400, 'malformed');
    if (!SAVE_KINDS.includes(kind as LoopbackSaveKind)) throw new Refusal(400, 'malformed');
    const grant = host.grant();
    if (typeof grant !== 'string' || grant.length === 0) throw new Refusal(403, 'unauthorized');
    if (detached || closed || res.destroyed) throw new Refusal(410, 'channel-closed');
    c.saves += 1;
    const abort = new AbortController();
    saves.add(abort);
    const stop = () => abort.abort();
    res.on('close', stop);
    try {
      const result = await host.edits.save(host.handle, grant, {
        kind,
        unattended: false,
        revision,
        maxOutputBytes: limits.maxSaveBytes,
        signal: abort.signal,
      });
      if (!result.ok) {
        c.saveRefusals += 1;
        // The writer holds no result of the revision, also after a restart. Tell the client before
        // the reply: a report after a newer run would withdraw that result.
        if (result.failure === 'calculation-required')
          connection.bridge.observe({ revision: revision as number, generation: 0 });
        return reply(res, 409, {
          ok: false,
          code: String(result.failure),
          ...(result.offers ? { offers: [...result.offers] } : {}),
        });
      }
      const copy = result.value;
      try {
        const status = copy.status;
        if (
          status.revision !== revision ||
          !Number.isSafeInteger(status.bytes) ||
          status.bytes < 1 ||
          status.bytes > limits.maxSaveBytes ||
          !isDigest(status.sha256)
        ) {
          c.saveFaults += 1;
          return reply(res, 502, { ok: false, code: 'save-failed' });
        }
        res.writeHead(
          200,
          headers({
            'content-type': XLSX_TYPE,
            'content-length': status.bytes,
            'content-disposition': 'attachment; filename="workbook.xlsx"',
            [DIGEST_HEADER]: status.sha256,
            [CALCULATION_HEADER]:
              status.incomplete === null
                ? 'unchanged'
                : status.incomplete
                  ? 'incomplete'
                  : 'complete',
          })
        );
        const hash = createHash('sha256');
        // Keep the last byte back until the iterator confirms delivery.
        // A refusal after the last chunk must still produce a short response.
        let last: number | undefined;
        let written = 0;
        for await (const chunk of copy.chunks) {
          if (abort.signal.aborted) break;
          written += chunk.byteLength;
          if (written > status.bytes) break;
          hash.update(chunk);
          if (chunk.length === 0) continue;
          if (written === status.bytes) last = chunk.at(-1);
          const prefix = last === undefined ? chunk : chunk.subarray(0, -1);
          if (prefix.length && !res.write(prefix)) {
            // A closed socket never drains. Its close event and session shutdown
            // both abort this wait and release the iterator and the copy.
            await once(res, 'drain', { signal: abort.signal });
          }
        }
        if (
          abort.signal.aborted ||
          last === undefined ||
          written !== status.bytes ||
          hash.digest('hex') !== status.sha256
        ) {
          // No complete file: the browser sees a short body against `content-length`.
          c.saveFaults += 1;
          res.destroy();
          return;
        }
        c.savedBytes += written;
        res.end(Uint8Array.of(last));
      } catch {
        c.saveFaults += 1;
        res.destroy();
      } finally {
        await copy.release();
      }
    } finally {
      res.off('close', stop);
      saves.delete(abort);
    }
  }

  return {
    handle,
    counters: () => Object.freeze({ ...c }),
    async close() {
      if (closed) return;
      closeChannel(editor, 'close');
      if (watch) closeChannel(watch, 'close');
      closed = true;
      connection.dispose();
      for (const abort of saves) abort.abort();
      await Promise.allSettled(deliveries);
    },
  };
}
