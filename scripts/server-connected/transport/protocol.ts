/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The loopback wire of the connected example (server task 5.1): routes, headers, bounds and the
 * typed shapes that the host server (`host-server.ts`) and the browser transport
 * (`browser-transport.ts`) share. No runtime dependency, so both sides import it.
 *
 * - One local demo session. `POST /attach` succeeds once and gives a random connection secret,
 *   which every later request carries in `X-Connection-Secret`. The secret is a channel
 *   capability for this loopback demo, never an authority grant: the host keeps the grant.
 * - A channel carries the client messages of the core connection contract in order: each `send`
 *   names the channel and the next sequence number; a repeat of the last number is a retry and is
 *   ignored. Host messages wait in a bounded outbox, and a long poll takes them; a poll names the
 *   last sequence that the client holds, which acknowledges every earlier one.
 * - A save streams the file of the session revision, with its length and SHA-256 digest.
 * - Watches, only when the host enables them: a separate channel of the same attach, with the same
 *   secret, sequences, bounds and long poll, for the watch messages of the bridge's audit
 *   endpoint (`watch`, `unwatch`, `watch-ack`, `watch-resync` in; `watch-*` out). Each side
 *   refuses a watch message on the editor channel and an editor message on the watch channel. A
 *   host without watches answers the watch routes as unknown routes (404, code `route`).
 */

export const ROUTES = Object.freeze({
  attach: '/attach',
  workbook: '/workbook',
  channel: '/channel',
  send: '/send',
  receive: '/receive',
  save: '/save',
  detach: '/detach',
  watchChannel: '/watch-channel',
  watchSend: '/watch-send',
  watchReceive: '/watch-receive',
});

/** The kinds of the client's watch messages: the only kinds of the watch channel. */
export const WATCH_CLIENT_KINDS = ['watch', 'unwatch', 'watch-ack', 'watch-resync'] as const;
/** The kinds of the host's watch messages: the only kinds that the watch poll hands on. */
export const WATCH_HOST_KINDS = [
  'watch-ready',
  'watch-page',
  'watch-stale',
  'watch-refused',
  'watch-removed',
  'watch-denied',
  'watch-closed',
] as const;

/** The `kind` of a message, when it is an own string property of a plain record. */
export function kindOf(message: unknown): string | null {
  if (typeof message !== 'object' || message === null || Array.isArray(message)) return null;
  const d = Object.getOwnPropertyDescriptor(message, 'kind');
  return d && 'value' in d && typeof d.value === 'string' ? d.value : null;
}

/** Whether a message belongs on the watch channel: `unwatch`, or a kind that starts with `watch`. */
export const isWatchKind = (kind: string | null): boolean =>
  kind !== null && (kind === 'unwatch' || kind.startsWith('watch'));

export const SECRET_HEADER = 'x-connection-secret';
/** x:calcPr/@calcCompleted (ECMA-376 Part 1, 18.2.2, CT_CalcPr).
 * An unchanged package keeps its original flags. */
export const CALCULATION_HEADER = 'x-workbook-calculation';
export type CopyCalculation = 'unchanged' | 'complete' | 'incomplete';

export const DIGEST_HEADER = 'x-content-sha256';
export const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/** The bounds of the loopback wire. A host may only lower them. */
export interface LoopbackLimits {
  /** Bytes of one request body: one client message, as JSON text. */
  readonly maxBodyBytes: number;
  /** Host messages waiting for a poll, and their bytes. More closes the channel. */
  readonly maxOutboxMessages: number;
  readonly maxOutboxBytes: number;
  /** Bytes of one poll answer: the rest waits for the next poll. */
  readonly maxReplyBytes: number;
  /** How long a poll waits for a message, in milliseconds. */
  readonly pollMs: number;
  /** A channel with no poll for this long is closed, in milliseconds. */
  readonly idleMs: number;
  /** Bytes of one saved file. */
  readonly maxSaveBytes: number;
}

const KiB = 1024;
const MiB = 1024 * KiB;

export const DEFAULT_LOOPBACK_LIMITS: LoopbackLimits = Object.freeze({
  // A command is at most 256 KiB as the client measures it; JSON text can escape more.
  maxBodyBytes: 1 * MiB,
  maxOutboxMessages: 64,
  // Four pages of 256 KiB in flight, and the small messages beside them.
  maxOutboxBytes: 2 * MiB,
  maxReplyBytes: 2 * MiB,
  pollMs: 15_000,
  idleMs: 30_000,
  maxSaveBytes: 64 * MiB,
});

// JSON punctuation of a successful (possibly empty) poll, in ASCII bytes.
export const POLL_BASE_BYTES = '{"ok":true,"messages":[]}'.length;

/** Validated limits: each may only be lowered, to a positive integer. */
export function loopbackLimits(overrides: Partial<LoopbackLimits> = {}): LoopbackLimits {
  const out: Record<string, number> = { ...DEFAULT_LOOPBACK_LIMITS };
  for (const key of Object.keys(overrides)) {
    if (!Object.hasOwn(DEFAULT_LOOPBACK_LIMITS, key)) throw new RangeError('loopback limits');
    const v = overrides[key as keyof LoopbackLimits];
    const max = DEFAULT_LOOPBACK_LIMITS[key as keyof LoopbackLimits];
    if (!Number.isSafeInteger(v) || (v as number) < 1 || (v as number) > max)
      throw new RangeError('loopback limits');
    out[key] = v as number;
  }
  if (out.maxReplyBytes! < POLL_BASE_BYTES) throw new RangeError('connected reply');
  return Object.freeze(out as unknown as LoopbackLimits);
}

/** The answer of `POST /attach`. */
export interface AttachReply {
  readonly ok: true;
  readonly secret: string;
  /** The SHA-256 digest of the pristine workbook, 64 lowercase hexadecimal characters. */
  readonly sha256: string;
  readonly bytes: number;
}

/** The answer of `POST /channel`. */
export interface ChannelReply {
  readonly ok: true;
  readonly channel: number;
}

/** One host message of a poll answer. */
export interface Delivery {
  readonly seq: number;
  readonly message: unknown;
}

/** The answer of `GET /receive`. */
export interface ReceiveReply {
  readonly ok: true;
  readonly messages: readonly Delivery[];
}

/** The kinds of save that a client may ask for: the facade's `SaveKind`. */
export const SAVE_KINDS = ['plain', 'stale-save', 'calculate-and-save'] as const;
export type LoopbackSaveKind = (typeof SAVE_KINDS)[number];

/** The body of `POST /save`. */
export interface SaveBody {
  readonly revision: number;
  readonly kind: LoopbackSaveKind;
}

/** A refusal of any route: a fixed code, never a text of the host or of a file. */
export interface WireRefusal {
  readonly ok: false;
  readonly code: string;
  /** Save only: the actions that the refusal offers, such as for `calculation-required`. */
  readonly offers?: readonly string[];
}

export const isDigest = (v: unknown): v is string =>
  typeof v === 'string' && /^[0-9a-f]{64}$/.test(v);
