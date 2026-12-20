/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The worker capsule: the worker side of the supervisor (design section 6). It runs inside the
 * isolated worker, after the release barrier, over the byte link that the gate gives to the
 * payload. It holds one transport responder and dispatches each validated command to a bounded
 * handler. Workbook concerns stay in the injected handlers: trusted callbacks (`compute`,
 * `checkpoint`, `restore`) and the typed workbook handlers (`open`, `view`) of
 * `workbook/handlers.ts`. The capsule parses no workbook bytes itself.
 *
 * Each transport request pairs with one executor operation of the same ordinal and attempt. The
 * capsule runs a command only when both exist, and it settles the operation only after the reply
 * exchange settled, so the CPU of the reply stays with its operation. A table of waiting halves
 * is bounded by the open exchange limit.
 *
 * Cancellation: a transport cancel (through the guarded `onCancel`) and the operation signal of
 * the gate both abort the handler's own signal. The capsule then acknowledges the transport
 * cancellation, waits until the exchange settled, and rejects the operation, so the gate reports
 * it as cancelled only after its last frame left.
 */
import { InFlightBudget } from '../transport/budget';
import type { TransportClock } from '../transport/clock';
import { createTransportConnection } from '../transport/connection';
import type { ConnectionRefusal, TransportConnection } from '../transport/connection-parts';
import type { IncomingRequest } from '../transport/exchange';
import { collectBody, type IncomingBody } from '../transport/incoming';
import { connectionReservationBytes, type TransportLimits } from '../transport/limits';
import type { ByteLink } from '../transport/link';
import type { OutgoingBody } from '../transport/outgoing';
import type { CloseRecord } from '../transport/types';
import { type ReplyReason, type Result, isCount, saturatingAdd } from './codes';
import {
  type CommandMetadata,
  decodeRequest,
  encodeReply,
  validateCommandMetadata,
} from './metadata';

/** Operation result codes that the capsule resolves with. Failures reject instead. */
export const OPERATION_OK = 0;
export const OPERATION_REFUSED = 1;

export interface CheckpointBody {
  /** The logical edit revision that the checkpoint holds. */
  readonly revision: number;
  /** The revision from which the retained journal replays. At most `revision`. */
  readonly replayBoundary: number;
  /** The checkpoint bytes. A source that yields more than `maxBytes` fails the reply. */
  readonly body: OutgoingBody;
}

/** The answer of a workbook handler: the exact reply bytes, or a typed refusal. */
export type HandlerReply =
  | { readonly ok: true; readonly bytes: Uint8Array }
  | { readonly ok: false; readonly reason: 'invalid' | 'too-large' };

/** A saved file can exceed the reply buffer. The transport pulls bounded pages. */
export type SaveHandlerReply =
  | { readonly ok: true; readonly body: OutgoingBody }
  | { readonly ok: false; readonly reason: 'invalid' | 'too-large' };

/** The context of a workbook handler. `limitBytes` is the reply bound of the request. */
export interface WorkbookHandlerContext {
  readonly revision: number;
  readonly body: IncomingBody;
  readonly signal: AbortSignal;
  readonly limitBytes: number;
}

/** Trusted application callbacks. Each one is optional: a missing one refuses as `unsupported`. */
export interface CapsuleHandlers {
  compute?(context: { readonly revision: number; readonly signal: AbortSignal }): unknown;
  checkpoint?(context: {
    readonly signal: AbortSignal;
    readonly limitBytes: number;
  }): CheckpointBody | Promise<CheckpointBody>;
  restore?(context: {
    readonly revision: number;
    readonly body: IncomingBody;
    readonly signal: AbortSignal;
  }): unknown;
  /** Opens the framed stored input. Replies with the fixed open summary. */
  open?(context: WorkbookHandlerContext): HandlerReply | Promise<HandlerReply>;
  /** Reads one bounded page of stored values for one fixed query. */
  view?(context: WorkbookHandlerContext): HandlerReply | Promise<HandlerReply>;
  /** Prepares one typed edit. It must not be visible until its journal frame is durable. */
  write?(context: WorkbookHandlerContext): HandlerReply | Promise<HandlerReply>;
  /** Releases a prepared edit after the supervisor has synchronized its journal record. */
  confirm?(context: WorkbookHandlerContext): HandlerReply | Promise<HandlerReply>;
  /**
   * Calculates one command at its pinned revision and replies with one fixed calculation reply.
   * A refusal of the calculation travels in that reply; `invalid` and `too-large` are for faults
   * of the transport body only.
   */
  calculate?(context: WorkbookHandlerContext): HandlerReply | Promise<HandlerReply>;
  /** Serializes a workbook copy without a change to the live store or history. */
  save?(context: WorkbookHandlerContext): SaveHandlerReply | Promise<SaveHandlerReply>;
}

/** One executor operation, as the gate gives it to the payload. */
export interface CapsuleOperation {
  readonly job: number;
  readonly attempt: number;
  readonly signal: AbortSignal;
  /** Confirms a phase to the executor, when the gate offers it. */
  readonly phase?: (phase: 'working' | 'finishing') => void;
}

export interface CapsuleOptions {
  readonly link: ByteLink;
  /** Must equal the supervisor's limits: the hello fingerprint refuses a mismatch. */
  readonly limits: TransportLimits;
  readonly clock: TransportClock;
  readonly handlers: CapsuleHandlers;
  /** The largest echo body. Defaults to the edit channel bound. */
  readonly echoMaxBytes?: number;
}

export interface CapsuleCounters {
  readonly requests: number;
  readonly operations: number;
  readonly paired: number;
  readonly completed: number;
  readonly refused: number;
  readonly failed: number;
  readonly cancelled: number;
  readonly unpaired: number;
  readonly echoBytes: number;
}

export interface Capsule {
  /** Pass to the gate's operation handler. Resolves with a result code, or rejects. */
  operation(op: CapsuleOperation): Promise<number>;
  close(): void;
  counters(): CapsuleCounters;
  readonly closed: Promise<CloseRecord>;
}

interface Waiting {
  request?: IncomingRequest;
  meta?: CommandMetadata;
  op?: CapsuleOperation;
  resolve?: (code: number) => void;
  reject?: (error: Error) => void;
  /** Removes the abort listener of a waiting operation: at pairing, at its end, or at close. */
  detach?: () => void;
}

class CapsuleState implements Capsule {
  readonly #handlers: CapsuleHandlers;
  readonly #echoMax: number;
  readonly #maxWaiting: number;
  readonly #waiting = new Map<string, Waiting>();
  #connection: TransportConnection | null = null;
  #closed = false;
  readonly #c = {
    requests: 0,
    operations: 0,
    paired: 0,
    completed: 0,
    refused: 0,
    failed: 0,
    cancelled: 0,
    unpaired: 0,
    echoBytes: 0,
  };
  closed!: Promise<CloseRecord>;

  constructor(options: CapsuleOptions) {
    this.#handlers = options.handlers;
    this.#echoMax = Math.min(
      options.echoMaxBytes ?? options.limits.channels.edit.maxBodyBytes,
      options.limits.channels.edit.maxBodyBytes
    );
    this.#maxWaiting = options.limits.maxOpenExchanges;
  }

  attach(connection: TransportConnection): void {
    this.#connection = connection;
    this.closed = connection.closed;
    void connection.closed.then(() => this.#shutdown());
  }

  onRequest(request: IncomingRequest): void {
    this.#c.requests++;
    const meta = decodeRequest(request.metadata);
    if (meta === undefined || this.#closed) {
      request.refuse('refused');
      return;
    }
    const key = `${meta.op}:${meta.attempt}`;
    const entry = this.#waiting.get(key);
    if (entry !== undefined) {
      if (entry.request !== undefined) {
        request.refuse('refused');
        return;
      }
      entry.request = request;
      entry.meta = meta;
      this.#pair(key, entry);
      return;
    }
    if (this.#waiting.size >= this.#maxWaiting) {
      this.#c.unpaired++;
      request.refuse('refused');
      return;
    }
    const waiting: Waiting = { request, meta };
    this.#waiting.set(key, waiting);
    request.onCancel(() => {
      if (this.#waiting.get(key) === waiting && waiting.op === undefined) {
        this.#waiting.delete(key);
        this.#c.unpaired++;
        request.acknowledgeCancel();
      }
    });
  }

  operation(op: CapsuleOperation): Promise<number> {
    this.#c.operations++;
    return new Promise<number>((resolve, reject) => {
      if (this.#closed) return reject(new Error('capsule closed'));
      const key = `${op.job}:${op.attempt}`;
      const entry = this.#waiting.get(key);
      if (entry !== undefined) {
        if (entry.op !== undefined) return reject(new Error('duplicate operation'));
        Object.assign(entry, { op, resolve, reject });
        this.#pair(key, entry);
        return;
      }
      if (this.#waiting.size >= this.#maxWaiting) return reject(new Error('operation table full'));
      const waiting: Waiting = { op, resolve, reject };
      this.#waiting.set(key, waiting);
      const onAbort = (): void => {
        waiting.detach?.();
        if (this.#waiting.get(key) === waiting && waiting.request === undefined) {
          this.#waiting.delete(key);
          this.#c.unpaired++;
          reject(new Error('cancelled'));
        }
      };
      if (op.signal.aborted) {
        onAbort();
        return;
      }
      op.signal.addEventListener('abort', onAbort, { once: true });
      waiting.detach = () => {
        waiting.detach = undefined;
        op.signal.removeEventListener('abort', onAbort);
      };
    });
  }

  #pair(key: string, entry: Waiting): void {
    this.#waiting.delete(key);
    // From here the run owns the operation signal: the waiting listener goes.
    entry.detach?.();
    const { request, meta, op, resolve, reject } = entry;
    if (request === undefined || meta === undefined || op === undefined) return;
    if (resolve === undefined || reject === undefined) return;
    this.#c.paired++;
    void this.#run(request, meta, op).then(
      async (code) => {
        await request.settled;
        if (code === 'cancelled') {
          this.#c.cancelled++;
          reject(new Error('cancelled'));
        } else if (code === 'failed') {
          this.#c.failed++;
          reject(new Error('failed'));
        } else {
          this.#c[code === OPERATION_OK ? 'completed' : 'refused']++;
          resolve(code);
        }
      },
      () => {
        this.#c.failed++;
        reject(new Error('failed'));
      }
    );
  }

  async #run(
    request: IncomingRequest,
    meta: CommandMetadata,
    op: CapsuleOperation
  ): Promise<number | 'failed' | 'cancelled'> {
    const abort = new AbortController();
    let running = true;
    // A late cancel or abort after the run ended reaches nothing.
    const stop = (): void => {
      if (running) abort.abort();
    };
    // `onCancel` guards its listener. The operation signal belongs to the gate: its listener is
    // removed when the run ends.
    request.onCancel(stop);
    op.signal.addEventListener('abort', stop, { once: true });
    if (request.signal.aborted || op.signal.aborted) abort.abort();
    const signal = abort.signal;
    const cancelled = (): 'cancelled' => {
      request.acknowledgeCancel();
      if (!request.signal.aborted) request.refuse('refused');
      return 'cancelled';
    };
    const refuse = (reason: ReplyReason): number => {
      reply(request, 'refused', reason);
      return OPERATION_REFUSED;
    };
    try {
      op.phase?.('working');
      if (signal.aborted) return cancelled();
      const handlers = this.#handlers;
      switch (meta.command) {
        case 'echo': {
          const read = await collectBody(request.body, this.#echoMax);
          if (signal.aborted) return cancelled();
          if (!read.ok) return read.reason === 'body-too-large' ? refuse('too-large') : cancelled();
          if (read.bytes.length > meta.replyMaxBytes) return refuse('too-large');
          this.#c.echoBytes = saturatingAdd(this.#c.echoBytes, read.bytes.length);
          op.phase?.('finishing');
          return reply(request, 'ok', 'none', 0, 0, {
            maxBytes: read.bytes.length,
            chunks: [read.bytes],
          });
        }
        case 'compute': {
          if (handlers.compute === undefined) return refuse('unsupported');
          await handlers.compute({ revision: meta.revision, signal });
          if (signal.aborted) return cancelled();
          op.phase?.('finishing');
          return reply(request, 'ok', 'none', meta.revision, 0);
        }
        case 'checkpoint': {
          if (handlers.checkpoint === undefined) return refuse('unsupported');
          const made = await handlers.checkpoint({ signal, limitBytes: meta.replyMaxBytes });
          if (signal.aborted) return cancelled();
          const bound = made.body instanceof Uint8Array ? made.body.length : made.body.maxBytes;
          if (!isCount(bound) || bound > meta.replyMaxBytes) return refuse('too-large');
          op.phase?.('finishing');
          return reply(request, 'ok', 'none', made.revision, made.replayBoundary, made.body);
        }
        case 'restore': {
          if (handlers.restore === undefined) return refuse('unsupported');
          await handlers.restore({ revision: meta.revision, body: request.body, signal });
          if (signal.aborted) return cancelled();
          op.phase?.('finishing');
          return reply(request, 'ok', 'none', meta.revision, 0);
        }
        case 'save': {
          if (!handlers.save) return refuse('unsupported');
          const made = await handlers.save({
            revision: meta.revision,
            body: request.body,
            signal,
            limitBytes: meta.replyMaxBytes,
          });
          if (signal.aborted) return cancelled();
          if (!made.ok) return refuse(made.reason === 'too-large' ? 'too-large' : 'invalid');
          const bound = made.body instanceof Uint8Array ? made.body.length : made.body.maxBytes;
          if (!isCount(bound) || bound > meta.replyMaxBytes) return refuse('too-large');
          op.phase?.('finishing');
          return reply(request, 'ok', 'none', meta.revision, 0, made.body);
        }
        case 'open':
        case 'write':
        case 'confirm':
        case 'view':
        case 'calculate': {
          const handler = handlers[meta.command];
          if (handler === undefined) return refuse('unsupported');
          const limitBytes = meta.replyMaxBytes;
          const made = await handler({
            revision: meta.revision,
            body: request.body,
            signal,
            limitBytes,
          });
          if (signal.aborted) return cancelled();
          if (!made.ok) return refuse(made.reason === 'too-large' ? 'too-large' : 'invalid');
          const bytes = made.bytes;
          if (!(bytes instanceof Uint8Array) || bytes.length > limitBytes)
            return refuse('too-large');
          op.phase?.('finishing');
          return reply(request, 'ok', 'none', meta.revision, 0, {
            maxBytes: bytes.length,
            chunks: [bytes],
          });
        }
      }
    } catch {
      if (signal.aborted) return cancelled();
      reply(request, 'failed', 'handler-failed');
      return 'failed';
    } finally {
      running = false;
      op.signal.removeEventListener('abort', stop);
    }
  }

  #shutdown(): void {
    this.#closed = true;
    for (const entry of this.#waiting.values()) {
      entry.detach?.();
      entry.reject?.(new Error('capsule closed'));
    }
    this.#waiting.clear();
  }

  close(): void {
    this.#shutdown();
    this.#connection?.close();
  }

  counters(): CapsuleCounters {
    return Object.freeze({ ...this.#c });
  }
}

/** Sends a reply. A reply that the transport refuses counts as a failure. */
function reply(
  request: IncomingRequest,
  status: 'ok' | 'refused' | 'failed',
  reason: ReplyReason,
  revision = 0,
  replayBoundary = 0,
  body?: OutgoingBody
): number {
  const metadata = encodeReply({ status, reason, revision, replayBoundary });
  if (metadata === undefined) {
    request.refuse('handler-failed');
    throw new Error('reply metadata');
  }
  const sent = request.respond(body === undefined ? { metadata } : { metadata, body });
  if (!sent.ok) throw new Error('reply refused');
  return status === 'ok' ? OPERATION_OK : OPERATION_REFUSED;
}

/** Starts the capsule over the gate's byte link. Call it once per worker. */
export function startCapsule(
  options: CapsuleOptions
): Result<Capsule, ConnectionRefusal | 'invalid-options'> {
  if (
    options === null ||
    typeof options !== 'object' ||
    typeof options.handlers !== 'object' ||
    options.handlers === null
  ) {
    return { ok: false, reason: 'invalid-options' };
  }
  const state = new CapsuleState(options);
  const connection = createTransportConnection({
    role: 'responder',
    link: options.link,
    limits: options.limits,
    budget: new InFlightBudget(connectionReservationBytes(options.limits)),
    clock: options.clock,
    validateMetadata: validateCommandMetadata,
    onRequest: (request) => state.onRequest(request),
  });
  if (!connection.ok) return connection;
  state.attach(connection.value);
  return { ok: true, value: state };
}
