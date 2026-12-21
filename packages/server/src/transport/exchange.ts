/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The public handles of one exchange and its internal state. An exchange is one request stream
 * from the initiator and at most one reply stream from the responder, on one channel.
 */
import { runCallback } from './callback';
import type { IncomingBody, IncomingStream } from './incoming';
import type { OutgoingBody, OutgoingStream } from './outgoing';
import type {
  ChannelName,
  ExchangeOutcome,
  ExchangeReason,
  ExchangeResult,
  Result,
  TransportRole,
} from './types';

/** A request from the initiator. */
export interface RequestInput {
  readonly channel: ChannelName;
  /** Opaque metadata, at most `maxMetadataBytes`. Keep it unchanged until the exchange settles. */
  readonly metadata: Uint8Array;
  readonly body?: OutgoingBody;
  /** A positive run-local ordinal for the outcome record. It never crosses the link. */
  readonly ordinal?: number;
}

export type RequestRefusal =
  | 'wrong-role'
  | 'not-open'
  | 'invalid-request'
  | 'metadata-too-large'
  | 'body-too-large'
  | 'exchange-limit'
  | 'exchange-ids-exhausted';

/** The initiator's handle of one exchange. */
export interface OutgoingExchange {
  /** The reply stream, or the reason that the exchange ended without one. */
  readonly reply: Promise<Result<IncomingBody, ExchangeReason>>;
  /** Resolves once, when the exchange releases every resource. */
  readonly settled: Promise<ExchangeOutcome>;
  /**
   * Cancels the exchange. A cancel frame overtakes queued pages. The responder must
   * acknowledge it within `cancelAckMs`, or the connection closes with `cancel-timeout`.
   * Returns false when the exchange already ended or is cancelling.
   */
  cancel(): boolean;
}

/** A reply from the responder. */
export interface ReplyInput {
  readonly metadata: Uint8Array;
  readonly body?: OutgoingBody;
}

export type RespondRefusal =
  | 'cancelled'
  | 'closed'
  | 'already-responded'
  | 'metadata-too-large'
  | 'body-too-large'
  | 'invalid-reply';

/** The responder's handle of one request. */
export interface IncomingRequest {
  /** The run-local exchange number. It authorizes nothing. */
  readonly exchange: number;
  readonly channel: ChannelName;
  /** Metadata that the validator accepted. */
  readonly metadata: Uint8Array;
  /** The upload stream. */
  readonly body: IncomingBody;
  /** Aborts when the initiator cancels or the exchange ends without completion. */
  /**
   * Aborts when the initiator cancels or the exchange ends without completion. The runtime
   * reports an exception from a `signal` listener as uncaught; `onCancel` guards its listeners.
   */
  readonly signal: AbortSignal;
  /**
   * Adds a guarded listener for the same event as `signal`. A listener that throws or returns a
   * rejected promise counts as a handler failure; it never escapes. Added after the event, it
   * runs at once.
   */
  onCancel(listener: () => unknown): void;
  /** Starts the reply. Unread upload pages are discarded. */
  respond(reply: ReplyInput): Result<void, RespondRefusal>;
  /** Refuses the request. After a cancellation, it acknowledges the cancellation instead. */
  refuse(reason?: 'refused' | 'handler-failed'): boolean;
  /** Confirms that the work stopped after a cancellation. Returns false without one. */
  acknowledgeCancel(): boolean;
  readonly settled: Promise<ExchangeOutcome>;
}

export type ExchangePhase = 'pending' | 'open' | 'cancelling' | 'done';

/** The internal state of one exchange. */
export class ExchangeState {
  id = 0;
  phase: ExchangePhase;
  out: OutgoingStream | null = null;
  in: IncomingStream | null = null;
  metadataCharge = 0;
  responded = false;
  cancelAtMs = -1;
  cancelReason: ExchangeReason = 'cancelled';
  droppedPages = 0;
  cancelTimer: (() => void) | null = null;
  abort: AbortController | null = null;
  /** Guarded cancellation listeners of a responder exchange. */
  readonly cancelListeners: (() => unknown)[] = [];
  readonly settled: Promise<ExchangeOutcome>;
  readonly reply: Promise<Result<IncomingBody, ExchangeReason>>;
  private settleResolve: (outcome: ExchangeOutcome) => void = () => undefined;
  private replyResolve: ((result: Result<IncomingBody, ExchangeReason>) => void) | null = null;

  constructor(
    readonly side: TransportRole,
    readonly channel: ChannelName,
    readonly ordinal: number,
    readonly openedAtMs: number
  ) {
    this.phase = side === 'initiator' ? 'pending' : 'open';
    this.settled = new Promise((resolve) => {
      this.settleResolve = resolve;
    });
    this.reply = new Promise((resolve) => {
      this.replyResolve = resolve;
    });
  }

  /** Aborts the signal, then runs and empties the guarded cancel listeners. */
  fireCancel(onFailure: () => void): void {
    this.abort?.abort();
    for (const listener of this.cancelListeners.splice(0)) runCallback(listener, onFailure);
  }

  /** Resolves the reply promise once. */
  resolveReply(result: Result<IncomingBody, ExchangeReason>): void {
    const resolve = this.replyResolve;
    this.replyResolve = null;
    resolve?.(result);
  }

  /** Builds the outcome record and resolves `settled`. */
  settle(
    result: ExchangeResult,
    reason: ExchangeReason | 'none',
    closeReason: ExchangeOutcome['closeReason'],
    endedAtMs: number
  ): ExchangeOutcome {
    const sent = { pages: this.out?.sentPages ?? 0, bytes: this.out?.sentBytes ?? 0 };
    const received = { pages: this.in?.receivedPages ?? 0, bytes: this.in?.receivedBytes ?? 0 };
    const request = this.side === 'initiator' ? sent : received;
    const reply = this.side === 'initiator' ? received : sent;
    const outcome: ExchangeOutcome = Object.freeze({
      exchange: this.id,
      ordinal: this.ordinal,
      side: this.side,
      channel: this.channel,
      result,
      reason,
      closeReason,
      requestPages: request.pages,
      requestBytes: request.bytes,
      replyPages: reply.pages,
      replyBytes: reply.bytes,
      droppedPages: this.droppedPages,
      openedAtMs: this.openedAtMs,
      endedAtMs,
      cancelAtMs: this.cancelAtMs,
    });
    this.settleResolve(outcome);
    return outcome;
  }
}

/** The connection operations behind a request handle. */
export interface RequestOps {
  respond(reply: ReplyInput): Result<void, RespondRefusal>;
  refuse(reason: 'refused' | 'handler-failed'): void;
  acknowledgeCancel(): void;
  onCancel(listener: () => unknown): void;
}

/** Builds the frozen responder handle of one validated request. */
export function requestHandle(
  ex: ExchangeState,
  stream: IncomingStream,
  abort: AbortController,
  ops: RequestOps
): IncomingRequest {
  return Object.freeze({
    exchange: ex.id,
    channel: ex.channel,
    metadata: stream.metadata,
    body: stream.facade(),
    signal: abort.signal,
    onCancel: (listener: () => unknown) => ops.onCancel(listener),
    respond: (reply: ReplyInput) => ops.respond(reply),
    refuse: (reason: 'refused' | 'handler-failed' = 'refused') => {
      if (ex.phase === 'done' || ex.out?.endQueued === true) return false;
      ops.refuse(reason === 'handler-failed' ? 'handler-failed' : 'refused');
      return true;
    },
    acknowledgeCancel: () => {
      if (ex.phase !== 'cancelling') return false;
      ops.acknowledgeCancel();
      return true;
    },
    settled: ex.settled,
  });
}
