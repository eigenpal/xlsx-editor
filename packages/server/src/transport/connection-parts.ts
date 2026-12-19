/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The public connection contract and the pure parts of the connection state machine: header
 * shape rules, timers and counters (design section 6, "Transport").
 */
import type { InFlightBudget } from './budget';
import type { TransportClock } from './clock';
import type {
  ExchangeState,
  IncomingRequest,
  OutgoingExchange,
  RequestInput,
  RequestRefusal,
} from './exchange';
import {
  CHANNEL_NAMES,
  CONTROL_PAYLOAD_MAX,
  type FrameHeader,
  OPEN_FIXED_BYTES,
  channelFromCode,
} from './frame';
import type { IncomingStream, PageRecord } from './incoming';
import type { TransportLimits } from './limits';
import type { ByteLink } from './link';
export { runCallback } from './callback';
import { type OutgoingBody, OutgoingStream } from './outgoing';
import type {
  ChannelName,
  CloseRecord,
  ConnectionCounters,
  ExchangeOutcome,
  ExchangeReason,
  ExchangeResult,
  MetadataValidator,
  Result,
  TransportRole,
} from './types';

export interface TransportConnectionOptions {
  readonly role: TransportRole;
  readonly link: ByteLink;
  /** Resolved limits. Both peers must use the same values, except the local timeouts. */
  readonly limits: TransportLimits;
  /** The in-flight budget that all connections of the process share. */
  readonly budget: InFlightBudget;
  readonly clock: TransportClock;
  readonly validateMetadata: MetadataValidator;
  /** Required for a responder. It receives each validated request. */
  /**
   * Required for a responder. It receives each validated request. A throw or a rejected
   * promise refuses the request with `handler-failed`; it never escapes.
   */
  readonly onRequest?: (request: IncomingRequest) => unknown;
  /** An observer of exchange outcomes. A throw or a rejection only counts a failure. */
  readonly onOutcome?: (outcome: ExchangeOutcome) => unknown;
  readonly onClose?: (record: CloseRecord) => unknown;
}

export type ConnectionRefusal = 'invalid-options' | 'invalid-size' | 'budget-exhausted';

export type ConnectionState = 'handshake' | 'open' | 'closing' | 'closed';

export interface TransportConnection {
  readonly role: TransportRole;
  readonly state: ConnectionState;
  /** Exchanges that hold a slot now, including requests that wait for credit. */
  readonly openExchanges: number;
  /** Starts an exchange. The initiator only. */
  request(input: RequestInput): Result<OutgoingExchange, RequestRefusal>;
  /** Closes in order: sends a close frame, ends every exchange and releases the reservation. */
  close(): void;
  counters(): ConnectionCounters;
  /** Resolves once the connection released its reservation. */
  readonly closed: Promise<CloseRecord>;
}

/** Pages leave in this order of channels. */
export const SEND_PRIORITY: readonly ChannelName[] = ['edit', 'job', 'diagnostic'];

export type Mutable<T> = { -readonly [K in keyof T]: T[K] };

/**
 * Checks the shape of a header before any payload byte: the kind, channel, exchange, sequence
 * and exact or maximum length that the kind allows. Nothing but a hello is valid before the
 * peer's hello. Credit, sequence and exchange state are checked after this.
 */
export function headerShapeValid(
  header: FrameHeader,
  limits: TransportLimits,
  peerHello: boolean
): boolean {
  if (!peerHello) {
    return (
      header.kind === 'hello' &&
      header.channel === 0 &&
      header.exchange === 0 &&
      header.seq === 0 &&
      header.length === CONTROL_PAYLOAD_MAX
    );
  }
  const connectionFrame = header.channel === 0 && header.exchange === 0 && header.seq === 0;
  const channel = channelFromCode(header.channel);
  if (header.kind === 'close') return connectionFrame && header.length === 1;
  if (header.kind === 'hello' || channel === undefined) return false;
  switch (header.kind) {
    case 'credit':
      return header.exchange === 0 && header.seq === 0 && header.length === 4;
    case 'cancel':
    case 'ack':
      return header.exchange > 0 && header.seq === 0 && header.length === 1;
    case 'end':
      return header.exchange > 0 && header.length === 0;
    case 'open':
      return (
        header.exchange > 0 &&
        header.seq === 0 &&
        header.length >= OPEN_FIXED_BYTES &&
        header.length <= OPEN_FIXED_BYTES + limits.maxMetadataBytes
      );
    case 'data':
      return (
        header.exchange > 0 &&
        header.seq > 0 &&
        header.length > 0 &&
        header.length <= limits.channels[channel].pageBytes
      );
  }
}

/** A one-shot timer on the transport clock. */
export class Timer {
  private cancel: (() => void) | null = null;
  private deadline = -1;

  constructor(
    private readonly clock: TransportClock,
    private readonly delayMs: number,
    private readonly run: () => void
  ) {}

  /** Arms from now. An armed timer keeps its deadline. */
  arm(): void {
    if (this.cancel !== null) return;
    this.armFrom(this.clock.now());
  }

  /** Arms for `startMs + delayMs`. It moves an armed timer only to a different deadline. */
  armFrom(startMs: number): void {
    const deadline = startMs + this.delayMs;
    if (this.cancel !== null && this.deadline === deadline) return;
    this.disarm();
    this.deadline = deadline;
    this.cancel = this.clock.schedule(Math.max(0, deadline - this.clock.now()), () => {
      this.cancel = null;
      this.deadline = -1;
      this.run();
    });
  }

  disarm(): void {
    const cancel = this.cancel;
    this.cancel = null;
    this.deadline = -1;
    cancel?.();
  }
}

export interface InboundChannel {
  /** Credits that the peer holds. */
  peerCredit: number;
  /** Credits to send at the next pump. */
  pendingGrant: number;
  /** Pages that arrived and that the consumer has not released, oldest first. */
  readonly held: PageRecord[];
  readonly consumerTimer: Timer;
}

export interface OutboundChannel {
  credit: number;
  /** Exchanges with an outgoing stream, in round-robin order. */
  readonly order: ExchangeState[];
  readonly creditTimer: Timer;
}

export function zeroCounters(reservedBytes: number): Mutable<ConnectionCounters> {
  return {
    framesSent: 0,
    framesReceived: 0,
    controlFramesSent: 0,
    pagesSent: 0,
    pagesReceived: 0,
    payloadBytesSent: 0,
    payloadBytesReceived: 0,
    creditsGranted: 0,
    creditsReceived: 0,
    exchangesOpened: 0,
    exchangesCompleted: 0,
    exchangesCancelled: 0,
    exchangesRefused: 0,
    exchangesClosed: 0,
    cancelsSent: 0,
    cancelsReceived: 0,
    cancelAcksSent: 0,
    cancelAcksReceived: 0,
    lateFrames: 0,
    droppedPages: 0,
    droppedBytes: 0,
    consumerBlockedCancels: 0,
    metadataRefusals: 0,
    localRefusals: 0,
    observerFailures: 0,
    handlerFailures: 0,
    bufferedBytes: 0,
    peakBufferedBytes: 0,
    unflushedBytes: 0,
    peakUnflushedBytes: 0,
    metadataBytes: 0,
    reservedBytes,
  };
}

/** `connection-closed` never crosses the link. */
export function asWireReason(reason: ExchangeReason): Exclude<ExchangeReason, 'connection-closed'> {
  return reason === 'connection-closed' ? 'cancelled' : reason;
}

/** Checks the shape of a request input: the fault that refuses it locally, or null. */
export function requestInputFault(
  input: RequestInput,
  limits: TransportLimits
): 'invalid-request' | 'metadata-too-large' | null {
  if (
    typeof input !== 'object' ||
    input === null ||
    !CHANNEL_NAMES.includes(input.channel) ||
    !(input.metadata instanceof Uint8Array) ||
    (input.ordinal !== undefined && (!Number.isSafeInteger(input.ordinal) || input.ordinal <= 0))
  ) {
    return 'invalid-request';
  }
  return input.metadata.length > limits.maxMetadataBytes ? 'metadata-too-large' : null;
}

/**
 * Classifies a checked data header against its exchange. An accepted or dropped page of a known
 * stream advances the stream sequence and byte count before its payload arrives, so a page out
 * of sequence or beyond the declared bound is refused before allocation.
 */
export function classifyDataPage(
  header: FrameHeader,
  channel: ChannelName,
  ex: ExchangeState | undefined,
  late: boolean
): 'accept' | 'drop' | 'violation' {
  if (ex === undefined) return late ? 'drop' : 'violation';
  const stream = ex.in;
  if (ex.channel !== channel) return 'violation';
  // A cancelling initiator drops the reply open frame, so its pages have no stream.
  if (stream === null && ex.phase === 'cancelling') return 'drop';
  if (stream === null || stream.ended) return 'violation';
  if (header.seq !== stream.nextSeq) return 'violation';
  if (header.length > stream.declaredMaxBytes - stream.admittedBytes) return 'violation';
  stream.admit(header.length);
  return stream.dropping || ex.phase === 'cancelling' ? 'drop' : 'accept';
}

/** Builds the inbound and outbound state of every channel. */
export function createChannels(
  limits: TransportLimits,
  clock: TransportClock,
  onConsumerStall: (channel: ChannelName) => void,
  onCreditStall: (channel: ChannelName) => void
): {
  readonly inbound: Record<ChannelName, InboundChannel>;
  readonly outbound: Record<ChannelName, OutboundChannel>;
} {
  const inbound = {} as Record<ChannelName, InboundChannel>;
  const outbound = {} as Record<ChannelName, OutboundChannel>;
  const blocked = limits.blockedReceiverMs;
  for (const channel of CHANNEL_NAMES) {
    inbound[channel] = {
      peerCredit: 0,
      pendingGrant: limits.channels[channel].windowPages,
      held: [],
      consumerTimer: new Timer(clock, blocked, () => onConsumerStall(channel)),
    };
    outbound[channel] = {
      credit: 0,
      order: [],
      creditTimer: new Timer(clock, blocked, () => onCreditStall(channel)),
    };
  }
  return { inbound, outbound };
}

/** Counts one terminal exchange by result. */
export function countResult(counts: Mutable<ConnectionCounters>, result: ExchangeResult): void {
  if (result === 'completed') counts.exchangesCompleted += 1;
  else if (result === 'cancelled') counts.exchangesCancelled += 1;
  else if (result === 'refused') counts.exchangesRefused += 1;
  else counts.exchangesClosed += 1;
}

/** A credited frame whose payload is still arriving, with the state that accepted its header. */
export interface PartialFrame {
  readonly charged: number;
  readonly ex: ExchangeState | null;
  readonly stream: IncomingStream | null;
}

/**
 * Checks again, at payload completion, that the exchange and stream that accepted the header
 * still take the payload. A refusal, cancellation, discard, reply or completion in between
 * makes it stale. A request open frame creates its exchange at completion, so it stays wanted.
 */
export function payloadStillWanted(
  header: FrameHeader,
  role: TransportRole,
  current: ExchangeState | undefined,
  partial: PartialFrame
): boolean {
  if (header.kind === 'open' && role === 'responder') return true;
  if (current === undefined || current !== partial.ex || current.phase !== 'open') return false;
  if (header.kind === 'open') return current.in === null;
  const stream = partial.stream;
  return stream !== null && current.in === stream && !stream.dropping;
}

/**
 * One deadline for each incomplete frame. Bytes within the frame do not extend it. A frame that
 * completes moves the deadline to the next incomplete frame.
 */
export class FrameDeadline {
  private mark = -1;
  private readonly timer: Timer;

  constructor(clock: TransportClock, delayMs: number, onStall: () => void) {
    this.timer = new Timer(clock, delayMs, () => {
      if (this.source?.midFrame === true && this.source.completed === this.mark) onStall();
    });
  }

  private source: { readonly midFrame: boolean; readonly completed: number } | null = null;

  update(decoder: { readonly midFrame: boolean; readonly completed: number }, live: boolean): void {
    this.source = decoder;
    if (!live || !decoder.midFrame) {
      this.disarm();
      return;
    }
    if (decoder.completed === this.mark) return;
    this.timer.disarm();
    this.mark = decoder.completed;
    this.timer.arm();
  }

  disarm(): void {
    this.timer.disarm();
    this.mark = -1;
  }
}

/** Checks a received open frame: the declared bound, then the required validator. */
export function openFault(
  limits: TransportLimits,
  validate: MetadataValidator,
  channel: ChannelName,
  direction: 'request' | 'reply',
  bound: number,
  metadata: Uint8Array
): 'body-too-large' | 'metadata-invalid' | null {
  if (bound > limits.channels[channel].maxBodyBytes) return 'body-too-large';
  try {
    return validate({ channel, direction, bytes: metadata }) === true ? null : 'metadata-invalid';
  } catch {
    return 'metadata-invalid';
  }
}

/** Builds an outgoing stream within the channel limits, or names the local refusal. */
export function buildOutgoing(
  limits: TransportLimits,
  channel: ChannelName,
  metadata: unknown,
  body: OutgoingBody | undefined
): OutgoingStream | 'invalid' | 'metadata-too-large' | 'body-too-large' {
  if (!(metadata instanceof Uint8Array)) return 'invalid';
  if (metadata.length > limits.maxMetadataBytes) return 'metadata-too-large';
  const channelLimits = limits.channels[channel];
  const stream = OutgoingStream.create(channel, metadata, body, channelLimits.pageBytes);
  if (stream === 'invalid-body') return 'invalid';
  return stream.maxBodyBytes > channelLimits.maxBodyBytes ? 'body-too-large' : stream;
}

/** True when a channel has a stream that cannot move without credit, and no credit. */
export function waitsForCredit(outbound: OutboundChannel): boolean {
  return outbound.credit === 0 && outbound.order.some((ex) => ex.out?.needsCredit() === true);
}

/** Arms the credit timer of each waiting channel and the consumer timer of each held page. */
export function updateChannelTimers(
  inbound: Record<ChannelName, InboundChannel>,
  outbound: Record<ChannelName, OutboundChannel>
): void {
  for (const channel of CHANNEL_NAMES) {
    if (waitsForCredit(outbound[channel])) outbound[channel].creditTimer.arm();
    else outbound[channel].creditTimer.disarm();
    // The deadline follows the oldest held page, so a release of a younger page cannot
    // extend it.
    const oldest = inbound[channel].held[0];
    if (oldest !== undefined) inbound[channel].consumerTimer.armFrom(oldest.arrivedAtMs);
    else inbound[channel].consumerTimer.disarm();
  }
}

/**
 * Runs a callback. On an exception it runs `fail`, and if `fail` throws too, `last`. No
 * exception escapes into the link or the event loop.
 */
export function runGuarded(run: () => void, fail: () => void, last: () => void): void {
  try {
    run();
  } catch {
    try {
      fail();
    } catch {
      last();
    }
  }
}
