/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * One bounded transport connection between a supervisor and a worker (design section 6,
 * "Transport"; server diagnostics, "Client and transport").
 *
 * - The connection reserves its worst-case share of the in-flight budget before it exists, and
 *   charges each frame and page inside it before it allocates or keeps the bytes.
 * - Each channel has a consumer credit window. A receiver credits a page only when its consumer
 *   releases one, so pages in flight never exceed the window.
 * - Control frames (hello, credit, cancel, acknowledgement, close) need no credit. They go to
 *   the link at once, ahead of every page that is not yet written. Pages go one at a time,
 *   edit before job before diagnostic.
 * - A peer that returns no credit or reads no bytes for `blockedReceiverMs` is disconnected. A
 *   local consumer that keeps a page for that time loses its exchange.
 * - A responder that does not acknowledge a cancellation within `cancelAckMs` closes the
 *   connection with `cancel-timeout`, so the owner can stop the worker.
 *
 * The transport never reads, keeps or logs payload or metadata content. It validates metadata
 * only through the required validator, and it never assembles a body.
 */
import type { BudgetReservation } from './budget';
import type { TransportClock } from './clock';
import {
  type ConnectionRefusal,
  type ConnectionState,
  type InboundChannel,
  type Mutable,
  type OutboundChannel,
  SEND_PRIORITY,
  Timer,
  type TransportConnection,
  type TransportConnectionOptions,
  FrameDeadline,
  type PartialFrame,
  asWireReason,
  buildOutgoing,
  classifyDataPage,
  openFault,
  payloadStillWanted,
  runCallback,
  runGuarded,
  updateChannelTimers,
  waitsForCredit,
  countResult,
  createChannels,
  headerShapeValid,
  requestInputFault,
  zeroCounters,
} from './connection-parts';
import {
  ExchangeState,
  requestHandle,
  type IncomingRequest,
  type OutgoingExchange,
  type ReplyInput,
  type RequestInput,
  type RequestRefusal,
  type RespondRefusal,
} from './exchange';
import {
  CHANNEL_NAMES,
  CLOSE_NORMAL,
  FrameDecoder,
  type FrameHeader,
  type FrameKindName,
  type HeaderFault,
  type HeaderVerdict,
  OPEN_FIXED_BYTES,
  U32_MAX,
  ackPayload,
  cancelPayload,
  channelCode,
  channelFromCode,
  creditPayload,
  decodeAck,
  decodeCancel,
  decodeCredit,
  decodeHello,
  decodeOpenBound,
  helloPayload,
  openPayload,
} from './frame';
import { IncomingStream, PageRecord } from './incoming';
import {
  connectionReservationBytes,
  controlFrameCap,
  limitsFingerprint,
  type TransportLimits,
} from './limits';
import type { ByteLink } from './link';
import type { OutgoingStream } from './outgoing';
import { FrameWriter } from './writer';
import type {
  ChannelName,
  CloseReason,
  CloseRecord,
  ConnectionCounters,
  ExchangeReason,
  ExchangeResult,
  Result,
  TransportRole,
} from './types';

/**
 * Creates a connection over a started-once byte link. It refuses without a validator, without a
 * request handler on a responder, or when the budget cannot hold its reservation.
 */
export function createTransportConnection(
  options: TransportConnectionOptions
): Result<TransportConnection, ConnectionRefusal> {
  if (
    (options.role !== 'initiator' && options.role !== 'responder') ||
    typeof options.validateMetadata !== 'function' ||
    (options.role === 'responder' && typeof options.onRequest !== 'function')
  ) {
    return { ok: false, reason: 'invalid-options' };
  }
  const reservation = options.budget.reserve(connectionReservationBytes(options.limits));
  if (!reservation.ok) return reservation;
  const connection = new Connection(options, reservation.value);
  connection.start();
  return { ok: true, value: connection };
}

class Connection implements TransportConnection {
  readonly role: TransportRole;
  private stateValue: ConnectionState = 'handshake';
  private readonly limits: TransportLimits;
  private readonly link: ByteLink;
  private readonly clock: TransportClock;
  private readonly decoder: FrameDecoder;
  private readonly counts: Mutable<ConnectionCounters>;
  private readonly inbound: Record<ChannelName, InboundChannel>;
  private readonly outbound: Record<ChannelName, OutboundChannel>;
  /** Exchanges that reached the link, by number. */
  private readonly exchanges = new Map<number, ExchangeState>();
  /** Every exchange that holds a slot. */
  private readonly active = new Set<ExchangeState>();
  private readonly controlCap: number;
  private readonly linkTimer: Timer;
  private readonly handshakeTimer: Timer;
  private readonly closeTimer: Timer;
  private nextExchange = 1;
  private highestPeerExchange = 0;
  private peerHello = false;
  private readonly writer: FrameWriter;
  private pumpQueued = false;
  private released = false;
  private closeRecord: CloseRecord | null = null;
  /**
   * The credited frame whose payload is still arriving: its charge and the exchange and stream
   * it was accepted for. Local code can end either before the payload completes.
   */
  private partial: PartialFrame | null = null;
  private readonly frameDeadline: FrameDeadline;
  private resolveClosed: (record: CloseRecord) => void = () => undefined;
  readonly closed: Promise<CloseRecord>;

  constructor(
    private readonly options: TransportConnectionOptions,
    private readonly reservation: BudgetReservation
  ) {
    this.role = options.role;
    this.limits = options.limits;
    this.link = options.link;
    this.clock = options.clock;
    this.counts = zeroCounters(reservation.bytes);
    this.controlCap = controlFrameCap(options.limits);
    const blocked = options.limits.blockedReceiverMs;
    const guard = (run: () => void) => () => this.guard(run);
    this.linkTimer = new Timer(
      this.clock,
      blocked,
      guard(() => this.onLinkStall())
    );
    this.handshakeTimer = new Timer(
      this.clock,
      blocked,
      guard(() => {
        if (!this.peerHello) this.terminate('peer-blocked');
      })
    );
    this.closeTimer = new Timer(
      this.clock,
      blocked,
      guard(() => this.finishClose())
    );
    this.writer = new FrameWriter(this.link, reservation, this.counts, this.controlCap, {
      written: () => this.onWritten(),
      overflow: () => this.terminate('internal-limit'),
    });
    this.frameDeadline = new FrameDeadline(this.clock, blocked, () =>
      this.terminate('peer-blocked')
    );
    const channels = createChannels(
      options.limits,
      this.clock,
      (channel) => this.guard(() => this.onConsumerStall(channel)),
      (channel) => this.guard(() => this.onCreditStall(channel))
    );
    this.inbound = channels.inbound;
    this.outbound = channels.outbound;
    this.closed = new Promise((resolve) => {
      this.resolveClosed = resolve;
    });
    this.decoder = new FrameDecoder({
      header: (header) => this.onHeader(header),
      frame: (header, payload) => this.onFrame(header, payload),
      fault: (fault) => this.onFault(fault),
    });
  }

  get state(): ConnectionState {
    return this.stateValue;
  }

  get openExchanges(): number {
    return this.active.size;
  }

  start(): void {
    this.link.start({
      data: (chunk) =>
        this.guard(() => {
          if (!this.live) return;
          this.decoder.push(chunk);
          this.frameDeadline.update(this.decoder, this.live);
        }),
      drain: () =>
        this.guard(() => {
          this.writer.ready = true;
          this.linkTimer.disarm();
          this.schedulePump();
        }),
      end: () =>
        this.guard(() =>
          this.stateValue === 'closing' ? this.finishClose() : this.terminate('link-ended')
        ),
      error: () =>
        this.guard(() =>
          this.stateValue === 'closing' ? this.finishClose() : this.terminate('link-error')
        ),
    });
    this.writer.control('hello', 0, 0, helloPayload(this.role, limitsFingerprint(this.limits)));
    this.handshakeTimer.arm();
    this.schedulePump();
  }

  counters(): ConnectionCounters {
    return Object.freeze({ ...this.counts });
  }

  close(): void {
    this.terminate('local-close');
  }

  // --- Initiator ------------------------------------------------------------------------

  request(input: RequestInput): Result<OutgoingExchange, RequestRefusal> {
    const refusal = this.checkRequest(input);
    if (refusal !== null) {
      this.counts.localRefusals += 1;
      return { ok: false, reason: refusal };
    }
    const channel = input.channel;
    const stream = buildOutgoing(this.limits, channel, input.metadata, input.body);
    if (typeof stream === 'string') {
      this.counts.localRefusals += 1;
      return { ok: false, reason: stream === 'invalid' ? 'invalid-request' : stream };
    }
    const ex = new ExchangeState('initiator', channel, input.ordinal ?? 0, this.clock.now());
    ex.out = stream;
    this.active.add(ex);
    this.outbound[channel].order.push(ex);
    this.schedulePump();
    return {
      ok: true,
      value: Object.freeze({
        reply: ex.reply,
        settled: ex.settled,
        cancel: () => this.cancelExchange(ex, 'cancelled'),
      }),
    };
  }

  private checkRequest(input: RequestInput): RequestRefusal | null {
    if (this.role !== 'initiator') return 'wrong-role';
    if (!this.live) return 'not-open';
    const fault = requestInputFault(input, this.limits);
    if (fault !== null) return fault;
    if (this.active.size >= this.limits.maxOpenExchanges) return 'exchange-limit';
    if (this.nextExchange + this.active.size > U32_MAX) return 'exchange-ids-exhausted';
    return null;
  }

  private cancelExchange(ex: ExchangeState, reason: ExchangeReason): boolean {
    if (ex.phase === 'pending') {
      ex.cancelAtMs = this.clock.now();
      this.finalize(ex, 'cancelled', reason);
      return true;
    }
    if (ex.phase !== 'open' || !this.live) return false;
    ex.phase = 'cancelling';
    ex.cancelAtMs = this.clock.now();
    ex.cancelReason = reason;
    this.stopOutgoing(ex);
    ex.in?.abort(reason);
    ex.resolveReply({ ok: false, reason });
    this.writer.control(
      'cancel',
      channelCode(ex.channel),
      ex.id,
      cancelPayload(asWireReason(reason))
    );
    this.counts.cancelsSent += 1;
    ex.cancelTimer = this.clock.schedule(this.limits.cancelAckMs, () => {
      ex.cancelTimer = null;
      if (ex.phase === 'cancelling') this.terminate('cancel-timeout');
    });
    return true;
  }

  private checkReplyDone(ex: ExchangeState): void {
    if (this.role !== 'initiator' || ex.phase !== 'open' || ex.in === null || !ex.in.drained)
      return;
    if (!this.live) return;
    this.writer.control('ack', channelCode(ex.channel), ex.id, ackPayload('consumed'));
    this.finalize(ex, 'completed', 'none');
  }

  // --- Responder ------------------------------------------------------------------------

  private respond(ex: ExchangeState, reply: ReplyInput): Result<void, RespondRefusal> {
    const refuse = (reason: RespondRefusal): Result<void, RespondRefusal> => {
      this.counts.localRefusals += 1;
      return { ok: false, reason };
    };
    if (ex.phase === 'done' || !this.live) return refuse('closed');
    if (ex.phase === 'cancelling') {
      this.ackCancel(ex);
      return refuse('cancelled');
    }
    if (ex.responded) return refuse('already-responded');
    const valid = typeof reply === 'object' && reply !== null;
    const stream = valid
      ? buildOutgoing(this.limits, ex.channel, reply.metadata, reply.body)
      : 'invalid';
    if (typeof stream === 'string') return refuse(stream === 'invalid' ? 'invalid-reply' : stream);
    ex.responded = true;
    ex.out = stream;
    ex.in?.discard();
    this.outbound[ex.channel].order.push(ex);
    this.schedulePump();
    return { ok: true, value: undefined };
  }

  private refuseExchange(ex: ExchangeState, reason: ExchangeReason): void {
    if (ex.phase === 'cancelling') {
      this.ackCancel(ex);
      return;
    }
    if (ex.phase !== 'open') return;
    this.writer.control(
      'cancel',
      channelCode(ex.channel),
      ex.id,
      cancelPayload(asWireReason(reason))
    );
    this.counts.cancelsSent += 1;
    this.finalize(ex, 'refused', reason);
  }

  /** Acknowledges a cancellation once. A listener may already have acknowledged it. */
  private ackCancel(ex: ExchangeState): void {
    if (ex.phase !== 'cancelling') return;
    this.writer.control('ack', channelCode(ex.channel), ex.id, ackPayload('cancelled'));
    this.counts.cancelAcksSent += 1;
    this.finalize(ex, 'cancelled', ex.cancelReason);
  }

  // --- Sending --------------------------------------------------------------------------

  private schedulePump(): void {
    if (this.pumpQueued || this.stateValue === 'closed') return;
    this.pumpQueued = true;
    queueMicrotask(() => this.guard(() => this.pump()));
  }

  private pump(): void {
    this.pumpQueued = false;
    if (!this.live) return;
    for (const channel of CHANNEL_NAMES) {
      const inbound = this.inbound[channel];
      if (inbound.pendingGrant === 0) continue;
      const grant = inbound.pendingGrant;
      inbound.pendingGrant = 0;
      inbound.peerCredit += grant;
      this.counts.creditsGranted += grant;
      this.writer.control('credit', channelCode(channel), 0, creditPayload(grant));
    }
    while (this.stateValue === 'open' && this.writer.canSendData) {
      if (!this.sendNext()) break;
    }
    this.updateTimers();
  }

  /** Sends one page, open or end frame. Returns false when nothing can move now. */
  private sendNext(): boolean {
    for (const channel of SEND_PRIORITY) {
      const outbound = this.outbound[channel];
      const order = outbound.order;
      // A held or pending chunk keeps its credit. An open frame or a new pull needs a credit
      // that no such chunk claims, so the channel never holds more chunks than its credit.
      let claimed = order.filter((ex) => ex.out?.claimsCredit === true).length;
      for (let index = 0; index < order.length; index += 1) {
        const ex = order[index];
        const stream = ex.out as OutgoingStream;
        const free = stream.claimsCredit ? outbound.credit > 0 : outbound.credit > claimed;
        const step = stream.step(free);
        if (step.kind === 'wait') continue;
        if (step.kind === 'fetch') {
          this.startFetch(ex, stream);
          claimed += 1;
          continue;
        }
        order.splice(index, 1);
        if (step.kind === 'end') {
          stream.endQueued = true;
          this.writeData('end', ex, stream.seq, new Uint8Array(0));
          return true;
        }
        outbound.credit -= 1;
        order.push(ex);
        if (step.kind === 'open') {
          if (ex.phase === 'pending') {
            ex.id = this.nextExchange;
            this.nextExchange += 1;
            ex.phase = 'open';
            this.exchanges.set(ex.id, ex);
            this.counts.exchangesOpened += 1;
          }
          stream.openSent = true;
          this.writeData('open', ex, 0, openPayload(stream.maxBodyBytes, stream.metadata));
          return true;
        }
        const seq = stream.seq;
        stream.sent(step.bytes.length);
        this.counts.pagesSent += 1;
        this.counts.payloadBytesSent += step.bytes.length;
        this.writeData('data', ex, seq, step.bytes);
        return true;
      }
    }
    return false;
  }

  private startFetch(ex: ExchangeState, stream: OutgoingStream): void {
    void stream.fetch().then((fault) =>
      this.guard(() => {
        if (fault !== null && ex.phase !== 'done' && !stream.stopped) {
          if (this.role === 'initiator') this.cancelExchange(ex, fault);
          else this.refuseExchange(ex, fault);
        }
        this.schedulePump();
      })
    );
  }

  /**
   * Runs a link, timer or microtask callback. No exception from frame processing or
   * scheduling may escape into the link or the event loop: the connection closes instead.
   */
  private readonly countHandlerFailure = (): void => {
    this.counts.handlerFailures += 1;
  };

  private guard(run: () => void): void {
    runGuarded(
      run,
      () => this.stateValue !== 'closed' && this.terminate('internal-error'),
      () => this.finishClose()
    );
  }

  private stopOutgoing(ex: ExchangeState): void {
    if (ex.out === null) return;
    ex.out.stop();
    const order = this.outbound[ex.channel].order;
    const index = order.indexOf(ex);
    if (index >= 0) order.splice(index, 1);
  }

  private writeData(
    kind: FrameKindName,
    ex: ExchangeState,
    seq: number,
    payload: Uint8Array
  ): void {
    this.writer.data(kind, channelCode(ex.channel), ex.id, seq, payload);
  }

  private onWritten(): void {
    this.linkTimer.disarm();
    if (this.stateValue === 'closing' && this.counts.unflushedBytes === 0) {
      this.finishClose();
      return;
    }
    this.schedulePump();
  }

  // --- Receiving ------------------------------------------------------------------------

  private onFault(fault: HeaderFault): void {
    this.terminate(fault === 'version-mismatch' ? 'version-mismatch' : 'protocol-error');
  }

  private violation(): 'stop' {
    this.terminate('protocol-error');
    return 'stop';
  }

  private onHeader(header: FrameHeader): HeaderVerdict {
    if (!this.live) return 'stop';
    if (!headerShapeValid(header, this.limits, this.peerHello)) return this.violation();
    return header.kind === 'open' || header.kind === 'data'
      ? this.onCreditedHeader(header)
      : 'buffer';
  }

  /** Takes one credit for a checked open or data header and charges its payload. */
  private onCreditedHeader(header: FrameHeader): HeaderVerdict {
    const channel = channelFromCode(header.channel) as ChannelName;
    const inbound = this.inbound[channel];
    if (inbound.peerCredit === 0) return this.violation();
    inbound.peerCredit -= 1;
    const target =
      header.kind === 'open'
        ? this.classifyOpen(header, channel)
        : this.classifyData(header, channel);
    if (target === 'violation') return this.violation();
    if (target === 'drop') return 'skip';
    if (!this.reservation.charge(header.length)) {
      this.terminate('internal-limit');
      return 'stop';
    }
    const ex = this.exchanges.get(header.exchange) ?? null;
    this.partial = {
      charged: header.length,
      ex: header.kind === 'open' && this.role === 'responder' ? null : ex,
      stream: header.kind === 'data' ? (ex?.in ?? null) : null,
    };
    return 'buffer';
  }

  private classifyOpen(header: FrameHeader, channel: ChannelName): 'accept' | 'drop' | 'violation' {
    if (this.role === 'responder') {
      if (header.exchange !== this.highestPeerExchange + 1) return 'violation';
      if (this.active.size >= this.limits.maxOpenExchanges) return 'violation';
      this.highestPeerExchange = header.exchange;
      return 'accept';
    }
    const ex = this.exchanges.get(header.exchange);
    if (ex === undefined) return this.isLate(header.exchange) ? 'drop' : 'violation';
    if (ex.channel !== channel || ex.in !== null) return 'violation';
    return ex.phase === 'cancelling' ? 'drop' : 'accept';
  }

  private classifyData(header: FrameHeader, channel: ChannelName): 'accept' | 'drop' | 'violation' {
    return classifyDataPage(
      header,
      channel,
      this.exchanges.get(header.exchange),
      this.isLate(header.exchange)
    );
  }

  private isLate(exchange: number): boolean {
    return this.role === 'responder'
      ? exchange <= this.highestPeerExchange
      : exchange < this.nextExchange;
  }

  private onFrame(header: FrameHeader, payload: Uint8Array | null): boolean {
    this.counts.framesReceived += 1;
    if (!this.live) return false;
    const channel = channelFromCode(header.channel);
    switch (header.kind) {
      case 'hello':
        this.onHello(payload as Uint8Array);
        break;
      case 'close':
        if ((payload as Uint8Array)[0] !== CLOSE_NORMAL) this.violation();
        else this.terminate('peer-close');
        break;
      case 'credit':
        this.onCredit(channel as ChannelName, decodeCredit(payload as Uint8Array));
        break;
      case 'cancel':
      case 'ack':
      case 'end':
        this.onExchangeControl(header, channel as ChannelName, payload as Uint8Array);
        break;
      case 'open':
      case 'data': {
        if (payload === null) {
          this.dropCredited(header, channel as ChannelName);
          break;
        }
        const partial = this.partial;
        this.partial = null;
        const current = this.exchanges.get(header.exchange);
        if (partial === null || !payloadStillWanted(header, this.role, current, partial)) {
          this.dropCharged(header, channel as ChannelName, partial?.charged ?? 0);
        } else if (header.kind === 'open') {
          this.onOpen(header, channel as ChannelName, payload);
        } else {
          this.onData(header, channel as ChannelName, payload, partial.stream as IncomingStream);
        }
        break;
      }
    }
    return this.live;
  }

  private onHello(payload: Uint8Array): void {
    const hello = decodeHello(payload);
    if (hello === undefined) {
      this.violation();
      return;
    }
    if (hello.role === this.role || hello.fingerprint !== limitsFingerprint(this.limits)) {
      this.terminate('limits-mismatch');
      return;
    }
    this.peerHello = true;
    this.stateValue = 'open';
    this.handshakeTimer.disarm();
    this.schedulePump();
  }

  private onCredit(channel: ChannelName, count: number | undefined): void {
    const outbound = this.outbound[channel];
    const window = this.limits.channels[channel].windowPages;
    if (count === undefined || count === 0 || count > window - outbound.credit) {
      this.violation();
      return;
    }
    outbound.credit += count;
    this.counts.creditsReceived += count;
    outbound.creditTimer.disarm();
    this.schedulePump();
  }

  private onExchangeControl(header: FrameHeader, channel: ChannelName, payload: Uint8Array): void {
    const ex = this.exchanges.get(header.exchange);
    if (ex === undefined) {
      if (this.isLate(header.exchange)) this.counts.lateFrames += 1;
      else this.violation();
      return;
    }
    if (ex.channel !== channel) {
      this.violation();
      return;
    }
    if (header.kind === 'end') {
      const stream = ex.in;
      if (stream === null && ex.phase === 'cancelling') {
        this.counts.lateFrames += 1;
        return;
      }
      if (stream === null || stream.ended || header.seq !== stream.nextSeq) {
        this.violation();
        return;
      }
      stream.markEnded();
      this.checkReplyDone(ex);
      return;
    }
    if (header.kind === 'cancel') {
      const reason = decodeCancel(payload);
      if (reason === undefined) this.violation();
      else this.onCancel(ex, reason);
      return;
    }
    const outcome = decodeAck(payload);
    if (this.role === 'initiator' && outcome === 'cancelled' && ex.phase === 'cancelling') {
      this.counts.cancelAcksReceived += 1;
      this.finalize(ex, 'cancelled', ex.cancelReason);
    } else if (
      this.role === 'responder' &&
      outcome === 'consumed' &&
      ex.phase === 'open' &&
      ex.out?.endQueued
    ) {
      this.finalize(ex, 'completed', 'none');
    } else {
      this.violation();
    }
  }

  private onCancel(ex: ExchangeState, reason: ExchangeReason): void {
    this.counts.cancelsReceived += 1;
    if (this.role === 'initiator') {
      // The responder refused, or it answered a cancellation with its own cancel frame.
      if (ex.phase === 'cancelling') this.finalize(ex, 'cancelled', ex.cancelReason);
      else this.finalize(ex, 'refused', reason);
      return;
    }
    if (ex.phase !== 'open') {
      this.violation();
      return;
    }
    ex.phase = 'cancelling';
    ex.cancelAtMs = this.clock.now();
    ex.cancelReason = reason;
    this.stopOutgoing(ex);
    ex.in?.abort(reason);
    ex.fireCancel(this.countHandlerFailure);
    // After a reply starts, the only remaining work is its source, which `stop` ended. Before
    // that, the handler must confirm through `acknowledgeCancel`, `respond` or `refuse`.
    // A listener can acknowledge during `fireCancel`, so check the phase again.
    if (ex.responded && ex.phase === 'cancelling') this.ackCancel(ex);
  }

  private onOpen(header: FrameHeader, channel: ChannelName, payload: Uint8Array): void {
    const bound = decodeOpenBound(payload);
    const metadata = payload.subarray(OPEN_FIXED_BYTES);
    let ex: ExchangeState;
    if (this.role === 'responder') {
      ex = new ExchangeState('responder', channel, 0, this.clock.now());
      ex.id = header.exchange;
      this.exchanges.set(ex.id, ex);
      this.active.add(ex);
      this.counts.exchangesOpened += 1;
    } else {
      ex = this.exchanges.get(header.exchange) as ExchangeState;
    }
    ex.metadataCharge = payload.length;
    this.counts.metadataBytes += payload.length;
    this.grant(channel);
    const direction = this.role === 'responder' ? 'request' : 'reply';
    const refusal = this.checkOpen(channel, direction, bound, metadata);
    if (this.role === 'initiator') {
      if (refusal !== null) {
        this.cancelExchange(ex, refusal);
        return;
      }
      ex.in = new IncomingStream(channel, metadata, bound, () => this.checkReplyDone(ex));
      ex.resolveReply({ ok: true, value: ex.in.facade() });
      return;
    }
    if (refusal !== null) {
      this.refuseExchange(ex, refusal);
      return;
    }
    const stream = new IncomingStream(channel, metadata, bound, () => undefined);
    const abort = new AbortController();
    ex.in = stream;
    ex.abort = abort;
    const request = requestHandle(ex, stream, abort, {
      respond: (reply) => this.respond(ex, reply),
      refuse: (reason) => this.refuseExchange(ex, reason),
      acknowledgeCancel: () => this.ackCancel(ex),
      onCancel: (listener) => {
        ex.cancelListeners.push(listener);
        if (ex.abort?.signal.aborted === true)
          queueMicrotask(() => ex.fireCancel(this.countHandlerFailure));
      },
    });
    const onRequest = this.options.onRequest as (request: IncomingRequest) => unknown;
    queueMicrotask(() => {
      if (ex.phase === 'done') return;
      runCallback(
        () => onRequest(request),
        () => {
          this.countHandlerFailure();
          this.guard(() => this.refuseExchange(ex, 'handler-failed'));
        }
      );
    });
  }

  private checkOpen(
    channel: ChannelName,
    direction: 'request' | 'reply',
    bound: number,
    metadata: Uint8Array
  ): ExchangeReason | null {
    const fault = openFault(
      this.limits,
      this.options.validateMetadata,
      channel,
      direction,
      bound,
      metadata
    );
    if (fault === 'metadata-invalid') this.counts.metadataRefusals += 1;
    return fault;
  }

  private onData(
    header: FrameHeader,
    channel: ChannelName,
    payload: Uint8Array,
    stream: IncomingStream
  ): void {
    const ex = this.exchanges.get(header.exchange) as ExchangeState;
    const page = new PageRecord(payload, channel, ex.id, this.clock.now(), (released) =>
      this.onPageRelease(released, ex)
    );
    if (!stream.push(page)) {
      this.dropCharged(header, channel, payload.length);
      return;
    }
    this.inbound[channel].held.push(page);
    this.counts.pagesReceived += 1;
    this.counts.payloadBytesReceived += payload.length;
    this.counts.bufferedBytes += payload.length;
    this.counts.peakBufferedBytes = Math.max(
      this.counts.peakBufferedBytes,
      this.counts.bufferedBytes
    );
    this.updateTimers();
  }

  /** Drops a complete payload that the header charged: returns the charge and one credit. */
  private dropCharged(header: FrameHeader, channel: ChannelName, charged: number): void {
    if (charged > 0 && !this.reservation.discharge(charged)) {
      this.terminate('internal-limit');
      return;
    }
    this.dropCredited(header, channel);
  }

  private dropCredited(header: FrameHeader, channel: ChannelName): void {
    this.grant(channel);
    this.counts.droppedPages += 1;
    this.counts.droppedBytes += header.length;
    const ex = this.exchanges.get(header.exchange);
    if (ex !== undefined) ex.droppedPages += 1;
  }

  private onPageRelease(page: PageRecord, ex: ExchangeState): void {
    ex.in?.forget(page);
    if (this.released) return;
    const inbound = this.inbound[page.channel];
    const index = inbound.held.indexOf(page);
    if (index >= 0) inbound.held.splice(index, 1);
    this.reservation.discharge(page.length);
    this.counts.bufferedBytes -= page.length;
    this.grant(page.channel);
    this.checkReplyDone(ex);
  }

  private grant(channel: ChannelName): void {
    this.inbound[channel].pendingGrant += 1;
    this.schedulePump();
  }

  // --- Timers ---------------------------------------------------------------------------

  private updateTimers(): void {
    if (!this.live) return;
    if (this.writer.stalled) this.linkTimer.arm();
    else this.linkTimer.disarm();
    updateChannelTimers(this.inbound, this.outbound);
  }

  private onLinkStall(): void {
    if (this.live && this.writer.stalled) this.terminate('peer-blocked');
  }

  private onCreditStall(channel: ChannelName): void {
    if (this.live && waitsForCredit(this.outbound[channel])) this.terminate('peer-blocked');
  }

  private onConsumerStall(channel: ChannelName): void {
    const oldest = this.inbound[channel].held[0];
    if (!this.live || oldest === undefined) return;
    const ex = this.exchanges.get(oldest.exchange);
    if (ex === undefined) {
      oldest.release();
      return;
    }
    this.counts.consumerBlockedCancels += 1;
    if (this.role === 'initiator') this.cancelExchange(ex, 'consumer-blocked');
    else this.refuseExchange(ex, 'consumer-blocked');
    this.updateTimers();
  }

  // --- Terminal states ------------------------------------------------------------------

  private get live(): boolean {
    return this.stateValue === 'handshake' || this.stateValue === 'open';
  }

  private finalize(
    ex: ExchangeState,
    result: ExchangeResult,
    reason: ExchangeReason | 'none',
    closeReason: CloseReason | 'none' = 'none'
  ): void {
    if (ex.phase === 'done') return;
    ex.phase = 'done';
    ex.cancelTimer?.();
    ex.cancelTimer = null;
    this.stopOutgoing(ex);
    const endReason: ExchangeReason = reason === 'none' ? 'cancelled' : reason;
    if (ex.in !== null && !(result === 'completed' && ex.in.drained)) ex.in.abort(endReason);
    ex.resolveReply({ ok: false, reason: endReason });
    if (result !== 'completed') ex.fireCancel(this.countHandlerFailure);
    if (!this.released) this.reservation.discharge(ex.metadataCharge);
    this.counts.metadataBytes -= ex.metadataCharge;
    ex.metadataCharge = 0;
    if (ex.id !== 0) this.exchanges.delete(ex.id);
    this.active.delete(ex);
    countResult(this.counts, result);
    const outcome = ex.settle(result, reason, closeReason, this.clock.now());
    this.notify(() => this.options.onOutcome?.(outcome));
  }

  private notify(run: () => unknown): void {
    queueMicrotask(() =>
      runCallback(run, () => {
        this.counts.observerFailures += 1;
      })
    );
  }

  private terminate(reason: CloseReason): void {
    if (!this.live) return;
    this.stateValue = 'closing';
    if (reason === 'local-close') {
      this.writer.control('close', 0, 0, Uint8Array.of(CLOSE_NORMAL), true);
    }
    this.closeRecord = Object.freeze({ reason, atMs: this.clock.now() });
    this.decoder.stop();
    // A partial payload's charge goes back with the whole reservation in `finishClose`.
    this.partial = null;
    this.frameDeadline.disarm();
    for (const ex of [...this.active]) this.finalize(ex, 'closed', 'connection-closed', reason);
    this.linkTimer.disarm();
    this.handshakeTimer.disarm();
    for (const channel of CHANNEL_NAMES) {
      this.inbound[channel].consumerTimer.disarm();
      this.outbound[channel].creditTimer.disarm();
    }
    if (reason === 'local-close' || reason === 'peer-close') {
      if (this.counts.unflushedBytes === 0) {
        this.finishClose();
      } else {
        this.closeTimer.arm();
      }
      return;
    }
    this.link.destroy();
    this.finishClose();
  }

  private finishClose(): void {
    if (this.stateValue === 'closed') return;
    this.closeTimer.disarm();
    if (this.counts.unflushedBytes > 0) this.link.destroy();
    else this.link.end();
    this.stateValue = 'closed';
    this.released = true;
    this.writer.stop();
    this.counts.unflushedBytes = 0;
    this.counts.bufferedBytes = 0;
    for (const channel of CHANNEL_NAMES) this.inbound[channel].held.length = 0;
    this.reservation.release();
    const record =
      this.closeRecord ?? Object.freeze({ reason: 'link-ended' as const, atMs: this.clock.now() });
    this.resolveClosed(record);
    this.notify(() => this.options.onClose?.(record));
  }
}
