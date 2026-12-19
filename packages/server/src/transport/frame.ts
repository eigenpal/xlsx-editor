/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Binary frames of the worker transport, protocol version 1 (design section 6, "Transport").
 * The framing is a project decision. ECMA-376 does not define it.
 *
 * Every frame starts with a 20-byte big-endian header:
 *
 * | Offset | Size | Field |
 * | --- | --- | --- |
 * | 0 | 2 | magic `0x5854` |
 * | 2 | 1 | protocol version |
 * | 3 | 1 | kind |
 * | 4 | 1 | channel (0 on connection frames) |
 * | 5 | 3 | reserved, zero |
 * | 8 | 4 | exchange (0 on connection frames) |
 * | 12 | 4 | sequence |
 * | 16 | 4 | payload length |
 *
 * The decoder checks the header before it reads a payload byte. The receiver then checks the
 * kind, the size limit, the sequence and the consumer credit, and only after that allocates a
 * buffer of the exact payload length. A frame that breaks a rule closes the connection.
 */
import type { ChannelName, ExchangeReason } from './types';

export const FRAME_MAGIC = 0x5854;
export const PROTOCOL_VERSION = 1;
export const HEADER_BYTES = 20;
/** The fixed part of an open payload: the declared body bound, u32. Metadata follows. */
export const OPEN_FIXED_BYTES = 4;
/** The largest payload of a control frame (hello). */
export const CONTROL_PAYLOAD_MAX = 8;
/** The wire maximum of a u32 field. */
export const U32_MAX = 0xffff_ffff;

export const FRAME_KIND = {
  hello: 1,
  open: 2,
  data: 3,
  end: 4,
  cancel: 5,
  credit: 6,
  ack: 7,
  close: 8,
} as const;

export type FrameKindName = keyof typeof FRAME_KIND;

const KIND_NAMES: readonly (FrameKindName | undefined)[] = [
  undefined,
  'hello',
  'open',
  'data',
  'end',
  'cancel',
  'credit',
  'ack',
  'close',
];

export const CHANNEL_NAMES: readonly ChannelName[] = ['job', 'edit', 'diagnostic'];

/** The wire code of a channel. Code 0 means a connection frame. */
export function channelCode(channel: ChannelName): number {
  return CHANNEL_NAMES.indexOf(channel) + 1;
}

/** The channel of a wire code, or undefined for an unknown code. */
export function channelFromCode(code: number): ChannelName | undefined {
  return code >= 1 && code <= CHANNEL_NAMES.length ? CHANNEL_NAMES[code - 1] : undefined;
}

/** A decoded frame header. Every field is a checked unsigned integer. */
export interface FrameHeader {
  readonly kind: FrameKindName;
  readonly channel: number;
  readonly exchange: number;
  readonly seq: number;
  readonly length: number;
}

/** A header fault that the decoder finds before any payload byte. */
export type HeaderFault = 'bad-magic' | 'version-mismatch' | 'bad-kind' | 'bad-reserved';

/** Encodes one header into a new 20-byte array. */
export function encodeHeader(header: FrameHeader): Uint8Array {
  const bytes = new Uint8Array(HEADER_BYTES);
  const view = new DataView(bytes.buffer);
  view.setUint16(0, FRAME_MAGIC);
  view.setUint8(2, PROTOCOL_VERSION);
  view.setUint8(3, FRAME_KIND[header.kind]);
  view.setUint8(4, header.channel);
  view.setUint32(8, header.exchange);
  view.setUint32(12, header.seq);
  view.setUint32(16, header.length);
  return bytes;
}

/** Decodes and checks one 20-byte header. */
export function decodeHeader(
  bytes: Uint8Array
):
  | { readonly ok: true; readonly header: FrameHeader }
  | { readonly ok: false; readonly fault: HeaderFault } {
  const view = new DataView(bytes.buffer, bytes.byteOffset, HEADER_BYTES);
  if (view.getUint16(0) !== FRAME_MAGIC) return { ok: false, fault: 'bad-magic' };
  if (view.getUint8(2) !== PROTOCOL_VERSION) return { ok: false, fault: 'version-mismatch' };
  const kind = KIND_NAMES[view.getUint8(3)];
  if (kind === undefined) return { ok: false, fault: 'bad-kind' };
  if (view.getUint8(5) !== 0 || view.getUint16(6) !== 0)
    return { ok: false, fault: 'bad-reserved' };
  return {
    ok: true,
    header: {
      kind,
      channel: view.getUint8(4),
      exchange: view.getUint32(8),
      seq: view.getUint32(12),
      length: view.getUint32(16),
    },
  };
}

// --- Control payloads ---------------------------------------------------------------------

/** Cancel reasons that cross the link. `connection-closed` is local only. */
const CANCEL_CODES: readonly ExchangeReason[] = [
  'cancelled',
  'refused',
  'metadata-invalid',
  'body-too-large',
  'consumer-blocked',
  'handler-failed',
];

export type WireCancelReason = Exclude<ExchangeReason, 'connection-closed'>;

export function cancelPayload(reason: WireCancelReason): Uint8Array {
  return Uint8Array.of(CANCEL_CODES.indexOf(reason) + 1);
}

export function decodeCancel(payload: Uint8Array): WireCancelReason | undefined {
  if (payload.length !== 1) return undefined;
  const reason = CANCEL_CODES[payload[0] - 1];
  return reason === 'connection-closed' ? undefined : (reason as WireCancelReason | undefined);
}

export type AckOutcome = 'consumed' | 'cancelled';

export function ackPayload(outcome: AckOutcome): Uint8Array {
  return Uint8Array.of(outcome === 'consumed' ? 1 : 2);
}

export function decodeAck(payload: Uint8Array): AckOutcome | undefined {
  if (payload.length !== 1) return undefined;
  return payload[0] === 1 ? 'consumed' : payload[0] === 2 ? 'cancelled' : undefined;
}

/** The only close code of version 1: an orderly close. */
export const CLOSE_NORMAL = 1;

export function creditPayload(count: number): Uint8Array {
  const bytes = new Uint8Array(4);
  new DataView(bytes.buffer).setUint32(0, count);
  return bytes;
}

export function decodeCredit(payload: Uint8Array): number | undefined {
  if (payload.length !== 4) return undefined;
  return new DataView(payload.buffer, payload.byteOffset, 4).getUint32(0);
}

/** Hello: role (1 initiator, 2 responder), three zero bytes, limits fingerprint u32. */
export function helloPayload(role: 'initiator' | 'responder', fingerprint: number): Uint8Array {
  const bytes = new Uint8Array(CONTROL_PAYLOAD_MAX);
  const view = new DataView(bytes.buffer);
  view.setUint8(0, role === 'initiator' ? 1 : 2);
  view.setUint32(4, fingerprint);
  return bytes;
}

export function decodeHello(
  payload: Uint8Array
): { readonly role: 'initiator' | 'responder'; readonly fingerprint: number } | undefined {
  if (payload.length !== CONTROL_PAYLOAD_MAX) return undefined;
  const view = new DataView(payload.buffer, payload.byteOffset, CONTROL_PAYLOAD_MAX);
  if (view.getUint8(1) !== 0 || view.getUint16(2) !== 0) return undefined;
  const code = view.getUint8(0);
  if (code !== 1 && code !== 2) return undefined;
  return { role: code === 1 ? 'initiator' : 'responder', fingerprint: view.getUint32(4) };
}

/** Builds an open payload: the declared body bound, then the metadata bytes. */
export function openPayload(maxBodyBytes: number, metadata: Uint8Array): Uint8Array {
  const bytes = new Uint8Array(OPEN_FIXED_BYTES + metadata.length);
  new DataView(bytes.buffer).setUint32(0, maxBodyBytes);
  bytes.set(metadata, OPEN_FIXED_BYTES);
  return bytes;
}

export function decodeOpenBound(payload: Uint8Array): number {
  return new DataView(payload.buffer, payload.byteOffset, OPEN_FIXED_BYTES).getUint32(0);
}

// --- Incremental decoder ------------------------------------------------------------------

/** What the receiver does with the payload of a checked header. */
export type HeaderVerdict = 'buffer' | 'skip' | 'stop';

/** The receiver of decoded frames. */
export interface FrameSink {
  /** Checks a header before any payload byte. `buffer` allocates the exact length. */
  header(header: FrameHeader): HeaderVerdict;
  /** Receives a complete frame. A skipped payload arrives as null. Returns false to stop. */
  frame(header: FrameHeader, payload: Uint8Array | null): boolean;
  /** Receives a header fault. The decoder stops after it. */
  fault(fault: HeaderFault): void;
}

const EMPTY = new Uint8Array(0);

/**
 * Splits a byte stream into frames. It holds at most one 20-byte header and one payload whose
 * length the sink accepted. It copies payload bytes into a buffer of exact size, so it never
 * retains an input chunk.
 */
export class FrameDecoder {
  private readonly headerBytes = new Uint8Array(HEADER_BYTES);
  private headerFill = 0;
  private current: FrameHeader | null = null;
  private payload: Uint8Array | null = null;
  private remaining = 0;
  private stopped = false;
  private completedFrames = 0;

  constructor(private readonly sink: FrameSink) {}

  /** True while a header or a payload is incomplete. */
  get midFrame(): boolean {
    return !this.stopped && (this.headerFill > 0 || this.current !== null);
  }

  /** Frames completed so far. A change shows progress past the current frame. */
  get completed(): number {
    return this.completedFrames;
  }

  /** True after a fault or a stop verdict. Later input is ignored. */
  get isStopped(): boolean {
    return this.stopped;
  }

  stop(): void {
    this.stopped = true;
    this.current = null;
    this.payload = null;
  }

  push(chunk: Uint8Array): void {
    let offset = 0;
    while (offset < chunk.length && !this.stopped) {
      if (this.current === null) {
        const take = Math.min(HEADER_BYTES - this.headerFill, chunk.length - offset);
        this.headerBytes.set(chunk.subarray(offset, offset + take), this.headerFill);
        this.headerFill += take;
        offset += take;
        if (this.headerFill === HEADER_BYTES) this.beginFrame();
        continue;
      }
      const take = Math.min(this.remaining, chunk.length - offset);
      if (this.payload !== null) {
        this.payload.set(
          chunk.subarray(offset, offset + take),
          this.payload.length - this.remaining
        );
      }
      this.remaining -= take;
      offset += take;
      if (this.remaining === 0) this.endFrame();
    }
  }

  private beginFrame(): void {
    this.headerFill = 0;
    const decoded = decodeHeader(this.headerBytes);
    if (!decoded.ok) {
      this.stop();
      this.sink.fault(decoded.fault);
      return;
    }
    const verdict = this.sink.header(decoded.header);
    if (verdict === 'stop' || this.stopped) {
      this.stop();
      return;
    }
    this.current = decoded.header;
    this.remaining = decoded.header.length;
    this.payload =
      verdict === 'buffer'
        ? decoded.header.length === 0
          ? EMPTY
          : new Uint8Array(decoded.header.length)
        : null;
    if (this.remaining === 0) this.endFrame();
  }

  private endFrame(): void {
    const header = this.current;
    const payload = this.payload;
    this.completedFrames += 1;
    this.current = null;
    this.payload = null;
    if (header !== null && !this.sink.frame(header, payload)) this.stop();
  }
}
