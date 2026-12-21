/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Transport limits from the initial acceptance profile in design section 6. These are proposed
 * limits: measure before the service accepts work. Only trusted configuration can lower them,
 * through `resolveTransportLimits`. Nothing raises them, and no workbook value reaches them.
 */
import {
  CHANNEL_NAMES,
  CONTROL_PAYLOAD_MAX,
  HEADER_BYTES,
  OPEN_FIXED_BYTES,
  PROTOCOL_VERSION,
  U32_MAX,
} from './frame';
import type { ChannelName, Result } from './types';

const KiB = 1024;
const MiB = 1024 * KiB;

/** The limits of one channel. */
export interface ChannelLimits {
  /** The largest data page. */
  readonly pageBytes: number;
  /** Pages that the receiver credits at one time: its consumer credit window. */
  readonly windowPages: number;
  /** The largest body of one request or reply stream. */
  readonly maxBodyBytes: number;
}

/** The limits of one connection. Both peers must run with the same values. */
export interface TransportLimits {
  /** The largest data page of any channel. */
  readonly maxPageBytes: number;
  /** Outstanding pages for each session: the sum of the channel windows cannot exceed it. */
  readonly sessionWindowPages: number;
  /** The largest metadata of one request or reply. */
  readonly maxMetadataBytes: number;
  /** Exchanges open at one time on one connection. */
  readonly maxOpenExchanges: number;
  /** Time without credit, drain or consumer release before the transport acts. */
  readonly blockedReceiverMs: number;
  /** Time for a responder to acknowledge a cancellation. */
  readonly cancelAckMs: number;
  readonly channels: { readonly [C in ChannelName]: ChannelLimits };
}

/** A partial set of lower limits from trusted configuration. */
export interface TransportLimitsInput {
  readonly maxPageBytes?: number;
  readonly sessionWindowPages?: number;
  readonly maxMetadataBytes?: number;
  readonly maxOpenExchanges?: number;
  readonly blockedReceiverMs?: number;
  readonly cancelAckMs?: number;
  readonly channels?: { readonly [C in ChannelName]?: Partial<ChannelLimits> };
}

/** Total in-flight transport bytes across all sessions (design section 6, "Transport"). */
export const TRANSPORT_IN_FLIGHT_BYTES = 16 * MiB;

/**
 * The transport profile. From design section 6: 256 KiB pages, four outstanding pages per
 * session, 64 KiB request metadata, 250 ms for a cancellation acknowledgement, 512 KiB edit
 * batches, 64 KiB diagnostic pages and a 1 MiB diagnostic record budget, and a 1 GiB save output
 * bound for a job body. Project decisions that the design does not number: the split of the four
 * pages (job 2, edit 1, diagnostic 1), four open exchanges, and a 10 s blocked receiver time
 * that matches the queue expiry. Measure these before use.
 */
export const TRANSPORT_PROFILE: TransportLimits = Object.freeze({
  maxPageBytes: 256 * KiB,
  sessionWindowPages: 4,
  maxMetadataBytes: 64 * KiB,
  maxOpenExchanges: 4,
  blockedReceiverMs: 10_000,
  cancelAckMs: 250,
  channels: Object.freeze({
    job: Object.freeze({ pageBytes: 256 * KiB, windowPages: 2, maxBodyBytes: 1024 * MiB }),
    edit: Object.freeze({ pageBytes: 256 * KiB, windowPages: 1, maxBodyBytes: 512 * KiB }),
    diagnostic: Object.freeze({ pageBytes: 64 * KiB, windowPages: 1, maxBodyBytes: 1 * MiB }),
  }),
});

export type LimitsRefusal = 'not-positive-integer' | 'above-profile' | 'window-exceeds-session';

function lower(value: number | undefined, ceiling: number): number | LimitsRefusal {
  if (value === undefined) return ceiling;
  if (!Number.isSafeInteger(value) || value <= 0) return 'not-positive-integer';
  return value > ceiling ? 'above-profile' : value;
}

/**
 * Resolves trusted lower limits against the profile. A value above the profile, a value that
 * is not a positive safe integer, or channel windows above the session window are refused.
 */
export function resolveTransportLimits(
  input: TransportLimitsInput = {},
  profile: TransportLimits = TRANSPORT_PROFILE
): Result<TransportLimits, LimitsRefusal> {
  const scalars = {
    maxPageBytes: lower(input.maxPageBytes, profile.maxPageBytes),
    sessionWindowPages: lower(input.sessionWindowPages, profile.sessionWindowPages),
    maxMetadataBytes: lower(input.maxMetadataBytes, profile.maxMetadataBytes),
    maxOpenExchanges: lower(input.maxOpenExchanges, profile.maxOpenExchanges),
    blockedReceiverMs: lower(input.blockedReceiverMs, profile.blockedReceiverMs),
    cancelAckMs: lower(input.cancelAckMs, profile.cancelAckMs),
  };
  for (const value of Object.values(scalars)) {
    if (typeof value === 'string') return { ok: false, reason: value };
  }
  const resolved = scalars as { [K in keyof typeof scalars]: number };
  const channels = {} as { [C in ChannelName]: ChannelLimits };
  let windowSum = 0;
  for (const name of CHANNEL_NAMES) {
    const base = profile.channels[name];
    const given = input.channels?.[name] ?? {};
    const pageBytes = lower(given.pageBytes, Math.min(base.pageBytes, resolved.maxPageBytes));
    const windowPages = lower(given.windowPages, base.windowPages);
    const maxBodyBytes = lower(given.maxBodyBytes, Math.min(base.maxBodyBytes, U32_MAX));
    for (const value of [pageBytes, windowPages, maxBodyBytes]) {
      if (typeof value === 'string') return { ok: false, reason: value };
    }
    channels[name] = Object.freeze({
      pageBytes: pageBytes as number,
      windowPages: windowPages as number,
      maxBodyBytes: maxBodyBytes as number,
    });
    windowSum += windowPages as number;
  }
  if (windowSum > resolved.sessionWindowPages)
    return { ok: false, reason: 'window-exceeds-session' };
  return { ok: true, value: Object.freeze({ ...resolved, channels: Object.freeze(channels) }) };
}

/** The largest inbound payload of one credited frame on a channel: a page or an open frame. */
export function creditedFrameBytes(limits: TransportLimits, channel: ChannelName): number {
  return Math.max(limits.channels[channel].pageBytes, OPEN_FIXED_BYTES + limits.maxMetadataBytes);
}

/**
 * Control frames that one connection can have unwritten: a cancel and an acknowledgement for
 * each exchange, doubled because a slot frees only when the link confirms the write, one
 * credit frame for each credited page, and the hello and close frames.
 */
export function controlFrameCap(limits: TransportLimits): number {
  return 4 * limits.maxOpenExchanges + limits.sessionWindowPages + 2;
}

/**
 * The fixed share of the in-flight budget that one connection reserves before it exists:
 * every credited inbound page, the metadata of every open exchange, one outbound frame and the
 * control queue. Each byte that the connection buffers is charged inside this share, so the
 * sum over connections bounds the in-flight bytes. With the profile it is 1,376,896 bytes, so
 * 16 MiB admits 12 connections.
 */
export function connectionReservationBytes(limits: TransportLimits): number {
  let inbound = 0;
  let largestFrame = 0;
  for (const name of CHANNEL_NAMES) {
    const unit = creditedFrameBytes(limits, name);
    inbound += limits.channels[name].windowPages * unit;
    largestFrame = Math.max(largestFrame, unit);
  }
  const metadata = limits.maxOpenExchanges * limits.maxMetadataBytes;
  const outbound = HEADER_BYTES + largestFrame;
  const control = controlFrameCap(limits) * (HEADER_BYTES + CONTROL_PAYLOAD_MAX);
  return inbound + metadata + outbound + control;
}

/**
 * A 32-bit FNV-1a fingerprint of the protocol version and the limits that both peers enforce.
 * The hello frame carries it, and a mismatch closes the connection before any exchange.
 * Timeouts stay local and are not part of it.
 */
export function limitsFingerprint(limits: TransportLimits): number {
  const fields = [
    PROTOCOL_VERSION,
    limits.maxPageBytes,
    limits.sessionWindowPages,
    limits.maxMetadataBytes,
    limits.maxOpenExchanges,
  ];
  for (const name of CHANNEL_NAMES) {
    const channel = limits.channels[name];
    fields.push(channel.pageBytes, channel.windowPages, channel.maxBodyBytes);
  }
  let hash = 0x811c9dc5;
  for (const field of fields) {
    for (let shift = 24; shift >= 0; shift -= 8) {
      hash ^= (field >>> shift) & 0xff;
      hash = Math.imul(hash, 0x01000193) >>> 0;
    }
  }
  return hash >>> 0;
}
