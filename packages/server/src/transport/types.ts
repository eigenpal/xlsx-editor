/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Shared types of the bounded worker transport (server-workbook-calculation task 1.3, design
 * section 6, "Transport"). Scheduling, transport and budgets are project decisions: ECMA-376
 * does not cover them (design section 1). Every reason is a fixed union. No type here carries a
 * tenant, workbook, session or user value. Payload bytes stay opaque to the transport.
 */

/** A tagged result. A refusal names one reason from a fixed union. */
export type Result<T, R extends string> =
  { readonly ok: true; readonly value: T } | { readonly ok: false; readonly reason: R };

/**
 * The channel of an exchange. Each channel has its own page size, consumer credit window and
 * body limit, so a blocked diagnostic reader cannot hold the credit of an edit or a job.
 */
export type ChannelName = 'job' | 'edit' | 'diagnostic';

/** The side of a connection. The initiator opens exchanges. The responder replies. */
export type TransportRole = 'initiator' | 'responder';

/** Why an exchange ended without completion. */
export type ExchangeReason =
  /** The initiator asked the responder to stop. */
  | 'cancelled'
  /** The responder refused the request without a reason that the transport knows. */
  | 'refused'
  /** The metadata validator refused the request or reply metadata. */
  | 'metadata-invalid'
  /** The declared body bound exceeds the channel limit. */
  | 'body-too-large'
  /** The local consumer kept a page beyond the blocked receiver time. */
  | 'consumer-blocked'
  /** The responder handler threw or returned no reply. */
  | 'handler-failed'
  /** The connection closed before the exchange ended. */
  | 'connection-closed';

/** Why a connection closed. */
export type CloseReason =
  /** The local owner called `close()`. */
  | 'local-close'
  /** The peer sent a close frame. */
  | 'peer-close'
  /** The peer broke the framing, sequence, credit or size rules. */
  | 'protocol-error'
  /** The peer sent a different protocol version. */
  | 'version-mismatch'
  /** The peer runs with different limits or the same role. */
  | 'limits-mismatch'
  /** The peer stopped returning credit or reading bytes for the blocked receiver time. */
  | 'peer-blocked'
  /** The responder did not acknowledge a cancellation in time. */
  | 'cancel-timeout'
  /** The byte link ended without a close frame. */
  | 'link-ended'
  /** The byte link reported an error. */
  | 'link-error'
  /** An internal bound failed. The connection closes instead of exceeding it. */
  | 'internal-limit'
  /** Frame processing failed unexpectedly. The connection closes instead of continuing. */
  | 'internal-error';

/** The terminal state of one exchange. */
export type ExchangeResult = 'completed' | 'cancelled' | 'refused' | 'closed';

/**
 * A causal record for one exchange, emitted once at its terminal state. It holds only counts,
 * monotonic milliseconds and fixed codes. It holds no metadata, payload or object reference.
 */
export interface ExchangeOutcome {
  /** The run-local exchange number on this connection. It authorizes nothing. */
  readonly exchange: number;
  /** The ordinal that the local initiator supplied, or 0. It never crosses the link. */
  readonly ordinal: number;
  readonly side: TransportRole;
  readonly channel: ChannelName;
  readonly result: ExchangeResult;
  /** `none` for a completed exchange. */
  readonly reason: ExchangeReason | 'none';
  /** The close reason when `result` is `closed`, otherwise `none`. */
  readonly closeReason: CloseReason | 'none';
  /** Pages and bytes that completed and reached the stream. Dropped pages count only below. */
  readonly requestPages: number;
  readonly requestBytes: number;
  readonly replyPages: number;
  readonly replyBytes: number;
  /** Pages that arrived after cancellation or refusal and that the receiver dropped. */
  readonly droppedPages: number;
  readonly openedAtMs: number;
  readonly endedAtMs: number;
  /** When the local side sent or received the cancellation, or -1. */
  readonly cancelAtMs: number;
}

/** The terminal record of one connection. */
export interface CloseRecord {
  readonly reason: CloseReason;
  readonly atMs: number;
}

/** Exact operational counters of one connection. They never drive enforcement. */
export interface ConnectionCounters {
  readonly framesSent: number;
  readonly framesReceived: number;
  readonly controlFramesSent: number;
  readonly pagesSent: number;
  readonly pagesReceived: number;
  readonly payloadBytesSent: number;
  readonly payloadBytesReceived: number;
  readonly creditsGranted: number;
  readonly creditsReceived: number;
  readonly exchangesOpened: number;
  readonly exchangesCompleted: number;
  readonly exchangesCancelled: number;
  readonly exchangesRefused: number;
  readonly exchangesClosed: number;
  readonly cancelsSent: number;
  readonly cancelsReceived: number;
  readonly cancelAcksSent: number;
  readonly cancelAcksReceived: number;
  readonly lateFrames: number;
  readonly droppedPages: number;
  readonly droppedBytes: number;
  readonly consumerBlockedCancels: number;
  readonly metadataRefusals: number;
  readonly localRefusals: number;
  readonly observerFailures: number;
  /** Request handlers and cancel listeners that threw or rejected. */
  readonly handlerFailures: number;
  /** Inbound page bytes that the local consumer holds now. */
  readonly bufferedBytes: number;
  readonly peakBufferedBytes: number;
  /** Outbound frame bytes that the link has not confirmed yet. */
  readonly unflushedBytes: number;
  readonly peakUnflushedBytes: number;
  /** Inbound metadata bytes that open exchanges hold now. */
  readonly metadataBytes: number;
  /** The fixed reservation of this connection in the shared in-flight budget. */
  readonly reservedBytes: number;
}

/**
 * The strict validator of exchange metadata. The transport has no default validator, so a
 * connection without one cannot exist. It sees the bytes only for the duration of the call.
 */
export type MetadataValidator = (input: {
  readonly channel: ChannelName;
  readonly direction: 'request' | 'reply';
  readonly bytes: Uint8Array;
}) => boolean;
