/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The ports, messages, limits and counters of the watch hub (`hub.ts`; a candidate for server task
 * 5.1; server design sections 2 and 4). Declarations and the limit check only. The ports are the
 * structural ports of the host bridge (`../ports.ts`): the supervised access facade, the host's
 * timer and the channel fit them with no import in either direction.
 *
 * The watch messages are not part of the connection contract (`../contract.ts`): the host carries
 * them on its own endpoint for authorized audit clients only (design section 4: "Expose trace and
 * watch endpoints only to authorized audit clients"). The editor client never sees them.
 */
import type { CellText } from '../cells';
import type { BridgeCell, BridgeInvalidation, BridgeRange } from '../contract';
import type { BridgeAccess, BridgeHandle, BridgeScheduler } from '../ports';

// ---- Ports ------------------------------------------------------------------------------------

/** Where the host checks the audit caller again: each request, each read, each delivery. */
export type AuditStage = 'request' | 'read' | 'delivery';

/** One check of the audit caller. No token, value, name or text of a file. */
export interface AuditCheck {
  readonly stage: AuditStage;
  /** The watch that the check is for. */
  readonly watchId: number;
}

/**
 * The host's decision about the audit caller, made fresh at each check against its live policy.
 * `allow` is the only decision that lets work go on. A throw counts as `deny`.
 */
export type AuditDecision = 'allow' | 'deny' | 'revoked' | 'expired';

export interface WatchHubOptions {
  /** The one session that the host opened through the supervised facade and approved. */
  readonly session: {
    readonly handle: BridgeHandle;
    /** The revision that the facade delivered last. */
    readonly revision: number;
    /** The result generation that serves `revision`, 0 for none. */
    readonly generation?: number;
    /** The writer token of a nonzero generation. Never sent to the client. */
    readonly writerToken?: number;
  };
  /** The facade's reads: the version 3 view query of the bridge. */
  readonly access: Pick<BridgeAccess, 'read'>;
  /**
   * The live `workbook.read` grant of the session owner, at each read and each delivery. Never
   * sent, never kept. `null`: no grant. The facade checks it again at each stage of each read.
   */
  readonly grant: () => string | null;
  /** The host's separate authorization of the audit caller, at each request, read and delivery. */
  readonly audit: (check: AuditCheck) => AuditDecision;
  /** The ordinal of a sheet of the bound workbook, or `null`. The host keeps the names. */
  readonly sheetOrdinal: (name: string) => number | null;
  /** Sends one message on the audit channel. A throw drops the channel. */
  readonly send: (message: WatchHostMessage) => void;
  /** Drops the audit channel at the host: after a send fault. */
  readonly disconnect?: () => void;
  /**
   * A later revision or result that a read of the hub revealed. The hub acts on it at once; the
   * host bridge also hears it, so that its editor client learns it, and its report back to the
   * hub is a duplicate that does no work.
   */
  readonly reveal?: (change: WatchResult) => void;
  /** A bridge shares its run numbers between the two independent readers. */
  readonly reserve?: (change: WatchResult) => number;
  readonly scheduler: BridgeScheduler;
  readonly limits?: Partial<WatchLimits>;
  readonly text?: CellText;
}

// ---- Client messages (untrusted) --------------------------------------------------------------

/**
 * Subscribes a watch of one bounded range. `watchId` rises strictly on the channel. `replaces`
 * names a watch of the channel that this one replaces: both change at once, or neither does.
 */
export interface WatchRequest {
  readonly kind: 'watch';
  readonly watchId: number;
  readonly sheet: string;
  readonly range: BridgeRange;
  /** Pages that the client takes before an acknowledgement: 1 to `MAX_WATCH_CREDIT`. */
  readonly credit: number;
  readonly replaces?: number;
}

export interface UnwatchRequest {
  readonly kind: 'unwatch';
  readonly watchId: number;
}

/** Acknowledges the oldest page of a delivery that the client has not acknowledged. */
export interface WatchAck {
  readonly kind: 'watch-ack';
  readonly watchId: number;
  readonly version: number;
  readonly sequence: number;
}

/**
 * Asks for a new delivery of a watch, such as after the client lost a page. `version` names the
 * delivery that the client holds: a request for an older one is late. A delivery that has sent
 * nothing yet is already new: the request does no work.
 */
export interface WatchResyncRequest {
  readonly kind: 'watch-resync';
  readonly watchId: number;
  readonly version: number;
}

export type WatchClientMessage = WatchRequest | UnwatchRequest | WatchAck | WatchResyncRequest;

// ---- Host messages ----------------------------------------------------------------------------

/**
 * The channel is ready for watches: the first message of each channel. Watches of an earlier
 * channel are gone; the client subscribes again, with ids from 1. The bounds are the host's.
 */
export interface WatchReadyMessage {
  readonly kind: 'watch-ready';
  readonly channel: number;
  readonly maxWatches: number;
  readonly maxWatchCells: number;
  readonly maxTotalCells: number;
  readonly maxCredit: number;
}

/**
 * One page of one delivery of a watch. A delivery is the full content of the range at one
 * revision and one result (`runId`), in pages `0..last`. `runId` rises with each result that the
 * hub learns or loses, and is 0 before the first: a page of a lower run is older. A higher
 * `version` of the same watch replaces every page of a lower one: the client drops the lower
 * pages.
 */
export interface WatchPageMessage {
  readonly kind: 'watch-page';
  /** The channel number of `channelUp`: a message of another channel is late. */
  readonly channel: number;
  readonly watchId: number;
  readonly version: number;
  readonly revision: number;
  readonly runId: number;
  readonly sequence: number;
  readonly last: boolean;
  readonly bytes: number;
  /** Existing cells only, row-major. A position that is not listed holds no cell. */
  readonly cells: readonly BridgeCell[];
}

/** The delivered `version` of the watch may have changed at `revision`: a new delivery follows. */
export interface WatchStaleMessage {
  readonly kind: 'watch-stale';
  readonly channel: number;
  readonly watchId: number;
  readonly version: number;
  readonly revision: number;
}

export type WatchRefusalCode =
  'forbidden' | 'unknown-sheet' | 'too-large' | 'too-many' | 'busy' | 'unavailable';

/** The watch is refused or ended. Nothing more comes for it. */
export interface WatchRefusedMessage {
  readonly kind: 'watch-refused';
  readonly channel: number;
  readonly watchId: number;
  readonly code: WatchRefusalCode;
}

/** The watch was removed on request or replaced. Nothing more comes for it. */
export interface WatchRemovedMessage {
  readonly kind: 'watch-removed';
  readonly channel: number;
  readonly watchId: number;
}

/** Access was withdrawn: nothing more comes on the channel. */
export interface WatchDeniedMessage {
  readonly kind: 'watch-denied';
  readonly channel: number;
  readonly code: 'unauthorized' | 'revoked' | 'expired';
}

/** The hub stopped: a shutdown, a new session epoch, or a session that no longer answers. */
export interface WatchClosedMessage {
  readonly kind: 'watch-closed';
  readonly channel: number;
  readonly code: 'shutdown' | 'epoch' | 'closed';
}

export type WatchHostMessage =
  | WatchReadyMessage
  | WatchPageMessage
  | WatchStaleMessage
  | WatchRefusedMessage
  | WatchRemovedMessage
  | WatchDeniedMessage
  | WatchClosedMessage;

// ---- Hub --------------------------------------------------------------------------------------

/**
 * A published result that the host saw: a generation for a revision, with its writer token.
 * Generation 0 says that the result of the revision is gone, such as after a replacement worker:
 * stored values again. Results are ordered as the calculation facade orders them: by writer
 * token, then generation. An older result is late. A result that is gone returns only as `restored`.
 */
export interface WatchResult {
  /** Retire at most this publication when a delayed loss reaches the other reader. */
  readonly lost?: { readonly generation: number; readonly writerToken: number };
  /** A run that started after the last loss report names the lost publication again. */
  readonly restored?: boolean;
  /** The run visible to the editor. A failed calculation can leave a gap between runs. */
  readonly runId?: number;
  readonly revision: number;
  readonly generation: number;
  /** Required for a nonzero generation. Never sent to the client. */
  readonly writerToken?: number;
}

export interface WatchHub {
  /** One message from the audit client, as the host decoded it. Untrusted. */
  receive(raw: unknown): void;
  /**
   * A new channel: earlier watches are gone, and its messages carry a new channel number. The hub
   * sends `watch-ready` first.
   */
  channelUp(): void;
  /** The channel is lost: every watch stops, and no reply of earlier work is sent. */
  channelDown(): void;
  /** A committed edit: its revision and the ranges whose values it may change. */
  invalidate(revision: number, invalidation: BridgeInvalidation): void;
  /** A published result of a calculation, or a result that is gone. */
  result(change: WatchResult): void;
  /** A write was delivered: watches that wait for one (an `uncertain` session) read again. */
  resume(): void;
  /** The host withdrew access. */
  revoke(code: 'unauthorized' | 'revoked' | 'expired'): void;
  /**
   * The host stops the hub: a shutdown, a new session epoch, or a session that no longer answers.
   * The client is told.
   */
  close(code: 'shutdown' | 'epoch' | 'closed'): void;
  /** Stops at once, silently. */
  dispose(): void;
  /** Resolves when no read or step is running or due now. */
  settled(): Promise<void>;
  counters(): WatchCounters;
}

// ---- Limits -----------------------------------------------------------------------------------

/** The most pages of one delivery in flight before an acknowledgement. */
export const MAX_WATCH_CREDIT = 4;

export interface WatchLimits {
  /** Watches of one channel at once. */
  readonly maxWatches: number;
  /** Cell positions of one watch range. */
  readonly maxWatchCells: number;
  /** Cell positions of all watch ranges of the channel together. */
  readonly maxTotalCells: number;
  /** Cells of one facade read (`VIEW_MAX_CELLS`). */
  readonly readCells: number;
  /** Facade reads of one delivery. */
  readonly maxReads: number;
  /** Bytes of one page, header included. The default fits one cell of the longest text. */
  readonly pageBytes: number;
  /** Cells of one page. */
  readonly pageCells: number;
  /** Page bytes of the channel sent and not yet acknowledged. */
  readonly inflightBytes: number;
  /** Retries of a transient read failure, and the first delay (doubled each time). */
  readonly readRetries: number;
  readonly retryMs: number;
  /** New deliveries of one watch before one completes: more refuses the watch (`busy`). */
  readonly restarts: number;
}

export const DEFAULT_WATCH_LIMITS: WatchLimits = Object.freeze({
  maxWatches: 16,
  maxWatchCells: 4_096,
  maxTotalCells: 16_384,
  readCells: 4_096,
  maxReads: 16,
  // One cell of the longest text: 16 + 3 × 32,767 bytes, with the page header.
  pageBytes: 128 * 1024,
  pageCells: 1_024,
  inflightBytes: 256 * 1024,
  readRetries: 3,
  retryMs: 100,
  restarts: 8,
});

/** Validated limits: each may only be lowered from its default, to a positive integer. */
export function watchLimits(overrides: Partial<WatchLimits> = {}): WatchLimits {
  const out: Record<string, number> = { ...DEFAULT_WATCH_LIMITS };
  for (const key of Object.keys(overrides)) {
    if (!Object.hasOwn(DEFAULT_WATCH_LIMITS, key)) throw new RangeError('watch limits');
    const v = overrides[key as keyof WatchLimits];
    const max = DEFAULT_WATCH_LIMITS[key as keyof WatchLimits];
    if (!Number.isSafeInteger(v) || (v as number) < 1 || (v as number) > max)
      throw new RangeError('watch limits');
    out[key] = v as number;
  }
  if (out.pageBytes! > out.inflightBytes!) throw new RangeError('watch limits');
  return Object.freeze(out as unknown as WatchLimits);
}

// ---- Counters ---------------------------------------------------------------------------------

/** Counts of fixed names. No value, name, text, token or identifier. */
export const WATCH_COUNTERS = [
  'received',
  'badMessages',
  'lateMessages',
  'watches',
  'replaced',
  'resyncs',
  'duplicates',
  'removed',
  'refused',
  'stale',
  'deliveries',
  'restarts',
  'reads',
  'readRetries',
  'dropped',
  'parked',
  'pages',
  'cells',
  'pageBytes',
  'acks',
  'badAcks',
  'auditDenied',
  'denied',
  'sendFaults',
  'faults',
] as const;
export type WatchCounter = (typeof WATCH_COUNTERS)[number];
export type WatchCounters = Readonly<Record<WatchCounter, number>>;
