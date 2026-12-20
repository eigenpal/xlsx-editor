// The typed contract of connected watches on the client side (server task 5.1, opt-in): an
// authorized audit page asks the host to deliver the values of a few bounded ranges again after
// each change that can reach them, such as one total cell while the grid shows other rows. The
// shapes mirror the watch messages of the host's audit endpoint; this module imports no server
// code, only the cell and range types of the connection contract (`../types.ts`).
//
// The watch messages are not connection messages: the host carries them on its own endpoint, for
// audit clients that it authorized, and checks that authority again at each request, read and
// delivery. The client holds no grant and no token.

import type { ConnectionCell, ConnectionRange } from '../types.ts';

// ---- Messages to the host ---------------------------------------------------------------------

/**
 * Subscribes one bounded range. `watchId` rises strictly on the channel, from 1. `replaces`
 * names a watch of the channel that this one replaces: both change, or neither does.
 */
export interface WatchSubscribeMessage {
  readonly kind: 'watch';
  readonly watchId: number;
  readonly sheet: string;
  readonly range: ConnectionRange;
  /** Pages that the client takes before an acknowledgement. */
  readonly credit: number;
  readonly replaces?: number;
}

export interface WatchUnsubscribeMessage {
  readonly kind: 'unwatch';
  readonly watchId: number;
}

/** Acknowledges the oldest page of the delivery that the client has not acknowledged. */
export interface WatchAckMessage {
  readonly kind: 'watch-ack';
  readonly watchId: number;
  readonly version: number;
  readonly sequence: number;
}

/** Asks for a new delivery of the version that the client holds, such as after a lost page. */
export interface WatchResyncMessage {
  readonly kind: 'watch-resync';
  readonly watchId: number;
  readonly version: number;
}

export type WatchClientMessage =
  WatchSubscribeMessage | WatchUnsubscribeMessage | WatchAckMessage | WatchResyncMessage;

// ---- Messages from the host -------------------------------------------------------------------

/** The channel is ready: the first message of each channel. Earlier watches are gone. */
export interface WatchReadyMessage {
  readonly kind: 'watch-ready';
  readonly channel: number;
  readonly maxWatches: number;
  readonly maxWatchCells: number;
  readonly maxTotalCells: number;
  readonly maxCredit: number;
}

/**
 * One page of one delivery: the whole range at one revision and one run, in pages from sequence
 * 0 to `last`, existing cells only, row-major. A higher `version` replaces a lower one.
 */
export interface WatchPageMessage {
  readonly kind: 'watch-page';
  readonly channel: number;
  readonly watchId: number;
  readonly version: number;
  readonly revision: number;
  readonly runId: number;
  readonly sequence: number;
  readonly last: boolean;
  readonly bytes: number;
  readonly cells: readonly ConnectionCell[];
}

/** The delivery `version` may have changed at `revision`: a new delivery follows. */
export interface WatchStaleMessage {
  readonly kind: 'watch-stale';
  readonly channel: number;
  readonly watchId: number;
  readonly version: number;
  readonly revision: number;
}

export type WatchRefusalCode =
  'forbidden' | 'unknown-sheet' | 'too-large' | 'too-many' | 'busy' | 'unavailable';

/** The watch is refused or ended: nothing more comes for it. */
export interface WatchRefusedMessage {
  readonly kind: 'watch-refused';
  readonly channel: number;
  readonly watchId: number;
  readonly code: WatchRefusalCode;
}

/** The watch was removed on request or replaced: nothing more comes for it. */
export interface WatchRemovedMessage {
  readonly kind: 'watch-removed';
  readonly channel: number;
  readonly watchId: number;
}

export type WatchDenialCode = 'unauthorized' | 'revoked' | 'expired';

/** Access was withdrawn: nothing more comes on the channel. */
export interface WatchDeniedMessage {
  readonly kind: 'watch-denied';
  readonly channel: number;
  readonly code: WatchDenialCode;
}

/** The host stopped the watches: a shutdown, a new session epoch, or a lost session. */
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

// ---- The client -------------------------------------------------------------------------------

/**
 * What the host gives the client: the send side of its audit endpoint. `watch` returns false when
 * the message was not sent; the client then waits for the next `watch-ready`. Host messages reach
 * the client through `WatchClient.receive`.
 */
export interface WatchTransport {
  watch(message: WatchClientMessage): boolean;
}

/**
 * The session that the watches read: the generation of the connection's `opened` message. A
 * different generation is another session, whose values the client never shows.
 */
export interface WatchSessionIdentity {
  readonly generation: string;
}

/**
 * The host's statement that this page is an authorized audit client of the session. Only `audit`
 * exists. The host still decides each request, read and delivery; the client holds no grant.
 */
export type WatchAuthorization = 'audit';

export interface WatchClientOptions {
  readonly transport: WatchTransport;
  readonly session: WatchSessionIdentity;
  readonly authorization: WatchAuthorization;
  /** Pages before an acknowledgement, 1 to 4; the host's bound lowers it. Default 4. */
  readonly credit?: number;
}

/** A bounded range of one sheet, by its name (`x:sheet/@name`). */
export interface WatchTarget {
  readonly sheet: string;
  readonly range: ConnectionRange;
}

/**
 * - `waiting`: no channel yet; nothing is sent until the host's `watch-ready`.
 * - `ready`: the channel is up.
 * - `offline`: the channel was lost; the next `watch-ready` subscribes again.
 * - `denied`, `closed`, `disposed`: final; nothing is sent again.
 */
export type WatchClientPhase = 'waiting' | 'ready' | 'offline' | 'denied' | 'closed' | 'disposed';

export interface WatchClientStatus {
  readonly phase: WatchClientPhase;
  /** The channel of the last `watch-ready`, 0 before the first. */
  readonly channel: number;
  /** Why the client is `denied` or `closed`; `session` when another session was observed. */
  readonly code: WatchDenialCode | 'shutdown' | 'epoch' | 'closed' | 'session' | null;
}

/**
 * The state of one watch:
 * - `waiting`: not subscribed on a channel yet.
 * - `loading`: subscribed; no complete delivery yet.
 * - `current`: a complete delivery, and no change can have reached it since.
 * - `stale`: a complete delivery that a change, a new delivery or a lost channel may have changed.
 * - `refused`: the host refused or ended the watch (see `refusal`); its last delivery stays stale.
 * - `ended`: access was withdrawn, the session ended or the client was disposed: no values.
 */
export type WatchState = 'waiting' | 'loading' | 'current' | 'stale' | 'refused' | 'ended';

export interface WatchSnapshot {
  readonly key: number;
  readonly target: WatchTarget;
  readonly state: WatchState;
  /** The refusal of the watch, or of its last replacement, which kept the watch as it was. */
  readonly refusal: WatchRefusalCode | null;
  /** The revision and run of the held delivery, or null without one. */
  readonly revision: number | null;
  readonly runId: number | null;
  /** The cells that the held delivery lists. */
  readonly cells: number;
}

/**
 * One position of a watch. `fresh` says whether the delivery is current or stale; the cell's own
 * `state` says what its value is (stored, stale, a current result, or an error).
 * - `missing`: no delivery holds the position, or it is outside the range.
 * - `empty`: the held delivery lists no cell there.
 * - `cell`: the held delivery lists this cell.
 */
export type WatchedCell =
  | { readonly kind: 'missing' }
  | { readonly kind: 'empty'; readonly fresh: 'current' | 'stale' }
  | { readonly kind: 'cell'; readonly fresh: 'current' | 'stale'; readonly cell: ConnectionCell };

/** Why the client refused a call: a host bound, a busy replacement or a final phase. */
export type WatchCallRefusal =
  'target' | 'too-large' | 'too-many' | 'busy' | 'unknown' | 'denied' | 'closed' | 'disposed';

export type WatchCallResult =
  | { readonly ok: true; readonly key: number }
  | { readonly ok: false; readonly code: WatchCallRefusal };

/** Counts of fixed names: no value, name, text or identifier. */
export interface WatchClientCounters {
  readonly received: number;
  readonly bad: number;
  readonly late: number;
  readonly pages: number;
  readonly acks: number;
  readonly resyncs: number;
  readonly sendFailures: number;
}
