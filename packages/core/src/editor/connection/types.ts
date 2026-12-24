// The typed contract between a connected editor and the host transport (server task 5.1, private
// trial). The host opts in by creating a `ConnectionController` with its own transport; an editor
// without one stays standalone and sends nothing. The host decodes the wire and authorizes every
// message: these types carry only typed operations, revisions, ordinals and fixed codes, never a
// grant, a token or a workbook value outside a typed cell input.
//
// The shapes follow the server design (`openspec/changes/server-workbook-calculation/design.md`,
// section 2): a session generation for each open, a logical edit revision, contiguous request ids
// with durable receipts, and result pages ordered by generation, revision, run and sequence. The
// module is browser safe: it imports only core store types, and no server code.

import type { CellInput, HistorySelection } from '../../store/index.ts';

/** Write one cell or clear the contents of a rectangle. ECMA-376 Part 1, 18.3.1.4
 * (x:c, CT_Cell), 18.18.7 (ST_CellRef) and 18.18.62 (ST_Ref). */
export type ConnectionOp =
  | {
      readonly op: 'setCellValue';
      readonly sheet: string;
      readonly ref: string;
      readonly value: CellInput;
    }
  | { readonly op: 'clearValues'; readonly sheet: string; readonly ref: string };

/** A user command: an edit of typed ops, or a step of the shared history. */
export type ConnectionCommand =
  | {
      readonly kind: 'edit';
      readonly ops: readonly ConnectionOp[];
      readonly selectionBefore: HistorySelection | null;
      readonly selectionAfter: HistorySelection | null;
    }
  | { readonly kind: 'undo' | 'redo' };

/** A rectangle of 0-based cells, inclusive. */
export interface ConnectionRange {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** A receipt of one command, as the writer keeps it. */
export interface ConnectionReceipt {
  readonly requestId: number;
  readonly baseRevision: number;
  /** `baseRevision + 1` when accepted, `baseRevision` for a no-op. */
  readonly revision: number;
  readonly outcome: 'accepted' | 'no-op';
  /** The digest of the canonical command, as the host computed it. Opaque here. */
  readonly contentDigest: string;
}

/** What a committed revision can change: a whole workbook, or bounded ranges of one sheet each. */
export type ConnectionInvalidation =
  | { readonly scope: 'workbook' }
  | {
      readonly scope: 'ranges';
      readonly ranges: readonly { readonly sheet: string; readonly range: ConnectionRange }[];
    };

/**
 * The calculation states of a revision (server design section 4). `stored` is the file's own
 * cache, never evaluated; `stale` marks results that an accepted edit can have changed.
 */
export type CalculationState =
  | 'stored'
  | 'stale'
  | 'queued'
  | 'calculating'
  | 'current'
  | 'unsupported'
  | 'cancelled'
  | 'failed';

/** A refusal code of a command: the writer's fixed catalog, and the session's own codes. */
export type ConnectionRefusalCode =
  | 'malformed'
  | 'too-large'
  | 'unsupported-operation'
  | 'internal-operation'
  | 'mixed-sheets'
  | 'too-many-ranges'
  | 'stale-generation'
  | 'request-gap'
  | 'request-reused'
  | 'request-expired'
  | 'stale-revision'
  | 'busy'
  | 'closed'
  | 'store-refused'
  | 'forbidden';

/**
 * A cell of a result page: its position and its shown text, with the state of its value. A
 * stored error value such as `#N/A` is a value: it keeps `stored`, `stale` or `current`. Only a
 * value that the host cannot show is `error`, with no text.
 */
export interface ConnectionCell {
  readonly row: number;
  readonly col: number;
  readonly text: string;
  /** A proven scalar in plain text. Without the tag the host supplies display text. */
  readonly valueKind?: 'number' | 'string' | 'boolean' | 'error' | 'date' | 'none';
  readonly state: 'stored' | 'stale' | 'current' | 'error';
}

// ---- Messages to the host ---------------------------------------------------------------------

/** Open or resume a session: the generation and the last receipt that the client holds. */
export interface HelloMessage {
  readonly kind: 'hello';
  readonly generation: string | null;
  readonly lastRequestId: number;
  /** This client accepts the `text-conversion` reason on published results. */
  readonly textConversion?: true;
}

/** One command, exactly as sent the first time: a retry sends the same object again. */
export interface CommandMessage {
  readonly kind: 'command';
  readonly generation: string;
  readonly requestId: number;
  readonly baseRevision: number;
  readonly command: ConnectionCommand;
}

/** A bounded view of one sheet, bound to a revision. `viewId` orders the client's views. */
export interface ViewMessage {
  readonly kind: 'view';
  readonly generation: string;
  readonly revision: number;
  readonly viewId: number;
  readonly sheet: string;
  readonly range: ConnectionRange;
  /**
   * The pages that the host may send before the client acknowledges one: the server design keeps
   * four outstanding pages per session (`MAX_OUTSTANDING_PAGES`).
   */
  readonly credit: number;
}

/**
 * The client consumed one page of a view: the host may send one more. A page that the client
 * drops (late, duplicate or of a released view) is never acknowledged.
 */
export interface PageAckMessage {
  readonly kind: 'page-ack';
  readonly generation: string;
  readonly viewId: number;
  /**
   * The run of the page. The host restarts a view for a newer run with a full credit: an
   * acknowledgement of an older run releases no credit of the newer one.
   */
  readonly runId: number;
  readonly sequence: number;
}

/** An explicit calculation of a revision (manual mode, server design section 4). */
export interface CalculateMessage {
  readonly kind: 'calculate';
  readonly generation: string;
  readonly revision: number;
  readonly scope:
    { readonly kind: 'workbook' } | { readonly kind: 'sheet'; readonly sheet: string };
}

/** Stop a view that the client no longer reads: its late pages are dropped anyway. */
export interface ReleaseViewMessage {
  readonly kind: 'release-view';
  readonly generation: string;
  readonly viewId: number;
}

export type ClientMessage =
  | HelloMessage
  | CommandMessage
  | ViewMessage
  | PageAckMessage
  | CalculateMessage
  | ReleaseViewMessage;

// ---- Messages from the host -------------------------------------------------------------------

/**
 * The session as the writer has it: after a hello, and after every reconnect. `receipts` are the
 * contiguous receipts that end at `lastRequestId`, oldest first, as the receipt window keeps them.
 */
export interface OpenedMessage {
  readonly kind: 'opened';
  readonly generation: string;
  readonly revision: number;
  readonly lastRequestId: number;
  /** The oldest request id whose receipt the window still keeps, or 0 for none. */
  readonly oldestRequestId: number;
  readonly receipts: readonly ConnectionReceipt[];
  readonly calculation: CalculationState;
  /** The reason of that state, as the last calculation message carried it. */
  readonly calculationReason?: CalculationReason;
}

/** A durable receipt. `duplicate` marks the reply to a retry of a recorded request. */
export interface ReceiptMessage {
  readonly kind: 'receipt';
  readonly generation: string;
  readonly receipt: ConnectionReceipt;
  readonly duplicate: boolean;
  readonly invalidation: ConnectionInvalidation;
}

/** A definite refusal: nothing was applied, and the request id stays free. */
export interface RefusedMessage {
  readonly kind: 'refused';
  readonly generation: string;
  readonly requestId: number;
  readonly code: ConnectionRefusalCode;
  readonly revision: number;
}

/** Results that a committed revision changed, such as after another step of the history. */
export interface InvalidatedMessage {
  readonly kind: 'invalidated';
  readonly generation: string;
  readonly revision: number;
  readonly invalidation: ConnectionInvalidation;
}

/**
 * Why a run gave no result: a fixed code of the host, never a text. With the state `current`,
 * `limits` says that some formulas need more work than the run can give them.
 * `text-conversion` says that a formula could not convert a value to or from text. A reason describes the
 * workbook. It does not identify a particular cell.
 */
export type CalculationReason = 'forbidden' | 'busy' | 'limits' | 'unavailable' | 'text-conversion';

/** The state of a calculation run of a revision. */
export interface CalculationMessage {
  readonly kind: 'calculation';
  readonly generation: string;
  readonly revision: number;
  readonly runId: number;
  readonly state: CalculationState;
  /**
   * Why a `failed`, `cancelled` or `unsupported` run gave no result, when the host says. A
   * `current` run can have `limits` or `text-conversion` when it published only some results.
   */
  readonly reason?: CalculationReason;
}

/** One ordered page of a view. `last` marks the final page of the view for this result. */
export interface PageMessage {
  readonly kind: 'page';
  readonly generation: string;
  readonly revision: number;
  /**
   * The latest run that the host announced for the session when it read the page, also on a
   * page of stored values, or 0 before any run. A page of an older run than the client knows is
   * late. The state of each cell, never this number, says whether its value is a result.
   */
  readonly runId: number;
  readonly viewId: number;
  readonly sequence: number;
  readonly last: boolean;
  /** The encoded size of the page on the wire, as the host decoded it: at most 256 KiB. */
  readonly bytes: number;
  readonly cells: readonly ConnectionCell[];
}

/** The host withdrew access, or refused a hello: the client stops sending. */
export interface DeniedMessage {
  readonly kind: 'denied';
  readonly code: 'unauthorized' | 'revoked' | 'expired';
}

/** Why a view gives no pages. */
export type ViewRefusalCode =
  'unknown-sheet' | 'too-large' | 'forbidden' | 'unavailable' | 'closed';

/** The host refused a view: it gives no more pages, and the client shows it as failed. */
export interface ViewRefusedMessage {
  readonly kind: 'view-refused';
  readonly generation: string;
  readonly viewId: number;
  readonly revision: number;
  readonly code: ViewRefusalCode;
}

export type HostMessage =
  | OpenedMessage
  | ReceiptMessage
  | RefusedMessage
  | InvalidatedMessage
  | CalculationMessage
  | PageMessage
  | DeniedMessage
  | ViewRefusedMessage;

// ---- Host ports -------------------------------------------------------------------------------

/**
 * What the host gives the controller. `send` takes one message; the host encodes it, sends it on
 * its authorized channel and reports replies through `ConnectionController.receive`. A host
 * reports a lost channel with `channelDown` and a new one with `channelUp`.
 */
export interface ConnectionTransport {
  send(message: ClientMessage): void;
}

/**
 * Callbacks that the host gives the controller. Each runs after the controller finished its state
 * change, in the order of the changes; a callback may call the controller again.
 */
export interface ConnectionPorts {
  /** The status changed. */
  status?(status: ConnectionStatus): void;
  /** An input left the pending inputs: each input settles exactly once. */
  settled?(settlement: InputSettlement): void;
  /** A complete view was published. */
  view?(view: PublishedView): void;
}

/**
 * The encoded size of a command, in bytes, as the host's encoder writes it. Without it, the
 * controller uses a conservative estimate (`estimateCommandBytes`).
 */
export type CommandSize = (command: ConnectionCommand) => number;

/** How an input left the pending inputs. */
export type InputOutcome =
  /** The writer recorded it and changed the workbook. */
  | 'confirmed'
  /** The writer recorded it, and it changed nothing. */
  | 'no-op'
  /** The writer did not take it, or its outcome is unknown: it is kept for correction. */
  | 'kept'
  /** The user dropped it before the writer took it. */
  | 'cancelled'
  /** The session ended before the writer answered. */
  | 'disposed';

export interface InputSettlement {
  readonly inputId: number;
  /** The command of the input, so a port can act on it also when it settles inside `submit`. */
  readonly command: ConnectionCommand;
  readonly outcome: InputOutcome;
  readonly reason: ConnectionRefusalCode | ConnectionFault | null;
  /** The user asked to cancel while it was in flight. */
  readonly cancelRequested: boolean;
  /**
   * For `confirmed` and `no-op`: the revision that the command was based on and the revision
   * after it, from the receipt. Null for every other outcome: nothing was applied, or it is
   * unknown. A mirror of the workbook checks the base before it applies the command.
   */
  readonly baseRevision: number | null;
  readonly revision: number | null;
}

/** Timers of the host realm, injected so that tests run in a fixed order. */
export interface ConnectionScheduler {
  setTimeout(run: () => void, ms: number): unknown;
  clearTimeout(handle: unknown): void;
}

/** The connection as the editor and chrome read it. */
export type ConnectionPhase =
  | 'idle'
  | 'connecting'
  | 'online'
  | 'offline'
  | 'resync-required'
  | 'unauthorized'
  | 'failed'
  | 'disposed';

/** The message of the visible worksheet while the editor follows a writer. @internal */
export type ConnectionNotice =
  | 'waiting'
  | 'stale'
  | 'calculating'
  | 'receiving'
  | 'unconfirmed'
  | 'visible'
  | 'current'
  | 'incomplete'
  | 'limited'
  | 'textConversion'
  | 'error'
  | 'cancelled'
  | 'failed'
  | 'limitReached'
  | 'offline'
  | 'unauthorized'
  | 'retry';

/** The state of the view that the editor shows. */
export type ViewState = 'none' | 'loading' | 'current' | 'stale' | 'failed';

export interface ConnectionStatus {
  readonly phase: ConnectionPhase;
  readonly generation: string | null;
  /** The last confirmed logical edit revision, or -1 before the first open. */
  readonly revision: number;
  /** Inputs that the writer has not confirmed: queued, in flight or waiting for the channel. */
  readonly pending: number;
  /** The encoded bytes of those inputs: at most 512 KiB (`MAX_PENDING_BYTES`). */
  readonly pendingBytes: number;
  /** Pages that wait for a slow reader, not yet acknowledged: at most four. */
  readonly heldPages: number;
  readonly calculation: CalculationState;
  /** Why the last run of the confirmed revision gave no result or only a part, or null. */
  readonly calculationReason: CalculationReason | null;
  readonly view: ViewState;
  /** Why the host refused the view, while the view is `failed` by that refusal; else null. */
  readonly viewRefusal: ViewRefusalCode | null;
  /** The last refusal or fault, as a fixed code, or null. */
  readonly error: ConnectionRefusalCode | ConnectionFault | null;
}

/** A fault of the session itself: never a code of the writer. */
export type ConnectionFault =
  | 'history-base-changed'
  | 'queue-full'
  | 'command-too-large'
  | 'flow-violation'
  | 'resync-exhausted'
  | 'retry-exhausted'
  | 'generation-changed'
  | 'view-gap'
  | 'view-too-large'
  | 'view-refused'
  | 'bad-message'
  | 'unauthorized'
  | 'revoked'
  | 'expired';

/** An input that the writer did not take, kept for correction. */
export interface UnconfirmedInput {
  readonly inputId: number;
  readonly command: ConnectionCommand;
  readonly reason: ConnectionRefusalCode | ConnectionFault | null;
}

/** A complete view of one result, published as one unit. */
export interface PublishedView {
  readonly viewId: number;
  readonly sheet: string;
  readonly range: ConnectionRange;
  readonly revision: number;
  readonly runId: number;
  readonly cells: readonly ConnectionCell[];
}
