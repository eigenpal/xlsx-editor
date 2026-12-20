/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The ordered client command of a connected workbook session: the typed subset that a client can
 * send, its persisted receipt, and the typed refusals of the command boundary.
 *
 * Internal to the server. There is no published wire format and no client yet. The boundary owns an
 * allowlist: a client batch carries only `setCellValue`, and undo and redo carry no operations. Every
 * other store operation is refused before it reaches `WorkbookDocumentStore.transact`.
 *
 * Revisions are logical edit revisions. The first is 1 at open (`OPEN_REVISION`). They are
 * persisted and never equal to a store revision, which restarts on every reopen.
 */
import type { HistorySelection } from '@xlsx-editor.dev/core/store';

declare const brand: unique symbol;
type Brand<T, B extends string> = T & { readonly [brand]: B };

/** A logical edit revision: 1 at open, one more for each accepted change, the same for a no-op. */
export type LogicalRevision = Brand<number, 'LogicalRevision'>;
/** The client retry key: 1, 2, 3 ... in order, scoped to one session generation. */
export type RequestId = Brand<number, 'RequestId'>;
/** The opaque generation of one open, from the access session. Compared as an exact string. */
export type SessionGeneration = Brand<string, 'SessionGeneration'>;
/** SHA-256 of the canonical command bytes, as 64 lowercase hexadecimal digits. */
export type ContentDigest = Brand<string, 'ContentDigest'>;

/**
 * The value of one cell, as the store's `CellInput` takes it. The type field decides the cell
 * type, never the text: a string that looks like a number or a formula stays a string.
 *
 * The store turns it into a cell (`c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4) whose `t` attribute
 * (`ST_CellType`, 18.18.11) and children follow the core `CellInput` rules. A formula becomes `f`
 * (`CT_CellFormula`, 18.3.1.40) with no cached value. The boundary only checks the shape and the
 * bounds.
 */
export type ClientCellValue =
  /** Finite. `-0` is read as `0`. */
  | { readonly type: 'number'; readonly value: number }
  /** At most `MAX_CELL_TEXT` UTF-16 code units, well formed. A byte order mark and controls stay. */
  | { readonly type: 'string'; readonly value: string }
  | { readonly type: 'boolean'; readonly value: boolean }
  /** Formula text without the leading `=`. The store tokenizer checks the syntax. */
  | { readonly type: 'formula'; readonly text: string }
  /** An ISO 8601 date or date and time without a zone, kept as written. */
  | { readonly type: 'date'; readonly iso: string }
  | { readonly type: 'empty' };

/**
 * The only operation that a client batch can carry. `ref` is one cell as an `ST_CellRef`
 * (ECMA-376 Part 1, 18.18.7), in the canonical form: uppercase, no `$`, no leading zero.
 */
export interface ClientOp {
  readonly op: 'setCellValue';
  readonly sheet: string;
  readonly ref: string;
  readonly value: ClientCellValue;
}

/**
 * The selection that the history keeps with an edit (the core `HistorySelection`). 0-based cells and
 * ranges, as the `selection` element holds them (`CT_Selection`, ECMA-376 Part 1, 18.3.1.78;
 * `sqref` is an `ST_Sqref`, 18.18.76). `ranges` holds 2 to 64 ranges with `activeRange`, or neither
 * is present.
 */
export type ClientSelection = HistorySelection;

/** One edit batch. All operations name one worksheet. */
export interface EditCommand {
  readonly kind: 'edit';
  readonly baseRevision: LogicalRevision;
  readonly ops: readonly ClientOp[];
  readonly selectionBefore: ClientSelection | null;
  readonly selectionAfter: ClientSelection | null;
}

/** Undo or redo of the session's own history. A new logical revision when it changes the workbook. */
export interface HistoryCommand {
  readonly kind: 'undo' | 'redo';
  readonly baseRevision: LogicalRevision;
}

export type ClientCommand = EditCommand | HistoryCommand;
export type CommandKind = ClientCommand['kind'];

/**
 * A decoded command and its canonical bytes. Only `decodeCommand` and `decodeRecord` make one, so
 * the bytes always equal the canonical encoding of `command`.
 */
export interface CommandEnvelope {
  readonly generation: SessionGeneration;
  readonly requestId: RequestId;
  readonly command: ClientCommand;
  /** The canonical command bytes: the digest input and the command part of the record. */
  readonly canonical: Uint8Array;
}

/** The durable result of one command. Journaled with the command before the reply. */
export interface EditReceipt {
  readonly requestId: RequestId;
  readonly kind: CommandKind;
  readonly baseRevision: LogicalRevision;
  /** `baseRevision + 1` when accepted, `baseRevision` for a no-op. */
  readonly revision: LogicalRevision;
  readonly outcome: 'accepted' | 'no-op';
  readonly contentDigest: ContentDigest;
}

/** One persisted record: the receipt and the command that it answers. */
export interface CommandRecord {
  readonly receipt: EditReceipt;
  readonly command: ClientCommand;
  readonly canonical: Uint8Array;
}

/** The receipt window inside a checkpoint. */
export interface ReceiptSnapshot {
  readonly revision: LogicalRevision;
  /** The highest request id with a receipt, or 0. */
  readonly lastRequestId: number;
  /** Contiguous request ids that end at `lastRequestId`, oldest first. */
  readonly receipts: readonly EditReceipt[];
}

/** The fields that a refusal can name: a fixed catalog, never a value from the input. */
export type CommandField =
  | 'body'
  | 'protocol'
  | 'generation'
  | 'requestId'
  | 'baseRevision'
  | 'kind'
  | 'ops'
  | 'op'
  | 'sheet'
  | 'ref'
  | 'value'
  | 'selection';

export type CommandRefusalCode =
  /** Not a command of this protocol, or a value outside its type. */
  | 'malformed'
  /** The input or its record is larger than the limits. */
  | 'too-large'
  /** A public store operation that the boundary does not take yet. */
  | 'unsupported-operation'
  /** An inverse, derived or side-effect operation. Never a client operation. */
  | 'internal-operation'
  /** One batch names two worksheets. */
  | 'mixed-sheets'
  /** A selection with more ranges than the history keeps. */
  | 'too-many-ranges'
  /** The digest port failed. Nothing was applied. */
  | 'digest-failed'
  /** The command belongs to another open of the workbook. */
  | 'stale-generation'
  /** The request id skips the next id. */
  | 'request-gap'
  /** The request id already has a receipt for other content. */
  | 'request-reused'
  /** The receipt of the request id left the window. The client must resynchronize. */
  | 'request-expired'
  /** The base revision is not the current revision. */
  | 'stale-revision'
  /** Another command of the session is in flight. */
  | 'busy'
  /** The window was closed after an unknown journal outcome. */
  | 'closed';

/** A definite refusal: nothing was applied, and the request id stays free. */
export interface CommandRefusal {
  readonly ok: false;
  readonly code: CommandRefusalCode;
  readonly field?: CommandField;
  /** The unchanged current revision, when the window answers. */
  readonly revision?: LogicalRevision;
}

export type ReplayFaultCode =
  | 'malformed'
  | 'too-large'
  /** The record bytes are not the canonical encoding of what they hold. */
  | 'non-canonical'
  /** The digest in the receipt does not match the command. */
  | 'digest-mismatch'
  | 'digest-failed'
  /** The receipt does not answer the command, or its revisions do not match its outcome. */
  | 'inconsistent'
  /** The record does not follow the window: wrong request id or base revision. */
  | 'sequence'
  | 'closed';

/** A persisted record or snapshot that cannot be restored. The session must not continue from it. */
export interface ReplayFault {
  readonly ok: false;
  readonly fault: ReplayFaultCode;
}

/** SHA-256 of the given bytes: 32 bytes. Injected, so the worker bundle needs no `node:` module. */
export type DigestPort = (bytes: Uint8Array) => Promise<Uint8Array>;
