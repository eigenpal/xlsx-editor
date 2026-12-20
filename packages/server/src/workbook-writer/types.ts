/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The types of the worker writer (server task 2.3; design section 2, "Edit and result contract",
// and section 5, "Save and recovery", of the change `server-workbook-calculation`). The writer
// keeps one private store of one session in the worker. It applies typed user edits, undo and
// redo, buffers the store changes until the journal reports a durable commit, and maps the logical
// revision of the session to the store revision. It never sees bytes of a command, a digest, a
// request id or a journal frame: the command module and the supervisor own those.
import type {
  CellInput,
  HistorySelection,
  OpRejection,
  StoreChange,
} from '@xlsx-editor.dev/core/store';

declare const brand: unique symbol;

/** The logical revision of a session: 1 at a new open, +1 for each accepted change. Never a store revision. */
export type WriterRevision = number & { readonly [brand]: 'WriterRevision' };

/** The revision counter of the private store. Worker-local, never sent. */
export type StoreRevision = number & { readonly [brand]: 'StoreRevision' };

/**
 * One user edit of a cell (`x:c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4), at an A1 reference
 * (`ST_CellRef`, 18.18.7), or a clear of cell contents (ST_Ref, 18.18.62). The shape of the decoded command: the command module's
 * branded types are assignable to it. The writer copies only the allowed fields.
 */
export type WriterCellEdit =
  | {
      readonly op: 'setCellValue';
      readonly sheet: string;
      readonly ref: string;
      readonly value: CellInput;
    }
  | { readonly op: 'clearValues'; readonly sheet: string; readonly ref: string };

/** A command as the command module decodes it. Only these kinds and this op are allowed. */
export type WriterInput =
  | {
      readonly kind: 'edit';
      readonly baseRevision: number;
      readonly ops: readonly WriterCellEdit[];
      /** The selection metadata of the client (`x:selection`, 18.3.1.78, as a history selection). */
      readonly selectionBefore: HistorySelection | null;
      readonly selectionAfter: HistorySelection | null;
    }
  | { readonly kind: 'undo' | 'redo'; readonly baseRevision: number };

/** The limits of one writer. */
export interface WriterLimits {
  /**
   * The charged bytes that the undo and redo entries keep: at most `HISTORY_BYTES_CONNECTED`
   * (64 MiB) of core, which is the default.
   */
  readonly historyBytes: number;
  /** The most ops of one edit. */
  readonly maxOps: number;
}

/** Why a command was not applied. A fixed catalog: no value, address or file text. */
export type WriterRefusalCode =
  /** The writer was disposed: reopen from the journal. */
  | 'disposed'
  /** A prepared command waits for `commit` or `abandon`. */
  | 'busy'
  /** The base revision is not the committed logical revision. */
  | 'stale-revision'
  /** A field has the wrong primitive type or shape. */
  | 'malformed'
  /** An op or a value type outside the allowlist. */
  | 'unsupported-operation'
  | 'too-many-ops'
  /** The store refused: `storeCode` names its fixed reason. */
  | 'store-refused';

/** The store reasons, as a fixed union: `OpRejection` codes and the history limit. */
export type WriterStoreCode = OpRejection['code'] | 'history-limit';

export interface WriterRefusal {
  readonly ok: false;
  readonly code: WriterRefusalCode;
  readonly storeCode?: WriterStoreCode;
  /** The committed logical revision, unchanged. */
  readonly revision: WriterRevision;
}

/** What a command did to the undo and redo stacks. */
export type HistoryEffect =
  | 'unchanged'
  /** An edit added an undo entry and cleared the redo stack. */
  | 'added'
  /** An undo or a redo moved its entry, with or without a content change. */
  | 'moved'
  /** An undo or a redo whose inverse no longer applied: the store cleared both stacks. */
  | 'cleared';

/** Fixed counts of what a change touched, for the invalidation of readers and results. */
export interface ChangeCounts {
  /** Changed parts. */
  readonly parts: number;
  /** Cells that an edit wrote. */
  readonly cells: number;
  /** Rows that an undo or a redo put back whole. Each one can hold formulas outside the edit. */
  readonly rows: number;
  /** Side-effect ops of the store, such as the stale flag or the calculation chain drop. */
  readonly effects: number;
  /** Parts or styles put back whole, or an op that a reader cannot place: invalidate everything. */
  readonly wholeWorkbook: boolean;
}

/** An opaque prepared command. Only the writer that made it can commit or abandon it. */
export interface PendingTicket {
  readonly [brand]: 'PendingTicket';
}

export interface Prepared {
  readonly ok: true;
  readonly ticket: PendingTicket;
  readonly baseRevision: WriterRevision;
  /** The proposed logical revision: the base for a no-op, else base + 1. */
  readonly revision: WriterRevision;
  /** `no-op`: the store found no content change, and the revision stays. */
  readonly outcome: 'accepted' | 'no-op';
  readonly history: HistoryEffect;
  /** The store reason of an undo or redo whose inverse no longer applied (`history: 'cleared'`). */
  readonly stepRefused?: WriterStoreCode;
  /**
   * The selection to show after the command: the selection after of an edit, the selection
   * before of the entry that an undo reverts, or the selection after of the entry that a redo
   * applies. Null when the history kept none.
   */
  readonly selection: HistorySelection | null;
  readonly changed: ChangeCounts;
}

export type PrepareResult = Prepared | WriterRefusal;

/** A durable journal answer for a prepared command. */
export interface DurableCommit {
  /** The journal sequence of the command frame: positive and increasing. */
  readonly sequence: number;
}

export type CommitResult =
  | { readonly ok: true; readonly revision: WriterRevision }
  | { readonly ok: false; readonly fault: 'unknown-ticket' | 'bad-sequence' | 'disposed' };

/** A journal record to replay: its receipt revision and outcome, and its sequence. */
export interface ReplayRecord {
  readonly revision: number;
  readonly outcome: 'accepted' | 'no-op';
  readonly sequence: number;
}

export type ReplayFault =
  'disposed' | 'busy' | 'refused' | 'revision-mismatch' | 'outcome-mismatch' | 'bad-sequence';

export type ReplayResult =
  | { readonly ok: true; readonly revision: WriterRevision }
  | { readonly ok: false; readonly fault: ReplayFault };

/** A store change, released only after a durable commit, with the logical revisions. */
export interface WriterChange {
  /** Identity of the writer that released this commit. Stays inside one worker. */
  readonly owner: object;
  readonly fromRevision: WriterRevision;
  readonly toRevision: WriterRevision;
  /** The journal sequence of the command. */
  readonly sequence: number;
  readonly replayed: boolean;
  /** The committed store change: its ops, the inverse ops of an undo or redo included, and parts. */
  readonly change: StoreChange;
  readonly counts: ChangeCounts;
}

/** The worker-local counters of one writer. Numbers only. */
export interface WriterCounters {
  readonly prepared: number;
  readonly committed: number;
  readonly abandoned: number;
  readonly disposed: number;
  readonly noOps: number;
  readonly historyMoves: number;
  readonly historyClears: number;
  readonly refused: Readonly<Partial<Record<WriterRefusalCode, number>>>;
  readonly replayed: number;
  readonly replayFaults: number;
  /** Store changes released to subscribers. */
  readonly released: number;
  /** Subscriber calls that threw. The writer state does not depend on them. */
  readonly listenerErrors: number;
  readonly snapshots: number;
  /** Checkpoint images written. */
  readonly checkpoints: number;
  /** Sums of the released change counts. */
  readonly cells: number;
  readonly rows: number;
  readonly parts: number;
  readonly effects: number;
  readonly wholeWorkbook: number;
}
