/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The types of the result ledger of one session (server task 2.4; design sections 2, 4, 5 and 7
// of the change `server-workbook-calculation`). Internal to the server: no wire format.
//
// A result generation is immutable. Its identity is the session generation of the open, the writer
// lease token, the logical edit revision and the run id (design section 7: "A result generation
// consists of session generation, logical edit revision and run ID. Check the writer token ...
// separately. A run ID never substitutes for an edit revision."). It is pinned to the snapshot
// of that revision, so a result of another open, lease, revision, run or snapshot is refused.
import type { LogicalRevision, SessionGeneration } from '../workbook-command/types';
import type { CalculatedValue, Unsupported } from '../formula/formula-values';
import type { SheetId } from '../formula-engine/source';
import type { ProofLayer } from '../workbook-source/proven-source';
import type { WorkbookSnapshot } from '../workbook-source/snapshot';

declare const brand: unique symbol;

/** The id of one run of one ledger: 1, 2, 3 ... Never an edit revision. */
export type RunId = number & { readonly [brand]: 'RunId' };

/** The identity of a run and of the result generation that it publishes. */
export interface ResultIdentity {
  readonly generation: SessionGeneration;
  /** The writer lease token (the journal `writerToken`), checked at publication. */
  readonly writerToken: number;
  readonly revision: LogicalRevision;
  readonly runId: RunId;
}

/** The trusted limits of one ledger. Only trusted configuration sets them, never a workbook. */
export interface ResultLimits {
  /** The most result cells of one run. */
  readonly maxResults: number;
  /** The most formula cells that one publication scans to prove completion. */
  readonly maxScan: number;
  /** The most text of all string results of one run, in UTF-16 code units. */
  readonly maxTextUnits: number;
}

/**
 * One result that an evaluator supplies for a formula cell of the pinned snapshot: a typed value
 * or an unsupported result (the reasons of design D7 of `workbook-formulas`). `formula` is the
 * formula text that the evaluator calculated (without `=`; a shared child's moved text), the
 * formula identity: it must equal the text of the cell in the snapshot.
 */
export interface SuppliedResult {
  readonly sheet: SheetId;
  readonly row: number;
  readonly col: number;
  readonly formula: string;
  readonly result: CalculatedValue | Unsupported;
}

/** The outcome of one formula cell in a published generation. Frozen. */
export type CellOutcome =
  | { readonly kind: 'current'; readonly value: CalculatedValue }
  | { readonly kind: 'unsupported'; readonly result: Unsupported };

/** Fixed counts of one generation. */
export interface GenerationCounts {
  /** Formula cells with a current typed value. */
  readonly current: number;
  /** Formula cells with an unsupported result: a completed run that cannot resolve them. */
  readonly unsupported: number;
  /** Formula cells of the snapshot with no result: not reached, blocked or unavailable. */
  readonly missing: number;
  /** Formula cells that the completion scan read. */
  readonly scanned: number;
}

/** Whether every formula of a sheet is current: the condition to clear its stale flag. */
export interface SheetCompletion {
  readonly ordinal: number;
  readonly id: SheetId;
  readonly complete: boolean;
}

/**
 * One immutable published result generation. `proof` holds the current values only, as a proof
 * layer of `snapshot` (`workbook-source/proven-source.ts`): an unsupported result and an imported
 * cache are never proven.
 */
export interface ResultGeneration {
  readonly identity: ResultIdentity;
  /** The sequence of this publication: 1, 2, 3 ... It is the generation of `proof`. */
  readonly sequence: number;
  readonly snapshot: WorkbookSnapshot;
  readonly proof: ProofLayer;
  /** Every formula cell of the snapshot is current. Only then is the whole workbook proven. */
  readonly complete: boolean;
  /** The scan stopped at `maxScan`: completion is not proven. */
  readonly scanLimited: boolean;
  readonly counts: GenerationCounts;
  readonly sheets: readonly SheetCompletion[];
  outcome(sheet: SheetId, row: number, col: number): CellOutcome | undefined;
  /** The outcomes in sheet order, then row, then column. */
  outcomes(): Iterable<{
    readonly sheet: SheetId;
    readonly row: number;
    readonly col: number;
    readonly outcome: CellOutcome;
  }>;
}

/** An opaque run. Only the ledger that made it accepts it. */
export interface RunTicket {
  readonly identity: ResultIdentity;
  /** The pinned snapshot of `identity.revision`. */
  readonly snapshot: WorkbookSnapshot;
}

/** How a run ended without publication. */
export type RunEnd =
  /** A later committed revision made the run obsolete. Its invalidations stay pending. */
  | 'superseded'
  /** The user cancelled. The work stays pending; nothing runs until a new request. */
  | 'cancelled'
  /** The run passed its time limit. Never retried on its own. */
  | 'timeout'
  /** The worker of the evaluator was lost. Never retried on its own. */
  | 'worker-lost'
  /** The lease of the writer moved to another worker. */
  | 'lease-lost';

/** Why the ledger refused a call. A fixed catalog: no value, address or file text. */
export type LedgerRefusalCode =
  /** The ledger was disposed, or fenced by a newer lease. */
  | 'closed'
  /** A view of a lower revision, or of the same revision with another snapshot. */
  | 'revision-order'
  /** The committed package has no snapshot: nothing can be calculated. */
  | 'no-snapshot'
  /** No calculation was requested for the committed revision. */
  | 'not-requested'
  /** A run is in flight: one running run for each session. */
  | 'busy'
  /** The ticket is not the running run of this ledger. */
  | 'unknown-run'
  /** The run ended: cancelled, superseded or failed. */
  | 'run-ended'
  /** The session generation of the ticket is not the session generation of the ledger. */
  | 'wrong-generation'
  /** The lease token of the run is not the current lease token. */
  | 'wrong-lease'
  /** The run is pinned to a revision that is no longer committed. */
  | 'stale-revision'
  /** The run is pinned to another snapshot than the committed one. */
  | 'wrong-snapshot'
  /** A result names no calculable formula cell of the snapshot, or a cell of another sheet. */
  | 'not-formula'
  /** The formula text of a result is not the formula of its cell. */
  | 'wrong-formula'
  /** A result value or unsupported reason outside its type. */
  | 'bad-result'
  /** Two results for one cell. */
  | 'duplicate-result'
  /** A run passed `maxResults` or `maxTextUnits`. */
  | 'too-many-results'
  /** The proof layer refused the current values. */
  | 'proof-refused'
  /** The supplied results stopped with a fault: the run is rejected. */
  | 'source-failed'
  /** A generation published after the save pin: the save would mix two generations. */
  | 'republished'
  /** A bad lease token, limit or argument of the host. */
  | 'bad-argument';

export interface LedgerRefusal {
  readonly ok: false;
  readonly code: LedgerRefusalCode;
}

/** The activity of the ledger for the committed revision. */
export type LedgerActivity = 'idle' | 'queued' | 'calculating';

/** The last run that ended, with how it ended. */
export interface LastRun {
  readonly runId: RunId;
  readonly revision: LogicalRevision;
  readonly end: RunEnd | 'published' | 'rejected';
}

/** A snapshot of the ledger state. Numbers and fixed words only. */
export interface LedgerStatus {
  readonly state: 'open' | 'closed';
  readonly revision: LogicalRevision;
  /** The revision of the published file: an unchanged round trip has this revision. */
  readonly baseline: LogicalRevision;
  readonly activity: LedgerActivity;
  /** The sequence of the published generation, or null. */
  readonly published: number | null;
  /** The published generation is of the committed revision. */
  readonly current: boolean;
  /** Edits after the baseline that no published generation of the committed revision covers. */
  readonly pending: boolean;
  readonly last: LastRun | null;
}

/**
 * The state of one formula cell in the connected view, for the committed revision.
 *
 * - `current`: a verified typed value of the committed revision.
 * - `unsupported`: a completed run of the committed revision cannot resolve the cell: a diagnostic.
 * - `queued`, `calculating`: a requested run of the committed revision has not published.
 * - `cancelled`, `failed`: the last run of the committed revision ended without publication.
 * - `stale`: edits since the last verified result. `previous` is the value of an older generation,
 *   never current, and only while the cell keeps the formula text that the value was proven for.
 * - `stored`: no edit and no result: the imported cache of the file, never proven.
 */
export type CellResultState =
  | { readonly state: 'current'; readonly value: CalculatedValue; readonly sequence: number }
  | {
      readonly state: 'unsupported';
      readonly result: Unsupported;
      readonly sequence: number;
      /** The value of an older generation with the same formula, never current. */
      readonly previous: CalculatedValue | null;
    }
  | {
      readonly state: 'queued' | 'calculating' | 'cancelled' | 'failed' | 'stale';
      readonly previous: CalculatedValue | null;
    }
  | { readonly state: 'stored' };

/**
 * A retained result: the last proven value of a formula cell, with the formula text of the
 * generation that proved it. Never current: a save that writes it checks `formula` against the
 * cell of its pinned snapshot, and writes it as a stale value (the sheet stays not current and
 * the workbook incomplete).
 */
export interface RetainedResult {
  readonly sheet: SheetId;
  readonly row: number;
  readonly col: number;
  readonly formula: string;
  readonly value: CalculatedValue;
}

/** Fixed counters of one ledger, for diagnostics. They never drive a decision. */
export interface LedgerCounters {
  readonly requests: number;
  readonly runs: number;
  readonly staged: number;
  readonly published: number;
  readonly rejected: number;
  readonly superseded: number;
  readonly cancelled: number;
  readonly failed: number;
  readonly scanned: number;
  readonly refused: Readonly<Partial<Record<LedgerRefusalCode, number>>>;
}
