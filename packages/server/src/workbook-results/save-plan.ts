/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The plan of the save copy of one save decision (server task 2.4; design section 5). It is the
// typed input of the disposable cache writer, which applies it through
// `WorkbookDocumentStore.transact` on a store over the pinned package. This file writes no XML:
// the writer escapes and serializes.
//
// - A current formula cell gets a typed cache (`x:c`, `CT_Cell`, ECMA-376 Part 1, 18.3.1.4): its
//   type is `n`, `str`, `b` or `e` of `ST_CellType` (18.18.11), and its value goes to `x:v`
//   (18.3.1.96). A date is a number serial, as the engine gives it.
// - An unresolved cell (an unsupported result, or no result) keeps its previous cache: nothing is
//   fabricated. The previous cache is the last verified value of the session for the same formula
//   (`CT_CellFormula`, 18.3.1.40, the same decoded text in the pinned snapshot), from the retained
//   results of the ledger; it replaces the imported cache, which is never proof (design section
//   4). With no such value, the cell keeps the cache of the pinned package, if any. A previous
//   value is never current: its write is marked `previous`, and its sheet is never cleared.
// - The plan lists the unsupported cells with their reasons, bounded.
// - The flags of `x:calcPr` (`CT_CalcPr`, 18.2.2) and `x:sheetCalcPr` (`CT_SheetCalcPr`,
//   18.3.1.79): a sheet flag is cleared only on a sheet whose formulas are all current, and set
//   on each sheet with an unresolved formula. A plan of kept caches sets it on each worksheet
//   that holds a formula, or that the bounded scan cannot show to be free of formulas, and keeps
//   it on the others. The workbook flag is cleared, and `calcCompleted` is true, only for a
//   generation that proves the whole workbook current. Otherwise `fullCalcOnLoad` is set, and
//   `calcCompleted` is false.
// - Cache writes are derived writes: they never add or drop a calculation chain entry
//   (`/xl/calcChain.xml`, `CT_CalcChain`, 18.6.2). The chain removal rule of formula edits stays
//   with the live store.
import type { FormulaError } from '../formula/formula-values';
import type { UnsupportedReason } from '../formula-engine/reasons';
import type { CalculatedValue } from '../formula/formula-values';
import type { SheetId } from '../formula-engine/source';
import type { LogicalRevision, SessionGeneration } from '../workbook-command/types';
import { snapshotCellSource } from '../workbook-source/sheet-reader';
import type { WorkbookSnapshot } from '../workbook-source/snapshot';
import type { SaveDecision } from './save-policy';
import { otherSheetsMayHoldFormulas } from './generation';
import { unseenFormulaSheets } from './unseen-formulas';
import type { RetainedResult, ResultIdentity } from './types';

/** The most unsupported cells that a plan lists with their reasons. */
export const MAX_LISTED_UNRESOLVED = 256;

/** The most retained results that one plan reads: the default `maxResults` of the ledger. */
export const MAX_RETAINED_READ = 262_144;

/** The most formula cells that a plan of kept caches scans for its sheet flags. */
export const MAX_FLAG_SCAN = 1_048_576;

/** The longest text that core writes to a cell, in UTF-16 code units (`MAX_CELL_TEXT` of core). */
export const MAX_CACHED_TEXT = 32_767;

/** Whether a save can write `value` as a cache: a text longer than a cell holds cannot be. */
export const cacheable = (value: CalculatedValue): boolean =>
  value.kind !== 'string' || value.text.length <= MAX_CACHED_TEXT;

/** The typed cache of one cell: the `t` attribute and the value for `x:v`. */
export type CacheValue =
  | { readonly type: 'n'; readonly value: number }
  | { readonly type: 'str'; readonly text: string }
  | { readonly type: 'b'; readonly value: boolean }
  | { readonly type: 'e'; readonly code: FormulaError };

export interface CacheWrite {
  readonly sheet: SheetId;
  /** The 0-based position of the sheet in `x:sheets`. */
  readonly ordinal: number;
  readonly row: number;
  readonly col: number;
  readonly cache: CacheValue;
  /** The last verified value of an older generation: written, but never current. */
  readonly previous?: true;
}

export interface UnresolvedCell {
  readonly sheet: SheetId;
  readonly row: number;
  readonly col: number;
  readonly reason: UnsupportedReason;
  readonly subject?: string;
}

/** What a save copy is pinned to: the committed revision, its snapshot, the open and the lease. */
export interface SavePin {
  readonly generation: SessionGeneration;
  readonly writerToken: number;
  readonly revision: LogicalRevision;
  readonly snapshot: WorkbookSnapshot;
  /**
   * The sequence of the published generation at the pin, or null with none. A pin of the ledger
   * always has it: a later publication changes the current and the retained values together, so
   * the save of the pin is refused. A pin without it checks no publication.
   */
  readonly sequence?: number | null;
}

export interface CacheWritePlan {
  readonly pin: SavePin;
  /** The identity of the generation whose values the plan writes, or null for kept caches. */
  readonly results: ResultIdentity | null;
  /** The current values, then the previous values (`previous: true`), in sheet order each. */
  readonly writes: readonly CacheWrite[];
  /** The writes of previous values. */
  readonly previous: number;
  readonly unresolved: {
    /**
     * Formula cells that keep their prior cache: unsupported or not calculated. Null: all of
     * them, or a count that is not known (a scan limit, a formula that the source does not give,
     * or a sheet that is not a modeled worksheet but can hold formula cells).
     */
    readonly count: number | null;
    /** The first unsupported cells in sheet order, at most `MAX_LISTED_UNRESOLVED`. */
    readonly listed: readonly UnresolvedCell[];
  };
  readonly sheets: readonly {
    readonly ordinal: number;
    readonly id: SheetId;
    /** `clear`: every formula is current; `set`: a formula is unresolved; `keep`: no change. */
    readonly fullCalcOnLoad: 'clear' | 'set' | 'keep';
  }[];
  readonly workbook: {
    readonly fullCalcOnLoad: 'clear' | 'set';
    readonly calcCompleted: boolean;
  };
  readonly calcChain: 'unchanged';
}

export type PlanResult =
  /** No save copy: save the committed package as it is. */
  | { readonly ok: true; readonly plan: null }
  | { readonly ok: true; readonly plan: CacheWritePlan }
  /** The decision writes nothing, or its generation is not of the pinned revision and snapshot. */
  | { readonly ok: false; readonly code: 'not-a-save' | 'wrong-generation' };

const freezeAll = <T>(items: T[]): readonly T[] =>
  Object.freeze(items.map((i) => Object.freeze(i)));

const cacheOf = (v: CalculatedValue): CacheValue =>
  Object.freeze(
    v.kind === 'number'
      ? { type: 'n' as const, value: v.value }
      : v.kind === 'string'
        ? { type: 'str' as const, text: v.text }
        : v.kind === 'boolean'
          ? { type: 'b' as const, value: v.value }
          : { type: 'e' as const, code: v.code }
  );

const keyOf = (sheet: SheetId, row: number, col: number) => `${sheet}\u0000${row}\u0000${col}`;

/**
 * The writes of previous values: each retained result whose cell is a formula cell of the pinned
 * snapshot with the same text, and that `resolved` does not hold. At most `MAX_RETAINED_READ` are
 * read. Sorted by sheet, then row, then column. With no source of the snapshot, nothing proves an
 * identity, and no previous value is written.
 */
function previousWrites(
  pin: SavePin,
  retained: Iterable<RetainedResult>,
  resolved: (sheet: SheetId, row: number, col: number) => boolean
): CacheWrite[] {
  const source = snapshotCellSource(pin.snapshot);
  if (!source) return [];
  const ordinals = new Map(pin.snapshot.sheets.map((s) => [s.id, s.ordinal]));
  const seen = new Set<string>();
  const out: CacheWrite[] = [];
  let read = 0;
  for (const r of retained) {
    if (read >= MAX_RETAINED_READ) break;
    read += 1;
    const { sheet, row, col, formula, value } = r;
    const ordinal = ordinals.get(sheet);
    if (ordinal === undefined || typeof formula !== 'string') continue;
    // Identity: the same formula of the same cell. A replaced formula has no previous value.
    const cell = source.cell(sheet, row, col);
    if (cell.kind !== 'formula' || (cell.type !== 'normal' && cell.type !== 'shared')) continue;
    if (cell.text !== formula || resolved(sheet, row, col)) continue;
    const key = keyOf(sheet, row, col);
    if (seen.has(key)) continue;
    seen.add(key);
    out.push({ sheet, ordinal, row, col, cache: cacheOf(value), previous: true });
  }
  return out.sort((a, b) => a.ordinal - b.ordinal || a.row - b.row || a.col - b.col);
}

/**
 * The worksheets of a plan of kept caches whose flag is set: each that holds a formula, also one
 * that the source does not give (`unseen-formulas.ts`). With no source, or past `MAX_FLAG_SCAN`
 * formula cells, each worksheet not yet found.
 */
function formulaSheets(snapshot: WorkbookSnapshot): (id: SheetId) => boolean {
  const worksheets = new Set(snapshot.sheets.filter((s) => s.worksheet).map((s) => s.id));
  const source = snapshotCellSource(snapshot);
  if (!source) return (id) => worksheets.has(id);
  const found = new Set<SheetId>(unseenFormulaSheets(snapshot));
  let scanned = 0;
  for (const place of source.formulas()) {
    if (found.size === worksheets.size) break;
    if (scanned >= MAX_FLAG_SCAN) return (id) => worksheets.has(id);
    scanned += 1;
    found.add(place.sheet);
  }
  return (id) => found.has(id) && worksheets.has(id);
}

/**
 * The plan of `decision` at `pin`. `retained` gives the last verified values of the session
 * (`ResultLedger.retained`): each previous value of an unresolved cell with the same formula is
 * written as a previous value.
 */
export function cacheWritePlan(
  decision: SaveDecision,
  pin: SavePin,
  retained: Iterable<RetainedResult> = []
): PlanResult {
  if (decision.action !== 'save') return { ok: false, code: 'not-a-save' };
  if (decision.caches === 'none') return { ok: true, plan: null };
  if (decision.caches === 'kept') {
    const previous = previousWrites(pin, retained, () => false);
    const flagged = formulaSheets(pin.snapshot);
    const withPrevious = new Set(previous.map((w) => w.sheet));
    return {
      ok: true,
      plan: Object.freeze({
        pin,
        results: null,
        writes: freezeAll(previous),
        previous: previous.length,
        unresolved: Object.freeze({ count: null, listed: Object.freeze([]) }),
        sheets: freezeAll(
          pin.snapshot.sheets.map((s) => ({
            ordinal: s.ordinal,
            id: s.id,
            fullCalcOnLoad:
              flagged(s.id) || withPrevious.has(s.id) ? ('set' as const) : ('keep' as const),
          }))
        ),
        workbook: Object.freeze({ fullCalcOnLoad: 'set' as const, calcCompleted: false }),
        calcChain: 'unchanged' as const,
      }),
    };
  }
  const g = decision.generation;
  if (
    g.snapshot !== pin.snapshot ||
    g.identity.revision !== pin.revision ||
    g.identity.generation !== pin.generation ||
    (pin.sequence !== undefined && g.sequence !== pin.sequence)
  )
    return { ok: false, code: 'wrong-generation' };
  const ordinals = new Map(pin.snapshot.sheets.map((s) => [s.id, s.ordinal]));
  const writes: CacheWrite[] = [];
  const listed: UnresolvedCell[] = [];
  // The sheets with a current value that no cell can hold: such a cell keeps a previous value of
  // its formula, or its prior cache, so its sheet and the workbook are not current.
  const uncacheable = new Set<SheetId>();
  const long = new Set<string>();
  for (const { sheet, row, col, outcome } of g.outcomes()) {
    const ordinal = ordinals.get(sheet)!;
    if (outcome.kind === 'current') {
      writes.push({ sheet, ordinal, row, col, cache: cacheOf(outcome.value) });
      if (!cacheable(outcome.value)) {
        uncacheable.add(sheet);
        long.add(keyOf(sheet, row, col));
      }
    } else if (listed.length < MAX_LISTED_UNRESOLVED) {
      const { reason, subject } = outcome.result;
      listed.push({ sheet, row, col, reason, ...(subject === undefined ? {} : { subject }) });
    }
  }
  // A complete generation with every value cacheable has no unresolved cell: no previous value
  // applies. A current value that no cell can hold takes the previous value of its formula.
  const complete = new Set(
    g.sheets.filter((s) => s.complete && !uncacheable.has(s.id)).map((s) => s.id)
  );
  const whole = g.complete && uncacheable.size === 0;
  const previous = whole
    ? []
    : previousWrites(
        pin,
        retained,
        (sheet, row, col) =>
          complete.has(sheet) ||
          (g.outcome(sheet, row, col)?.kind === 'current' && !long.has(keyOf(sheet, row, col)))
      );
  return {
    ok: true,
    plan: Object.freeze({
      pin,
      results: g.identity,
      writes: freezeAll([...writes, ...previous]),
      previous: previous.length,
      unresolved: Object.freeze({
        // A formula that the source does not give has no count: the count is not known. So is
        // one of a sheet that is not a modeled worksheet but can hold formula cells (an opaque
        // part, for example one in another namespace): the generation counts none of its cells.
        count:
          g.scanLimited ||
          unseenFormulaSheets(pin.snapshot).size > 0 ||
          otherSheetsMayHoldFormulas(pin.snapshot)
            ? null
            : g.counts.unsupported + g.counts.missing,
        listed: freezeAll(listed),
      }),
      sheets: freezeAll(
        g.sheets.map((s) => ({
          ordinal: s.ordinal,
          id: s.id,
          fullCalcOnLoad: complete.has(s.id) ? ('clear' as const) : ('set' as const),
        }))
      ),
      workbook: Object.freeze(
        whole
          ? { fullCalcOnLoad: 'clear' as const, calcCompleted: true }
          : { fullCalcOnLoad: 'set' as const, calcCompleted: false }
      ),
      calcChain: 'unchanged' as const,
    }),
  };
}
