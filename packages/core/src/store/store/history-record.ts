// The record of the history of a store (change `workbook-action-performance`, task 4.3): the
// charge of an entry on both stacks (`history-charge.ts`), and the test reader of the history of
// each store, with the test default of its byte limit. The test state is dead code in the
// package build: each use is behind the build guard.

import { countWork } from '../work-probe.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The charge of an entry, in bytes. */
export interface HistoryCharge {
  /** What the entry holds now, as an undo entry for a new edit. */
  readonly undo: number;
  /** What it holds after an undo moves it to the redo stack. */
  readonly redo: number;
  /** What it holds after that undo and a redo, which puts it back on the undo stack. */
  readonly again: number;
  /**
   * What it holds after a second undo. It differs from `redo` only after an undo that set the
   * stale flag or dropped the calculation chain at its end (`history-effects.ts`): the redo then
   * puts back the parts with that change, and the second undo holds those copies. Later moves
   * repeat `redoAgain` and `again`.
   */
  readonly redoAgain: number;
  /**
   * What a later stale flag can add to any of the four, for an entry that holds the workbook part
   * of a workbook without the flag: a later transaction can set it, and then a move of the entry
   * puts back copies with it (`history-effects.ts`). 0 when the workbook has the flag.
   */
  readonly staleRoom: number;
}

/** What an entry holds besides its ops: its label, selections and reference edit. */
export interface HistoryMeta {
  readonly label?: string;
  readonly selectionBefore?: unknown;
  readonly selectionAfter?: unknown;
  readonly references?: unknown;
}

let testLimit: number | undefined;
let testGrowth = 0;
const histories = new WeakMap<object, HistoryState>();

/** The charged bytes and the entries of the history of one store. */
export interface HistoryState {
  readonly bytes: number;
  readonly entries: number;
  /** The entries that the limits dropped, since the store was made. */
  readonly evicted: number;
}

/** The byte limit of a store made with no `historyByteLimit`: `standalone`, or a test value. */
export function defaultHistoryByteLimit(standalone: number): number {
  if (typeof __XLSX_SHIPPING__ === 'undefined' && testLimit !== undefined) return testLimit;
  return standalone;
}

/**
 * The charge of an entry that an undo or a redo moved: `charge`, or in a test after
 * `grow(bytes)`, an entry that holds `bytes` more than the estimate.
 */
export function movedCharge<C extends { readonly undo: number }>(charge: C): C {
  if (typeof __XLSX_SHIPPING__ === 'undefined' && testGrowth !== 0)
    return { ...charge, undo: charge.undo + testGrowth };
  return charge;
}

/** Records the history of `store` after a change (`document-store.ts`). */
export function noteHistory(store: object, bytes: number, entries: number, evicted: number): void {
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    countWork('historyEvictions', evicted);
    const before = histories.get(store)?.evicted ?? 0;
    histories.set(store, { bytes, entries, evicted: before + evicted });
  }
}

/**
 * @internal A test reader: the history of a store, and the default byte limit of the stores that
 * a test makes after `limit(bytes)`, until `limit(undefined)`. After `grow(bytes)`, until
 * `grow(0)`, each entry that an undo or a redo moves holds `bytes` more than its estimate. A
 * shipped build keeps no record.
 */
export function historyTestRecorder(): {
  of(store: object): HistoryState;
  limit(bytes: number | undefined): void;
  grow(bytes: number): void;
} {
  return {
    of: (store) => histories.get(store) ?? { bytes: 0, entries: 0, evicted: 0 },
    limit(bytes) {
      testLimit = bytes;
    },
    grow(bytes) {
      testGrowth = bytes;
    },
  };
}
