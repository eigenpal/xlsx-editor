// The record of the history of a store (change `workbook-action-performance`, task 4.3): the
// charge of an entry on both stacks (`history-charge.ts`), and the test reader of the history of
// each store, with the test default of its byte limit. The test state is dead code in the
// package build: each use is behind the build guard.

import type { XlsxPackage } from '../package/package.ts';
import { countWork } from '../work-probe.ts';
import type { HistoryOp } from './ops.ts';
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
  /**
   * Whether a move of the entry, from the package that this charge read, puts back exactly what
   * the entry holds, so the charge of the moved entry is this one with its directions swapped
   * (`KnownCharge`). False for an entry whose moves make copies or drop ops, that keeps room for the
   * stale flag, or that holds content that the charge does not read by part.
   */
  readonly exact: boolean;
}

/**
 * The exact charge of the entry that made the current package of a store, for an immediate undo or
 * redo of that entry. It holds for the package that the charge read only, and for that entry only.
 * The store calls `keep` or `clear` each time that it replaces its package, so this keeps no
 * earlier package alive.
 */
export class KnownCharge {
  #known:
    { readonly pkg: XlsxPackage; readonly id: object; readonly charge: HistoryCharge } | undefined;

  /** Keeps `charge`, of the entry `id` against `pkg`, when it is exact; drops the one before. */
  keep(pkg: XlsxPackage, id: object, charge: HistoryCharge | undefined): void {
    this.#known = charge?.exact ? { pkg, id, charge } : undefined;
  }

  clear(): void {
    this.#known = undefined;
  }

  /**
   * The charge of the entry `id` after a move of it from `pkg`: the kept charge with its
   * directions swapped. Undefined when the kept charge is of another entry or read another
   * package. `step` describes the move for a test (`historyTestRecorder`).
   */
  moved(pkg: XlsxPackage, id: object, step: MovedEntry): HistoryCharge | undefined {
    const known = this.#known;
    if (!known || known.pkg !== pkg || known.id !== id) return undefined;
    const { undo, redo, again, redoAgain, staleRoom, exact } = known.charge;
    const charge: HistoryCharge = {
      undo: redo,
      redo: undo,
      again: redoAgain,
      redoAgain: again,
      staleRoom,
      exact,
    };
    if (typeof __XLSX_SHIPPING__ === 'undefined') noteReuse({ ...step, charge });
    return charge;
  }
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
let testReuse: ((reuse: ChargeReuse) => void) | undefined;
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

/** An entry that an undo or a redo moved. */
export interface MovedEntry {
  /** The inverse ops of the moved entry, and the package after the move. */
  readonly inverse: readonly HistoryOp[];
  readonly after: XlsxPackage;
  readonly meta: HistoryMeta;
}

/** A moved entry with the charge that it reuses. */
export interface ChargeReuse extends MovedEntry {
  readonly charge: HistoryCharge;
}

/** Records a charge that a move reuses (`KnownCharge`). */
function noteReuse(reuse: ChargeReuse): void {
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    countWork('historyChargeReuses');
    testReuse?.(reuse);
  }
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
 * `grow(0)`, each entry that an undo or a redo moves holds `bytes` more than its estimate.
 * `reuse(seen)` gives `seen` each reused charge, until `reuse(undefined)`, so that a test can
 * compare it with a new one. A shipped build keeps no record.
 */
export function historyTestRecorder(): {
  of(store: object): HistoryState;
  limit(bytes: number | undefined): void;
  grow(bytes: number): void;
  reuse(seen: ((reuse: ChargeReuse) => void) | undefined): void;
} {
  return {
    of: (store) => histories.get(store) ?? { bytes: 0, entries: 0, evicted: 0 },
    limit(bytes) {
      testLimit = bytes;
    },
    grow(bytes) {
      testGrowth = bytes;
    },
    reuse(seen) {
      testReuse = seen;
    },
  };
}
