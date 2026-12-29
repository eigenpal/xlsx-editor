/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The scans that the conditional calls of one calculation pass share: AVERAGEIF (ECMA-376 Part 1,
// 18.17.7.20), AVERAGEIFS (18.17.7.21), COUNTIF (18.17.7.55), COUNTIFS (18.17.7.56), SUMIF
// (18.17.7.307) and SUMIFS (18.17.7.308). A report repeats one range in many formulas. The store
// reads each cell of that range once, and each call then works on the cells that can match.
//
// - Owner: one pass. The caller makes a store for each pass and drops it at the end. A store has no
//   link to a workbook, a revision, or another pass, so an edit or a changed result needs no
//   invalidation: the next pass starts from no scan. No module keeps a store.
// - Growth: a scan reads the rows from its top down, and grows when a call needs more rows. So
//   `A$1:A2`, `A$1:A3`, and a window that moves down extend one scan. A scan never reads a cell
//   outside the range of the call that grows it: that cell can have no result yet.
// - Running totals: a call that starts where an earlier one started, with the same criteria and more
//   rows, adds only the new rows. The order of the additions is the sheet order in both cases.
// - Results: a scan keeps a value only when no later step of the pass can change it. It stops
//   before a formula cell that still waits for its result.
// - Inputs: a scan reports no input. Each call reports its own ranges (`AreaReader`), so the graph
//   holds the same edges with a shared scan and with a scan of its own.
// - Work: each cell of a scan is one step of the call that reads it. A failed charge leaves each
//   scan correct, because a scan moves its end only after it holds the cell.
// - Memory: a store counts what it keeps, and starts again past `MAX_SHARED_UNITS`. A new start
//   costs steps, never a result.
// - LOOKUP (18.17.7.202) keeps its valid keys here in the same way (`lookup-vector.ts`).
import { MAX_COLS } from '@xlsx-editor.dev/core/store';
import type { ErrorValue, OperandValue } from '../../formula/formula-values';
import { MAX_RUN_STEPS, type RunCounter } from '../engine-limits';
import type { AreaReader, Reference } from '../evaluate';
import type { SheetId } from '../source';
import type { Criterion } from './criteria';
import type { RangeGroups } from './range-groups';

/** The most units that a store keeps: a cell, a group, a match list entry, or a kept result. */
export const MAX_SHARED_UNITS = 2 * MAX_RUN_STEPS;
/** The most scans of the same columns that one call compares with its range. */
const MAX_SCAN_CHECKS = 8;
/** One step covers the lookup of a text of this many code units. A longer text costs its length. */
const MAX_KEY_UNITS = 128;

/** The value of a criterion, or a symbol for one with no value. */
export type CriterionKey = string | number | boolean | symbol;

export type Area = Reference['areas'][number];

/** One range argument: its sheet and its one area. */
export interface Range {
  readonly sheet: SheetId;
  readonly area: Area;
}

/** A value of a scan: a number, a text, or a logical value as itself, or an error value. */
export type Held = number | string | boolean | ErrorValue;

/** The steps of one lookup of a text in a `Map`. */
export const keySteps = (text: string) => (text.length <= MAX_KEY_UNITS ? 1 : text.length);

/** The first index of ascending `list` whose item is `value` or more. Each probe is one step. */
export function lowerBound(
  list: readonly number[],
  value: number,
  counter: RunCounter,
  low = 0,
  high = list.length
): number {
  // The ends answer a range that covers the whole list.
  if (low >= high || list[low]! >= value) return low;
  if (list[high - 1]! < value) return high;
  let a = low + 1;
  let b = high - 1;
  while (a < b) {
    counter.step();
    const mid = (a + b) >>> 1;
    if (list[mid]! < value) a = mid + 1;
    else b = mid;
  }
  return a;
}

/**
 * The cells of some columns of one sheet, from `top` down. A position counts the cells of the
 * columns from the first cell, row by row. A scan holds each cell with a value before `end`.
 */
export class RangeScan {
  readonly positions: number[] = [];
  readonly values: Held[] = [];
  /** The positions of the cells that have no result in this pass. */
  readonly stops: number[] = [];
  end = 0;
  /** The cells by value, when a criterion reads this scan. */
  groups: RangeGroups | undefined;

  constructor(
    readonly id: number,
    readonly top: number,
    readonly left: number,
    readonly width: number
  ) {}
}

/** One range of a call as a part of a scan. */
export interface RangeView {
  readonly scan: RangeScan;
  /** The first position of the range, and the position after its last one. */
  readonly from: number;
  readonly to: number;
  /** The cells with a value: indexes of `scan.positions`, before `stop`. */
  readonly low: number;
  readonly high: number;
  /** The first position with no result, when the range has one. */
  readonly stop: number | undefined;
}

/** The row and the column of a position. */
export const cellOf = (scan: RangeScan, position: number) => ({
  row: scan.top + Math.floor(position / scan.width),
  col: scan.left + (position % scan.width),
});

/** What a store did, for the work check `formula.lookup`. */
export interface SharedWork {
  /** Conditional and LOOKUP calls that read a range, and those that took a kept result. */
  calls: number;
  reused: number;
  /** Scans made, cells read by all scans, and new starts at the memory limit. */
  scans: number;
  cells: number;
  restarts: number;
  /** Comparisons of a criterion with a value or with a set of equal values. */
  matches: number;
  /** Positions that a count or a reduction visited. */
  visits: number;
}

/** The store of one pass. */
export class SharedRanges {
  readonly work: SharedWork = {
    calls: 0,
    reused: 0,
    scans: 0,
    cells: 0,
    restarts: 0,
    matches: 0,
    visits: 0,
  };
  readonly #limit: number;
  #scans = new Map<SheetId, Map<number, RangeScan[]>>();
  #criteria = new Map<CriterionKey, Criterion>();
  #results = new Map<string, unknown>();
  #progress = new Map<string, unknown>();
  #units = 0;
  #ids = 0;

  /** `limit` can only lower the memory limit. */
  constructor(limit = MAX_SHARED_UNITS) {
    this.#limit = Math.min(limit, MAX_SHARED_UNITS);
  }

  /** Count what the store keeps. A call never loses a scan that it works on. */
  retain(units: number): void {
    this.#units += units;
  }

  /** A new identity for a scan or a match list. */
  id(): number {
    this.#ids += 1;
    return this.#ids;
  }

  /** Start one call. Past the memory limit, the store first drops all that it keeps. */
  begin(): void {
    this.work.calls += 1;
    if (this.#units <= this.#limit) return;
    this.#scans = new Map();
    this.#criteria = new Map();
    this.#results = new Map();
    this.#progress = new Map();
    this.#units = 0;
    this.work.restarts += 1;
  }

  /** The criterion of one value. The same value gives the same criterion object. */
  criterion<T>(key: CriterionKey, counter: RunCounter, parse: () => Criterion | T): Criterion | T {
    if (typeof key === 'string') counter.step(keySteps(key));
    const known = this.#criteria.get(key);
    if (known) return known;
    const made = parse();
    if (made !== null && typeof made === 'object' && 'readings' in made) {
      this.#criteria.set(key, made);
      this.retain(typeof key === 'string' ? 1 + (key.length >> 3) : 1);
    }
    return made;
  }

  /** The kept result of a call, by its ranges and criteria. */
  result(key: string): unknown {
    const known = this.#results.get(key);
    if (known !== undefined) this.work.reused += 1;
    return known;
  }

  keep(key: string, result: object): void {
    this.#results.set(key, result);
    this.retain(4);
  }

  /** How far a count or a reduction came over ranges with these starts and criteria. */
  progress(key: string): unknown {
    return this.#progress.get(key);
  }

  /** Keep the progress of a call that read its ranges in full. */
  advance(key: string, state: object): void {
    if (!this.#progress.has(key)) this.retain(4);
    this.#progress.set(key, state);
  }

  /** The cells of one range, read as far as the range needs. */
  view(range: Range, reader: AreaReader, counter: RunCounter): RangeView {
    const { area, sheet } = range;
    const width = area.right - area.left + 1;
    // The lookup, and the check of the newest scan of these columns.
    counter.step();
    let columns = this.#scans.get(sheet);
    if (!columns) this.#scans.set(sheet, (columns = new Map()));
    const key = area.left * MAX_COLS + area.right;
    let list = columns.get(key);
    if (!list) columns.set(key, (list = []));
    let scan: RangeScan | undefined;
    const oldest = Math.max(0, list.length - MAX_SCAN_CHECKS);
    for (let i = list.length - 1; i >= oldest && !scan; i -= 1) {
      if (i < list.length - 1) counter.step();
      const s = list[i]!;
      if (s.top <= area.top && (area.top - s.top) * width <= s.end) scan = s;
    }
    if (!scan) {
      scan = new RangeScan(this.id(), area.top, area.left, width);
      list.push(scan);
      this.work.scans += 1;
      this.retain(4);
    }
    const from = (area.top - scan.top) * width;
    const to = from + (area.bottom - area.top + 1) * width;
    const known = scan.stops[lowerBound(scan.stops, from, counter)];
    let stop = known !== undefined && known < to ? known : undefined;
    if (stop === undefined && scan.end < to) stop = this.#grow(scan, range, to, reader);
    const low = lowerBound(scan.positions, from, counter);
    const high = lowerBound(scan.positions, stop ?? to, counter, low);
    return { scan, from, to, low, high, stop };
  }

  /** Read the cells from the end of `scan` to `to`. Gives the position with no result, if any. */
  #grow(scan: RangeScan, range: Range, to: number, reader: AreaReader): number | undefined {
    const { sheet, area } = range;
    let stop: number | undefined;
    const visit = (
      row: number,
      col: number,
      value: OperandValue | undefined,
      settled: boolean
    ): boolean => {
      const position = (row - scan.top) * scan.width + (col - scan.left);
      this.work.cells += 1;
      if (value === undefined) {
        stop = position;
        // A cell that waits for its result stays unread, so a later call reads it again.
        if (settled) scan.stops.push(position);
        scan.end = settled ? position + 1 : position;
        return false;
      }
      // A formatted cell with no value is an empty position.
      if (value.kind !== 'empty') {
        scan.positions.push(position);
        scan.values.push(
          value.kind === 'error' ? value : value.kind === 'string' ? value.text : value.value
        );
        this.retain(1);
      }
      scan.end = position + 1;
      return true;
    };
    const { left, right, prefix } = area;
    const part = (top: number, first: number, bottom: number): Area => ({
      top,
      left: first,
      bottom,
      right,
      ...(prefix === undefined ? {} : { prefix }),
    });
    let top = scan.top + Math.floor(scan.end / scan.width);
    const first = left + (scan.end % scan.width);
    // A scan can stop inside a row of several columns. Finish that row first.
    if (first > left) {
      reader.scan(sheet, part(top, first, top), visit);
      if (stop !== undefined) return stop;
      top += 1;
      scan.end = (top - scan.top) * scan.width;
    }
    if (scan.end < to) {
      reader.scan(sheet, part(top, left, area.bottom), visit);
      if (stop !== undefined) return stop;
      scan.end = to;
    }
    return undefined;
  }
}
