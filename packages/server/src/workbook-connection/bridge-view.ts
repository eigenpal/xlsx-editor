/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The state of the one view of a connected session, and the steps on it that need no facade call
 * (server task 5.1). The bridge (`bridge.ts`) owns the reads, the sends and the timers.
 */
import { Wakeup } from './wakeup';
import type { CellArea } from '../workbook/protocol';
import { cellBytes, PAGE_HEADER_BYTES } from './cells';
import type { BridgeCell } from './contract';
import type { BridgeCursor, BridgeLimits, BridgeViewQuery } from './ports';

export const U32_MAX = 0xffff_ffff;
export const isU32 = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0 && v <= U32_MAX;
export const isToken = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 1;

/** A sheet name must map to a valid writer ordinal before it can enter a read. */
export function sheetOrdinal(
  host: { sheetOrdinal(name: string): number | null },
  name: string
): number | null {
  try {
    const n = host.sheetOrdinal(name);
    return isU32(n) ? n : null;
  } catch {
    return null;
  }
}

/** A result generation of the session, and the writer that serves it. */
export interface Result {
  readonly generation: number;
  readonly writerToken: number;
}

/**
 * Whether a result is newer than every result seen at the revision (`seen`): a later writer
 * token, or the same writer token with a later generation, as the calculation facade orders them.
 */
export function isNewerResult(
  seen: Result | null,
  generation: number,
  writerToken: number
): boolean {
  return (
    seen === null ||
    writerToken > seen.writerToken ||
    (writerToken === seen.writerToken && generation > seen.generation)
  );
}

/** Whether a result has the identity of `seen`. */
export function isSameResult(
  seen: Result | null,
  generation: number,
  writerToken: number
): boolean {
  return seen !== null && seen.generation === generation && seen.writerToken === writerToken;
}

export interface View {
  readonly viewId: number;
  readonly sheet: number;
  readonly area: CellArea;
  readonly revision: number;
  readonly credit: number;
  generation: number;
  writerToken: number | undefined;
  runId: number;
  cursor: BridgeCursor | null;
  exhausted: boolean;
  buffer: BridgeCell[];
  bufferBytes: number;
  sequence: number;
  /** Sequences of `runId` sent and not acknowledged, oldest first: at most `credit`. */
  sent: number[];
  reads: number;
  retries: number;
  restarts: number;
  readonly timer: Wakeup;
  parked: boolean;
  done: boolean;
}

/** A new view at sequence 0 of the run `runId`, for the result `result` (null: stored values). */
export function newView(
  fields: Pick<View, 'viewId' | 'sheet' | 'area' | 'revision' | 'credit'>,
  result: Result | null,
  runId: number
): View {
  const view = { ...fields, restarts: 0, timer: new Wakeup() } as View;
  resetView(view, result, runId);
  return view;
}

/** Start the view again at sequence 0 for the run `runId`, as a newer result. */
export function resetView(view: View, result: Result | null, runId: number): void {
  view.generation = result?.generation ?? 0;
  view.writerToken = result?.writerToken;
  view.runId = runId;
  view.cursor = null;
  view.exhausted = false;
  view.buffer = [];
  view.bufferBytes = 0;
  view.sequence = 0;
  // The client drops pages of the older run unacknowledged: their credit comes back now.
  view.sent = [];
  view.reads = 0;
  view.retries = 0;
  view.parked = false;
  view.done = false;
}

/** One page from the buffer of the view within the page bounds, or null when none fits. */
export function takePage(
  view: View,
  limits: Pick<BridgeLimits, 'pageCells' | 'pageBytes'>
): {
  readonly cells: readonly BridgeCell[];
  readonly bytes: number;
  readonly last: boolean;
} | null {
  const cells: BridgeCell[] = [];
  let bytes = PAGE_HEADER_BYTES;
  if (bytes > limits.pageBytes) return null;
  while (view.buffer.length > 0 && cells.length < limits.pageCells) {
    const size = cellBytes(view.buffer[0]!);
    if (bytes + size > limits.pageBytes) {
      if (cells.length === 0) return null;
      break;
    }
    cells.push(view.buffer.shift()!);
    bytes += size;
    view.bufferBytes -= size;
  }
  return { cells: Object.freeze(cells), bytes, last: view.exhausted && view.buffer.length === 0 };
}

/** The facade query of the view's next read (protocol version 3): the token only for a result. */
export function viewQuery(view: View, maxCells: number): BridgeViewQuery {
  return {
    revision: view.revision,
    generation: view.generation,
    ...(view.generation > 0 && view.writerToken !== undefined
      ? { writerToken: view.writerToken }
      : {}),
    sheet: view.sheet,
    area: view.area,
    maxCells,
    after: view.cursor,
  };
}
