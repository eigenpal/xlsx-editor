/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The caller supplies the sheet facts that a value does not carry. When an
// option needs an unknown fact, calculation stops for this formula.
//
// - `rowState` gives the state of a row of a sheet: `visible`, `hidden` (`x:row/@hidden`,
//   `CT_Row`, ECMA-376 Part 1, 18.3.1.73), or `filtered`: a filter left the row out of its
//   result (`x:autoFilter`, `CT_AutoFilter`, 18.3.1.2).
// - `totalCall` tells whether an existing cell holds a SUBTOTAL call (18.17.7.305) or an
//   AGGREGATE call: such a cell is a nested total, which an option can leave out to avoid double
//   counting, as SUBTOTAL leaves out a SUBTOTAL call.
// - `filteredRows` decides how a filtered row counts for an option that keeps hidden rows:
//   `counted`, as any hidden row, or `excluded`, as SUBTOTAL leaves it out for every function
//   number. With no choice, a call that meets such a cell is not calculated.
//
// Each callback reads the pinned revision. Only this revision can reuse its row
// definitions. Budget stops and cancellation must reach the caller.
import type { SheetId } from '../../source';

import { CalculationStopped, CapReached } from '../../engine-limits';

/** The state of one row in the pinned snapshot. */
export type AggregateRowState = 'visible' | 'hidden' | 'filtered';

/** What an existing cell holds: no total call, a SUBTOTAL call, or an AGGREGATE call. */
export type AggregateTotal = 'none' | 'subtotal' | 'aggregate';

/** The explicit facts and choices that AGGREGATE reads. */
export interface AggregateProfile {
  /** The state of `row` (0-based) of `sheet`, or undefined when the caller cannot give it. */
  readonly rowState: (
    sheet: SheetId,
    row: number,
    skipHidden?: boolean
  ) => AggregateRowState | undefined;
  /** The total call of the existing cell at (`sheet`, `row`, `col`), or undefined. */
  readonly totalCall: (sheet: SheetId, row: number, col: number) => AggregateTotal | undefined;
  /** How a filtered row counts for an option that keeps hidden rows. No default. */
  readonly filteredRows?: 'counted' | 'excluded';
}

const ROW_STATES: readonly string[] = ['visible', 'hidden', 'filtered'];
const TOTALS: readonly string[] = ['none', 'subtotal', 'aggregate'];

/** `profile`, checked: a callback that is no function, or an unknown choice, throws a TypeError. */
export function checkProfile(profile: AggregateProfile): AggregateProfile {
  if (typeof profile !== 'object' || profile === null)
    throw new TypeError('aggregate family: the profile is not an object');
  const { rowState, totalCall, filteredRows } = profile;
  if (typeof rowState !== 'function' || typeof totalCall !== 'function')
    throw new TypeError('aggregate family: rowState and totalCall must be functions');
  if (filteredRows !== undefined && filteredRows !== 'counted' && filteredRows !== 'excluded')
    throw new TypeError('aggregate family: filteredRows must be "counted" or "excluded"');
  return Object.freeze({ rowState, totalCall, ...(filteredRows ? { filteredRows } : {}) });
}

/** The state of a row by the profile, or null when the answer is absent or not valid. */
export function rowStateOf(
  profile: AggregateProfile,
  sheet: SheetId,
  row: number,
  skipHidden = false
): AggregateRowState | null {
  try {
    const state = profile.rowState(sheet, row, skipHidden);
    return typeof state === 'string' && ROW_STATES.includes(state) ? state : null;
  } catch (cause) {
    if (cause instanceof CalculationStopped || cause instanceof CapReached) throw cause;
    return null;
  }
}

/** The total call of a cell by the profile, or null when the answer is absent or not valid. */
export function totalOf(
  profile: AggregateProfile,
  sheet: SheetId,
  row: number,
  col: number
): AggregateTotal | null {
  try {
    const total = profile.totalCall(sheet, row, col);
    return typeof total === 'string' && TOTALS.includes(total) ? total : null;
  } catch (cause) {
    if (cause instanceof CalculationStopped || cause instanceof CapReached) throw cause;
    return null;
  }
}
