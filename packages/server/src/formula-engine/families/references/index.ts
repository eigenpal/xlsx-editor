/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The lookup and reference family of connected calculation (server task 4.2): ADDRESS
// (ECMA-376 Part 1, 18.17.7.6), AREAS (18.17.7.10), CHOOSE (18.17.7.39), COLUMN (18.17.7.42),
// COLUMNS (18.17.7.43), LOOKUP (18.17.7.202), ROW (18.17.7.281) and ROWS (18.17.7.282).
//
// The entries use the function table interfaces of `functions/table.ts`. A caller passes them as
// the connected functions of a run, which take precedence over the first set (`callEntry`). The
// connected context supplies the position, the references, the sparse reads (`values`) and the
// step counter. No entry needs other dependencies, so `entries` takes no options.
//
// - Scalar modes only. A form that gives an array where several values are expected, and every
//   form with no stated or measured result, is `function-not-calculated` with the name.
// - ROW, COLUMN, ROWS, COLUMNS and AREAS inspect a reference and read none of its cells. CHOOSE
//   evaluates only the argument that it selects. LOOKUP reads the keys of its search line and one
//   result cell. So a connected run reports only these reads for a formula with a selecting call.
// - Each step, each scanned value, and each code unit of supplied or written text counts on the
//   run counter before the work. No entry allocates or loops by a number from the file.
// - The extensions of this family have no subclause in ECMA-376 and no measured result here, so
//   this family adds no entry for them and they stay not calculated.
import type { FunctionEntry } from '../../functions/table';
import { ADDRESS } from './address';
import { CHOOSE } from './choose';
import { LOOKUP } from './lookup-vector';
import { AREAS, COLUMN, COLUMNS, ROW, ROWS } from './shape';

/** The entries of the lookup and reference family, by folded name. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    ['ADDRESS', ADDRESS],
    ['AREAS', AREAS],
    ['CHOOSE', CHOOSE],
    ['COLUMN', COLUMN],
    ['COLUMNS', COLUMNS],
    ['LOOKUP', LOOKUP],
    ['ROW', ROW],
    ['ROWS', ROWS],
  ]);
}
