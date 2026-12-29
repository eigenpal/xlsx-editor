/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The arithmetic family of the server formula engine (server-workbook-calculation task 4.3): the
// scalar math and trigonometric calls of ECMA-376 Part 1, 18.17.7, and the compatibility names
// CEILING (18.17.7.33) and FLOOR (18.17.7.125). Internal to the server.
//
// The entries plug into the connected function table: `EvalContext.functions` of the evaluator, or
// `RunScope.functions` of a connected calculation. A name outside this map falls back to the first
// set, so ABS (18.17.7.1) and ROUND (18.17.7.278) keep their entries of `functions/math.ts`. The
// map grants no status in the function register: each name needs its own evidence records.
//
// Only the names with a subclause are here. The extension names of the register row group have no
// subclause and no committed evidence yet, so they stay outside the map: a call of one gives
// `function-not-calculated`.
//
// Options: `sample` gives RAND and RANDBETWEEN a number in [0, 1) for the cell of the call
// (`random.ts`). Without it those calls are refused; every other entry needs no option.
import type { FunctionEntry } from '../../functions/table';
import { INTEGERS } from './integers';
import { randomEntries, type RandomOptions } from './random';
import { ROMAN } from './roman';
import { ROUNDING } from './rounding';
import { SERIESSUM } from './series';
import { TRIGONOMETRY } from './trigonometry';

export type { RandomOptions } from './random';

/** The options of the arithmetic family. */
export type ArithmeticOptions = RandomOptions;

/** Each entry of the arithmetic family, by folded name. */
export function entries(options: ArithmeticOptions = {}): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    ...TRIGONOMETRY,
    ...ROUNDING,
    ...INTEGERS,
    ['ROMAN', ROMAN],
    ['SERIESSUM', SERIESSUM],
    ...randomEntries(options),
  ]);
}
