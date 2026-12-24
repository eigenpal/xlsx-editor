/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// RAND (ECMA-376 Part 1, 18.17.7.267) and RANDBETWEEN (18.17.7.268) of the arithmetic family
// (server-workbook-calculation task 4.3), from a sample that the host supplies.
//
// - The engine reads no clock and no generator of its own. The host gives `sample`: a number in
//   [0, 1) for the cell of the call, from `context.position`. The same host input gives the same
//   value. With no sample, no position, or a sample outside [0, 1), the call is refused
//   (`function-not-calculated`): the engine never makes up a random value.
// - One sample serves each call of one cell: `=RAND()-RAND()` is 0. 18.17.7.267 asks for a new
//   number each time the cell is calculated, which a new sample for the cell gives.
// - RAND is the sample. RANDBETWEEN is lower + floor(sample * (upper - lower + 1)), an integer in
//   [lower, upper]. It gives #NUM! when lower is above upper (18.17.7.268). Equal bounds give that
//   bound with no sample, because the range has one integer. A bound with a fraction has no
//   evidence, and a range of 2^53 integers or more is not exact in doubles: both are refused.
import { errorValue, numberResult } from '../../../formula/formula-values';
import type { CellRef } from '../../source';
import type { FunctionContext, FunctionEntry } from '../../functions/table';
import { EXACT, numeric, refuse } from './args';

/** What the random calls read from the host. */
export interface RandomOptions {
  /**
   * The sample of one cell: a number in [0, 1). The host derives it from `position` and its own
   * seed, so a run with the same host input gives the same value.
   */
  readonly sample?: (position: CellRef) => number;
}

/** The sample of the cell of the call, or undefined when the host gives none in [0, 1). */
function sampleOf(options: RandomOptions, context: FunctionContext): number | undefined {
  if (!options.sample || !context.position) return undefined;
  const u = options.sample(context.position);
  return typeof u === 'number' && u >= 0 && u < 1 ? u : undefined;
}

/** The entries of the random calls, by folded name. */
export function randomEntries(options: RandomOptions): ReadonlyMap<string, FunctionEntry> {
  return new Map<string, FunctionEntry>([
    [
      'RAND',
      numeric(0, 0, (_numbers, context) => {
        const u = sampleOf(options, context);
        return u === undefined ? refuse('RAND') : numberResult(u);
      }),
    ],
    [
      'RANDBETWEEN',
      numeric(2, 2, ([lower, upper], context) => {
        if (!Number.isInteger(lower) || !Number.isInteger(upper)) return refuse('RANDBETWEEN');
        if (lower! > upper!) return errorValue('#NUM!');
        if (lower === upper) return numberResult(lower!);
        const span = upper! - lower! + 1;
        if (span >= EXACT) return refuse('RANDBETWEEN');
        const u = sampleOf(options, context);
        return u === undefined
          ? refuse('RANDBETWEEN')
          : numberResult(lower! + Math.floor(u * span));
      }),
    ],
  ]);
}
