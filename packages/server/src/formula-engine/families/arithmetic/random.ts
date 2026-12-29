/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// RAND (ECMA-376 Part 1, 18.17.7.267) and RANDBETWEEN (18.17.7.268) of the arithmetic family
// (server-workbook-calculation task 4.3), from a sample that the host supplies.
//
// - A connected calculation supplies a draw for the call site, so repeated
//   calls within one cell have separate draws. An isolated host can instead
//   supply its own fixed sample by position. Refuse an absent or invalid
//   sample. The evaluator reads no system time or process random state.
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
  const u =
    options.sample && context.position ? options.sample(context.position) : context.sample?.(0);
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
        if (!Number.isSafeInteger(lower) || !Number.isSafeInteger(upper))
          return refuse('RANDBETWEEN');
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
