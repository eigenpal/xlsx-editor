/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// PERCENTILE.EXC and QUARTILE.EXC of the extra ranks family (server-workbook-calculation task 4.4).
// ECMA-376 has no subclause for either name; the rules below are those of this engine. They
// read their data set and their k as PERCENTILE (Part 1, 18.17.7.248) and QUARTILE
// (Part 1, 18.17.7.264) do (`shared.ts`), and differ only in the position of the value:
//
// - PERCENTILE.EXC: k strictly between 0 and 1, else #NUM!. The position is `(n + 1) * k` of the
//   sorted numbers, 1-based, linearly between its two neighbors; a position below 1 or above n is
//   #NUM!. The position is taken at its decimal form of 15 significant digits (design D3), so a
//   product such as `6 * 0.8 = 4.800000000000001` is 4.8 and an exact position has no spurious
//   fraction.
// - QUARTILE.EXC: the quart, truncated to an integer, from 1 to 3, else #NUM!; then
//   PERCENTILE.EXC at a quarter of it. A quart whose integer part is not definite is not
//   calculated (`integer-part.ts`).
// - An empty data set is not calculated, as for PERCENTILE ("the return value is unspecified").
//   The interpolation of two far apart doubles falls back to a weighted sum, so it never leaves
//   the double range. Each kept number and each comparison of the sort counts first (`Sample`).
import { errorValue, numberResult } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions/table';
import { integerPart } from '../integer-part';
import { Sample, scanValues } from '../order-statistics/values';
import { DATA_THEN_ONE, dataRules, fixed, notCalculated, oneNumber } from './shared';

/** The value at the 1-based position `(n + 1) * p` of `sorted`, or #NUM! outside 1 to n. */
export function exclusiveAt(sorted: Float64Array, p: number) {
  const n = sorted.length;
  const position = Number(((n + 1) * p).toPrecision(15));
  if (!(position >= 1 && position <= n)) return errorValue('#NUM!');
  const i = Math.floor(position);
  const f = position - i;
  const low = sorted[i - 1]!;
  if (f === 0 || i >= n) return numberResult(low);
  const high = sorted[i]!;
  const value = low + f * (high - low);
  return numberResult(Number.isFinite(value) ? value : low * (1 - f) + high * f);
}

/** PERCENTILE.EXC, or QUARTILE.EXC (`quarter`). */
function exclusive(name: string, quarter: boolean): FunctionEntry {
  const rules = dataRules(name);
  return fixed(2, 2, DATA_THEN_ONE, (context) => {
    const sample = new Sample(context.counter);
    let p = 0;
    return {
      take(index, value) {
        if (index === 0) return scanValues(value, context, rules, (n) => sample.add(n));
        const v = oneNumber(value, context, name);
        if (typeof v !== 'number') return v;
        if (quarter) {
          const q = integerPart(v);
          if (q === undefined) return notCalculated(name);
          if (q < 1 || q > 3) return errorValue('#NUM!');
          p = q / 4;
        } else {
          if (!(v > 0 && v < 1)) return errorValue('#NUM!');
          p = v;
        }
        return undefined;
      },
      value() {
        if (sample.size === 0) return notCalculated(name);
        return exclusiveAt(sample.sorted(), p);
      },
    };
  });
}

/** The exclusive position functions, by folded name. */
export const EXCLUSIVE: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['PERCENTILE.EXC', exclusive('PERCENTILE.EXC', false)],
  ['QUARTILE.EXC', exclusive('QUARTILE.EXC', true)],
]);
