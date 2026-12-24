/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// PERCENTOF divides the sum of its first argument by the sum of its second. ECMA-376 does not
// define it. Each sum adds in order and rounds after each addition, as SUM does (18.17.7.306,
// `reductions/total.ts`), and the quotient rounds once, as the `/` operator does (18.17.2.2). So
// the result equals the quotient of the two SUM calls, and `writer-totals-agree.test.ts` compares
// them.
//
// - Each of the two parameters takes several values, in order (`inOrder`, `scanArg`): the first
//   value that stops the call ends it, and the evaluator evaluates no later argument.
// - A number counts, in the argument list and in an array or a reference. The first error or
//   unsupported input, in order, stops the call, as for SUM (18.17.7.306). An empty value is
//   skipped: it gives the same sum as 0.
// - A logical value and a text, in the list or inside, are refused: no subclause says whether
//   they are skipped or converted.
// - A total of 0, a sum past the double range and a ratio past it are refused: no subclause gives
//   their error code.
// - A reference reads its existing cells only, one step each (`context.values`).
import { numberResult } from '../../../formula/formula-values';
import { inOrder, MANY, scanArg, type FunctionEntry, type ValueRule } from '../../functions/table';
import { refuse } from '../arithmetic/args';
import { Total } from '../reductions/total';

/** A number counts; an error stops; an empty value is skipped; any other value is refused. */
const PARTS: ValueRule<number> = {
  direct(value) {
    if (value.kind === 'number') return value.value;
    return value.kind === 'error' ? value : refuse('PERCENTOF');
  },
  inside(value) {
    if (value.kind === 'number') return value.value;
    if (value.kind === 'empty') return 'skip';
    return value.kind === 'error' ? value : refuse('PERCENTOF');
  },
};

/** The entry of PERCENTOF. */
export const PERCENTOF: FunctionEntry = inOrder(2, 2, MANY, (context) => {
  const sums = [new Total(), new Total()] as const;
  let index = 0;
  return {
    take(value) {
      const at = index;
      index += 1;
      return scanArg(value, context, PARTS, (n) => {
        sums[at]!.add(n);
      });
    },
    value() {
      const [subset, total] = sums;
      // A finite number divided by an infinite total would be 0.
      if (total.sum === 0 || !Number.isFinite(total.sum)) return refuse('PERCENTOF');
      const result = subset.sum / total.sum;
      return Number.isFinite(result) ? numberResult(result) : refuse('PERCENTOF');
    },
  };
});
