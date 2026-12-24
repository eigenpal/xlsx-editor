/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The paired functions: two sets of numbers, paired by position. CORREL (ECMA-376 Part 1,
// 18.17.7.49), COVAR (18.17.7.63), FORECAST (18.17.7.126), INTERCEPT (18.17.7.170), PEARSON
// (18.17.7.247), PROB (18.17.7.260), RSQ (18.17.7.283), SLOPE (18.17.7.294) and STEYX
// (18.17.7.303).
//
// - Each set is a reference of one area, an array, or one number written in its place
//   (18.17.2.4). "If an array or reference argument contains text, logical values, or empty
//   cells, those values are ignored." RSQ, SLOPE and STEYX also include a logical value and the
//   text of a number written in the list; the others leave such a value unstated, so it is not
//   calculated. An error stops the call.
// - The subclauses do not say how an ignored value pairs. A position where both sets hold no
//   number drops out; a position where only one set holds a number is not calculated (see
//   `pairWith`). PROB states no rule for text or logical values: it reads numbers only, and any
//   other value in either set is not calculated.
// - "A different number of data points" is unspecified for each function, as are sets with no
//   pair, and RSQ of one pair: not calculated.
// - A standard deviation of 0 for CORREL, and a variance of known-xs of 0 for FORECAST, are
//   unspecified, and PEARSON, RSQ, SLOPE and STEYX state no value for them: not calculated.
//   INTERCEPT states it: a line that does not intersect the y-axis is #DIV/0!. Equal numbers
//   are detected exactly, not from a rounded sum.
// - STEYX of fewer than three pairs is unspecified: not calculated.
// - The slope is `b = sum((x - mx)(y - my)) / sum((x - mx)^2)` and the intercept `my - b mx`
//   (18.17.7.170, 18.17.7.294). FORECAST gives `a + b x`. CORREL and PEARSON give
//   `sum((x - mx)(y - my)) / sqrt(sum((x - mx)^2) sum((y - my)^2))`, RSQ its square, COVAR
//   `sum((x - mx)(y - my)) / n`. STEYX sums the squared residuals from the fitted line, which
//   equals the bracket of 18.17.7.303 and is never negative, and divides by `n - 2`.
// - PROB: a probability of 0 or less is #NUM!, and probabilities whose sum is not 1 are #NUM!,
//   as stated. The sum of rounded probabilities is 1 when their precision includes 1, and the
//   call is not calculated when it does not decide (`addToOne`). With no upper-limit, the
//   result is the probability of the values equal to lower-limit. The subclause gives no rule
//   for a lower-limit above upper-limit: not calculated.
//
// Each argument goes in order (`inOrder`): the first value that stops the call ends it, and no
// later argument is evaluated. Each kept value and each pass over the pairs counts on the run
// counter before the work.
import {
  errorValue,
  numberResult,
  type OperandValue,
  type Stop,
} from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import type { FunctionContext, FunctionEntry } from '../../functions/table';
import { coefficient, rounded } from '../reductions/binary';
import { addToOne } from './decimals';
import { fit, type Fit } from './fit';
import {
  fixed,
  listNumber,
  notCalculated,
  numberOnly,
  oneNumber,
  pairWith,
  readGrid,
  type Grid,
  type GridRule,
  type Pairs,
  type Reading,
} from './values';

/** A number written in the place of a set; every other value is not calculated. */
const numberWritten =
  (name: string) =>
  (value: OperandValue): Reading => {
    if (value.kind === 'number') return value.value;
    return value.kind === 'error' ? value : notCalculated(name);
  };

/** The grid reading of a set: only numbers inside, and the stated values written in the list. */
function setRule(name: string, listIncluded: boolean): GridRule {
  return { direct: listIncluded ? listNumber : numberWritten(name), inside: numberOnly };
}

/** How a paired function treats its sets and gives its value. */
interface PairSpec {
  readonly name: string;
  /** Whether a logical value and the text of a number written in the list count. */
  readonly listIncluded: boolean;
  /** The value from the pairs: `xs` from the first set, `ys` from the second. */
  result(pairs: Pairs, context: FunctionContext, x: number): StackValue;
}

/** An entry of `lead` one-value numbers, then two sets. */
function paired(spec: PairSpec, lead: 0 | 1): FunctionEntry {
  const rule = setRule(spec.name, spec.listIncluded);
  return fixed(
    2 + lead,
    2 + lead,
    (index) => (index < lead ? 'one' : 'many'),
    (context) => {
      let x = 0;
      let first: Grid | undefined;
      let pairs: Pairs | undefined;
      return {
        take(index, value): Stop | undefined {
          if (index < lead) {
            const n = oneNumber(value, context, spec.name);
            if (typeof n !== 'number') return n;
            x = n;
            return undefined;
          }
          if (first === undefined) {
            const grid = readGrid(value, context, rule, spec.name);
            if ('kind' in grid) return grid;
            first = grid;
            return undefined;
          }
          const both = pairWith(first, value, context, rule, spec.name);
          if ('kind' in both) return both;
          pairs = both;
          return undefined;
        },
        value: () => (pairs ? spec.result(pairs, context, x) : notCalculated(spec.name)),
      };
    }
  );
}

/** The correlation of the pairs: not calculated when either set has equal numbers. */
function correlation(name: string, square: boolean) {
  return (pairs: Pairs, context: FunctionContext): StackValue => {
    const n = pairs.xs.length;
    if (n === 0 || (square && n === 1)) return notCalculated(name);
    const line = fit(pairs, context.counter);
    if (line.flatX || line.flatY) return notCalculated(name);
    return numberResult(square ? line.r2() : line.correlation());
  };
}

/**
 * The known-ys come first in the call and the known-xs second, so the pairs from `paired` hold
 * the ys in `xs`. This swaps them to x and y.
 */
const known = (pairs: Pairs): Pairs => ({ xs: pairs.ys, ys: pairs.xs });

/** A line value of the known pairs: not calculated with no pair, and `flat` for a flat x. */
function lineValue(
  name: string,
  pick: (line: Fit, x: number) => number,
  flat: Stop = notCalculated(name)
) {
  return (pairs: Pairs, context: FunctionContext, x: number): StackValue => {
    if (pairs.xs.length === 0) return notCalculated(name);
    const line = fit(known(pairs), context.counter);
    if (line.flatX) return flat;
    return numberResult(pick(line, x));
  };
}

function steyx(raw: Pairs, context: FunctionContext): StackValue {
  if (raw.xs.length < 3) return notCalculated('STEYX');
  const pairs = known(raw);
  const line = fit(pairs, context.counter);
  if (line.flatX) return notCalculated('STEYX');
  return numberResult(line.standardError());
}

function covar(pairs: Pairs, context: FunctionContext): StackValue {
  const n = pairs.xs.length;
  if (n === 0) return notCalculated('COVAR');
  return numberResult(fit(pairs, context.counter).covariance(0));
}

const FORECAST = paired(
  {
    name: 'FORECAST',
    listIncluded: false,
    result: lineValue('FORECAST', (line, x) => line.predict(x)),
  },
  1
);

/** The sets of PROB: numbers only, and an empty position in both sets drops out. */
const PROB_RULE: GridRule = {
  direct: numberWritten('PROB'),
  inside: (value) => {
    if (value.kind === 'number') return value.value;
    if (value.kind === 'empty') return 'skip';
    return value.kind === 'error' ? value : notCalculated('PROB');
  },
};

const PROB = fixed(
  3,
  4,
  (index) => (index < 2 ? 'many' : 'one'),
  (context) => {
    let first: Grid | undefined;
    let pairs: Pairs | undefined;
    const limits: number[] = [];
    return {
      take(index, value) {
        if (index < 2) {
          if (first === undefined) {
            const grid = readGrid(value, context, PROB_RULE, 'PROB');
            if ('kind' in grid) return grid;
            first = grid;
            return undefined;
          }
          const both = pairWith(first, value, context, PROB_RULE, 'PROB');
          if ('kind' in both) return both;
          pairs = both;
          return undefined;
        }
        const n = oneNumber(value, context, 'PROB');
        if (typeof n !== 'number') return n;
        limits.push(n);
        return undefined;
      },
      value() {
        if (!pairs || pairs.xs.length === 0) return notCalculated('PROB');
        const n = pairs.xs.length;
        context.counter.step(n);
        for (const p of pairs.ys) if (p <= 0) return errorValue('#NUM!');
        context.counter.step(n);
        const whole = addToOne(pairs.ys);
        if (whole !== 'yes') return whole === 'no' ? errorValue('#NUM!') : notCalculated('PROB');
        const lower = limits[0]!;
        const upper = limits.length > 1 ? limits[1]! : lower;
        if (lower > upper) return notCalculated('PROB');
        context.counter.step(n);
        let inside = 0;
        let sum = 0n;
        for (let i = 0; i < n; i += 1) {
          const v = pairs.xs[i]!;
          if (v < lower || v > upper) continue;
          inside += 1;
          sum += coefficient(pairs.ys[i]!);
        }
        // All the probabilities add to 1, also when the sum of their doubles rounds below it.
        return numberResult(inside === n ? 1 : rounded(sum));
      },
    };
  }
);

/** The paired entries of the family, by folded name. */
export const PAIRED_FUNCTIONS: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  [
    'CORREL',
    paired(
      {
        name: 'CORREL',
        listIncluded: false,
        result: correlation('CORREL', false),
      },
      0
    ),
  ],
  ['COVAR', paired({ name: 'COVAR', listIncluded: false, result: covar }, 0)],
  ['FORECAST', FORECAST],
  [
    'INTERCEPT',
    paired(
      {
        name: 'INTERCEPT',
        listIncluded: false,
        result: lineValue('INTERCEPT', (l) => l.intercept(), errorValue('#DIV/0!')),
      },
      0
    ),
  ],
  [
    'PEARSON',
    paired({ name: 'PEARSON', listIncluded: false, result: correlation('PEARSON', false) }, 0),
  ],
  ['PROB', PROB],
  ['RSQ', paired({ name: 'RSQ', listIncluded: true, result: correlation('RSQ', true) }, 0)],
  [
    'SLOPE',
    paired({ name: 'SLOPE', listIncluded: true, result: lineValue('SLOPE', (l) => l.slope()) }, 0),
  ],
  ['STEYX', paired({ name: 'STEYX', listIncluded: true, result: steyx }, 0)],
]);
