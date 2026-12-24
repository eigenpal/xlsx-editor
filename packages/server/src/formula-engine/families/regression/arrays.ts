/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The array functions: FREQUENCY (ECMA-376 Part 1, 18.17.7.127), GROWTH (18.17.7.138), LINEST
// (18.17.7.195), LOGEST (18.17.7.199) and TREND (18.17.7.328).
//
// Each gives an array value. In an argument that takes several values, such as the array of
// INDEX, the array stays whole. Where one value is expected, the evaluator takes its first
// item: "When a single-cell formula results in multiple values, the designated cell takes on
// the first of those values" (18.17.2.7). MINVERSE, MMULT and TRANSPOSE do not use that reading
// (`families/matrix`, `families/transpose`). The engine makes no array formula: a cell whose
// formula is an array formula (`x:f/@t`, 18.18.6) stays `array-formula` (`run.ts`), and no
// result spreads to other cells.
//
// - FREQUENCY: the data set holds numbers; text and empty cells are ignored, as stated. A
//   logical value there is not stated: not calculated. The bins hold numbers in ascending order;
//   an empty cell there is ignored. Text, a logical value, or bins out of strict ascending order
//   are not stated: not calculated. The result is a vertical array of one count more than the
//   bins: the count of values up to each bin and above the bin before, then the count above the
//   last bin. No bin gives one count: all the values. No value gives zeros. A number written in
//   the place of either set is a set of one value (18.17.2.4).
// - LINEST, LOGEST, TREND and GROWTH fit one independent variable. known-ys and known-xs hold a
//   number at every position, and known-xs has the dimensions of known-ys. Several variables
//   (a known-xs of other dimensions), an empty cell, text or a logical value in a set are
//   not calculated. An omitted known-xs is `{1, 2, 3, ...}` of the size of known-ys: a row or
//   a column of known-ys only, as the order of a two-dimensional series is not stated.
// - The line: `m = sum((x - mx)(y - my)) / sum((x - mx)^2)` and `b = my - m mx` (18.17.7.195).
//   With const-flag FALSE, b is 0 and `m = sum(x y) / sum(x^2)`, the least squares line through
//   the origin. Equal x values (or all zero, through the origin) give no line, and no subclause
//   states a value for them: not calculated.
// - The exponential curve of LOGEST and GROWTH, `y = b * m^x`, is the line of `ln y`: m is
//   `e^slope` and b is `e^intercept`, or 1 with const-flag FALSE. GROWTH states #NUM! for a
//   known-y of 0 or less. LOGEST states nothing for one: not calculated.
// - A const-flag or stats-flag is a logical value or a number (not 0 is TRUE); an empty cell is
//   FALSE; an omitted or empty argument is the stated default. Text and an error are not
//   stated: not calculated.
// - LINEST gives `{m, b}`. With stats-flag TRUE it gives five rows (18.17.7.195): `{m, b; se_m,
//   se_b; r2, sey; F, df; ssreg, ssresid}`, with df = n - 2, ssresid the sum of the squared
//   residuals, ssreg = `m^2 sum((x - mx)^2)`, r2 = ssreg / (ssreg + ssresid), sey =
//   `sqrt(ssresid / df)`, se_m = `sey / sqrt(sum((x - mx)^2))`, se_b = `sey sqrt(1 / n + mx^2 /
//   sum((x - mx)^2))` and F = `ssreg / (ssresid / df)`. These are only stated with const-flag
//   TRUE, for n of 3 or more, and where no statistic divides by 0. Every other stats call, and
//   every LOGEST stats call, is not calculated: an exact line has ssresid 0, so F has no value,
//   and an array of the engine holds no item without a value.
// - TREND gives `b + m x` for each new x, and GROWTH `b * m^x`, in the shape of new-xs. With a
//   known-ys of one column, new-xs is one column; with one row, new-xs is one row. TREND takes
//   an omitted new-xs as known-xs. GROWTH takes it as `{1, 2, 3, ...}` of the size of
//   known-ys, as 18.17.7.138 states. new-xs holds a number at every position.
//
// Each argument goes in order (`inOrder`): the first value that stops the call ends it. Each
// kept value, each pass over the values, each comparison and each result item counts on the
// run counter before the work.
import {
  errorValue,
  numberResult,
  toLogical,
  type CalculatedValue,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { ArrayValue } from '../../evaluate';
import type { FunctionArg, FunctionContext, FunctionEntry } from '../../functions/table';
import { readMatrix, shapeOf } from '../matrix/read';
import { lightSteps } from '../matrix/weights';
import { fit as fitLine, type Fit } from './fit';
import { fixed, notCalculated, scanGrid, type GridRule, type Reading } from './values';

/** A number written in the place of a set; every other value is not calculated. */
const numberWritten =
  (name: string) =>
  (value: OperandValue): Reading => {
    if (value.kind === 'number') return value.value;
    return value.kind === 'error' ? value : notCalculated(name);
  };

/** A const-flag or stats-flag by the rule in the header; `fallback` when it is omitted. */
function flagOf(value: FunctionArg, fallback: boolean, name: string): boolean | Stop {
  if (value === null) return fallback;
  if (value.kind === 'unsupported') return value;
  if (value.kind === 'reference' || value.kind === 'array') return notCalculated(name);
  if (value.kind === 'string' || value.kind === 'error') return notCalculated(name);
  const flag = toLogical(value);
  return typeof flag === 'boolean' ? flag : notCalculated(name);
}

/** A row-major array of `rows` by `cols` items, `steps` steps for each item before the push. */
function arrayOf(
  rows: number,
  cols: number,
  values: readonly number[],
  map: (v: number) => number,
  context: FunctionContext,
  steps = 1
): ArrayValue {
  context.counter.step(values.length * steps);
  const items: CalculatedValue[] = [];
  for (const v of values) items.push(numberResult(map(v)));
  return { kind: 'array', rows, cols, items };
}

/** A set of numbers with its dimensions: a number at every position (`readMatrix`). */
interface Series {
  readonly rows: number;
  readonly cols: number;
  readonly items: readonly number[];
}

/** `{1, 2, 3, ...}` of the size of `ys`: a row or a column only. One step for each number. */
function counting(ys: Series, name: string, context: FunctionContext): Series | Unsupported {
  if (ys.rows !== 1 && ys.cols !== 1) return notCalculated(name);
  context.counter.step(ys.items.length);
  return { rows: ys.rows, cols: ys.cols, items: ys.items.map((_y, i) => i + 1) };
}

/** How one fit function reads its y values and gives its value. */
interface FitSpec {
  readonly name: string;
  /** Whether the curve is exponential (LOGEST, GROWTH): it fits `ln y`. */
  readonly exponential: boolean;
  /** The error for a known-y of 0 or less, where the subclause states one. */
  readonly nonPositive?: '#NUM!';
}

/** The y values to fit: themselves, or their logarithms for an exponential curve. */
function fitValues(ys: Series, spec: FitSpec, context: FunctionContext): readonly number[] | Stop {
  if (!spec.exponential) return ys.items;
  context.counter.step(ys.items.length);
  const out: number[] = [];
  for (const y of ys.items) {
    if (y <= 0) return spec.nonPositive ? errorValue(spec.nonPositive) : notCalculated(spec.name);
    out.push(Math.log(y));
  }
  return out;
}

/** The arguments of a fit, as the steps of one call read them. */
interface FitArgs {
  ys?: Series;
  xs?: Series;
  news?: Series;
  constant: boolean;
  stats: boolean;
}

/** Read argument `index` of a fit call: 0 known-ys, 1 known-xs, then `extra` (new-xs or flags). */
function takeFit(
  spec: FitSpec,
  order: readonly ('ys' | 'xs' | 'news' | 'constant' | 'stats')[],
  args: FitArgs,
  index: number,
  value: FunctionArg,
  context: FunctionContext
): Stop | undefined {
  const role = order[index]!;
  if (role === 'constant' || role === 'stats') {
    const flag = flagOf(value, role === 'constant', spec.name);
    if (typeof flag !== 'boolean') return flag;
    args[role] = flag;
    return undefined;
  }
  if (value === null) return role === 'ys' ? notCalculated(spec.name) : undefined;
  const shape = shapeOf(value, spec.name);
  if ('kind' in shape) return shape;
  const series = readMatrix(value, shape, context, spec.name);
  if ('kind' in series) return series;
  args[role] = series;
  return undefined;
}

/** The fitted line of the arguments, or what stops the call. */
function lineOfArgs(
  spec: FitSpec,
  args: FitArgs,
  context: FunctionContext
): { line: Fit; xs: Series; ys: Series } | Stop {
  const ys = args.ys;
  if (!ys) return notCalculated(spec.name);
  const xs = args.xs ?? counting(ys, spec.name, context);
  if ('kind' in xs) return xs;
  if (xs.rows !== ys.rows || xs.cols !== ys.cols) return notCalculated(spec.name);
  const fitted = fitValues(ys, spec, context);
  if ('kind' in fitted) return fitted;
  const line = fitLine({ xs: xs.items, ys: fitted }, context.counter, args.constant);
  if (line.flatX) return notCalculated(spec.name);
  return { line, xs, ys };
}

/** Whether new-xs fits known-ys of one row or one column (see the header). */
function newShapeFits(ys: Series, news: Series): boolean {
  const column = ys.cols === 1;
  const row = ys.rows === 1;
  if (column && row) return news.cols === 1 || news.rows === 1;
  if (column) return news.cols === 1;
  if (row) return news.rows === 1;
  return true;
}

const FIT_KINDS = () => 'many' as const;

/** TREND or GROWTH: the fitted values at each new x. */
function predict(spec: FitSpec): FunctionEntry {
  const order = ['ys', 'xs', 'news', 'constant'] as const;
  return fixed(
    1,
    4,
    (index) => (index < 3 ? FIT_KINDS() : 'one'),
    (context) => {
      const args: FitArgs = { constant: true, stats: false };
      return {
        take: (index, value) => takeFit(spec, order, args, index, value, context),
        value() {
          const fit = lineOfArgs(spec, args, context);
          if ('kind' in fit) return fit;
          const { line, xs, ys } = fit;
          let news = args.news;
          if (!news) {
            if (spec.exponential) {
              const base = counting(ys, spec.name, context);
              if ('kind' in base) return base;
              news = base;
            } else news = xs;
          }
          if (!newShapeFits(ys, news)) return notCalculated(spec.name);
          const at = spec.exponential ? (x: number) => Math.exp(line.predict(x)) : line.predict;
          return arrayOf(news.rows, news.cols, news.items, at, context, line.predictSteps);
        },
      };
    },
    1
  );
}

/** LINEST or LOGEST: the line, or the curve, with the statistics where stated. */
function estimate(spec: FitSpec): FunctionEntry {
  const order = ['ys', 'xs', 'constant', 'stats'] as const;
  return fixed(
    1,
    4,
    (index) => (index < 2 ? FIT_KINDS() : 'one'),
    (context) => {
      const args: FitArgs = { constant: true, stats: false };
      return {
        take: (index, value) => takeFit(spec, order, args, index, value, context),
        value() {
          if (args.stats && (spec.exponential || !args.constant)) return notCalculated(spec.name);
          const fit = lineOfArgs(spec, args, context);
          if ('kind' in fit) return fit;
          const { line } = fit;
          if (!args.stats) {
            const pair = [line.slope(), line.intercept()];
            return arrayOf(1, 2, pair, spec.exponential ? Math.exp : (v) => v, context);
          }
          const rows = line.statistics();
          if (!rows) return notCalculated(spec.name);
          return arrayOf(5, 2, rows, (v) => v, context);
        },
      };
    },
    1
  );
}

/** The data set of FREQUENCY: numbers; text and empty cells ignored; logical values refused. */
const DATA_RULE: GridRule = {
  direct: numberWritten('FREQUENCY'),
  inside: (value) => {
    if (value.kind === 'number') return value.value;
    if (value.kind === 'string' || value.kind === 'empty') return 'skip';
    return value.kind === 'error' ? value : notCalculated('FREQUENCY');
  },
};

/** The bins of FREQUENCY: numbers; empty cells ignored; text and logical values refused. */
const BIN_RULE: GridRule = {
  direct: numberWritten('FREQUENCY'),
  inside: (value) => {
    if (value.kind === 'number') return value.value;
    if (value.kind === 'empty') return 'skip';
    return value.kind === 'error' ? value : notCalculated('FREQUENCY');
  },
};

const FREQUENCY = fixed(
  2,
  2,
  () => 'many',
  (context) => {
    const { counter } = context;
    const data: number[] = [];
    const bins: number[] = [];
    return {
      take(index, value) {
        const kept = index === 0 ? data : bins;
        const rule = index === 0 ? DATA_RULE : BIN_RULE;
        // Only the numbers count, not their positions: one step for each before the push.
        const size = scanGrid(value, context, rule, 'FREQUENCY', (_position, n) => {
          if (n === null) return;
          counter.step();
          kept.push(n);
        });
        return 'kind' in size ? size : undefined;
      },
      value() {
        counter.step(bins.length);
        for (let i = 1; i < bins.length; i += 1)
          if (!(bins[i]! > bins[i - 1]!)) return notCalculated('FREQUENCY');
        // One count for each bin and one above the last, each one step before the push.
        counter.step(bins.length + 1);
        const counts: number[] = [];
        for (let i = 0; i <= bins.length; i += 1) counts.push(0);
        // A binary search of the bins for each value: ceil(log2(bins + 1)) comparisons.
        const comparisons = data.length * Math.ceil(Math.log2(bins.length + 1));
        counter.step(data.length + lightSteps(comparisons));
        for (const v of data) {
          let low = 0;
          let high = bins.length;
          while (low < high) {
            const mid = (low + high) >> 1;
            if (v <= bins[mid]!) high = mid;
            else low = mid + 1;
          }
          counts[low] = counts[low]! + 1;
        }
        return arrayOf(counts.length, 1, counts, (v) => v, context);
      },
    };
  }
);

/** The array entries of the family, by folded name. */
export const ARRAY_FUNCTIONS: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['FREQUENCY', FREQUENCY],
  ['GROWTH', predict({ name: 'GROWTH', exponential: true, nonPositive: '#NUM!' })],
  ['LINEST', estimate({ name: 'LINEST', exponential: false })],
  ['LOGEST', estimate({ name: 'LOGEST', exponential: true })],
  ['TREND', predict({ name: 'TREND', exponential: false })],
]);
