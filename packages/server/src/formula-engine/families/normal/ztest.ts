/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ZTEST (ECMA-376 Part 1, 18.17.7.356) of the normal family (server-workbook-calculation task
// 4.4): 1 - NORMSDIST((x̄ - test-value) / (sigma / √n)), with the sample standard deviation s of
// STDEV (18.17.7.299) when sigma is omitted.
//
// - The array parameter takes several values (18.17.2.4). n, x̄ and s are COUNT, AVERAGE and
//   STDEV of the array, so they read the numbers of an array or a reference, and skip empty
//   cells, logical values and text there (18.17.7.52, 18.17.7.18, 18.17.7.299). A reference reads
//   its existing cells only, one step each, through the reference reader. A value written as the
//   array argument itself counts as AVERAGE counts it: a number, a logical value, or the text of
//   a number (design D3).
// - An error value inside the array is not calculated: COUNT and STDEV ignore it (18.17.7.52,
//   18.17.7.299), and AVERAGE returns it (the aggregate group, design D5). 18.17.7.356 names all
//   three and does not say which rule ZTEST takes.
// - An empty array is unspecified (18.17.7.356): not calculated. With sigma omitted, a sample of
//   one number is #DIV/0!: STDEV divides by n - 1 (18.17.7.299), which is 0 (18.17.3). A sample
//   whose numbers are all equal has s = 0: the division by zero is #DIV/0! (design D3).
// - sigma of 0 or less is #NUM! (18.17.7.356). An empty sigma is 0 (design D3), so it is #NUM!.
// - Keep n times the centered sum of squares in binary units until division.
//   A supplied deviation needs only the sum. Charge each square separately.
// - The result is 1 - NORMSDIST(z), the subtraction that the formula of 18.17.7.356 states. So it
//   equals that expression in a workbook. For a large z it has fewer digits than the upper tail.
import { errorValue, numberResult, unsupported, type Stop } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import {
  eager,
  MANY,
  numberArg,
  ONE,
  scanArg,
  type FunctionContext,
  type FunctionEntry,
  type ValueRule,
} from '../../functions/table';
import { Moments as Sample, coefficient, rootRatio } from '../reductions/binary';
import { firstStop, type Arg } from './args';
import { normalLower, NotConverged } from './distribution';

const refuse = () => unsupported('function-not-calculated', 'ZTEST');

/** The numbers of the array argument: an error inside is not calculated (see the header). */
const SAMPLE: ValueRule<number> = {
  direct(value, context) {
    return numberArg(value, context.counter);
  },
  inside(value) {
    if (value.kind === 'number') return value.value;
    return value.kind === 'error' ? refuse() : 'skip';
  },
};

/** The sample of the array argument, or the value that stops the call. */
function sampleOf(arg: StackValue, context: FunctionContext, squares: boolean): Sample | Stop {
  const sample = new Sample();
  const stop = scanArg(arg, context, SAMPLE, (x) => {
    if (squares) context.counter.step();
    sample.add(x, squares);
  });
  return stop ?? sample;
}

const ZTEST: FunctionEntry = {
  ...eager(
    2,
    3,
    (index) => (index === 0 ? MANY() : ONE()),
    (args, context) => {
      const array = args[0]!;
      const scalars = args.slice(1) as readonly (Arg | null)[];
      // Stops by design D3: an unsupported argument, then an unsupported value that the array
      // read meets (an input that is not calculated, or an error inside the array), then the
      // leftmost error argument, then the conversions from left to right.
      const direct = array.kind !== 'reference' && array.kind !== 'array';
      const written = [direct ? (array as Arg) : undefined, ...scalars.map((a) => a ?? undefined)];
      const early = firstStop(written);
      if (early?.kind === 'unsupported') return early;
      const sample = sampleOf(array, context, scalars.length === 1);
      if (!(sample instanceof Sample) && sample.kind === 'unsupported') return sample;
      if (early) return early;
      if (!(sample instanceof Sample)) return sample;
      const mu = numberArg(scalars[0]!, context.counter);
      if (typeof mu !== 'number') return mu;
      let sigma: number | undefined;
      if (scalars.length > 1) {
        const given = scalars[1];
        const s = given === null || given === undefined ? 0 : numberArg(given, context.counter);
        if (typeof s !== 'number') return s;
        if (!(s > 0)) return errorValue('#NUM!');
        sigma = s;
      }
      if (sample.count === 0) return refuse();
      const n = BigInt(sample.count);
      const diff = sample.units - n * coefficient(mu);
      let magnitude: number;
      if (sigma === undefined) {
        const centered = sample.centered;
        if (sample.count <= 1 || centered === 0n) return errorValue('#DIV/0!');
        magnitude = rootRatio(diff * diff * (n - 1n), centered);
      } else {
        const deviation = coefficient(sigma);
        magnitude = rootRatio(diff * diff, n * deviation * deviation);
      }
      const z = diff < 0n ? -magnitude : magnitude;
      if (Number.isNaN(z)) return refuse();
      try {
        const p = 1 - normalLower(z, context.counter);
        return numberResult(p);
      } catch (error) {
        if (error instanceof NotConverged) return refuse();
        throw error;
      }
    }
  ),
  empty: 2,
};

/** The ZTEST entry, by folded name. */
export const ZTEST_ENTRIES: readonly (readonly [string, FunctionEntry])[] = [['ZTEST', ZTEST]];
