/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The beta, F and Student t calls of the distributions family (server-workbook-calculation task
// 4.4): BETADIST (ECMA-376 Part 1, 18.17.7.27), BETAINV (18.17.7.28), FDIST (18.17.7.118), FINV
// (18.17.7.121), TDIST (18.17.7.321) and TINV (18.17.7.325). Each parameter takes one value
// (`args.ts`). Each call is the regularized incomplete beta function I (`special.ts`).
//
// - BETADIST is I_z(alpha, beta) with z = (x - A) / (B - A); A is 0 and B is 1 when omitted. It
//   gives #NUM! for alpha <= 0 or beta <= 0, and for x < A, x > B or A = B. The example
//   BETADIST(0.5,1,2,,2.3) gives an empty A its default 0. An empty B has two readings, the
//   default 1 or 0, and no evidence decides between them, so it is refused. BETAINV seeks z with
//   I_z(alpha, beta) = probability and gives A + (B - A) z. It gives #NUM! for alpha <= 0,
//   beta <= 0, a probability of 0 or less or of 1 or more, and A >= B.
// - FDIST is P(F > x) = I_w(df2/2, df1/2) with w = df2 / (df2 + df1 x). Both degrees of freedom
//   are truncated to integers. It gives #NUM! for a negative x, and for degrees of freedom below
//   1 or 10^10 and above. FINV seeks x with FDIST(x) = probability: #NUM! for a probability below
//   0 or above 1, 0 for a probability of 1, and #N/A for a probability of 0, which has no finite x.
// - TDIST is P(|X| > x) = I_w(df/2, 1/2) with w = df / (df + x²) for two tails, and half of it for
//   one tail. degrees-freedom and distribution-tails are truncated to integers. It gives #NUM!
//   for degrees-freedom below 1, tails other than 1 or 2, and x < 0. TINV seeks the x with the
//   two-tailed probability: #NUM! for a probability below 0 or above 1 or degrees-freedom below
//   1, 0 for a probability of 1, and #N/A for a probability of 0.
// - Each search solves for the variable of I that is at most about 1/2, and computes x from it,
//   so that a small probability or a small x keeps its precision. An inverse that does not
//   converge gives #N/A; a distribution whose continued fraction does not converge is refused.
import { errorValue, numberResult } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import { eager, ONE, type FunctionContext, type FunctionEntry } from '../../functions/table';
import { degrees, DEGREES_LIMIT, numbersOf, refuse } from './args';
import { inverseBeta } from './inverse';
import { incompleteBeta, split, splitSquare } from './special';

/** An entry whose arguments are all numbers; `empty` is the first index that may be empty. */
const numeric = (
  min: number,
  max: number,
  compute: (
    numbers: readonly (number | undefined)[],
    context: FunctionContext,
    empty: readonly boolean[]
  ) => StackValue,
  empty?: number
): FunctionEntry => {
  const entry = eager(min, max, ONE, (args, context) => {
    const numbers = numbersOf(args, context);
    if (!Array.isArray(numbers)) return numbers;
    return compute(
      numbers,
      context,
      args.map((arg) => arg === null)
    );
  });
  return empty === undefined ? entry : { ...entry, empty };
};

/**
 * The z with I_z(a, b) = p for 0 < p < 1, as [z, 1 - z]: the search matches the tail at most 1/2,
 * with I_(1-z)(b, a) = 1 - p for the upper half. #N/A when it does not converge, or refused.
 */
function betaQuantile(
  name: string,
  a: number,
  b: number,
  p: number,
  context: FunctionContext
): readonly [number, number] | StackValue {
  const root =
    p <= 0.5 ? inverseBeta(a, b, p, context.counter) : inverseBeta(b, a, 1 - p, context.counter);
  if (root === undefined) return refuse(name);
  if (root === 'not-converged') return errorValue('#N/A');
  return p <= 0.5 ? root : [root[1], root[0]];
}

/** Whether a degrees-of-freedom value is in [1, 10^10) after truncation. */
const fDegrees = (df: number) => df >= 1 && df < DEGREES_LIMIT;

/** The entries of the beta, F and Student t calls, by folded name. */
export const BETA: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  [
    'BETADIST',
    numeric(
      3,
      5,
      ([x, alpha, beta, low = 0, high = 1], context, empty) => {
        if (empty[4]) return refuse('BETADIST');
        if (alpha! <= 0 || beta! <= 0) return errorValue('#NUM!');
        if (x! < low || x! > high || low === high) return errorValue('#NUM!');
        const width = high - low;
        const tails = incompleteBeta(
          alpha!,
          beta!,
          (x! - low) / width,
          (high - x!) / width,
          context.counter
        );
        return tails === undefined ? refuse('BETADIST') : numberResult(tails.lower);
      },
      3
    ),
  ],
  [
    'BETAINV',
    numeric(
      3,
      5,
      ([p, alpha, beta, low = 0, high = 1], context, empty) => {
        if (empty[4]) return refuse('BETAINV');
        if (alpha! <= 0 || beta! <= 0 || p! <= 0 || p! >= 1 || low >= high)
          return errorValue('#NUM!');
        const z = betaQuantile('BETAINV', alpha!, beta!, p!, context);
        if (!Array.isArray(z)) return z as StackValue;
        return numberResult(low + (high - low) * z[0]!);
      },
      3
    ),
  ],
  [
    'FDIST',
    numeric(3, 3, ([x, df1, df2], context) => {
      if (x! < 0) return errorValue('#NUM!');
      const m = degrees(df1!);
      const n = degrees(df2!);
      if (m === undefined || n === undefined) return refuse('FDIST');
      if (!fDegrees(m) || !fDegrees(n)) return errorValue('#NUM!');
      // w = n / (n + m x) = 1 / (1 + r) with r = (m / n) x, which can pass the double range.
      const ratio = (m / n) * x!;
      const tails = Number.isFinite(ratio)
        ? incompleteBeta(n / 2, m / 2, ...split(ratio), context.counter)
        : incompleteBeta(
            n / 2,
            m / 2,
            n / m / x!,
            1,
            context.counter,
            Math.log(n / m) - Math.log(x!)
          );
      return tails === undefined ? refuse('FDIST') : numberResult(tails.lower);
    }),
  ],
  [
    'FINV',
    numeric(3, 3, ([p, df1, df2], context) => {
      if (p! < 0 || p! > 1) return errorValue('#NUM!');
      const m = degrees(df1!);
      const n = degrees(df2!);
      if (m === undefined || n === undefined) return refuse('FINV');
      if (!fDegrees(m) || !fDegrees(n)) return errorValue('#NUM!');
      if (p === 1) return numberResult(0);
      if (p === 0) return errorValue('#N/A');
      // FDIST(x) = I_w(n/2, m/2) = p, with w = n / (n + m x) and 1 - w = m x / (n + m x).
      const w = betaQuantile('FINV', n / 2, m / 2, p!, context);
      if (!Array.isArray(w)) return w as StackValue;
      if (w[0] === 0) return errorValue('#N/A');
      return numberResult((n * w[1]!) / (m * w[0]!));
    }),
  ],
  [
    'TDIST',
    numeric(3, 3, ([x, df, tails], context) => {
      if (x! < 0) return errorValue('#NUM!');
      const k = degrees(df!);
      const t = degrees(tails!);
      if (k === undefined || t === undefined) return refuse('TDIST');
      if (k < 1 || (t !== 1 && t !== 2)) return errorValue('#NUM!');
      // w = k / (k + x²) = 1 / (1 + r²) with r = x / √k.
      const [w, v, lnW] = splitSquare(x! / Math.sqrt(k));
      const both = incompleteBeta(k / 2, 0.5, w, v, context.counter, lnW);
      if (both === undefined) return refuse('TDIST');
      return numberResult(t === 2 ? both.lower : both.lower / 2);
    }),
  ],
  [
    'TINV',
    numeric(2, 2, ([p, df], context) => {
      if (p! < 0 || p! > 1) return errorValue('#NUM!');
      const k = degrees(df!);
      if (k === undefined) return refuse('TINV');
      if (k < 1) return errorValue('#NUM!');
      if (p === 1) return numberResult(0);
      if (p === 0) return errorValue('#N/A');
      // For one degree of freedom, w can underflow even when x is finite.
      // Invert the integral of 1/(π(1+x²)) on the smaller side of the median.
      if (k === 1) {
        context.counter.step();
        return numberResult(
          p! <= 0.5 ? 1 / Math.tan((Math.PI / 2) * p!) : Math.tan((Math.PI / 2) * (1 - p!))
        );
      }
      // The two-tailed probability is I_w(k/2, 1/2) = p, with w = k / (k + x²).
      const w = betaQuantile('TINV', k / 2, 0.5, p!, context);
      if (!Array.isArray(w)) return w as StackValue;
      if (w[0] === 0) return errorValue('#N/A');
      return numberResult(Math.sqrt(k * w[1]!) / Math.sqrt(w[0]!));
    }),
  ],
]);
