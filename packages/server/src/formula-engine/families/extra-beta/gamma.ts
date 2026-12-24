/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// GAMMA and GAMMA.INV of the extra beta family. Neither name has a subclause of ECMA-376 Part 1.
// Each parameter takes one value, converted as the distributions family converts it
// (`distributions/args.ts`, design D3): an unsupported argument first, then the leftmost error.
//
// GAMMA(x) is the gamma function Γ(x), written here from its definition:
// - An integer x from 1 to 171 gives the exact factorial (x - 1)!, rounded once to a double.
// - Another x >= 1 is Γ(f) f (f + 1) ... (x - 1) with f in [1, 2), and Γ(f) = exp(ln Γ(f)) from
//   the shared `lnGamma`. Each factor counts one step. A product past the double range is not
//   finite: #NUM! (18.17.5.4, design D3).
// - 0 < x < 1 is Γ(x + 1) / x.
// - x = 0 and each negative integer are poles of Γ: #NUM!.
// - A negative x that is not an integer is the reflection π / (sin(πx) Γ(1 - x)), with sin(πx)
//   reduced to an argument of at most π/2. Past the double range of Γ(1 - x) it is computed from
//   logarithms. A value below the normal doubles has no stated result here: refused.
//
// GAMMA.INV(probability, alpha, beta) seeks x with GAMMA.DIST(x, alpha, beta, TRUE) = probability,
// with the shared search of the distributions family (`distributions/inverse.ts`):
// - #NUM! for a probability below 0 or above 1, alpha <= 0 or beta <= 0, as for GAMMAINV
//   (18.17.7.132); a probability of 0 gives 0.
// - A probability of 1 has no finite x. GAMMAINV gives #N/A there, but no evidence states the
//   result of the dotted name: refused. A search that does not converge is refused for the same
//   reason, and so is a kernel that does not converge in its bound.
// - The search matches the tail that is at most 1/2, so a small probability keeps its precision.
import { errorValue, numberResult } from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { StackValue } from '../../evaluate';
import { eager, ONE, type FunctionEntry } from '../../functions/table';
import { numbersOf, refuse } from '../distributions/args';
import { inverseGamma } from '../distributions/inverse';
import { lnGamma } from '../distributions/special';

const NUM = errorValue('#NUM!');

/** The smallest positive normal double. */
const MIN_NORMAL = 2 ** -1022;

/** The largest x whose Γ(x) = (x - 1)! is finite as a double. */
const MAX_FACTORIAL_X = 171;

/** sin(πx) with full relative precision near each zero: the argument is reduced to [0, 1/2]. */
export function sinPi(x: number): number {
  // r = x mod 2 in [0, 2); for |x| below 2^52 the subtraction is exact.
  let r = x - 2 * Math.floor(x / 2);
  let sign = 1;
  if (r >= 1) {
    r -= 1;
    sign = -1;
  }
  if (r > 0.5) r = 1 - r;
  return sign * Math.sin(Math.PI * r);
}

/** Γ(x) for x > 0, counting one step for each factor of the recurrence. */
export function gammaPositive(x: number, counter: RunCounter): number {
  if (x < 1) return gammaPositive(x + 1, counter) / x;
  if (Number.isInteger(x) && x <= MAX_FACTORIAL_X) {
    counter.step(x);
    let product = 1n;
    for (let i = 2; i < x; i += 1) product *= BigInt(i);
    return Number(product);
  }
  const whole = Math.floor(x);
  const f = x - whole + 1;
  // Past about 171.6 the product leaves the double range: stop before more factors.
  const factors = Math.min(whole - 1, MAX_FACTORIAL_X + 1);
  counter.step(factors);
  let value = Math.exp(lnGamma(f));
  for (let k = 0; k < factors && Number.isFinite(value); k += 1) value *= f + k;
  return value;
}

/** GAMMA(x): Γ(x), #NUM! at a pole or past the double range, or refused when it falls to 0. */
function gamma(x: number, counter: RunCounter): StackValue {
  if (x === 0 || (x < 0 && Number.isInteger(x))) return NUM;
  if (x > 0) return numberResult(gammaPositive(x, counter));
  const s = sinPi(x);
  const mirror = gammaPositive(1 - x, counter);
  let value = Math.PI / (s * mirror);
  if (!Number.isFinite(mirror)) {
    const ln = Math.log(Math.PI) - Math.log(Math.abs(s)) - lnGamma(1 - x);
    value = Math.sign(s) * Math.exp(ln);
  }
  // A value below the normal doubles keeps few digits, and its result is not stated: refused.
  if (Math.abs(value) < MIN_NORMAL) return refuse('GAMMA');
  return numberResult(value);
}

/** The entries of GAMMA and GAMMA.INV, by folded name. */
export function gammaEntries(): [string, FunctionEntry][] {
  return [
    [
      'GAMMA',
      eager(1, 1, ONE, (args, context) => {
        const numbers = numbersOf(args, context);
        if (!Array.isArray(numbers)) return numbers;
        return gamma(numbers[0]!, context.counter);
      }),
    ],
    [
      'GAMMA.INV',
      eager(3, 3, ONE, (args, context) => {
        const numbers = numbersOf(args, context);
        if (!Array.isArray(numbers)) return numbers;
        const [p, alpha, beta] = numbers as [number, number, number];
        if (p < 0 || p > 1 || alpha <= 0 || beta <= 0) return NUM;
        if (p === 0) return numberResult(0);
        if (p === 1) return refuse('GAMMA.INV');
        const root =
          p <= 0.5
            ? inverseGamma(alpha, p, 'lower', context.counter, beta)
            : inverseGamma(alpha, 1 - p, 'upper', context.counter, beta);
        if (typeof root !== 'number') return refuse('GAMMA.INV');
        return numberResult(root);
      }),
    ],
  ];
}
