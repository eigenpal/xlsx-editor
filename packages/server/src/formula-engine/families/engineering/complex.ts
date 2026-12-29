/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// COMPLEX (18.17.7.45) and the complex-number functions IMABS to IMSUM (18.17.7.149 to
// 18.17.7.165) of ECMA-376 Part 1, and the extension names IMCOSH, IMCOT, IMCSC, IMCSCH,
// IMSEC, IMSECH, IMSINH and IMTAN. The text of a complex number is in `complex-text.ts`.
//
// - Each function follows the formula of its subclause. 18.17.7.162 prints sin(x+yi) with a
//   minus before the imaginary part, but its examples hold cos(x) sinh(y) with a plus, which is
//   the identity. The examples decide.
// - IMAGINARY keeps the sign of the coefficient. The example of 18.17.7.150 prints 34.6 for
//   "-2.5-34.6j", but y of x + yj is -34.6 there (18.17.2.6), as IMCONJUGATE and IMSUB read it.
// - IMSQRT uses the stable form of the square root of 18.17.7.163. It gives the same value, and
//   gives `2i` for "-4" with no rounding residue.
// - IMPOWER uses the polar formula of 18.17.7.159, as stated, with its rounding residue:
//   `IMPOWER("i",2)` is -1 with an imaginary part of 1.22464679914735e-16. So the `integer` mode
//   of `complex-text.ts`, which writes whole coefficients only, refuses it, and most results of
//   IMSIN, IMEXP and IMLN also.
// - A result past the largest double is #NUM! (18.17.5.4). Each condition that a subclause
//   states is #NUM! (an ill-formed number; a zero for IMDIV, IMLN, IMLOG10, IMLOG2 and IMPOWER).
// - A call with no value and no stated error is not calculated: IMARGUMENT of zero, and IMCOT,
//   IMCSC and IMCSCH at their pole at zero.
// - The suffix of a result is the suffix of its first argument that has one, else "i". The two
//   suffixes are equivalent (18.17.2.6), so arguments with both have a result.
// - A blank complex number is not calculated (`complexOf`), and so is a reference of IMSUM or
//   IMPRODUCT with a blank cell. Their subclauses do not say that they ignore one, as that of
//   SUM (18.17.7.306) does.
import {
  errorValue,
  numberResult,
  type CalculatedValue,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { Reference } from '../../evaluate';
import {
  eager,
  inOrder,
  MANY,
  ONE,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { coefficient, productSum, ratio, rounded } from '../reductions/binary';
import { complexOf, complexText, type CoefficientMode, type Complex } from './complex-text';
import { firstStopOf, isStopValue, notCalculated, numberOf, one, textOf } from './engineering-args';

type Pair = { readonly re: number; readonly im: number };

const pair = (re: number, im: number): Pair => ({ re, im });

// Each coefficient has the same unit of 2^-1074. This cancels in a quotient.
// ECMA-376 Part 1, 18.17.7.154. Round after addition and division, including
// when a * c or c * c alone cannot be stored as a finite number.
export function div(p: Pair, q: Pair): Pair {
  if (!Number.isFinite(q.re) || !Number.isFinite(q.im)) return pair(0, 0);
  const a = coefficient(p.re),
    b = coefficient(p.im);
  const c = coefficient(q.re),
    d = coefficient(q.im);
  const den = c * c + d * d;
  if (!den) return pair(NaN, NaN);
  return pair(ratio(a * c + b * d, den), ratio(b * c - a * d, den));
}

// 18.17.7.160 and 18.17.7.165. Keep both coefficients exact through
// cancellation, even if a partial sum or product exceeds the numeric range.
// A shared binary exponent prevents repeated small integers from widening
// the product. Charge for the current width before each multiplication.
class ComplexFold {
  private real = 0n;
  private imaginary = 0n;
  private units = 1074;
  private width = 0;

  constructor(private readonly product: boolean) {
    if (product) {
      this.real = 1n;
      this.units = 0;
    }
  }

  add(z: Pair, counter: RunCounter) {
    let a = coefficient(z.re),
      b = coefficient(z.im);
    if (!this.product) {
      this.real += a;
      this.imaginary += b;
      return;
    }
    if (!this.real && !this.imaginary) return;
    if (!a && !b) {
      this.real = this.imaginary = 0n;
      return;
    }
    counter.step(1 + Math.floor(this.width / 512));
    const both = a | b;
    const shift = (both & -both).toString(2).length - 1;
    a >>= BigInt(shift);
    b >>= BigInt(shift);
    this.units += 1074 - shift;
    this.width += 1 + Math.max(a.toString(2).length, b.toString(2).length);
    const re = this.real * a - this.imaginary * b;
    this.imaginary = this.real * b + this.imaginary * a;
    this.real = re;
  }

  value(): Pair {
    const number = (part: bigint) => {
      if (!part) return 0;
      if (this.units < -1023) return part < 0n ? -Infinity : Infinity;
      if (this.units < 1074) return rounded(part << BigInt(1074 - this.units));
      if (this.units > this.width + 1075) return 0;
      return rounded(part, 1n, this.units);
    };
    return pair(number(this.real), number(this.imaginary));
  }
}

/** The square root with the branch of 18.17.7.163 (argument in (-pi, pi]), in a stable form. */
export function sqrt(z: Pair): Pair {
  const { re: x, im: y } = z;
  if (x === 0 && y === 0) return pair(0, 0);
  // Scale by an even power of two before forming half the sum. This
  // keeps a subnormal on either axis and avoids overflow in the magnitude.
  const max = Math.max(Math.abs(x), Math.abs(y));
  const shift = max < 2 ** -1000 ? 512 : max > 2 ** 1000 ? -512 : 0;
  const a = Math.abs(x) * 2 ** shift,
    b = Math.abs(y) * 2 ** shift;
  const t = Math.sqrt((a + Math.hypot(a, b)) / 2) * 2 ** (-shift / 2);
  if (x === 0) return pair(t, y < 0 ? -t : t);
  if (x >= 0) return pair(t, y / (2 * t));
  return pair(Math.abs(y) / (2 * t), y < 0 ? -t : t);
}

// 18.17.7.156 to 18.17.7.158. Near the unit circle, form |z|² - 1
// before rounding. Elsewhere the scale and the ratio fit individually.
function logMagnitude(z: Pair, base: 'ln' | 'log2' | 'log10' = 'ln') {
  const a = Math.max(Math.abs(z.re), Math.abs(z.im));
  const b = Math.min(Math.abs(z.re), Math.abs(z.im));
  const convert = base === 'ln' ? 1 : base === 'log2' ? Math.LOG2E : Math.LOG10E;
  if (a >= 0.5 && a <= 1.25) {
    const u = coefficient(a),
      v = coefficient(b),
      one = coefficient(1);
    return Math.log1p(productSum(u * u + v * v - one * one)) * 0.5 * convert;
  }
  const log = base === 'ln' ? Math.log : Math[base];
  return log(a) + Math.log1p((b / a) ** 2) * 0.5 * convert;
}

/** cos(x + yi) = cos(x) cosh(y) - sin(x) sinh(y) i (18.17.7.153). */
const cos = (z: Pair): Pair =>
  pair(Math.cos(z.re) * Math.cosh(z.im), -Math.sin(z.re) * Math.sinh(z.im));
/** sin(x + yi) = sin(x) cosh(y) + cos(x) sinh(y) i (18.17.7.162, by its examples). */
const sin = (z: Pair): Pair =>
  pair(Math.sin(z.re) * Math.cosh(z.im), Math.cos(z.re) * Math.sinh(z.im));
/** sinh(x + yi) = sinh(x) cos(y) + cosh(x) sin(y) i. */
const sinh = (z: Pair): Pair =>
  pair(Math.sinh(z.re) * Math.cos(z.im), Math.cosh(z.re) * Math.sin(z.im));
/** cosh(x + yi) = cosh(x) cos(y) + sinh(x) sin(y) i. */
const cosh = (z: Pair): Pair =>
  pair(Math.cosh(z.re) * Math.cos(z.im), Math.sinh(z.re) * Math.sin(z.im));

/**
 * tan(x + yi) = (sin 2x + i sinh 2y) / (cos 2x + cosh 2y), with cos 2x + cosh 2y written as
 * 2(cos^2 x + sinh^2 y), which has no cancellation. Past |y| = 20 the imaginary part is
 * tanh(2y) / (1 + cos 2x / cosh 2y), which stays finite where sinh 2y overflows.
 */
function tan(z: Pair): Pair {
  const { re: x, im: y } = z;
  if (Math.abs(y) > 20) {
    const c = Math.cosh(2 * y);
    return pair(
      Math.sin(2 * x) / (Math.cos(2 * x) + c),
      Math.tanh(2 * y) / (1 + Math.cos(2 * x) / c)
    );
  }
  const d = 2 * (Math.cos(x) ** 2 + Math.sinh(y) ** 2);
  return pair(Math.sin(2 * x) / d, Math.sinh(2 * y) / d);
}

/** 1 / z, which is 0 where z overflows. */
const recip = (z: Pair): Pair => div(pair(1, 0), z);

/** A single complex function, by its name. */
type Unary = (z: Pair) => Pair | Stop;

const isZero = (z: Pair) => z.re === 0 && z.im === 0;

/** The complex functions of one complex number that give a complex number. */
const UNARY: ReadonlyMap<string, Unary> = new Map<string, Unary>([
  ['IMCONJUGATE', (z) => pair(z.re, -z.im)], // 18.17.7.152
  ['IMCOS', cos], // 18.17.7.153
  [
    'IMEXP',
    (z) => {
      // 18.17.7.155: e^x (cos y + i sin y).
      const r = Math.exp(z.re);
      return pair(r * Math.cos(z.im), r * Math.sin(z.im));
    },
  ],
  // 18.17.7.156: ln|z| + i atan2(y, x). Zero is #NUM!.
  [
    'IMLN',
    (z) => (isZero(z) ? errorValue('#NUM!') : pair(logMagnitude(z), Math.atan2(z.im, z.re))),
  ],
  // 18.17.7.157: log10(e) ln z, with log10 |z| taken directly. Zero is #NUM!.
  [
    'IMLOG10',
    (z) =>
      isZero(z)
        ? errorValue('#NUM!')
        : pair(logMagnitude(z, 'log10'), Math.atan2(z.im, z.re) * Math.LOG10E),
  ],
  // 18.17.7.158: log2(e) ln z, with log2 |z| taken directly. Zero is #NUM!.
  [
    'IMLOG2',
    (z) =>
      isZero(z)
        ? errorValue('#NUM!')
        : pair(logMagnitude(z, 'log2'), Math.atan2(z.im, z.re) * Math.LOG2E),
  ],
  ['IMSIN', sin], // 18.17.7.162
  ['IMSQRT', sqrt], // 18.17.7.163
]);

/** The reciprocal of `h`, which has a pole at zero and at no other double. */
const pole =
  (name: string, h: (z: Pair) => Pair): Unary =>
  (z) =>
    isZero(z) ? notCalculated(name) : recip(h(z));

/** The extension functions of one complex number: mathematical identities only. */
const UNARY_EXTENSIONS: ReadonlyMap<string, Unary> = new Map<string, Unary>([
  ['IMCOSH', cosh],
  ['IMCOT', pole('IMCOT', tan)],
  ['IMCSC', pole('IMCSC', sin)],
  ['IMCSCH', pole('IMCSCH', sinh)],
  ['IMSEC', (z) => recip(cos(z))],
  ['IMSECH', (z) => recip(cosh(z))],
  ['IMSINH', sinh],
  ['IMTAN', tan],
]);

/** The complex functions of one complex number that give a number. */
const REAL: ReadonlyMap<string, (z: Pair) => number | Stop> = new Map<
  string,
  (z: Pair) => number | Stop
>([
  ['IMABS', (z) => Math.hypot(z.re, z.im)], // 18.17.7.149
  ['IMAGINARY', (z) => z.im], // 18.17.7.150
  // 18.17.7.151: atan2(y, x) in (-pi, pi]. Zero has no angle, and the subclause gives no error.
  ['IMARGUMENT', (z) => (isZero(z) ? notCalculated('IMARGUMENT') : Math.atan2(z.im, z.re))],
  ['IMREAL', (z) => z.re], // 18.17.7.161
]);

/** The suffix of a result: the first suffix of `values`, else "i". */
const suffixOf = (...values: readonly Complex[]): 'i' | 'j' =>
  values.find((v) => v.suffix !== undefined)?.suffix ?? 'i';

/** The text of a complex result, or the value that stops it. */
function result(value: Pair | Stop, suffix: 'i' | 'j', mode: CoefficientMode, counter: RunCounter) {
  if (isStopValue(value)) return value;
  return complexText(value, suffix, mode, counter);
}

/** The complex number of each one-value argument, in order, or the value that stops. */
function complexArgs(
  name: string,
  args: readonly FunctionArg[],
  mode: CoefficientMode,
  counter: RunCounter
): Complex[] | Stop {
  const stop = firstStopOf(args);
  if (stop) return stop;
  const values: Complex[] = [];
  for (const arg of args) {
    const z = complexOf(name, one(arg), mode, counter);
    if (isStopValue(z)) return z;
    values.push(z);
  }
  return values;
}

/** An entry of one or two complex numbers. */
function complexEntry(
  name: string,
  count: 1 | 2,
  compute: (values: readonly Complex[], counter: RunCounter) => CalculatedValue | Stop,
  mode: CoefficientMode
): FunctionEntry {
  return eager(count, count, ONE, (args, context) => {
    const values = complexArgs(name, args, mode, context.counter);
    return isStopValue(values) ? values : compute(values, context.counter);
  });
}

/**
 * IMSUM (18.17.7.165) or IMPRODUCT (18.17.7.160): each value of each argument, in order. The
 * read of an area visits its existing cells in row order, so a cell past the next position shows
 * a blank before it. The read stops there, whatever the size of the area.
 */
function foldEntry(name: string, mode: CoefficientMode): FunctionEntry {
  return inOrder(1, 255, MANY, (context: FunctionContext) => {
    const total = new ComplexFold(name === 'IMPRODUCT');
    let suffix: 'i' | 'j' | undefined;
    const add = (value: OperandValue | Unsupported): Stop | undefined => {
      const z = complexOf(name, value, mode, context.counter);
      if (isStopValue(z)) return z;
      suffix ??= z.suffix;
      total.add(z, context.counter);
      return undefined;
    };
    const area = (reference: Reference, at: Reference['areas'][number]): Stop | undefined => {
      const width = at.right - at.left + 1;
      let seen = 0;
      let stop: Stop | undefined;
      const unread = context.values({ ...reference, areas: [at] }, (value, row, col) => {
        const position = (row - at.top) * width + col - at.left;
        stop = position === seen ? add(value) : notCalculated(name);
        seen += 1;
        return stop === undefined;
      });
      if (unread ?? stop) return unread ?? stop;
      return seen === width * (at.bottom - at.top + 1) ? undefined : notCalculated(name);
    };
    return {
      take(arg) {
        if (arg === null) return notCalculated(name);
        if (arg.kind === 'reference') {
          for (const at of arg.areas) {
            const stop = area(arg, at);
            if (stop) return stop;
          }
          return undefined;
        }
        if (arg.kind !== 'array') return add(arg);
        let stop: Stop | undefined;
        const unread = context.values(arg, (value) => {
          stop = add(value);
          return stop === undefined;
        });
        return unread ?? stop;
      },
      value: () => complexText(total.value(), suffix ?? 'i', mode, context.counter),
    };
  });
}

/**
 * The entries of COMPLEX and the IM functions of ECMA-376, by folded name, in `mode` (see
 * `complex-text.ts`).
 */
export function complexEntries(mode: CoefficientMode): ReadonlyMap<string, FunctionEntry> {
  const entries = new Map<string, FunctionEntry>();
  const complexEntryOf = (name: string, f: Unary) =>
    entries.set(
      name,
      complexEntry(name, 1, ([z], counter) => result(f(z!), suffixOf(z!), mode, counter), mode)
    );
  for (const [name, f] of UNARY) complexEntryOf(name, f);
  for (const [name, f] of REAL)
    entries.set(
      name,
      complexEntry(
        name,
        1,
        ([z]) => {
          const value = f(z!);
          return typeof value === 'number' ? numberResult(value) : value;
        },
        mode
      )
    );
  // 18.17.7.164: (a + bi) - (c + di).
  entries.set(
    'IMSUB',
    complexEntry(
      'IMSUB',
      2,
      ([p, q], counter) =>
        result(pair(p!.re - q!.re, p!.im - q!.im), suffixOf(p!, q!), mode, counter),
      mode
    )
  );
  // 18.17.7.154: a zero divisor is #NUM!.
  entries.set(
    'IMDIV',
    complexEntry(
      'IMDIV',
      2,
      ([p, q], counter) =>
        result(isZero(q!) ? errorValue('#NUM!') : div(p!, q!), suffixOf(p!, q!), mode, counter),
      mode
    )
  );
  entries.set('IMSUM', foldEntry('IMSUM', mode));
  entries.set('IMPRODUCT', foldEntry('IMPRODUCT', mode));
  entries.set('IMPOWER', impower(mode));
  entries.set('COMPLEX', complex(mode));
  return entries;
}

/** The entries of the extension names, in `mode`: mathematical identities only. */
export function complexExtensions(mode: CoefficientMode): ReadonlyMap<string, FunctionEntry> {
  return new Map(
    [...UNARY_EXTENSIONS].map(([name, f]) => [
      name,
      complexEntry(name, 1, ([z], counter) => result(f(z!), suffixOf(z!), mode, counter), mode),
    ])
  );
}

/**
 * IMPOWER (18.17.7.159): r^n (cos n theta + i sin n theta), theta in (-pi, pi]. A zero or an
 * ill-formed complex number is #NUM!.
 */
function impower(mode: CoefficientMode): FunctionEntry {
  return eager(2, 2, ONE, (args, context) => {
    const stop = firstStopOf(args);
    if (stop) return stop;
    const z = complexOf('IMPOWER', one(args[0]!), mode, context.counter);
    if (isStopValue(z)) return z;
    const n = numberOf(args[1]!, context.counter);
    if (typeof n !== 'number') return n;
    if (isZero(z)) return errorValue('#NUM!');
    const magnitude = Math.hypot(z.re, z.im);
    if (n === -1 && !Number.isFinite(magnitude))
      return result(recip(z), suffixOf(z), mode, context.counter);
    const r =
      Number.isFinite(magnitude) && magnitude >= 2 ** -1022
        ? magnitude ** n
        : Math.exp(n * logMagnitude(z));
    const theta = Math.atan2(z.im, z.re) * n;
    return result(
      pair(r * Math.cos(theta), r * Math.sin(theta)),
      suffixOf(z),
      mode,
      context.counter
    );
  });
}

/**
 * COMPLEX (18.17.7.45): a complex text from two numbers and the suffix "i" or "j". An omitted
 * suffix is "i". Any other suffix is #VALUE!, also that of a blank cell: it is not omitted, and it
 * is neither "i" nor "j".
 */
function complex(mode: CoefficientMode): FunctionEntry {
  const entry = eager(2, 3, ONE, (args, context) => {
    const stop = firstStopOf(args);
    if (stop) return stop;
    const re = numberOf(args[0]!, context.counter);
    if (typeof re !== 'number') return re;
    const im = numberOf(args[1]!, context.counter);
    if (typeof im !== 'number') return im;
    let suffix: 'i' | 'j' = 'i';
    const arg = args[2] ?? null;
    if (arg !== null) {
      const text = textOf(arg, context.counter);
      if (typeof text !== 'string') return text;
      if (text !== 'i' && text !== 'j') return errorValue('#VALUE!');
      suffix = text;
    }
    return complexText(pair(re, im), suffix, mode, context.counter);
  });
  // An empty suffix argument, as in `COMPLEX(3,4,)`, takes the default of an omitted one, as the
  // examples of ADDRESS (18.17.7.6) and LINEST (18.17.7.195) read an empty argument.
  return { ...entry, empty: 2 };
}
