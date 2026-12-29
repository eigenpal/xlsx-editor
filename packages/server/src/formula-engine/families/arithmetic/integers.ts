/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The integer calls of the arithmetic family (server-workbook-calculation task 4.3): FACT
// (ECMA-376 Part 1, 18.17.7.115), FACTDOUBLE (18.17.7.116), COMBIN (18.17.7.44), GCD
// (18.17.7.134), LCM (18.17.7.190) and MULTINOMIAL (18.17.7.222).
//
// - Each argument is truncated to an integer, as these subclauses state. `integerPart` refuses a
//   number whose two readings have different integer parts, such as 4.35*100. 18.17.7.222 states no
//   truncation for MULTINOMIAL, so a fraction there refuses the call. A negative argument (before
//   the truncation) gives #NUM!, also beside a refused number, and so does a result too large to
//   represent (18.17.3, 18.17.5.4). COMBIN gives #NUM! when number-chosen is above number.
// - Exact products. A factorial, a double factorial and a binomial coefficient are exact integer
//   products in `bigint`, rounded once to the nearest double, so `FACT(170)` is the double nearest
//   to 170!. Each product is bounded before it starts: FACT stops above 170, FACTDOUBLE above
//   400, and a binomial coefficient stops as soon as it passes the double range. Each factor
//   counts one step before the product takes it.
// - GCD, LCM and MULTINOMIAL take a list (`argument-list`). A value written in the list, and the
//   one value of a reference to one cell, convert as one number does (design D3). In an array or
//   a reference of several cells, numbers count, and empty cells and text are skipped. A logical
//   value there has no evidence and refuses the call. An error stops the call, in argument order.
//   A domain error comes only after every argument is read, so an error argument always wins.
// - No subclause says whether a reference to one empty cell is 0 or is skipped. Both readings give
//   one result in GCD and MULTINOMIAL, where 0 changes nothing. In LCM they give 0 and the
//   multiple of the other numbers, so the call is refused. A list with no number at all, such as
//   a range of text, has no stated result: each of the three calls is refused.
// - GCD and LCM refuse an argument of 2^53 or more, and LCM a result of 2^53 or more: above 2^53
//   a double is not an exact integer. Euclid's algorithm counts one step for each remainder.
import { errorValue, numberResult, type Stop } from '../../../formula/formula-values';
import type { Reference, StackValue } from '../../evaluate';
import {
  inOrder,
  MANY,
  numberArg,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { integerPart } from '../integer-part';
import { EXACT, numeric, refuse, type One } from './args';

/** The largest double, as an exact integer: a product past it is not finite (18.17.5.4). */
const LARGEST = 2n ** 1024n - 2n ** 971n;

/** The nearest double of an exact integer, or #NUM! past the double range. */
const exact = (value: bigint) =>
  value > LARGEST ? errorValue('#NUM!') : numberResult(Number(value));

/** n!, or #NUM! for an n above 170, whose factorial is past the double range. */
function factorial(n: number, context: FunctionContext) {
  if (n > 170) return errorValue('#NUM!');
  context.counter.step(n);
  let product = 1n;
  for (let i = 2; i <= n; i += 1) product *= BigInt(i);
  return exact(product);
}

/** n!!, or #NUM! for an n above 400, whose double factorial is past the double range. */
function doubleFactorial(n: number, context: FunctionContext) {
  if (n > 400) return errorValue('#NUM!');
  context.counter.step(Math.ceil(n / 2));
  let product = 1n;
  for (let i = n; i > 1; i -= 2) product *= BigInt(i);
  return exact(product);
}

/**
 * The binomial coefficient of the integers n and k, 0 <= k <= n, as an exact integer, or
 * undefined past the double range. It takes min(k, n-k) factors. Each partial product is itself a
 * binomial coefficient, so each division is exact, and the product only grows: it stops at the
 * first partial product past the double range.
 */
function binomial(n: bigint, k: bigint, context: FunctionContext): bigint | undefined {
  const m = k < n - k ? k : n - k;
  const base = n - m;
  let product = 1n;
  // Each partial product C(base + i, i) is at least 2^i, so the loop ends after at most 1025
  // factors, whatever n and k are.
  for (let i = 1n; i <= m; i += 1n) {
    context.counter.step();
    product = (product * (base + i)) / i;
    if (product > LARGEST) return undefined;
  }
  return product;
}

/** The greatest common divisor of two integers below 2^53, one step for each remainder. */
function gcd(a: number, b: number, context: FunctionContext): number {
  while (b !== 0) {
    context.counter.step();
    const r = a % b;
    a = b;
    b = r;
  }
  return a;
}

/** Whether a reference names exactly one cell. */
const oneCell = (value: Reference) =>
  value.areas.length === 1 &&
  value.areas[0]!.top === value.areas[0]!.bottom &&
  value.areas[0]!.left === value.areas[0]!.right;

/**
 * Each number of one list argument, in order, or the value that stops the call. Values of
 * several cells, and array items, count only when they are numbers. `blank` receives a reference
 * to one empty cell (see the header).
 */
function listNumbers(
  name: string,
  arg: FunctionArg,
  context: FunctionContext,
  visit: (n: number) => void,
  blank: () => void
): Stop | undefined {
  // An entry with no `empty` receives no empty argument.
  if (arg === null) return undefined;
  if (arg.kind === 'unsupported') return arg;
  if (arg.kind === 'reference' && oneCell(arg)) {
    let one: One | undefined;
    const stop = context.values(arg, (value) => {
      one = value;
      return false;
    });
    if (stop) return stop;
    // A reference to an empty cell visits no value.
    if (one === undefined || one.kind === 'empty') {
      blank();
      return undefined;
    }
    const n = numberArg(one, context.counter);
    if (typeof n !== 'number') return n;
    visit(n);
    return undefined;
  }
  if (arg.kind !== 'reference' && arg.kind !== 'array') {
    const n = numberArg(arg, context.counter);
    if (typeof n !== 'number') return n;
    visit(n);
    return undefined;
  }
  let stop: Stop | undefined;
  const unsupported = context.values(arg, (value) => {
    if (value.kind === 'number') visit(value.value);
    else if (value.kind === 'error') stop = value;
    else if (value.kind === 'boolean') stop = refuse(name);
    return stop === undefined;
  });
  return unsupported ?? stop;
}

/** What one list call keeps between its arguments. */
interface ListState {
  /** The value of the call from its numbers, once every argument is read. */
  value(): StackValue;
  /** Take one number of the list. */
  add(n: number): void;
  /** Take a reference to one empty cell. Without it the cell changes nothing. */
  blank?(): void;
}

/** An entry of a list of one or more arguments, read in order (`inOrder`). */
const list = (name: string, begin: (context: FunctionContext) => ListState): FunctionEntry =>
  inOrder(1, Number.POSITIVE_INFINITY, MANY, (context) => {
    const state = begin(context);
    let some = false;
    const add = (n: number) => {
      some = true;
      state.add(n);
    };
    const blank = () => state.blank?.();
    return {
      take: (arg) => listNumbers(name, arg, context, add, blank),
      value: () => (some ? state.value() : refuse(name)),
    };
  });

/** The entries of the integer calls, by folded name. */
export const INTEGERS: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  [
    'COMBIN',
    numeric(2, 2, ([n, k], context) => {
      if (n! < 0 || k! < 0) return errorValue('#NUM!');
      const total = integerPart(n!);
      const chosen = integerPart(k!);
      if (total === undefined || chosen === undefined) return refuse('COMBIN');
      if (total < chosen) return errorValue('#NUM!');
      // Each truncated double is an exact integer, so the coefficient is exact.
      const value = binomial(BigInt(total), BigInt(chosen), context);
      return value === undefined ? errorValue('#NUM!') : exact(value);
    }),
  ],
  [
    'FACT',
    numeric(1, 1, ([x], context) => {
      if (x! < 0) return errorValue('#NUM!');
      const n = integerPart(x!);
      return n === undefined ? refuse('FACT') : factorial(n, context);
    }),
  ],
  [
    'FACTDOUBLE',
    numeric(1, 1, ([x], context) => {
      if (x! < 0) return errorValue('#NUM!');
      const n = integerPart(x!);
      return n === undefined ? refuse('FACTDOUBLE') : doubleFactorial(n, context);
    }),
  ],
  [
    'GCD',
    list('GCD', (context) => {
      let result = 0;
      let domain: StackValue | undefined;
      return {
        add(n) {
          // A negative argument is #NUM! beside a refused number too.
          if (n < 0) domain = errorValue('#NUM!');
          if (domain) return;
          const v = integerPart(n);
          if (v === undefined || v >= EXACT) domain = refuse('GCD');
          else result = gcd(result, v, context);
        },
        value: () => domain ?? numberResult(result),
      };
    }),
  ],
  [
    'LCM',
    list('LCM', (context) => {
      let result = 1;
      let domain: StackValue | undefined;
      return {
        add(n) {
          if (n < 0) domain = errorValue('#NUM!');
          if (domain) return;
          const v = integerPart(n);
          if (v === undefined || v >= EXACT) domain = refuse('LCM');
          else if (result !== 0) {
            if (v === 0) result = 0;
            else {
              const part = result / gcd(result, v, context);
              if (part > (EXACT - 1) / v) domain = refuse('LCM');
              else result = part * v;
            }
          }
        },
        blank() {
          domain ??= refuse('LCM');
        },
        value: () => domain ?? numberResult(result),
      };
    }),
  ],
  [
    'MULTINOMIAL',
    list('MULTINOMIAL', (context) => {
      let sum = 0n;
      let product = 1n;
      let domain: StackValue | undefined;
      let negative = false;
      let fraction = false;
      return {
        add(n) {
          negative ||= n < 0;
          fraction ||= !Number.isInteger(n);
          if (domain || negative || fraction) return;
          // (a + b + ...)! / (a! b! ...) is the product of C(sum + a, a) over the list.
          const a = BigInt(n);
          sum += a;
          const factor = binomial(sum, a, context);
          const next = factor === undefined ? undefined : product * factor;
          if (next === undefined || next > LARGEST) domain = errorValue('#NUM!');
          else product = next;
        },
        value() {
          if (negative) return errorValue('#NUM!');
          return fraction ? refuse('MULTINOMIAL') : (domain ?? exact(product));
        },
      };
    }),
  ],
]);
