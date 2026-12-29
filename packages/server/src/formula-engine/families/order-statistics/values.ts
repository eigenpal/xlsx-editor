/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The values of the order statistics family (server-workbook-calculation task 4.2): how each
// function reads one value, and a bounded sample of numbers that counts its working storage and
// its comparisons on the run counter (design D6 of `workbook-formulas`).
//
// - A value written in the argument list, a value inside a reference, and a value inside an
//   array can count differently. Each subclause of ECMA-376 Part 1, 18.17.7 states its own rule,
//   so each function gives three readings (`Rules`).
// - A reference reads its existing cells only, one step each (design D4, `range-reads.ts`), and
//   stops at its first unsupported input. A reading that stops ends the scan of the argument.
// - The sample keeps one double for each number that a scan keeps, one step each before the
//   push, so its length never passes the steps that the run allowed. A sort counts
//   `n * ceil(log2 n)` comparisons before it sorts.
import {
  toNumber,
  unsupported,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { FunctionArg, FunctionContext } from '../../functions/table';
import { subjectText } from '../../reasons';

/** The result of a call that the engine does not calculate: no evidence decides the mode. */
export const notCalculated = (name: string): Unsupported =>
  unsupported('function-not-calculated', subjectText(name));

/** How one value counts: a number to keep, `skip`, or the value that stops the call. */
export type Reading = number | 'skip' | Stop;

/** The three readings of one function. */
export interface Rules {
  /** A value written in the argument list (also the result of a nested call). */
  direct(value: OperandValue, context: FunctionContext): Reading;
  /** A value of a cell that a reference argument names. */
  reference(value: OperandValue, context: FunctionContext): Reading;
  /** An item of an array constant, or an empty result in the argument list. */
  array(value: OperandValue, context: FunctionContext): Reading;
}

/** A number counts; an error stops; every other value is skipped. */
export function numberOnly(value: OperandValue): Reading {
  if (value.kind === 'number') return value.value;
  return value.kind === 'error' ? value : 'skip';
}

/**
 * The number of a text inside a reference (design D3): ASCII digits with an optional sign give
 * their number, a text of letters is no number and is skipped, and every other text depends on
 * the locale and stops (`text-conversion`). Each code unit is one step before the read.
 */
export function textNumber(text: string, counter: RunCounter): Reading {
  counter.step(text.length);
  const n = toNumber({ kind: 'string', text });
  if (typeof n === 'number') return n;
  return n.kind === 'error' ? 'skip' : n;
}

/** Each value of one argument by `rules`, in order, or the value that stops the call. */
export function scanValues(
  arg: FunctionArg,
  context: FunctionContext,
  rules: Rules,
  visit: (n: number) => void
): Stop | undefined {
  if (arg === null) return undefined;
  if (arg.kind === 'unsupported') return arg;
  if (arg.kind === 'reference' || arg.kind === 'array') {
    const rule = arg.kind === 'reference' ? rules.reference : rules.array;
    let stop: Stop | undefined;
    const bad = context.values(arg, (value) => {
      const r = rule(value, context);
      if (typeof r === 'object') {
        stop = r;
        return false;
      }
      if (r !== 'skip') visit(r);
      return true;
    });
    return bad ?? stop;
  }
  // An empty result of a nested call still denotes an empty cell (`functions/table.ts`).
  const r = arg.kind === 'empty' ? rules.array(arg, context) : rules.direct(arg, context);
  if (typeof r === 'object') return r;
  if (r !== 'skip') visit(r);
  return undefined;
}

/** The comparisons that a sort of `n` numbers can take: `n * ceil(log2 n)`. */
export function sortCost(n: number): number {
  return n < 2 ? 0 : n * Math.ceil(Math.log2(n));
}

/** The numbers that a call keeps, in the order of its scans. */
export class Sample {
  private readonly list: number[] = [];

  constructor(private readonly counter: RunCounter) {}

  /** Keep `n`: one step of working storage before the push. */
  add(n: number): void {
    this.counter.step(1);
    this.list.push(n);
  }

  get size(): number {
    return this.list.length;
  }

  /** The numbers in the order that the scans kept them. */
  values(): readonly number[] {
    return this.list;
  }

  /** The numbers in ascending order. The comparisons count before the sort. */
  sorted(): Float64Array {
    this.counter.step(sortCost(this.list.length));
    const out = Float64Array.from(this.list);
    out.sort();
    return out;
  }
}

/**
 * The value at the fraction `p` of the sorted numbers, from 0 to 1: the number at the position
 * `(n - 1) * p`, linearly between its two neighbors when the position has a fraction.
 */
export function interpolate(sorted: Float64Array, p: number): number {
  const position = (sorted.length - 1) * p;
  const i = Math.floor(position);
  const f = position - i;
  const low = sorted[i]!;
  if (f === 0 || i + 1 >= sorted.length) return low;
  const high = sorted[i + 1]!;
  const value = low + f * (high - low);
  // The difference of two far apart doubles can pass the double range; the weighted sum cannot.
  return Number.isFinite(value) ? value : low * (1 - f) + high * f;
}
