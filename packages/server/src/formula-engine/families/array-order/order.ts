/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The order of the lines of a grid by key values, for SORT and SORTBY.
//
// - Two keys compare as the comparison operators of ECMA-376 Part 1, 18.17.2.2 compare them, by
//   the shared `compareValues` of design D3: numbers before texts, texts before logical values,
//   FALSE before TRUE, and two texts by their ASCII upper case, with ASCII letters, digits and
//   U+0020 only. Any other text depends on the locale: `text-locale`.
// - A key that is an error or a cell with no value has no stated place in the order: the call is
//   `function-not-calculated` with the name. The family never guesses that place.
// - Keep equal keys in input order, as in the equal-key fixture in table-edit-sort.test.ts.
//   The array fixtures in sort.test.ts cover ties across rows, columns and multiple keys.
// - Charge each key during validation and each comparison during the merge.
//   The merge takes at most n * ceil(log2 n) line comparisons and two index arrays.
import { compareValues, type CalculatedValue, type Stop } from '../../../formula/formula-values';
import type { FunctionContext } from '../../functions/table';
import { notCalculated } from './grid';

/** One sort key: the value of each line, and the direction. */
export interface SortKey {
  readonly values: readonly (CalculatedValue | null)[];
  readonly order: 1 | -1;
}

/** -1, 0 or 1 for the order of two keys of 18.17.2.2, or the value that stops the call. */
export function compareKeys(
  a: CalculatedValue | null,
  b: CalculatedValue | null,
  name: string
): -1 | 0 | 1 | Stop {
  if (a === null || b === null || a.kind === 'error' || b.kind === 'error')
    return notCalculated(name);
  const less = compareValues('<', a, b);
  if (less.kind === 'unsupported') return less;
  if (less.kind === 'boolean' && less.value) return -1;
  const more = compareValues('>', a, b);
  if (more.kind === 'unsupported') return more;
  return more.kind === 'boolean' && more.value ? 1 : 0;
}

/** Compare the keys in order. Each inspected key costs one step. */
function compareLines(
  keys: readonly SortKey[],
  i: number,
  j: number,
  context: FunctionContext,
  name: string
): -1 | 0 | 1 | Stop {
  for (const key of keys) {
    context.counter.step();
    const c = compareKeys(key.values[i]!, key.values[j]!, name);
    if (typeof c === 'object') return c;
    if (c !== 0) return key.order === 1 ? c : c === 1 ? -1 : 1;
  }
  return 0;
}

/** The left line wins a tie in every merge, including descending order. */
export function sortedLines(
  keys: readonly SortKey[],
  context: FunctionContext,
  name: string
): number[] | Stop {
  const n = keys[0]?.values.length ?? 0;
  // A key with no value or an error refuses the call before any comparison.
  for (const key of keys) {
    context.counter.step(key.values.length);
    for (const v of key.values) if (v === null || v.kind === 'error') return notCalculated(name);
  }
  let from = Array.from({ length: n }, (_, i) => i);
  let to = new Array<number>(n);
  for (let width = 1; width < n; width *= 2) {
    for (let lo = 0; lo < n; lo += 2 * width) {
      const mid = Math.min(lo + width, n);
      const hi = Math.min(lo + 2 * width, n);
      let a = lo;
      let b = mid;
      let k = lo;
      while (a < mid && b < hi) {
        const c = compareLines(keys, from[a]!, from[b]!, context, name);
        if (typeof c === 'object') return c;
        to[k++] = c <= 0 ? from[a++]! : from[b++]!;
      }
      while (a < mid) to[k++] = from[a++]!;
      while (b < hi) to[k++] = from[b++]!;
    }
    [from, to] = [to, from];
  }
  return from;
}
