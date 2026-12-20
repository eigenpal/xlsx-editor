/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/** A stable sort with a suspension point for each result moved. The input
 * is owned by the caller and contains only materialized result entries. */
export function* ordered<T>(items: T[], compare: (a: T, b: T) => number): Generator<void, T[]> {
  let current = items;
  let next: T[] = [];
  for (let width = 1; width < items.length; width *= 2) {
    for (let start = 0; start < items.length; start += 2 * width) {
      let left = start;
      const middle = Math.min(start + width, items.length);
      let right = middle;
      const end = Math.min(middle + width, items.length);
      for (let index = start; index < end; index++) {
        yield;
        next[index] =
          left < middle && (right === end || compare(current[left]!, current[right]!) <= 0)
            ? current[left++]!
            : current[right++]!;
      }
    }
    [current, next] = [next, current];
  }
  return current;
}
