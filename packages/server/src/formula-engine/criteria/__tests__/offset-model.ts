/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A plain model of COUNTIFS, SUMIFS and AVERAGEIFS (ECMA-376 Part 1, 18.17.7.56, 18.17.7.308 and
// 18.17.7.21) for whole numbers and order comparisons, with ranges that start on different rows.
// It compares each row with the JavaScript operators and uses no code of the engine.

/** A fixed sequence of numbers, so each run checks the same calls. */
export function numbers(seed: number) {
  let state = seed;
  const next = () => {
    state = (Math.imul(state, 1103515245) + 12345) >>> 0;
    return ((state >>> 8) & 0xffffff) / 0x1000000;
  };
  const below = (n: number) => Math.floor(next() * n);
  return { next, below, pick: <T>(list: readonly T[]): T => list[below(list.length)]! };
}
export type Numbers = ReturnType<typeof numbers>;

export type Order = '>' | '>=' | '<' | '<=';
/** One pair: a column of the model, its first row, and a bound. */
export interface Pair {
  readonly col: 'A' | 'B';
  readonly top: number;
  readonly op: Order;
  readonly bound: number;
}
export interface Call {
  readonly name: 'COUNTIFS' | 'SUMIFS' | 'AVERAGEIFS';
  readonly height: number;
  /** The first row of the amounts, in column D. */
  readonly target: number;
  readonly pairs: readonly Pair[];
}
/** The numbers of each column, from row 1. */
export type Columns = Readonly<Record<'A' | 'B' | 'D', number[]>>;

const HOLDS: Readonly<Record<Order, (a: number, b: number) => boolean>> = {
  '>': (a, b) => a > b,
  '>=': (a, b) => a >= b,
  '<': (a, b) => a < b,
  '<=': (a, b) => a <= b,
};

/** The result of a call, or undefined for the average of no numbers. */
export function answer({ name, height, target, pairs }: Call, columns: Columns) {
  const selected: number[] = [];
  for (let i = 0; i < height; i += 1)
    if (pairs.every(({ col, top, op, bound }) => HOLDS[op](columns[col][top - 1 + i]!, bound)))
      selected.push(name === 'COUNTIFS' ? 1 : columns.D[target - 1 + i]!);
  const sum = selected.reduce((a, b) => a + b, 0);
  if (name !== 'AVERAGEIFS') return sum;
  return selected.length === 0 ? undefined : sum / selected.length;
}

/** The formula text of a call, with its ranges on `sheet`. */
export function textOf({ name, height, target, pairs }: Call, sheet = ''): string {
  const range = (col: string, top: number) => `${sheet}${col}${top}:${col}${top + height - 1}`;
  const tests = pairs.map(({ col, top, op, bound }) => `${range(col, top)},"${op}${bound}"`);
  return `${name}(${[...(name === 'COUNTIFS' ? [] : [range('D', target)]), ...tests].join(',')})`;
}

/**
 * A call with `count` pairs over overlapping rows, in both directions. Most bounds let most of the
 * numbers from 0 to `top` pass, so many pairs together still select rows.
 */
export function randomCall(s: Numbers, count: number, height: number, top: number): Call {
  const start = 1 + s.below(2);
  const pairs = Array.from({ length: count }, (): Pair => {
    const up = s.next() < 0.5;
    const loose = s.next() < 0.75;
    const part = s.below(Math.floor(top * (loose ? 0.15 : 0.6)));
    return {
      col: s.next() < 0.8 ? 'A' : 'B',
      top: start + s.pick([0, 0, 1, 1, 2, 3]),
      op: s.pick(up ? (['>', '>='] as const) : (['<', '<='] as const)),
      bound: up ? part : top - part,
    };
  });
  return {
    name: s.pick(['COUNTIFS', 'COUNTIFS', 'SUMIFS', 'AVERAGEIFS'] as const),
    height,
    target: start + s.below(3),
    pairs,
  };
}
/** The rows that `randomCall` can read after its height. */
export const OVERHANG = 5;

/** Whole numbers from 0 to `top`: all different, or with many equal ones. */
export function randomColumns(s: Numbers, rows: number, top: number, equal: boolean): Columns {
  const column = () => {
    const seen = new Set<number>();
    return Array.from({ length: rows }, () => {
      let n = s.below(top + 1);
      if (equal) return n - (n % Math.ceil(top / 24));
      while (seen.has(n)) n = (n + 1) % (top + 1);
      seen.add(n);
      return n;
    });
  };
  return { A: column(), B: column(), D: Array.from({ length: rows }, () => s.below(100)) };
}
