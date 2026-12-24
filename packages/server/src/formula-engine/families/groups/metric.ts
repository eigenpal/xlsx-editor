/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Use the existing aggregate calls for both group data and totals.
// The arguments are temporary columns (ECMA-376 Part 1, 18.17.2.7).
// SUM and COUNT use 18.17.7.306 and 18.17.7.52. No formula is built
// from workbook text and no unregistered function can be invoked.
import type { CalculatedValue as Value, Unsupported } from '../../../formula/formula-values';
import type { ArrayValue, EvalContext, StackValue } from '../../evaluate';
import { FUNCTIONS, type FunctionContext } from '../../functions';
import { isMultiValue } from '../../range-reads';
import { notCalculated, ZERO, type Block } from '../rearrange/grid';
import { blank, type Group, type Axis } from './axis';

export interface Callback {
  readonly pair: boolean;
  readonly zeroForBlank?: boolean;
  run(args: readonly ArrayValue[], serial: number): StackValue;
}

export function reduced(name: string, ctx: EvalContext): Callback | undefined {
  const entry = ctx.functions?.get(name) ?? FUNCTIONS.get(name);
  const count = name === 'PERCENTOF' ? 2 : 1;
  if (!entry || entry.min > count || entry.max < count) return;
  const context: FunctionContext = {
    kind: 'many',
    counter: ctx.counter,
    values: (arg, visit) => ctx.references.values(arg, visit),
  };
  return {
    pair: count === 2,
    zeroForBlank: name === 'SUM',
    run(values) {
      const call = entry.start(count, context);
      for (let i = call.next(); i !== undefined; i = call.next()) {
        ctx.counter.step();
        call.take(i, values[i]!);
      }
      return call.value();
    },
  };
}

// Index populated intersections once. A wide cross table cannot scan
// the input again for each output position. Each copied value costs a
// step, including a repeated denominator in a two-parameter callback.
export function aggregate(
  rows: Axis,
  cols: Axis | undefined,
  values: Block,
  relative: number,
  callback: Callback,
  ctx: EvalContext,
  name: string
) {
  const counter = ctx.counter;
  const cross = new Map<number, Map<number, number[]>>();
  if (cols)
    for (const i of rows.total.rows) {
      counter.step();
      const r = rows.byRow.get(i)!.id;
      const c = cols.byRow.get(i)!.id;
      let line = cross.get(r);
      if (!line) cross.set(r, (line = new Map()));
      let subset = line.get(c);
      if (!subset) line.set(c, (subset = []));
      subset.push(i);
    }

  function vector(indices: readonly number[], field: number): ArrayValue | Unsupported {
    counter.step(indices.length);
    const items: Value[] = [];
    for (const i of indices) {
      const at = i * values.cols + field;
      // SUM ignores empty cells (18.17.7.306), so the zero in a missing
      // position leaves the sum unchanged. Other callbacks can count it.
      if (values.blank[at] && !callback.zeroForBlank) return notCalculated(name);
      items.push(values.items[at]!);
    }
    return { kind: 'array', rows: items.length, cols: 1, items };
  }

  let serial = 0;
  const cache = new Map<string, Value>();
  return (row: Group, col: Group | undefined, field: number): Value | Unsupported => {
    counter.step();
    if (field >= values.cols) return notCalculated(name);
    // A grand total or a sort key can be used more than once.
    const key = row.id + ',' + (col?.id ?? -1) + ',' + field;
    const prior = cache.get(key);
    if (prior) return prior;
    const selected =
      !col || col.id === -1 ? row.rows : row.id === -1 ? col.rows : cross.get(row.id)?.get(col.id);
    if (!selected) return blank;
    const data = vector(selected, field);
    if (data.kind === 'unsupported') return data;
    const args = [data];
    if (callback.pair) {
      const all = relative === 0 && col ? col.rows : relative === 1 ? row.rows : rows.total.rows;
      const denominator = vector(all, field);
      if (denominator.kind === 'unsupported') return denominator;
      args.push(denominator);
    }
    const result = callback.run(args, serial++);
    if (isMultiValue(result)) return notCalculated(name);
    const value =
      result.kind === 'reference'
        ? ctx.references.scalar(result)
        : result.kind === 'array'
          ? result.items[0]!
          : result;
    if (value.kind === 'unsupported') return value;
    const stored = value.kind === 'empty' ? ZERO : value;
    cache.set(key, stored);
    return stored;
  };
}
