/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.2 (operators), 18.17.2.4 (arguments)
// and 18.17.2.6 (array values). A selection mask takes an expression
// at every position. Repeat only a single value over a larger operand.
// See entered-extensions.test.ts for the stored FILTER examples.
import type { CalculatedValue, OperandValue, Stop } from '../formula/formula-values';
import type { EvalContext, StackValue } from './evaluate';
import { readGrid, ZERO, type Grid } from './families/array-order/grid';
import { ARRAY_OPERATION } from './range-reads';

const MAX_ITEMS = 100_000;
const EMPTY: OperandValue = { kind: 'empty' };

export function operatorGrid(value: StackValue, context: EvalContext): Grid | Stop {
  if (value.kind === 'reference') {
    const area = value.areas[0];
    if (!area || value.areas.length !== 1) return ARRAY_OPERATION;
    if ((area.bottom - area.top + 1) * (area.right - area.left + 1) > MAX_ITEMS)
      return ARRAY_OPERATION;
  }
  if (value.kind === 'array' && value.items.length > MAX_ITEMS) return ARRAY_OPERATION;
  return readGrid(
    value,
    {
      counter: context.counter,
      values: (v, visit) => context.references.values(v, visit),
    },
    'FILTER'
  );
}

const at = (grid: Grid, i: number): OperandValue =>
  grid.items[grid.items.length === 1 ? 0 : i] ?? EMPTY;

/** A second non-scalar input must have the exact shape of the first.
 * Never form a product of two dimensions from different operands. */
export function mapOperator(
  first: Grid | Stop,
  second: Grid | Stop | undefined,
  context: EvalContext,
  scalar: (values: readonly OperandValue[]) => StackValue
): StackValue {
  if ('kind' in first) return first;
  if (second && 'kind' in second) return second;
  if (
    second &&
    first.items.length !== 1 &&
    second.items.length !== 1 &&
    (first.rows !== second.rows || first.cols !== second.cols)
  )
    return ARRAY_OPERATION;
  const grid = second && first.items.length === 1 ? second : first;
  context.counter.step(grid.items.length);
  const items: CalculatedValue[] = [];
  for (let i = 0; i < grid.items.length; i++) {
    const value = scalar(second ? [at(first, i), at(second, i)] : [at(first, i)]);
    if (value.kind === 'unsupported') return value;
    if (value.kind === 'array' || value.kind === 'reference') return ARRAY_OPERATION;
    items.push(value.kind === 'empty' ? ZERO : value);
  }
  return { kind: 'array', rows: grid.rows, cols: grid.cols, items };
}
