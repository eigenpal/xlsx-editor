/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Local array calls extend ECMA-376 Part 1, 18.17.2.4 and 18.17.2.7.
// Examples in writer-bindings.test.ts cover row order and scalar consumers.
// No caller gets a partial block or a silently truncated spill.
import {
  errorValue,
  numberResult,
  type CalculatedValue,
  type Stop,
} from '../formula/formula-values';
import type { EvalContext, StackValue } from './evaluate';
import { numberArg, type FunctionContext } from './functions/table';
import { isMultiValue, type ParameterKind } from './range-reads';
import {
  arrayOf,
  blockOf,
  gridOf,
  newBlock,
  notCalculated,
  type Block,
  type Grid,
} from './families/rearrange/grid';

export const ARRAY_CALLS: ReadonlySet<string> = new Set([
  'MAP',
  'BYCOL',
  'BYROW',
  'MAKEARRAY',
  'SCAN',
  'REDUCE',
]);

type Invoke = (values: readonly StackValue[], item: number) => StackValue;
type Read = (at: number) => StackValue;

function scalar(result: StackValue, ctx: EvalContext, name: string) {
  if (isMultiValue(result)) return notCalculated(name);
  if (result.kind === 'reference') return ctx.references.scalar(result);
  return result.kind === 'array' ? result.items[0]! : result;
}

function dimensions(at: number | null | undefined, read: Read, ctx: EvalContext, max: number) {
  if (at == null) return errorValue('#VALUE!');
  const v = scalar(read(at), ctx, 'MAKEARRAY');
  const n = numberArg(v, ctx.counter);
  if (typeof n !== 'number') return n;
  if (!Number.isInteger(n) || n < 1 || n > max) return errorValue('#VALUE!');
  return n;
}

// Keep reference slices sparse, including empty cells in the selected area.
// An array has no cell coordinates. Copy only the selected row or column.
function slice(input: Grid, byRow: boolean, i: number, fc: FunctionContext): StackValue {
  const rows = byRow ? 1 : input.rows;
  const cols = byRow ? input.cols : 1;
  if (input.kind === 'reference') {
    const area = input.ref.areas[0]!;
    const top = area.top + (byRow ? i : 0);
    const left = area.left + (byRow ? 0 : i);
    return {
      kind: 'reference',
      sheet: input.ref.sheet,
      areas: [{ ...area, top, left, bottom: top + rows - 1, right: left + cols - 1 }],
    };
  }
  const data = blockOf(input, byRow ? i : 0, byRow ? 0 : i, rows, cols, fc);
  return 'items' in data ? arrayOf(data) : data;
}

function inputAt(data: Block, i: number): StackValue {
  return data.blank[i] ? { kind: 'empty' } : data.items[i]!;
}

export function applyArray(
  name: string,
  args: readonly (number | null)[],
  kind: ParameterKind,
  ctx: EvalContext,
  arity: number,
  read: Read,
  invoke: Invoke
): StackValue {
  const fc: FunctionContext = {
    kind,
    counter: ctx.counter,
    values: (ref, visit) => ctx.references.values(ref, visit),
  };
  const invalid = () => errorValue('#VALUE!');
  const single = (rows: number, cols: number) => kind === 'many' || (rows === 1 && cols === 1);
  function collect(
    rows: number,
    cols: number,
    argsFor: (i: number) => StackValue[] | Stop
  ): StackValue {
    if (!single(rows, cols)) return notCalculated(name);
    const data = newBlock(rows, cols, fc);
    for (let i = 0; i < data.items.length; i++) {
      const input = argsFor(i);
      if (!Array.isArray(input)) return input;
      const value = scalar(invoke(input, i), ctx, name);
      if (value.kind === 'unsupported') return value;
      data.items[i] = value.kind === 'empty' ? numberResult(0) : value;
    }
    return kind === 'many' ? arrayOf(data) : data.items[0]!;
  }
  if (name === 'MAKEARRAY') {
    if (args.length !== 2 || arity !== 2) return invalid();
    const rows = dimensions(args[0], read, ctx, 1048576);
    if (typeof rows !== 'number') return rows;
    const cols = dimensions(args[1], read, ctx, 16384);
    if (typeof cols !== 'number') return cols;
    return collect(rows, cols, (i) => [
      numberResult(1 + Math.floor(i / cols)),
      numberResult(1 + (i % cols)),
    ]);
  }
  if (name === 'BYROW' || name === 'BYCOL') {
    if (args.length !== 1 || args[0] == null || arity !== 1) return invalid();
    const grid = gridOf(read(args[0]), name);
    if (grid.kind === 'unsupported' || grid.kind === 'error') return grid;
    const byRow = name === 'BYROW';
    return collect(byRow ? grid.rows : 1, byRow ? 1 : grid.cols, (i) => {
      const part = slice(grid, byRow, i, fc);
      return part.kind === 'unsupported' || part.kind === 'error' ? part : [part];
    });
  }
  function data(at: number | null | undefined): Block | Stop {
    if (at == null) return invalid();
    const grid = gridOf(read(at), name);
    if (grid.kind === 'error' || grid.kind === 'unsupported') return grid;
    return blockOf(grid, 0, 0, grid.rows, grid.cols, fc);
  }
  if (name === 'MAP') {
    if (!args.length || args.length !== arity) return invalid();
    const inputs: Block[] = [];
    for (const at of args) {
      const block = data(at);
      if (!('items' in block)) return block;
      if (inputs.length && (block.rows !== inputs[0]!.rows || block.cols !== inputs[0]!.cols))
        return invalid();
      inputs.push(block);
    }
    const { rows, cols } = inputs[0]!;
    return collect(rows, cols, (i) => {
      ctx.counter.step(inputs.length);
      return inputs.map((block) => inputAt(block, i));
    });
  }
  if (arity !== 2 || args.length !== 2) return invalid();
  let accumulator = args[0] == null ? undefined : scalar(read(args[0]), ctx, name);
  if (accumulator?.kind === 'unsupported') return accumulator;
  const input = data(args[1]);
  if (!('items' in input)) return input;
  const scan = name === 'SCAN';
  if (scan && !single(input.rows, input.cols)) return notCalculated(name);
  const values = scan ? newBlock(input.rows, input.cols, fc) : undefined;
  for (let i = 0; i < input.items.length; i++) {
    ctx.counter.step();
    const cell = inputAt(input, i);
    const next: StackValue =
      accumulator === undefined ? cell : scalar(invoke([accumulator, cell], i), ctx, name);
    if (next.kind === 'unsupported') return next;
    if (next.kind === 'array' || next.kind === 'reference') return notCalculated(name);
    const value: CalculatedValue = next.kind === 'empty' ? numberResult(0) : next;
    accumulator = value;
    if (values) values.items[i] = value;
  }
  if (!values) return accumulator ?? invalid();
  return kind === 'many' ? arrayOf(values) : values.items[0]!;
}
