/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A name is a value, never a property access on a host object. Only
// a finite set of scalar fields can be retained by one local expression.
// See writer-fields.test.ts for field order and matching.
import {
  numberText,
  errorValue,
  type Stop,
  type CalculatedValue,
} from '../../../formula/formula-values';
import type { FunctionArg, FunctionContext } from '../../functions/table';
import { notCalculated, gridOf, blockOf, type Block } from '../rearrange/grid';
import type { Item } from './metadata';

const maxFields = 256;
const refuse = () => notCalculated('.SETFIELDS');
function block(arg: FunctionArg | undefined, ctx: FunctionContext): Block | Stop {
  const grid = gridOf(arg, '.SETFIELDS');
  if (!('rows' in grid)) return grid;
  if (grid.rows * grid.cols > maxFields) return refuse();
  return blockOf(grid, 0, 0, grid.rows, grid.cols, ctx);
}

interface Label {
  name: string;
  key: string;
}
interface Labels {
  rows: number;
  cols: number;
  list: Label[];
}
export function labels(args: readonly FunctionArg[], ctx: FunctionContext): Labels | Stop {
  const list: Label[] = [];
  let rows = 0,
    cols = 1;
  for (const arg of args) {
    const names = block(arg, ctx);
    if (!('items' in names)) return names;
    if (list.length + names.items.length > maxFields) return refuse();
    for (const [i, v] of names.items.entries()) {
      if (v.kind === 'error') return v;
      if (names.blank[i] || (v.kind !== 'string' && v.kind !== 'number')) return refuse();
      const name = v.kind === 'number' ? numberText(v.value) : v.text;
      if (!name.length || name.length > 255) return refuse();
      ctx.counter.step(name.length);
      // Only printable ASCII has a fixed, locale-free lookup in this profile.
      if (!/^[ -~]+$/.test(name)) return refuse();
      list.push({ name, key: name.toUpperCase() });
    }
    rows = names.rows;
    cols = names.cols;
  }
  return args.length === 1 ? { rows, cols, list } : { rows: list.length, cols: 1, list };
}

export type Fields = ReadonlyMap<string, Item>;
export function assign(
  fields: Fields,
  args: readonly FunctionArg[],
  ctx: FunctionContext
): { map: Fields } | Stop {
  if (args.length % 2 !== 0) return refuse();
  ctx.counter.step(fields.size);
  const map = new Map(fields);
  for (let i = 0; i < args.length; i += 2) {
    const names = labels([args[i]!], ctx);
    if (!('list' in names)) return names;
    const values = block(args[i + 1], ctx);
    if (!('items' in values)) return values;
    if (values.rows !== names.rows || values.cols !== names.cols) return refuse();
    for (const [j, { name, key }] of names.list.entries()) {
      if (values.blank[j]) return refuse();
      const value = values.items[j]!;
      if (value.kind === 'error') return value;
      ctx.counter.step(key.length + 1);
      map.set(key, { name, value });
      if (map.size > maxFields) return refuse();
    }
  }
  return { map };
}

export function ordered(fields: Fields, ctx: FunctionContext): Label[] | Stop {
  ctx.counter.step(fields.size);
  const list = [...fields].map(([key, { name }]) => ({ key, name }));
  // Alphabetic names have a fixed order. Refuse a decision that would
  // depend on the collation of punctuation, digits or accented letters.
  if (list.length > 1 && list.some(({ key }) => !/^[A-Z]+$/.test(key))) return refuse();
  return list.sort((a, b) => {
    ctx.counter.step(Math.min(a.key.length, b.key.length) + 1);
    return a.key < b.key ? -1 : a.key === b.key ? 0 : 1;
  });
}
export function fieldValues(
  fields: Fields,
  selection: Label[],
  pairs: boolean,
  namesOnly: boolean,
  ctx: FunctionContext
): CalculatedValue[] | Stop {
  const out: CalculatedValue[] = [];
  for (const { key, name } of selection) {
    ctx.counter.step(key.length + 1);
    const item = fields.get(key);
    // A missing field requires an extension error. Never replace it with zero.
    if (pairs || namesOnly) out.push({ kind: 'string', text: name });
    if (!namesOnly) out.push(item?.value ?? errorValue('#FIELD!'));
  }
  return out;
}
