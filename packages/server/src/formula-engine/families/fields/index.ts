/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Local field expressions extend the value and function rules in
// ECMA-376 Part 1, 18.17.2.4, 18.17.2.6 and 18.17.2.7. The editor
// never creates a new x:metadata part (18.9.8, CT_Metadata) for them.
// See writer-fields.test.ts for the bounded input and output cases.
import { booleanValue, errorValue, type CalculatedValue } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import {
  eager,
  MANY,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { single, firstStop } from '../extra-text/args';
import { gridOf, blockOf, arrayOf, notCalculated } from '../rearrange/grid';
import { attach, entity, properties, type Properties, type Receiver } from './metadata';
import { assign, labels, fieldValues, ordered } from './selection';

function result(
  items: CalculatedValue[],
  rows: number,
  cols: number,
  ctx: FunctionContext
): StackValue {
  if (!items.length) return notCalculated('.GETFIELDS');
  if (items.length === 1) return items[0]!;
  // Only a consumer that asks for the whole array may receive it.
  if (ctx.kind !== 'many') return notCalculated('.GETFIELDS');
  return arrayOf({ rows, cols, items });
}

function presentation(
  name: string,
  args: readonly FunctionArg[],
  ctx: FunctionContext
): StackValue {
  const image = name === '.SETICON';
  const source = args[0]!;
  const option = single(args[1] ?? null, ctx, name);
  const stop = firstStop([entity(source) ? null : source, option]);
  if (stop) return stop;
  let icon: number | undefined;
  let format: string | undefined;
  if (option && image) {
    if (option.kind !== 'number') return errorValue('#VALUE!');
    const id = Math.trunc(option.value);
    icon = id >= 1 && id <= 550 ? id : 1;
  } else if (option) {
    if (option.kind !== 'string' || option.text.length > 255) return notCalculated(name);
    ctx.counter.step(option.text.length);
    format = option.text;
  }
  // A preferred number format is value metadata, separate from the
  // x:numFmt of a cell style (18.8.30, CT_NumFmt). Never execute the code.
  function decorate(v: Receiver) {
    const old = properties(v);
    if (image) return attach(v, { ...old, icon });
    return v.kind === 'number' ? attach(v, { ...old, format }) : v;
  }
  if (entity(source)) return decorate(source as Receiver);
  const grid = gridOf(source, name);
  if (!('rows' in grid)) return grid;
  if (grid.rows * grid.cols > 8192 || (ctx.kind !== 'many' && grid.rows * grid.cols !== 1))
    return notCalculated(name);
  const data = blockOf(grid, 0, 0, grid.rows, grid.cols, ctx);
  if (!('items' in data)) return data;
  const items: CalculatedValue[] = [];
  ctx.counter.step(data.items.length);
  for (const [i, v] of data.items.entries()) {
    if (data.blank[i]) return notCalculated(name);
    if (v.kind === 'error') {
      items.push(v);
      continue;
    }
    const next = decorate(v);
    if (next.kind === 'unsupported') return next;
    items.push(next);
  }
  return result(items, grid.rows, grid.cols, ctx);
}

function act(name: string, args: readonly FunctionArg[], ctx: FunctionContext): StackValue {
  const refuse = () => notCalculated(name);
  if (name === 'FORMATNUMBER' || name === '.SETNUMBERFORMAT' || name === '.SETICON')
    return presentation(name, args, ctx);
  const base = single(args[0]!, ctx, name);
  if (!base || base.kind === 'empty') return refuse();
  if (base.kind === 'error' || (base.kind === 'unsupported' && !entity(base))) return base;
  // A reference can carry value metadata outside x:v (18.3.1.96,
  // ST_Xstring). A cached scalar alone cannot prove a field is absent.
  if (
    args[0]?.kind === 'reference' &&
    !properties(base) &&
    (name === 'FIELDVALUE' ||
      name === '.HASFIELD' ||
      name === '.SETENTITYTEXT' ||
      name === '.GETFIELDNAMES' ||
      name === '.GETFIELDVALUES' ||
      name === '.GETFIELDS')
  )
    return refuse();
  const rest = args.slice(1);
  const stop = firstStop(rest);
  if (stop) return stop;
  if (name === 'ENTITY') {
    if (base.kind !== 'string') return refuse();
    const assigned = assign(new Map(), rest, ctx);
    if (!('map' in assigned)) return assigned;
    return attach(notCalculated(name), { fields: assigned.map, display: base.text });
  }
  const attrs: Properties = properties(base) ?? {};
  const fields = attrs.fields ?? new Map();
  if (name === '.SETENTITYTEXT') {
    if (!entity(base)) return errorValue('#VALUE!');
    const label = single(args[1]!, ctx, name);
    if (label?.kind === 'unsupported' || label?.kind === 'error') return label;
    if (label?.kind !== 'string') return refuse();
    return attach(base, { ...attrs, display: label.text });
  }
  if (name === '.SETFIELDS') {
    const assigned = assign(fields, rest, ctx);
    return 'map' in assigned ? attach(base, { ...attrs, fields: assigned.map }) : assigned;
  }
  const requested = labels(rest, ctx);
  if (!('list' in requested)) return requested;
  if (name === '.HASFIELD') {
    const items = requested.list.map(({ key }) => {
      ctx.counter.step(key.length + 1);
      return booleanValue(fields.has(key));
    });
    return result(items, requested.rows, requested.cols, ctx);
  }
  if (name === '.REMOVEFIELDS') {
    ctx.counter.step(fields.size);
    const copy = new Map(fields);
    for (const { key } of requested.list) {
      ctx.counter.step(key.length + 1);
      copy.delete(key);
    }
    return attach(base, { ...attrs, fields: copy });
  }
  if (name === 'FIELDVALUE' && requested.list.length !== 1) return refuse();
  const selected = requested.list.length ? requested.list : ordered(fields, ctx);
  if (!Array.isArray(selected)) return selected;
  const pairs = name === '.GETFIELDS';
  const out = fieldValues(fields, selected, pairs, name === '.GETFIELDNAMES', ctx);
  return Array.isArray(out) ? result(out, selected.length, pairs ? 2 : 1, ctx) : out;
}

const signatures: readonly [string, number, number][] = [
  ['FORMATNUMBER', 1, 2],
  ['ENTITY', 3, 253],
  ['FIELDVALUE', 2, 2],
  ['.GETFIELDNAMES', 1, 1],
  ['.GETFIELDVALUES', 1, 255],
  ['.GETFIELDS', 1, 255],
  ['.HASFIELD', 2, 2],
  ['.REMOVEFIELDS', 2, 255],
  ['.SETENTITYTEXT', 2, 2],
  ['.SETFIELDS', 3, 253],
  ['.SETICON', 1, 2],
  ['.SETNUMBERFORMAT', 1, 2],
];

export const fieldEntries: readonly (readonly [string, FunctionEntry])[] = signatures.map(
  ([name, min, max]) => [name, eager(min, max, MANY, (args, ctx) => act(name, args, ctx))] as const
);
