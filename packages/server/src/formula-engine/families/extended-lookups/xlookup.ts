/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// XLOOKUP takes the lookup value, a line of keys, a return table, a value for no match,
// a match mode (0 when absent) and a search mode (1 when absent).
//
// - Alignment: keys in one column take the row of the return table at the found offset, and
//   keys in one row take its column. The return table must have as many rows (for a column of
//   keys) or columns (for a row of keys) as the line has keys. A single key needs a single
//   return cell. Every other shape is refused.
// - The result is the part of the return table, as INDEX gives one (18.17.7.166): a reference to
//   the row, the column or the cell of a reference, which the formula reads by its parameter
//   kind, or the items of an array, one step each before the copy, or the one item.
// - The value for no match is evaluated only when the search finds no key, in the kind of the
//   argument that the call is in, as the fallback of IFERROR (18.17.7.148). Without it, no match
//   is #N/A.
// - The other arguments are all evaluated first, and stop the call as an operator's operands do
//   (design D3): an unsupported argument first, then the leftmost error. Refusals are as for
//   XMATCH: `function-not-calculated` with the name.
import {
  errorValue,
  numberResult,
  type CalculatedValue,
  type OperandValue,
} from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import type { StackValue } from '../../evaluate';
import type {
  ArgumentKind,
  FunctionArg,
  FunctionContext,
  FunctionEntry,
} from '../../functions/table';
import { notCalculated, one, stopOf } from '../references/values';
import {
  lineOf,
  MATCH_CODES,
  modeArg,
  REFUSED,
  search,
  SEARCH_CODES,
  tableOf,
  type Table,
} from './search';

const NAME = 'XLOOKUP';
/** The index of the value for no match. */
const FALLBACK = 3;

/** The row (`across` false) or the column at `at` of a table. */
function partOf(table: Table, at: number, across: boolean, counter: RunCounter): StackValue {
  const r0 = across ? 0 : at;
  const r1 = across ? table.rows - 1 : at;
  const c0 = across ? at : 0;
  const c1 = across ? at : table.cols - 1;
  if (table.kind === 'reference') {
    const a = table.ref.areas[0]!;
    const area = {
      top: a.top + r0,
      left: a.left + c0,
      bottom: a.top + r1,
      right: a.left + c1,
      ...(a.prefix ? { prefix: a.prefix } : {}),
    };
    return { kind: 'reference', sheet: table.ref.sheet, areas: [area] };
  }
  const rows = r1 - r0 + 1;
  const cols = c1 - c0 + 1;
  if (rows === 1 && cols === 1) return table.array.items[r0 * table.cols + c0]!;
  counter.step(rows * cols);
  const items: CalculatedValue[] = [];
  for (let r = r0; r <= r1; r += 1)
    for (let c = c0; c <= c1; c += 1) items.push(table.array.items[r * table.cols + c]!);
  return { kind: 'array', rows, cols, items };
}

/** The value of the call from every argument but the value for no match, or `null` for none. */
function lookupValue(args: readonly FunctionArg[], context: FunctionContext): StackValue | null {
  const lookup = one(args[0]);
  const keys = args[1]!;
  const results = args[2]!;
  const matchArg = args[4] == null ? undefined : one(args[4]);
  const searchArg = args[5] == null ? undefined : one(args[5]);
  const stop = stopOf([lookup, keys, results, matchArg, searchArg]);
  if (stop) return stop;
  const line = lineOf(keys);
  const table = tableOf(results);
  if (!line || !table) return notCalculated(NAME);
  const aligned =
    line.length === 1
      ? table.rows === 1 && table.cols === 1
      : line.across
        ? table.cols === line.length
        : table.rows === line.length;
  if (!aligned) return notCalculated(NAME);
  const match = matchArg === undefined ? 'exact' : modeArg(matchArg, MATCH_CODES);
  if (match === REFUSED) return notCalculated(NAME);
  if (typeof match !== 'string') return match;
  const direction = searchArg === undefined ? 'forward' : modeArg(searchArg, SEARCH_CODES);
  if (direction === REFUSED) return notCalculated(NAME);
  if (typeof direction !== 'string') return direction;
  const at = search(lookup as OperandValue, line, match, direction, context);
  if (at === REFUSED) return notCalculated(NAME);
  if (typeof at !== 'number') return at;
  return at < 0 ? null : partOf(table, at, line.across, context.counter);
}

export const XLOOKUP: FunctionEntry = {
  min: 3,
  empty: FALLBACK,
  max: 6,
  kind: (index): ArgumentKind =>
    index === 1 || index === 2 ? 'many' : index === FALLBACK ? 'own' : 'one',
  start(count, context) {
    // Every argument but the value for no match, in order; that one only when no key matches.
    const order = [0, 1, 2, ...(count > 4 ? [4] : []), ...(count > 5 ? [5] : [])];
    const args: FunctionArg[] = new Array<FunctionArg>(count).fill(null);
    let taken = 0;
    let next: number | undefined = order[0];
    let result: StackValue = errorValue('#N/A');
    return {
      next: () => next,
      take(index, value) {
        if (index === FALLBACK) {
          // As the fallback of IFERROR: an empty value is 0 where one value is expected.
          const v = value ?? errorValue('#N/A');
          result = v.kind === 'empty' && context.kind === 'one' ? numberResult(0) : v;
          next = undefined;
          return;
        }
        args[index] = value;
        taken += 1;
        if (taken < order.length) {
          next = order[taken];
          return;
        }
        const found = lookupValue(args, context);
        if (found !== null) result = found;
        next = found === null && count > FALLBACK ? FALLBACK : undefined;
      },
      value: () => result,
    };
  },
};
