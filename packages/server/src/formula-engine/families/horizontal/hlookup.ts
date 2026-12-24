/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// HLOOKUP (ECMA-376 Part 1, 18.17.7.143): a search of the top row of a table, and the value of a
// given row of the column that it finds.
//
// - The search is the key search of the first set (design D5), `topRowIndex` of
//   `functions/lookup.ts`. So HLOOKUP and VLOOKUP (18.17.7.343) share one key contract, except for
//   two numbers that differ as doubles and are equal at 15 significant digits:
//   - Keys are the existing cells of the top row, read left to right, one step each; an array
//     reads its top row items in place. An empty key is skipped.
//   - An exact match takes the leftmost key that equals the lookup value: numbers as doubles,
//     logical values as themselves, and ASCII text without case (18.17.7.143: "Uppercase and
//     lowercase text is treated as equivalent"). A text lookup value with `*`, `?`, or `~` is a
//     pattern (18.17.7.143: "A question mark matches any single character; an asterisk matches
//     any sequence of characters. To find a question mark or asterisk, use a tilde (~) before
//     the character"). The search stops at the first match.
//   - An approximate match takes the last key at or below the lookup value (18.17.7.143: "the
//     next largest value that is less than lookup-value"). A lookup value below every key is
//     #N/A. The subclause requires "ascending order"; keys that are not all numbers or all
//     texts of the type of the lookup value, strictly ascending with no empty cell between
//     them, give `unsorted-lookup`, and a logical lookup value gives `unsorted-lookup`. So the
//     mixed order "…, -2, -1, 0, 1, 2, …, A–Z, FALSE, TRUE" is refused, never guessed. The
//     search reads every key to check the order.
//   - Two numbers such as `=0.1+0.2` and 0.3 have two orders (`number-order.ts`). A key that can
//     change the result in this way gives `function-not-calculated` with the name: in an exact
//     match, such a key before the first equal key; in an approximate match, such a key above the
//     lookup value, or two such keys side by side. VLOOKUP compares the doubles (design D3).
//   - Text outside ASCII gives `text-locale`; an approximate match also refuses text outside
//     ASCII letters, digits and U+0020. An empty lookup value is the text "".
//   - Each code unit of text counts one step before it is read; the pattern matcher has no
//     backtracking (`matchesPattern` of the first set states its bound).
// - row-index-num: a number by design D3. Below 1 is #VALUE! and above the rows of the table is
//   #REF! (18.17.7.143). Otherwise its integer part selects the row, as VLOOKUP reads
//   col-index-num (`VlookupColumnFraction`). A number whose two readings have different integer
//   parts gives `function-not-calculated` with the name (`integer-part.ts`).
// - range-lookup-flag: TRUE when omitted (18.17.7.143), else a logical value by design D3, so a
//   text flag is `text-conversion`. An empty flag (`HLOOKUP(1,A1:C2,2,)`) has no stated value and
//   no measured record for HLOOKUP: the entry allows no empty argument, so the call is
//   `function-not-calculated` with the name. VLOOKUP reads an empty flag as FALSE only by its own
//   record (`VlookupEmptyFlag`).
// - table-array: a reference of one area, an array, or one value as a 1x1 array (18.17.2.4). A
//   reference of several areas has no stated result: `function-not-calculated` with the name.
// - The result is the value of the one cell that the search selects (18.17.7.143: "any"), read
//   as an input, as VLOOKUP reads it: an array item, or the value of the sheet cell through
//   `context.values`. An empty cell is the number 0 (design D3, `VlookupEmptyRef`). The call
//   reads no other cell of the table, so a connected run reports only the top row and that cell.
// - Arguments stop the call as an operator's operands do (design D3): an unsupported argument
//   first, then the leftmost error. Each call reads every argument first.
import {
  EMPTY,
  errorValue,
  toLogical,
  unsupported,
  type CalculatedValue,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { ArrayValue, Reference, StackValue } from '../../evaluate';
import { topRowIndex } from '../../functions/lookup';
import {
  eager,
  numberArg,
  type ArgumentKind,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { integerPart } from '../integer-part';
import { undecidedOrder } from '../number-order';

const NAME = 'HLOOKUP';
const ZERO: OperandValue = { kind: 'number', value: 0 };

/** A one-value argument as a function receives it. */
const one = (arg: FunctionArg | undefined) => arg as OperandValue | Unsupported;

/** The first unsupported value, then the leftmost error, or undefined (design D3). */
function stopOf(values: readonly (StackValue | null | undefined)[]): Stop | undefined {
  for (const v of values) if (v && v.kind === 'unsupported') return v;
  for (const v of values) if (v && v.kind === 'error') return v;
  return undefined;
}

/** A table of one area, with its size: a reference of one area, or an array. */
type Table =
  | {
      readonly kind: 'reference';
      readonly ref: Reference;
      readonly rows: number;
      readonly cols: number;
    }
  | {
      readonly kind: 'array';
      readonly array: ArrayValue;
      readonly rows: number;
      readonly cols: number;
    };

/** The table of an argument, or undefined for a reference of several areas. */
function tableOf(value: StackValue): Table | undefined {
  if (value.kind === 'reference') {
    if (value.areas.length !== 1) return undefined;
    const a = value.areas[0]!;
    return {
      kind: 'reference',
      ref: value,
      rows: a.bottom - a.top + 1,
      cols: a.right - a.left + 1,
    };
  }
  if (value.kind === 'array')
    return { kind: 'array', array: value, rows: value.rows, cols: value.cols };
  const item = value as CalculatedValue;
  return {
    kind: 'array',
    array: { kind: 'array', rows: 1, cols: 1, items: [item] },
    rows: 1,
    cols: 1,
  };
}

/**
 * A reference to the one cell of a table at 0-based `row` and `col`. It keeps the sheet prefix of
 * the area.
 */
function cellAt(table: Extract<Table, { kind: 'reference' }>, row: number, col: number) {
  const a = table.ref.areas[0]!;
  const area = {
    top: a.top + row,
    left: a.left + col,
    bottom: a.top + row,
    right: a.left + col,
    ...(a.prefix ? { prefix: a.prefix } : {}),
  };
  return { kind: 'reference', sheet: table.ref.sheet, areas: [area] } satisfies Reference;
}

/**
 * The value of the cell at 0-based `row` and `col` of a table, as VLOOKUP returns it: an array
 * item, or the value of the sheet cell read as an input through `context.values`, which counts
 * its step. An empty cell, with or without an `x:c`, is the number 0 (design D3, `VlookupEmptyRef`).
 */
function valueAt(
  table: Table,
  row: number,
  col: number,
  context: FunctionContext
): OperandValue | Unsupported {
  let value: OperandValue = EMPTY;
  if (table.kind === 'array') value = table.array.items[row * table.cols + col] as OperandValue;
  else {
    const input = context.values(cellAt(table, row, col), (v) => {
      value = v;
      return false;
    });
    if (input) return input;
  }
  return value.kind === 'empty' ? ZERO : value;
}

/** The refusal of two keys, or a key and the lookup value, that have two orders. */
const undecided = (a: number, b: number) =>
  undecidedOrder(a, b) ? unsupported('function-not-calculated', NAME) : undefined;

/** HLOOKUP: the lookup value, the table, the row number, and the flag, TRUE when omitted. */
const HLOOKUP_CALL = eager(
  3,
  4,
  (index): ArgumentKind => (index === 1 ? 'many' : 'one'),
  (args, context) => {
    const lookup = one(args[0]);
    const source = args[1]!;
    const row = one(args[2]);
    const flag = args.length < 4 ? undefined : one(args[3]);
    const stop = stopOf([lookup, source, row, flag]);
    if (stop) return stop;
    const table = tableOf(source);
    if (!table) return unsupported('function-not-calculated', NAME);
    const n = numberArg(row, context.counter);
    if (typeof n !== 'number') return n;
    const r = integerPart(n);
    if (r === undefined) return unsupported('function-not-calculated', NAME);
    if (r < 1) return errorValue('#VALUE!');
    if (r > table.rows) return errorValue('#REF!');
    const approximate = flag === undefined ? true : toLogical(flag as OperandValue);
    if (typeof approximate !== 'boolean') return approximate;
    const at = topRowIndex(lookup as OperandValue, source, approximate, context, undecided);
    if (typeof at !== 'number') return at;
    return at < 0 ? errorValue('#N/A') : valueAt(table, r - 1, at, context);
  }
);

/** The HLOOKUP entry. It allows no empty argument (see the header). */
export const HLOOKUP: FunctionEntry = HLOOKUP_CALL;
