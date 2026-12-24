/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The information family of the server formula engine (server-workbook-calculation task 4.2):
// ERROR.TYPE, ISBLANK, ISERR, ISERROR, ISEVEN, ISLOGICAL, ISNA, ISNONTEXT, ISNUMBER, ISODD, ISREF,
// ISTEXT, N, NA and TYPE (ECMA-376 Part 1, 18.17.7.110, 18.17.7.174 to 18.17.7.181,
// 18.17.7.183, 18.17.7.185, 18.17.7.186, 18.17.7.223, 18.17.7.224 and 18.17.7.334), and the
// logical constants TRUE and FALSE (18.17.7.331 and 18.17.7.117).
//
// `entries()` gives these entries by folded name, in the shape of `functions/table.ts`. A
// connected run adds them to its function map; the isolated table does not change. The family
// holds no state, reads no clock and allocates nothing from a number that a file supplies.
//
// Rules, from the standard first, then design D3 of `workbook-formulas`. ISEVEN and ISODD refuse
// a value that neither decides. The cases of `information.test.ts` check these rules: they are no
// evidence for them. This family changes no register status (task 4.1).
// - Each value has one type of 18.17.2.6. A logical value is never a number, so ISNUMBER(TRUE) is
//   FALSE and TYPE(TRUE) is 4, as the table of 18.17.7.334 states.
// - A test of one value (ISBLANK to ISTEXT, ERROR.TYPE) takes the parameter kind `one`: a
//   reference gives its implicit intersection, and an array its first element (18.17.2.4), as
//   the examples of 18.17.7.178, 18.17.7.180, 18.17.7.181 and 18.17.7.186 show. An intersection
//   that fails is #VALUE!, which the test then reads as a value.
// - ISBLANK is TRUE only for an empty cell. Text of length 0 is text (18.17.7.174).
// - An unsupported argument is returned as it is: its value is unknown, so no test can give a
//   logical value for it.
// - ISREF reads no cell. It is TRUE for a reference value, also for a union of areas, and FALSE
//   for every other value, such as an error of a failed intersection (18.17.7.185).
// - N reads the first cell of a range, wherever the formula cell is. 18.17.2.4 permits the first
//   element or the implicit intersection. The example `N(A10:A11)` of 18.17.7.223 gives 0 for FALSE
//   and 321 and names no formula cell, so only the first cell always agrees with it. An array gives
//   its first element, as the example `N({12.5,13.6,56.9})` shows. A reference of several areas is
//   not calculated. The parameter takes several values, so N of an operator on a range, such as
//   `N(A1:A3*2)`, is `array-operation`.
// - TYPE reads the cell of a reference of one cell (18.17.7.334). An array is 64. An empty cell is
//   1. The subclause states no result for a reference of several cells: it can be 64, the type of
//   one cell, or the type of a failed intersection. So TYPE refuses it and reads no cell.
// - ISEVEN and ISODD truncate a number (18.17.7.177, 18.17.7.183). They refuse a number whose two
//   readings have different integer parts, such as 4.35*100 (`integer-part.ts`).
// - ISEVEN and ISODD refuse an empty cell, a text and a logical value. The two subclauses give FALSE
//   for a reference to a cell that holds no even or no odd number. Design D3 reads such a value
//   as a number, or gives #VALUE! for it. No committed case decides between the two.
// - In an argument that takes several values, a value of several cells or items is evaluated
//   element by element, which the engine does not calculate: `array-operation`.
import {
  booleanValue,
  errorValue,
  numberResult,
  unsupported,
  type FormulaError,
  type OperandValue,
  type Unsupported,
} from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import {
  eager,
  MANY,
  ONE,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { ARRAY_OPERATION, isMultiValue } from '../../range-reads';
import { integerPart } from '../integer-part';

/** One value as the parameter kind `one` gives it. */
type One = OperandValue | Unsupported;

/** The code of each error value of 18.17.3 (ECMA-376 Part 1, 18.17.7.110). */
const ERROR_CODES: ReadonlyMap<FormulaError, number> = new Map<FormulaError, number>([
  ['#NULL!', 1],
  ['#DIV/0!', 2],
  ['#VALUE!', 3],
  ['#REF!', 4],
  ['#NAME?', 5],
  ['#NUM!', 6],
  ['#N/A', 7],
  ['#GETTING_DATA', 8],
]);

/** An entry of one argument of the kind `one` whose value depends on the value only. */
function test(check: (value: OperandValue) => boolean): FunctionEntry {
  return eager(1, 1, ONE, (args) => {
    const value = args[0] as One;
    return value.kind === 'unsupported' ? value : booleanValue(check(value));
  });
}

/** An entry of no argument. */
const constant = (value: OperandValue): FunctionEntry => eager(0, 0, ONE, () => value);

/** ERROR.TYPE: the code of an error value; any other value is #N/A (18.17.7.110). */
function errorType(args: readonly FunctionArg[]): StackValue {
  const value = args[0] as One;
  if (value.kind === 'unsupported') return value;
  // ERROR.TYPE (18.17.7.110) has no standard ordinal for the field extension.
  if (value.kind === 'error' && value.code === '#FIELD!')
    return unsupported('function-not-calculated', 'ERROR.TYPE');
  const code = value.kind === 'error' ? ERROR_CODES.get(value.code) : undefined;
  return code === undefined ? errorValue('#N/A') : numberResult(code);
}

/** The first value of an argument of N: the first cell of one area, or the first array item. */
function firstOf(value: StackValue, context: FunctionContext): One {
  if (value.kind === 'array') return value.items[0]!;
  if (value.kind !== 'reference') return value;
  if (value.areas.length !== 1 || !context.references) return ARRAY_OPERATION;
  const area = value.areas[0]!;
  const cell = { ...area, bottom: area.top, right: area.left };
  return context.references.scalar({ ...value, areas: [cell] });
}

/** N: a number, 1 or 0 for a logical value, an error as it is, else 0 (18.17.7.223). */
function toN(args: readonly FunctionArg[], context: FunctionContext): StackValue {
  if (context.kind === 'many' && isMultiValue(args[0]!)) return ARRAY_OPERATION;
  const value = firstOf(args[0]!, context);
  switch (value.kind) {
    case 'number':
    case 'error':
    case 'unsupported':
      return value;
    case 'boolean':
      return numberResult(value.value ? 1 : 0);
    default:
      return numberResult(0);
  }
}

/**
 * ISEVEN or ISODD: the parity of the truncated number (18.17.7.177, 18.17.7.183). Each value that
 * the header leaves undecided is refused with the function name.
 */
function parity(name: string, even: boolean): FunctionEntry {
  return eager(1, 1, ONE, (args) => {
    const value = args[0] as One;
    if (value.kind === 'unsupported' || value.kind === 'error') return value;
    const whole = value.kind === 'number' ? integerPart(value.value) : undefined;
    if (whole === undefined) return unsupported('function-not-calculated', name);
    // A double of 2^53 or more is an even integer, so the remainder is exact for each value.
    return booleanValue((whole % 2 === 0) === even);
  });
}

/** ISREF: whether the value is a reference. It reads no cell (18.17.7.185). */
const isRef: FunctionEntry = eager(1, 1, MANY, (args) => {
  const value = args[0]!;
  if (value.kind === 'unsupported') return value;
  return booleanValue(value.kind === 'reference');
});

/** The type code of one value (18.17.7.334). An empty cell is 1. */
function typeCode(value: OperandValue): StackValue {
  switch (value.kind) {
    case 'string':
      return numberResult(2);
    case 'boolean':
      return numberResult(4);
    case 'error':
      return numberResult(16);
    default:
      return numberResult(1);
  }
}

/** TYPE: the type code of a value, or of the cell of a reference (18.17.7.334). */
const type: FunctionEntry = eager(1, 1, MANY, (args, context) => {
  const value = args[0]!;
  if (value.kind === 'unsupported') return value;
  if (context.kind === 'many' && isMultiValue(value)) return ARRAY_OPERATION;
  if (value.kind === 'array') return numberResult(64);
  if (value.kind !== 'reference') return typeCode(value);
  if (isMultiValue(value) || !context.references) return ARRAY_OPERATION;
  const cell = context.references.scalar(value);
  return cell.kind === 'unsupported' ? cell : typeCode(cell);
});

const ENTRIES: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  ['TRUE', constant(booleanValue(true))],
  ['FALSE', constant(booleanValue(false))],
  ['NA', constant(errorValue('#N/A'))],
  ['ERROR.TYPE', eager(1, 1, ONE, errorType)],
  ['ISBLANK', test((v) => v.kind === 'empty')],
  ['ISERR', test((v) => v.kind === 'error' && v.code !== '#N/A')],
  ['ISERROR', test((v) => v.kind === 'error')],
  ['ISNA', test((v) => v.kind === 'error' && v.code === '#N/A')],
  ['ISLOGICAL', test((v) => v.kind === 'boolean')],
  ['ISNONTEXT', test((v) => v.kind !== 'string')],
  ['ISNUMBER', test((v) => v.kind === 'number')],
  ['ISTEXT', test((v) => v.kind === 'string')],
  ['ISEVEN', parity('ISEVEN', true)],
  ['ISODD', parity('ISODD', false)],
  ['ISREF', isRef],
  ['N', eager(1, 1, MANY, toN)],
  ['TYPE', type],
]);

/** The entries of the information family, by folded name. The same map on each call. */
export function entries(): ReadonlyMap<string, FunctionEntry> {
  return ENTRIES;
}
