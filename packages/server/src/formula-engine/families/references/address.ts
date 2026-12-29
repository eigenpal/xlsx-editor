/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ADDRESS (ECMA-376 Part 1, 18.17.7.6): the text of a cell address. The result is text and never
// a reference, so the call reads no cell and opens no area.
//
// - row-number and col-number are numbers (design D3), with their integer part, as the first set
//   reads a position (design D5). A value below 1 is #NUM! (18.17.7.6). A value past the grid
//   (18.17.2.3.1 names rows and columns of the grid only) has no stated result: the engine does not
//   calculate it, so it never writes a column name from an unbounded number.
// - ref-type is 1 when it is omitted or empty, and #NUM! outside 1 to 4 (18.17.7.6). The example
//   `ADDRESS(5,7,,,"Sheet1")` gives an empty ref-type and an empty flag their omitted value.
// - A1-ref-style-flag is a logical value (design D3), TRUE when it is omitted or empty. FALSE gives
//   the R1C1 style of 18.17.2.3.2, with the forms of the examples: `R5C7`, `R5C[7]`, `R[5]C7` and
//   `R[5]C[7]`.
// - sheet-name is text (design D3). An omitted sheet name gives no prefix (18.17.7.6), and an empty
//   argument, as in `ADDRESS(5,7,1,TRUE,)`, takes its omitted value too. A name of length 0, from
//   `""` or an empty cell, is not omitted. No sheet has that name (`sheet-name`, 18.17.2.3) and
//   18.17.7.6 states no result, so the engine does not calculate it. Otherwise the prefix is the
//   name and `!` (`work-sheet-prefix`, 18.17.2.3). `sheetPrefix` states which names it writes and
//   which names it does not calculate.
// - Arguments stop the call as an operator's operands do (design D3): an unsupported argument
//   first, then the leftmost error. Each code unit of the sheet name and of the result counts one
//   step before the work.
import { MAX_COLS, MAX_ROWS, columnLetters } from '@xlsx-editor.dev/core/store';
import { errorValue, toLogical, toText, type OperandValue } from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import { eager, type FunctionEntry } from '../../functions/table';
import { integerArg, notCalculated, one, stopOf } from './values';

const NAME = 'ADDRESS';

const isLetter = (c: number) => (c >= 65 && c <= 90) || (c >= 97 && c <= 122);
const isDigit = (c: number) => c >= 48 && c <= 57;

/** Whether text has a form that formula text reads as a reference or a logical value. */
function readsAsOther(name: string): boolean {
  const upper = name.toUpperCase();
  if (upper === 'TRUE' || upper === 'FALSE') return true;
  // An A1 cell (18.17.2.3.1): one to three letters and then digits.
  if (/^[A-Z]{1,3}[0-9]+$/.test(upper)) return true;
  // An R1C1 row, column, or cell (18.17.2.3.2): `R`, `C`, `R2`, `C3`, `RC`, `R2C3`.
  return /^R[0-9]*(C[0-9]*)?$/.test(upper) || /^C[0-9]*$/.test(upper);
}

/**
 * The prefix of a sheet name with its `!`, or undefined for a name that the engine does not write.
 * Each code unit counts one step before the check.
 *
 * - A name of ASCII letters, digits, and `_`, that starts with a letter or `_`, is a `sheet-name`
 *   with no quotes, as in the example `Sheet1!$G$5` (18.17.2.3, 18.17.7.6).
 * - A name of ASCII letters, digits, `_`, U+0020, and `'` in other places is quoted as
 *   `work-sheet-prefix-special`, with each `'` doubled (`sheet-name-character-special`). A space is
 *   the intersection operator, which `sheet-name-character` excludes.
 * - A name of length 0, a name that formula text reads as a cell, an R1C1 reference, or a logical
 *   value, a name that starts or ends with `'` (`sheet-name-start-character-special`), and a name
 *   with any other code unit, have no stated form: the engine does not calculate them.
 */
function sheetPrefix(name: string, counter: RunCounter): string | undefined {
  if (name === '') return undefined;
  counter.step(name.length);
  if (readsAsOther(name)) return undefined;
  const first = name.charCodeAt(0);
  let plain = isLetter(first) || first === 95;
  for (let i = 0; i < name.length; i += 1) {
    const c = name.charCodeAt(i);
    if (isLetter(c) || isDigit(c) || c === 95) continue;
    if (c !== 32 && c !== 39) return undefined;
    plain = false;
  }
  if (plain) return `${name}!`;
  if (first === 39 || name.charCodeAt(name.length - 1) === 39) return undefined;
  return `'${name.replace(/'/g, "''")}'!`;
}

/** The address of 1-based `row` and `col`, by ref-type 1 to 4 and the style (18.17.7.6). */
function addressText(row: number, col: number, type: number, a1: boolean): string {
  const absoluteRow = type === 1 || type === 2;
  const absoluteCol = type === 1 || type === 3;
  if (!a1) {
    const r = absoluteRow ? `R${row}` : `R[${row}]`;
    return `${r}${absoluteCol ? `C${col}` : `C[${col}]`}`;
  }
  return `${absoluteCol ? '$' : ''}${columnLetters(col)}${absoluteRow ? '$' : ''}${row}`;
}

/** ADDRESS: row-number, col-number, and three optional arguments that can be empty. */
export const ADDRESS: FunctionEntry = {
  ...eager(
    2,
    5,
    () => 'one',
    (args, context) => {
      const counter = context.counter;
      const row = one(args[0]);
      const col = one(args[1]);
      const type = args.length > 2 && args[2] !== null ? one(args[2]) : undefined;
      const flag = args.length > 3 && args[3] !== null ? one(args[3]) : undefined;
      const sheet = args.length > 4 && args[4] !== null ? one(args[4]) : undefined;
      const stop = stopOf([row, col, type, flag, sheet]);
      if (stop) return stop;
      const r = integerArg(NAME, row, counter);
      if (typeof r !== 'number') return r;
      const c = integerArg(NAME, col, counter);
      if (typeof c !== 'number') return c;
      const t = type === undefined ? 1 : integerArg(NAME, type, counter);
      if (typeof t !== 'number') return t;
      const a1 = flag === undefined ? true : toLogical(flag as OperandValue);
      if (typeof a1 !== 'boolean') return a1;
      const name = sheet === undefined ? undefined : toText(sheet as OperandValue, counter);
      if (typeof name === 'object') return name;
      if (r < 1 || c < 1 || t < 1 || t > 4) return errorValue('#NUM!');
      if (r > MAX_ROWS || c > MAX_COLS) return notCalculated(NAME);
      const prefix = name === undefined ? '' : sheetPrefix(name, counter);
      if (prefix === undefined) return notCalculated(NAME);
      // The address holds at most 3 letters and 7 digits, or 15 code units in R1C1 style.
      counter.step(prefix.length + 15);
      return { kind: 'string', text: prefix + addressText(r, c, t, a1) };
    }
  ),
  // `ADDRESS(5,7,,,"Sheet1")`: ref-type, the flag and sheet-name can be empty (18.17.7.6).
  empty: 2,
};
