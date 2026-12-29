/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// TRIMRANGE(range, [trim_rows], [trim_cols]): a reference of one area without its empty outer
// rows or columns. ECMA-376 Part 1 does not define this name: it is an extension function of
// the identifier register. The result is a reference (18.17.2.3), so the caller reads its cells
// as it reads any reference.
//
// - `range`: a reference of one area. An array or one value is not calculated, and so is a
//   reference of several areas.
// - `trim_rows` and `trim_cols`: 0 keeps the rows (or columns), 1 removes the empty ones before
//   the first value, 2 the empty ones after the last value, 3 both; 3 when omitted. Each other
//   value is not calculated.
// - A cell is empty when it has no value. A text of no characters has no stated reading here:
//   the call is `function-not-calculated` with the name. So is a range with no value at all.
// - Work: the scan reads the existing cells of the range only, one step each, through
//   `context.values`, which records each read for a connected run. A whole column with few cells
//   costs few steps. The result allocates one area.
import type { Stop } from '../../../formula/formula-values';
import type { Reference } from '../../evaluate';
import type { Fold, FunctionContext } from '../../functions/table';
import { arrayEntry, isStop, notCalculated, option, wholeOption } from './grid';

const NAME = 'TRIMRANGE';

/** The bounds of the values of `reference`, or the value that stops the call. */
function bounds(
  reference: Reference,
  context: FunctionContext
): { top: number; bottom: number; left: number; right: number } | Stop {
  let top = Infinity;
  let bottom = -1;
  let left = Infinity;
  let right = -1;
  let blank = false;
  const input = context.values(reference, (value, row, col) => {
    if (value.kind === 'empty') return true;
    if (value.kind === 'string' && value.text.length === 0) {
      blank = true;
      return false;
    }
    top = Math.min(top, row);
    bottom = Math.max(bottom, row);
    left = Math.min(left, col);
    right = Math.max(right, col);
    return true;
  });
  if (input) return input;
  if (blank || bottom < 0) return notCalculated(NAME);
  return { top, bottom, left, right };
}

function trimFold(context: FunctionContext): Fold {
  let index = 0;
  let range: Reference | undefined;
  let rows = 3;
  let cols = 3;
  return {
    take(arg) {
      const at = index++;
      if (at === 0) {
        if (arg === null) return notCalculated(NAME);
        if (arg.kind === 'error' || arg.kind === 'unsupported') return arg;
        if (arg.kind !== 'reference' || arg.areas.length !== 1) return notCalculated(NAME);
        context.counter.step();
        range = arg;
        return undefined;
      }
      const v = option(arg, context, NAME, (x) => wholeOption(x, 0, 3, NAME));
      if (isStop(v)) return v;
      if (v !== undefined) {
        if (at === 1) rows = v as number;
        else cols = v as number;
      }
      return undefined;
    },
    value() {
      const ref = range!;
      const b = bounds(ref, context);
      if (isStop(b)) return b;
      const found = b as { top: number; bottom: number; left: number; right: number };
      const a = ref.areas[0]!;
      const area = {
        ...a,
        top: rows & 1 ? found.top : a.top,
        bottom: rows & 2 ? found.bottom : a.bottom,
        left: cols & 1 ? found.left : a.left,
        right: cols & 2 ? found.right : a.right,
      };
      return { kind: 'reference', sheet: ref.sheet, areas: [area] };
    },
  };
}

/** TRIMRANGE: the range, then up to two trim options, each of which may be empty. */
export const TRIMRANGE = arrayEntry(NAME, 1, 3, 1, () => 'many', trimFold);
