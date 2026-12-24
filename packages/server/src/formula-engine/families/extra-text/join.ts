/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// CONCAT and TEXTJOIN of the extra text family: extension names with no subclause in ECMA-376
// Part 1. They join the text of each value of their arguments, as CONCATENATE (18.17.7.46) joins
// the text of each argument.
//
// - The text arguments take several values: each value of a reference or an array, in order. A
//   reference reads its existing cells only, in sheet order, one step each (`context.values`),
//   and each area of a reference in its order. A cell with no value is an empty item.
// - Each item converts to text by design D3: an integer below 10^15 writes its digits, and every
//   other number and each logical value is `text-conversion`. The first value in reading order
//   that stops the call ends it, and no later argument is evaluated, as for SUM (`inOrder`).
// - CONCAT joins the items with no delimiter, so an empty item adds nothing.
// - TEXTJOIN puts `delimiter` between the items. With `ignore_empty` TRUE, it skips each empty
//   cell and each item of zero code units. With FALSE, each of them is an item, so a run of empty
//   cells in a reference gives a run of delimiters: the count comes from the area, and no cell
//   that does not exist is read or allocated.
// - `delimiter` and `ignore_empty` take one value each (`single`). `ignore_empty` converts to a
//   number by D3, and is TRUE when it is not 0. No argument of TEXTJOIN or CONCAT may be empty.
// - The length of the result is known before the text is written: a result above 32767 code
//   units is `function-not-calculated` (18.17.2.6 guidance), and the call stops at the first
//   item that passes that length, so it holds at most that much text.
import { toText, type OperandValue, type Stop } from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import {
  inOrder,
  MANY,
  type Fold,
  type FunctionArg,
  type FunctionContext,
  type FunctionEntry,
} from '../../functions/table';
import { notCalculated, numberOf, textOf, written } from '../text/args';
import { MAX_TEXT, single } from './args';

/** The text of the joined items, with the count of the items and the length of the result. */
class Joined {
  private readonly parts: string[] = [];
  private seen = 0;
  private pending = 0;
  private units = 0;

  constructor(
    private readonly delimiter: string,
    private readonly skipEmpty: boolean
  ) {}

  /** The length of the result so far, delimiters included. */
  length(): number {
    return this.units + Math.max(this.seen - 1, 0) * this.delimiter.length;
  }

  /** Add `count` empty items. */
  empty(count: number): void {
    if (this.skipEmpty || count <= 0) return;
    this.pending += this.seen > 0 ? count : count - 1;
    this.seen += count;
  }

  /**
   * Add one item of text, or give false when the result passes MAX_TEXT. The delimiters that
   * wait before the item are written only after that check, so their count is bounded.
   */
  item(text: string): boolean {
    if (text.length === 0 && this.skipEmpty) return true;
    if (this.seen > 0) this.pending += 1;
    this.seen += 1;
    this.units += text.length;
    if (this.length() > MAX_TEXT) return false;
    this.flush();
    this.parts.push(text);
    return true;
  }

  /** Write the delimiters that wait before the next item. The caller bounded the result. */
  private flush(): void {
    if (this.delimiter.length > 0)
      for (let i = 0; i < this.pending; i += 1) this.parts.push(this.delimiter);
    this.pending = 0;
  }

  /** The result, or a refusal when it passes MAX_TEXT. */
  value(context: FunctionContext, name: string): StackValue {
    if (this.length() > MAX_TEXT) return notCalculated(name);
    this.flush();
    return written(this.parts, context.counter);
  }
}

/**
 * Add each value of one text argument to `joined`, in reading order, or give the value that
 * stops the call. A reference adds the empty cells between the cells that exist, by their place
 * in the area, row by row.
 */
function addArg(
  arg: Exclude<FunctionArg, null>,
  joined: Joined,
  context: FunctionContext,
  name: string
): Stop | undefined {
  let stop: Stop | undefined;
  const add = (value: OperandValue): boolean => {
    if (value.kind === 'empty') joined.empty(1);
    else {
      const text = toText(value, context.counter);
      if (typeof text !== 'string') {
        stop = text;
        return false;
      }
      if (!joined.item(text)) {
        stop = notCalculated(name);
        return false;
      }
    }
    if (joined.length() > MAX_TEXT) {
      stop = notCalculated(name);
      return false;
    }
    return true;
  };
  if (arg.kind === 'unsupported') return arg;
  if (arg.kind === 'array') {
    const input = context.values(arg, add);
    return input ?? stop;
  }
  if (arg.kind !== 'reference') {
    add(arg);
    return stop;
  }
  for (const a of arg.areas) {
    const cols = a.right - a.left + 1;
    const size = (a.bottom - a.top + 1) * cols;
    let next = 0;
    const input = context.values({ ...arg, areas: [a] }, (value, row, col) => {
      const at = (row - a.top) * cols + (col - a.left);
      // The reader gives the cells of an area in sheet order; another order has no reading.
      if (at < next) {
        stop = notCalculated(name);
        return false;
      }
      joined.empty(at - next);
      next = at + 1;
      if (joined.length() > MAX_TEXT) {
        stop = notCalculated(name);
        return false;
      }
      return add(value);
    });
    if (input) return input;
    if (stop) return stop;
    joined.empty(size - next);
    if (joined.length() > MAX_TEXT) return notCalculated(name);
  }
  return undefined;
}

/** CONCAT: the text of each value of each argument, with no delimiter. */
export const CONCAT: FunctionEntry = inOrder(1, Number.POSITIVE_INFINITY, MANY, (context) => {
  const joined = new Joined('', false);
  return {
    take: (arg) =>
      arg === null ? notCalculated('CONCAT') : addArg(arg, joined, context, 'CONCAT'),
    value: () => joined.value(context, 'CONCAT'),
  };
});

/** TEXTJOIN: `delimiter`, `ignore_empty`, and then the text arguments. */
export const TEXTJOIN: FunctionEntry = inOrder(3, Number.POSITIVE_INFINITY, MANY, (context) => {
  const NAME = 'TEXTJOIN';
  let delimiter: string | undefined;
  let joined: Joined | undefined;
  const fold: Fold = {
    take(arg) {
      if (arg === null) return notCalculated(NAME);
      if (delimiter === undefined) {
        const text = textOf(single(arg, context, NAME), context.counter);
        if (typeof text !== 'string') return text;
        delimiter = text;
        return undefined;
      }
      if (joined === undefined) {
        const n = numberOf(single(arg, context, NAME), context.counter);
        if (typeof n !== 'number') return n;
        joined = new Joined(delimiter, n !== 0);
        return undefined;
      }
      return addArg(arg, joined, context, NAME);
    },
    value: () => (joined ? joined.value(context, NAME) : notCalculated(NAME)),
  };
  return fold;
});
