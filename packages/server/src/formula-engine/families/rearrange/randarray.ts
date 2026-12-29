/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// RANDARRAY is an extension. Its saved examples are in writer-random.test.ts.
// Each item follows the real or integer interval of ECMA-376 Part 1,
// 18.17.7.267 and 18.17.7.268. A block with several values needs an array
// consumer. Never discard items to make a scalar cache.
import { errorValue, numberResult } from '../../../formula/formula-values';
import { eager, numberArg, type FunctionEntry } from '../../functions/table';
import { arrayOf, newBlock, notCalculated, one, stopOf } from './grid';

const NAME = 'RANDARRAY';
const entry = eager(
  0,
  5,
  () => 'one',
  (args, context) => {
    const stop = stopOf(args);
    if (stop) return stop;
    const number = (i: number, fallback: number) =>
      args[i] == null ? fallback : numberArg(one(args[i]), context.counter);
    const rows = number(0, 1);
    if (typeof rows !== 'number') return rows;
    const cols = number(1, 1);
    if (typeof cols !== 'number') return cols;
    const min = number(2, 0);
    if (typeof min !== 'number') return min;
    const max = number(3, 1);
    if (typeof max !== 'number') return max;
    const flag = args[4];
    if (flag != null && flag.kind !== 'boolean' && flag.kind !== 'number' && flag.kind !== 'empty')
      return notCalculated(NAME);
    const integer =
      flag?.kind === 'boolean' ? flag.value : flag?.kind === 'number' && flag.value !== 0;
    if (!Number.isInteger(rows) || !Number.isInteger(cols)) return notCalculated(NAME);
    if (min > max || rows < 1 || cols < 1 || rows > 1_048_576 || cols > 16_384)
      return errorValue('#VALUE!');
    const single = rows === 1 && cols === 1;
    if (!single && context.kind !== 'many') return notCalculated(NAME);
    const span = max - min + (integer ? 1 : 0);
    if (!Number.isFinite(span) || (integer && ![min, max, span].every(Number.isSafeInteger)))
      return notCalculated(NAME);
    const draw = context.sample;
    if (!draw) return notCalculated(NAME);
    // The block charges its entire size before any allocation or draw.
    const out = newBlock(rows, cols, context);
    for (let i = 0; i < out.items.length; i++) {
      const u = draw(i);
      if (!(u >= 0 && u < 1)) return notCalculated(NAME);
      const value: number = min + (integer ? Math.floor(u * span) : u * span);
      if (value < min || value > max || (!integer && value === max && min !== max))
        return notCalculated(NAME);
      out.items[i] = numberResult(value);
    }
    return context.kind === 'many' ? arrayOf(out) : out.items[0]!;
  }
);

export const RANDARRAY: FunctionEntry = { ...entry, empty: 0 };
