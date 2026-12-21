/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The time group of the formula engine (design D5, task 6.5): NOW (ECMA-376 Part 1,
// 18.17.7.234) and TODAY (18.17.7.326), from the `now` of the run (`RunOptions.now`, design D1).
//
// - `now` is a serial date-time of local time (18.17.4.1), as the caller gives it. Every NOW of a
//   run is that one now, and the engine reads no clock. The engine does no calendar arithmetic.
// - TODAY is the date of `now`: its integer part toward minus infinity, so a negative serial
//   date-time also gives its own day, as the example of 18.17.4.1 (-4.25 is in the day of -5).
// - With no `now`, or a `now` that is not a finite number, both give `no-clock`.
import { numberResult, unsupported } from '../../formula/formula-values';
import { eager, ONE, type FunctionContext, type FunctionEntry } from './table';

/** The now of the run, or `no-clock`. */
function nowOf(context: FunctionContext) {
  const now = context.now;
  return now !== undefined && Number.isFinite(now) ? now : unsupported('no-clock');
}

/** The entries of the time group, by folded name. */
export const TIME: ReadonlyMap<string, FunctionEntry> = new Map<string, FunctionEntry>([
  [
    'NOW',
    eager(0, 0, ONE, (_args, context) => {
      const now = nowOf(context);
      // Part 4, 15.3.4 ends the 1900 scale at 23:59:59 on the
      // last day. No instant on the 1904 scale reaches this serial.
      // TODAY still has a valid day for the final fraction of a second.
      if (typeof now !== 'number') return now;
      return now > 2_958_465 + 86_399 / 86_400 ? unsupported('no-clock') : numberResult(now);
    }),
  ],
  [
    'TODAY',
    eager(0, 0, ONE, (_args, context) => {
      const now = nowOf(context);
      return typeof now === 'number' ? numberResult(Math.floor(now)) : now;
    }),
  ],
]);
