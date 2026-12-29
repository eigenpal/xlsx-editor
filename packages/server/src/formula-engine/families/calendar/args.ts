/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The arguments of the calendar family (server task 4.3), as one value each.
//
// - A date argument is a serial date-time or a date text (`text-dates.ts`). Its day is the
//   greatest integer that does not exceed it (ECMA-376 Part 1, 18.17.4.2), or the value
//   truncated toward zero where the subclause of the function states "truncated to integer".
// - A count, a flag or a basis is a number in a number context (design D3 of
//   `workbook-formulas`), truncated toward zero where its subclause states it.
import type { Stop } from '../../../formula/formula-values';
import type { FunctionArg, FunctionContext } from '../../functions';
import { numberArg } from '../../functions/table';
import { dayOfSerial, weekdayDayOfSerial } from './serial';
import { noDay, one, type CalendarEnv } from './shared';
import { dateTimeArg } from './text-dates';

/** How a date argument becomes a day: its floor (18.17.4.2), or its truncation. */
export type DayRule = 'floor' | 'trunc';

/** The serial date-time of a date argument. */
export const serialArg = (
  arg: FunctionArg | undefined,
  env: CalendarEnv,
  context: FunctionContext,
  name: string
): number | Stop => dateTimeArg(one(arg)!, env, context.counter, context.now, name);

/**
 * The civil day of a date argument, or the value that stops the call: `#NUM!` out of the range
 * of the calendar, a refusal for a day with no stated date, or with no stated weekday when the
 * call reads its weekday.
 */
export function dayArg(
  arg: FunctionArg | undefined,
  env: CalendarEnv,
  context: FunctionContext,
  name: string,
  rule: DayRule,
  weekday = false
): number | Stop {
  const v = serialArg(arg, env, context, name);
  if (typeof v !== 'number') return v;
  const serial = rule === 'floor' ? Math.floor(v) : Math.trunc(v);
  const day = (weekday ? weekdayDayOfSerial : dayOfSerial)(env.calendar, serial);
  return typeof day === 'number' ? day : noDay(name, day);
}

/** A number argument truncated toward zero. */
export function intArg(arg: FunctionArg | undefined, context: FunctionContext): number | Stop {
  const n = numberArg(one(arg)!, context.counter);
  return typeof n === 'number' ? Math.trunc(n) : n;
}
