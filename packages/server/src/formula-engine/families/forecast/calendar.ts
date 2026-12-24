/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.4.1. Calendar intervals can contain
// different numbers of days. Use the workbook date system. Do not
// convert fractional serials, gaps or arbitrary irregular points.
import { civilDate, dayOfSerial, daysInMonth, type Calendar } from '../calendar/serial';
import type { RunCounter } from '../../engine-limits';

function dateOf(calendar: Calendar, time: number) {
  if (!Number.isSafeInteger(time)) return;
  const day = dayOfSerial(calendar, time);
  if (typeof day === 'number') return civilDate(day);
}

export function calendarUnit(
  points: readonly { time: number }[],
  calendar: Calendar,
  counter: RunCounter
) {
  if (points.length < 3) return;
  const first = dateOf(calendar, points[0]!.time);
  if (!first) return;
  let monthEnd = true,
    dayOfMonth = true;
  let previous = first.year * 12 + first.month;
  for (const [i, { time }] of points.entries()) {
    counter.step();
    const d = dateOf(calendar, time);
    if (!d) return;
    const m = d.year * 12 + d.month;
    if (i > 0 && previous >= m) return;
    previous = m;
    if (d.day !== daysInMonth(d.year, d.month)) monthEnd = false;
    if (d.day !== first.day) dayOfMonth = false;
    if (!monthEnd && !dayOfMonth) return;
  }
  return (time: number) => {
    const d = dateOf(calendar, time);
    if (!d || d.day !== (monthEnd ? daysInMonth(d.year, d.month) : first.day)) return;
    return d.year * 12 + d.month;
  };
}
