/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4, 18.17.2.7 and 18.17.4.1. Each
// observation has a numeric position, including a serial date or time.
// The bounded extension cases live in writer-forecast.test.ts.
import { errorValue, type Stop } from '../../../formula/formula-values';
import type { FunctionArg, FunctionContext } from '../../functions/table';
import { gridOf, blockOf, notCalculated } from '../rearrange/grid';
import type { RunCounter } from '../../engine-limits';

import type { Calendar } from '../calendar/serial';
import { calendarUnit } from './calendar';

type Observation = { time: number; value: number | undefined };
export interface Series {
  values: number[];
  last: number;
  step: number;
  unit: ((serial: number) => number | undefined) | undefined;
}

// At most two full cycles at the largest period, plus a small margin.
const MAX_SAMPLES = 20000;
const num = () => errorValue('#NUM!');

function combine(sample: number[], code: number, counter: RunCounter) {
  counter.step(sample.length);
  if (code === 2 || code === 3) return sample.length;
  if (code === 4 || code === 6) {
    const pick = code === 4 ? Math.max : Math.min;
    return sample.reduce((a, b) => pick(a, b));
  }
  if (code === 5) {
    sample.sort((a, b) => {
      counter.step();
      return a - b;
    });
    const middle = Math.floor(sample.length / 2);
    return sample.length % 2 ? sample[middle]! : sample[middle - 1]! / 2 + sample[middle]! / 2;
  }
  let sum = 0,
    low = 0;
  for (const v of sample) {
    const next = sum + v;
    low += Math.abs(sum) >= Math.abs(v) ? sum - next + v : v - next + sum;
    sum = next;
  }
  return (sum + low) / (code === 7 ? 1 : sample.length);
}

function compact(observations: Observation[], code: number, counter: RunCounter) {
  observations.sort((a, b) => {
    counter.step();
    return a.time - b.time;
  });
  const unique: Observation[] = [];
  for (let i = 0; i < observations.length;) {
    const { time } = observations[i]!;
    const sample: number[] = [];
    do {
      counter.step();
      const { value } = observations[i++]!;
      if (value !== undefined) sample.push(value);
    } while (i < observations.length && observations[i]!.time === time);
    unique.push({ time, value: sample.length ? combine(sample, code, counter) : undefined });
  }
  return unique;
}

export function integral(value: number) {
  const near = Math.round(value);
  // Serial dates with fractional days lose some precision on subtraction.
  return Number.isSafeInteger(near) && Math.abs(value - near) < 1e-7 ? near : undefined;
}

export function timeline(
  data: FunctionArg,
  times: FunctionArg,
  fill: number,
  method: number,
  fc: FunctionContext,
  name: string,
  calendar: Calendar
): Series | Stop {
  const a = gridOf(data, name);
  if (!('rows' in a)) return a;
  const b = gridOf(times, name);
  if (!('rows' in b)) return b;
  const n = a.rows * a.cols;
  if (n !== b.rows * b.cols) return errorValue('#N/A');
  if (n < 2) return num();
  if (n > MAX_SAMPLES || (a.rows > 1 && a.cols > 1) || (b.rows > 1 && b.cols > 1))
    return notCalculated(name);
  const amounts = blockOf(a, 0, 0, a.rows, a.cols, fc);
  if (!('items' in amounts)) return amounts;
  const dates = blockOf(b, 0, 0, b.rows, b.cols, fc);
  if (!('items' in dates)) return dates;
  const { counter } = fc;
  const observations: Observation[] = [];
  for (let i = 0; i < n; i++) {
    counter.step();
    const y = amounts.items[i]!,
      x = dates.items[i]!;
    if (y.kind === 'error') return y;
    if (x.kind === 'error') return x;
    if (dates.blank[i] || x.kind !== 'number' || y.kind !== 'number') return notCalculated(name);
    observations.push({ time: x.value, value: amounts.blank[i] ? undefined : y.value });
  }
  const points = compact(observations, method, counter);
  if (points.length < 2) return num();
  let unit: Series['unit'];
  // Preserve a constant numeric spacing. Interpret a variable number
  // of days as months only when every observed date has one anchor.
  const delta = points[1]!.time - points[0]!.time;
  if (delta >= 28 && points.some((point, i) => i && point.time - points[i - 1]!.time !== delta)) {
    const convert = calendarUnit(points, calendar, counter);
    if (convert) {
      unit = convert;
      for (const point of points) {
        counter.step();
        point.time = convert(point.time)!;
      }
    }
  }
  let step = Infinity;
  for (let i = 1; i < points.length; i++) {
    counter.step();
    step = Math.min(step, points[i]!.time - points[i - 1]!.time);
  }
  if (!(step > 0) || !Number.isFinite(step)) return num();
  const first = points[0]!.time,
    last = points.at(-1)!.time;
  const extent = integral((last - first) / step);
  // Bound the number of intervals before writing any gap. Irregular
  // calendar sequences need calendar units, never an inferred daily step.
  if (extent === undefined || extent < 1) return num();
  const length = extent + 1;
  if (points.length * 10 < 7 * length) return num();
  if (length > MAX_SAMPLES) return notCalculated(name);
  const values: number[] = [];
  let used = 0,
    previous = -1;
  for (const point of points) {
    counter.step();
    const at = integral((point.time - first) / step);
    if (at === undefined || at <= previous || at >= length) return num();
    previous = at;
    if (point.value === undefined) continue;
    if (!Number.isFinite(point.value)) return num();
    const missing = at - values.length;
    if (missing > 0) {
      if (fill && values.length === 0) return notCalculated(name);
      const before = values.at(-1) ?? 0;
      counter.step(missing);
      for (let j = 1; j <= missing; j++) {
        const t = j / (missing + 1);
        values.push(fill ? (1 - t) * before + t * point.value : 0);
      }
    }
    values.push(point.value);
    used++;
  }
  if (used < 2 || used * 10 < 7 * length) return num();
  if (values.length < length) {
    if (fill) return notCalculated(name);
    counter.step(length - values.length);
    while (values.length < length) values.push(0);
  }
  return { values, last, step, unit };
}
