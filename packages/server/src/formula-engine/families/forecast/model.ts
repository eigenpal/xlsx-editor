/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Additive innovations, a local calculation profile of FORECAST.ETS.
// See writer-forecast.test.ts and the equations for additive level,
// trend and season in Forecasting: Principles and Practice, chapter 8,
// sections 8.5 to 8.7, including the variance in table 8.7.
// https://otexts.com/fpp3/exponential-smoothing.html
// No file value is used as a loop bound without a checked input length.
import type { RunCounter } from '../../engine-limits';

const close = (a: number, b: number) =>
  Math.abs(a - b) <= 64 * Number.EPSILON * Math.max(1, Math.abs(a), Math.abs(b));

// After scaling, a repeating difference sequence also recognizes a
// seasonal cycle with linear drift. The failure links keep the exact
// search linear even for a long run of equal differences.
export function season(y: number[], counter: RunCounter): number | undefined {
  const n = y.length - 1;
  counter.step(n * 2);
  const diff = y.slice(1).map((v, i) => v - y[i]!);
  const match = new Uint32Array(n);
  for (let i = 1; i < n; i++) {
    let length = match[i - 1]!;
    while (length && !close(diff[i]!, diff[length]!)) {
      counter.step();
      length = match[length - 1]!;
    }
    if (close(diff[i]!, diff[length]!)) length++;
    match[i] = length;
  }
  const cycle = n - match[n - 1]!;
  if (cycle === 1) return 0;
  if (cycle * 2 <= y.length) return cycle;
  if (y.length < 6) return 0;
  // A short noisy series can have a repeat even without exact matches.
  // Compare mean squared, drift-adjusted seasonal differences. Keep the
  // smallest period when a multiple has a similar score.
  if (y.length > 1024) return;
  let baseline = 0,
    best = Infinity,
    period = 0;
  const limit = Math.min(48, Math.floor(y.length / 3));
  for (let lag = 1; lag <= limit; lag++) {
    let mean = 0,
      cost = 0;
    counter.step(y.length - lag);
    for (let i = lag; i < y.length; i++) {
      const delta = y[i]! - y[i - lag]!;
      const change = delta - mean;
      mean += change / (i - lag + 1);
      cost += change * (delta - mean);
    }
    const score = cost / (y.length - lag);
    if (lag === 1) baseline = score;
    else if (score < baseline * 0.35 && score < best * 0.85) {
      period = lag;
      best = score;
    }
  }
  return period;
}

interface Weights {
  alpha: number;
  beta: number;
  gamma: number;
}
interface State extends Weights {
  level: number;
  trend: number;
  offsets: number[];
  squared: number;
  absolute: number;
  proportional: number;
}
export interface Model extends State {
  count: number;
  duration: number;
  divisor: number;
  scale: number;
}

export function fit(
  y: number[],
  period: number,
  scale: number,
  counter: RunCounter
): Model | undefined {
  const n = y.length,
    width = period || 1;
  if (n < 2 * width) return;
  const seasonal = period > 1;
  counter.step(2 * n);
  let trend = 0,
    level = 0,
    divisor = 0;
  for (let i = 0; i < width; i++) trend += (y[i + width]! - y[i]!) / width / width;
  for (let i = 0; i < width; i++) level += (y[i]! - i * trend) / width;
  const offsets = y.slice(0, width).map((v, i) => v - level - i * trend);
  let exact = true;
  for (let i = width; i < n; i++) {
    divisor += Math.abs(y[i]! - y[i - width]!) / (n - width);
    if (!close(y[i]!, level + trend * i + offsets[i % width]!)) exact = false;
  }
  const initial: Weights = { alpha: 0.5, beta: 0.125, gamma: seasonal ? 0.25 : 0 };
  if (exact)
    return {
      ...initial,
      level: level + (n - 1) * trend,
      trend,
      offsets,
      squared: 0,
      absolute: 0,
      proportional: 0,
      count: n - width,
      duration: period,
      divisor,
      scale,
    };
  // The coefficients are not identifiable from a perfect fit. Only
  // report fitted coefficients when there are nonzero residuals.
  if (n > 640 || n <= width + 2) return;
  function score(w: Weights): State {
    counter.step(n);
    const phase = offsets.slice();
    let l = level + (width - 1) * trend,
      b = trend;
    let squared = 0,
      absolute = 0,
      proportional = 0;
    for (let i = width; i < n; i++) {
      const slot = i % width;
      const predicted = l + b + phase[slot]!;
      const err = y[i]! - predicted;
      const magnitude = Math.abs(predicted) + Math.abs(y[i]!);
      squared += err * err;
      absolute += Math.abs(err);
      if (magnitude) proportional += (2 * Math.abs(err)) / magnitude;
      l += b + w.alpha * err;
      b += w.beta * err;
      if (seasonal) phase[slot] = phase[slot]! + w.gamma * err;
    }
    return { ...w, level: l, trend: b, offsets: phase, squared, absolute, proportional };
  }

  // Conditional least squares. Keep the coefficients within the
  // additive smoothing bounds. A finite search has no random restarts.
  let best = score(initial);
  function consider(w: Weights) {
    if (
      w.alpha < 0 ||
      w.alpha > 1 ||
      w.beta < 0 ||
      w.beta > w.alpha ||
      w.gamma < 0 ||
      w.gamma > 1 - w.alpha
    )
      return;
    const next = score(w);
    if (next.squared < best.squared) best = next;
  }
  for (const alpha of [0, 0.25, 0.5, 0.75, 1]) {
    for (const beta of [0, alpha / 2, alpha]) {
      for (const gamma of seasonal ? [0, (1 - alpha) / 2, 1 - alpha] : [0])
        consider({ alpha, beta, gamma });
    }
  }
  for (let step = 0.125; step >= 1 / 32768; step /= 2) {
    for (const key of ['alpha', 'beta', 'gamma'] as const) {
      if (key === 'gamma' && !seasonal) continue;
      const { alpha, beta, gamma } = best;
      const w = { alpha, beta, gamma };
      consider({ ...w, [key]: w[key] - step });
      consider({ ...w, [key]: w[key] + step });
    }
  }
  return { ...best, count: n - width, duration: period, divisor, scale };
}

export function prediction(s: Model, h: number) {
  const i = (s.count + h - 1) % s.offsets.length;
  return (s.level + s.trend * h + s.offsets[i]!) * s.scale;
}
export function radius(s: Model, h: number, z: number) {
  if (s.squared === 0) return 0;
  const { alpha: a, beta: b, gamma: g, duration: m } = s;
  const k = m ? Math.floor((h - 1) / m) : 0;
  const multiplier =
    1 +
    (h - 1) * (a * a + a * b * h + (b * b * h * (2 * h - 1)) / 6) +
    g * k * (2 * a + g + b * m * (k + 1));
  return z * s.scale * Math.sqrt((multiplier * s.squared) / s.count);
}

export function statistic(s: Model, kind: number) {
  switch (kind) {
    case 1:
      return s.squared ? s.alpha : undefined;
    case 2:
      return s.squared ? s.beta : undefined;
    case 3:
      return !s.duration ? 0 : s.squared ? s.gamma : undefined;
    case 4:
      return s.divisor ? s.absolute / s.count / s.divisor : undefined;
    case 5:
      return s.proportional / s.count;
    case 6:
      return s.scale * (s.absolute / s.count);
    case 7:
      return s.scale * Math.sqrt(s.squared / s.count);
    default:
      return undefined;
  }
}
