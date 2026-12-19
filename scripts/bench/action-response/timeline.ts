// The timing of each input from its scheduled arrival to its first correct frame (change
// `workbook-action-performance`, diagnostics.md, "Check visible work and the next input", items
// 1, 3 and 5). Pure functions over times of one clock: the observer's monotonic clock in the
// runner process. Every time here is a reading of that clock: the scheduled arrival, the dispatch,
// the acknowledgement of the input and the receipt of each frame. No time of the page clock or of
// the browser's frame clock enters a subtraction.
//
// The receipt of a frame comes after its paint, so a latency is an upper bound of the true time
// to the first correct paint. It never reports a breach as a pass.
//
// No ECMA-376 subclause applies: this file measures time, not workbook content.

import { MIN_SAMPLES } from '../action-report/limits.ts';
import type { FrameCode, FrameVerdict } from './verdict.ts';

/** The proposed limit to the first correct frame of a controlled input, in ms. Equality fails. */
export const RESPONSE_LIMIT_MS = 200;

/** One measured input on the observer's clock. */
export interface InputTimes {
  /** When the input was due. A later dispatch counts as queue time. */
  readonly scheduledAt: number;
  /** When the runner sent it, or null when it was never sent. */
  readonly dispatchedAt: number | null;
  /** When the browser acknowledged the handled input, or null with no acknowledgement. */
  readonly ackedAt: number | null;
}

/** One received frame, with its verdict against the view of each input. */
export interface FrameTimes {
  readonly receivedAt: number;
  /** The verdict against the expected view of each input index, where the observer judged it. */
  readonly verdicts: ReadonlyMap<number, FrameVerdict>;
}

/** The outcome codes of one input. */
export const INPUT_CODES = [
  'ok',
  'no-dispatch',
  'no-ack',
  'no-frame',
  'blocked-input',
  'delayed-repaint',
  'unstable',
] as const;
export type InputCode = (typeof INPUT_CODES)[number] | FrameCode;

/** The result of one input. */
export interface InputResult {
  readonly index: number;
  /** `pass`, a timing `breach`, an incorrect `fail` or a missing measurement (`gap`). */
  readonly outcome: 'pass' | 'breach' | 'fail' | 'gap';
  readonly code: InputCode;
  /** From the scheduled arrival to the receipt of the first correct frame. */
  readonly latencyMs: number | null;
  /** From the scheduled arrival to the acknowledgement of the handled input. */
  readonly queueMs: number | null;
  /** From the scheduled arrival to the receipt of the first frame after the dispatch. */
  readonly feedbackMs: number | null;
  /** The frames received after the dispatch and before the end of the input's window. */
  readonly frames: number;
  /** When the first correct frame arrived, on the observer's clock. */
  readonly firstCorrectAt: number | null;
}

/** Whether `latencyMs` is under the limit. Equality fails, as diagnostics.md item 5 asks. */
export const underLimit = (latencyMs: number, limitMs = RESPONSE_LIMIT_MS): boolean =>
  Number.isFinite(latencyMs) && latencyMs >= 0 && latencyMs < limitMs;

/**
 * The result of each input. The window of input `i` starts at its dispatch and ends at the first
 * correct frame of the next input, or at the last frame. A frame that is correct for the input
 * after its first correct frame, or differs only by the blinking caret, keeps it stable. A later
 * frame of another state before the next input dispatches makes it `unstable`.
 */
export function analyzeInputs(
  inputs: readonly InputTimes[],
  frames: readonly FrameTimes[],
  limitMs = RESPONSE_LIMIT_MS
): InputResult[] {
  const results: InputResult[] = [];
  for (let i = 0; i < inputs.length; i += 1) {
    const input = inputs[i]!;
    const base = {
      index: i,
      latencyMs: null,
      queueMs: null,
      feedbackMs: null,
      frames: 0,
      firstCorrectAt: null,
    } as const;
    if (input.dispatchedAt === null) {
      results.push({ ...base, outcome: 'gap', code: 'no-dispatch' });
      continue;
    }
    // A command that the browser never acknowledged may not have reached the page: no frame can
    // prove its result.
    if (input.ackedAt === null) {
      results.push({ ...base, outcome: 'fail', code: 'no-ack' });
      continue;
    }
    const next = inputs[i + 1];
    const nextDispatch = next?.dispatchedAt ?? Infinity;
    const queueMs = input.ackedAt - input.scheduledAt;
    const after = frames.filter((f) => f.receivedAt > input.dispatchedAt!);
    const own = after.filter((f) => f.verdicts.has(i));
    const firstFeedback = after[0];
    const correctIndex = own.findIndex((f) => f.verdicts.get(i)!.correct);
    const inWindow = own.filter((f) => f.receivedAt <= nextDispatch);
    const feedbackMs = firstFeedback ? firstFeedback.receivedAt - input.scheduledAt : null;
    if (correctIndex < 0) {
      if (inWindow.length === 0) {
        results.push({ ...base, queueMs, feedbackMs, outcome: 'gap', code: 'no-frame' });
        continue;
      }
      // The code of the last judged frame: the state the input settled in.
      const last = inWindow[inWindow.length - 1]!.verdicts.get(i)!;
      results.push({
        ...base,
        queueMs,
        feedbackMs,
        frames: inWindow.length,
        outcome: 'fail',
        code: last.code,
      });
      continue;
    }
    const first = own[correctIndex]!;
    const latencyMs = first.receivedAt - input.scheduledAt;
    // A later frame of another state, before the next input, breaks the result of this input.
    const unstable = own
      .slice(correctIndex + 1)
      .filter((f) => f.receivedAt <= nextDispatch)
      .find((f) => {
        const v = f.verdicts.get(i)!;
        return !v.correct && !v.blinkOnly;
      });
    const common = {
      ...base,
      queueMs,
      feedbackMs,
      frames: inWindow.length,
      latencyMs,
      firstCorrectAt: first.receivedAt,
    };
    if (unstable) {
      results.push({ ...common, outcome: 'fail', code: 'unstable' });
      continue;
    }
    if (underLimit(latencyMs, limitMs)) {
      results.push({ ...common, outcome: 'pass', code: 'ok' });
      continue;
    }
    // A breach: the input waited for the page when its acknowledgement took at least half of the
    // time. Otherwise the page took the input in time and painted late.
    const blocked = queueMs * 2 >= latencyMs;
    results.push({
      ...common,
      outcome: 'breach',
      code: blocked ? 'blocked-input' : 'delayed-repaint',
    });
  }
  return results;
}

/** A percentile, or null with fewer samples than the minimum of the statistic. */
export function percentile(samples: readonly number[], p: 95 | 99): number | null {
  const need = p === 95 ? MIN_SAMPLES.p95 : MIN_SAMPLES.p99;
  if (samples.length < need) return null;
  const sorted = [...samples].sort((a, b) => a - b);
  return sorted[Math.min(sorted.length - 1, Math.ceil((p / 100) * sorted.length) - 1)]!;
}

/** One latency sample with what it belongs to, for breaches and the worst pair. */
export interface LatencySample {
  readonly key: string;
  readonly index: number;
  readonly latencyMs: number;
}

/** The timing summary of one set of samples. Percentiles stay null below their minimum. */
export interface TimingSummary {
  readonly samples: number;
  readonly medianMs: number | null;
  readonly p95Ms: number | null;
  readonly p99Ms: number | null;
  readonly maxMs: number | null;
  /** Every sample at or over the limit. */
  readonly breaches: readonly LatencySample[];
  /** The consecutive pair of inputs of one run with the slowest second input. */
  readonly worstPair: {
    readonly key: string;
    readonly firstMs: number;
    readonly nextMs: number;
  } | null;
}

/** The summary of `samples` against `limitMs`. */
export function summarize(
  samples: readonly LatencySample[],
  limitMs = RESPONSE_LIMIT_MS
): TimingSummary {
  const values = samples.map((s) => s.latencyMs).sort((a, b) => a - b);
  let worstPair: TimingSummary['worstPair'] = null;
  for (const s of samples) {
    if (s.index === 0) continue;
    const first = samples.find((p) => p.key === s.key && p.index === s.index - 1);
    if (first && (worstPair === null || s.latencyMs > worstPair.nextMs))
      worstPair = { key: s.key, firstMs: first.latencyMs, nextMs: s.latencyMs };
  }
  return {
    samples: values.length,
    medianMs: values.length ? values[Math.floor((values.length - 1) / 2)]! : null,
    p95Ms: percentile(values, 95),
    p99Ms: percentile(values, 99),
    maxMs: values.length ? values[values.length - 1]! : null,
    breaches: samples.filter((s) => !underLimit(s.latencyMs, limitMs)),
    worstPair,
  };
}
