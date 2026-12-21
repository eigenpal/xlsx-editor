// Caller attribution for the action work checks, test-side. A probe opens a span of the collector
// (`collector.ts`), samples every measured read of the inventory (`reads.ts`) before and after the
// measured function, and writes the change of each counter as a work record of that span. The
// engine keeps only integer counters, so attribution needs no stack capture and no label in
// shipped code (design.md, "Initial measurements and missing counters": "Keep attribution, stack
// inspection and the read inventory in test wrappers").
//
// Rules:
// - Exclusive attribution. A probe inside another probe owns its own work; the outer probe
//   records its counts minus the counts of its inner probes. The totals of a report so stay
//   equal to the work that the counters saw, with no double count.
// - One timeline. The counters are global, so every probe of the process shares one record of
//   open probes and one `AsyncLocalStorage` of the current probe, also across two `createProbe`
//   calls and two collectors. A probe that one probe object opens inside a probe of another
//   object is nested, not overlapping.
// - Overlap. Two probes that are open at the same time, and neither inside the other, cannot
//   split their work. A probe that returns while an inner probe stays open (a child that outlives
//   its parent) interleaves its own work with the work of that child. In both cases every probe
//   involved, and each open probe around it, is ambiguous: it writes no work record, its result
//   has no counts, and the report gets the gap `overlapping-probe`. It never guesses a split.
//   The same restriction applies when a global counter changes after a nested call returns
//   a promise and before it settles. A waiting parent can still change that counter.
// - Zero. Every counter of every measured read gets a work record, a measured 0 included. A read
//   that the engine does not count yet gets none, so it stays unknown.
// - Reset. A counter that goes down during a probe was reset by other code. Its count is unknown
//   for that probe and for each probe around it: none of them writes a record for it, and the
//   report gets the gap `counter-reset`.
// - Broken sample. A sample that throws (`reads.ts` refuses a missing or invalid counter) before
//   the measured function runs opens no span. After it, the span closes as `failed`, the report
//   gets the gap `failed-setup`, and the error goes on.
// - Failure. A measured function that throws or rejects closes its span as `failed`, and the
//   probe passes the error on unchanged. When the result callback or the sample also throws,
//   the probe throws an `AggregateError` whose first error is the error of the function.

import { AsyncLocalStorage } from 'node:async_hooks';
import type { ActionCollector, SpanInput } from './collector.ts';
import { diffSamples, type ReadDelta, type ReadInventory, type ReadSample } from './reads.ts';

/** What one probe measured. */
export interface ProbeResult {
  readonly span: number;
  /**
   * The exclusive change of every measured counter, zero changes included. A counter with an
   * unknown change (a reset) is absent, and an ambiguous probe has no counts at all.
   */
  readonly deltas: readonly ReadDelta[];
  /** The reads of the inventory that the engine does not count. Their work is unknown. */
  readonly unmeasured: readonly string[];
  /** Whether another probe overlapped this one, so its counts are not attributable. */
  readonly ambiguous: boolean;
}

interface Frame {
  readonly span: number;
  readonly parent: Frame | undefined;
  readonly before: ReadSample;
  suspended?: ReadSample;
  /** The inclusive counts of the closed inner probes, by read and counter. */
  readonly inner: Map<string, number>;
  /** The counters whose change is unknown, after a reset inside an inner probe. */
  readonly unknown: Set<string>;
  ambiguous: boolean;
}

/** A probe over one collector and one inventory. */
export interface Probe {
  /**
   * Runs `fn` in a new span of `action` and records its work. Returns what `fn` returns; for a
   * promise, the work is recorded when it settles. `onResult` receives the measurement.
   */
  run<T>(action: number, input: SpanInput, fn: () => T, onResult?: (r: ProbeResult) => void): T;
  /** The probes of this object that are open now. */
  readonly open: number;
}

/** The current probe, shared by every probe object: the counters are global. */
const current = new AsyncLocalStorage<Frame>();
/** Every open probe of the process. */
const live = new Set<Frame>();

const keyOf = (d: { read: string; counter: string }): string => `${d.read}|${d.counter}`;

/** Whether `a` is `of` or one of its outer probes. */
const encloses = (a: Frame, of: Frame | undefined): boolean => {
  for (let f = of; f; f = f.parent) if (f === a) return true;
  return false;
};

/** Marks `frame` and every probe around it ambiguous. */
const markChain = (frame: Frame): void => {
  for (let f: Frame | undefined = frame; f; f = f.parent) f.ambiguous = true;
};

/** The error to throw when `first`, the error of the measured function, is followed by `next`. */
const both = (first: { error: unknown } | undefined, next: unknown): unknown =>
  first
    ? new AggregateError([first.error, next], 'the probe failed after the measured function threw')
    : next;

/** A probe that writes to `collector` and samples `inventory`. */
export function createProbe(collector: ActionCollector, inventory: ReadInventory): Probe {
  const mine = new Set<Frame>();
  const unmeasured = inventory.reads.filter((r) => r.status === 'unmeasured').map((r) => r.id);

  const finish = (frame: Frame, failed: boolean): ProbeResult => {
    live.delete(frame);
    mine.delete(frame);
    // An inner probe that is still open ran beside the rest of this one.
    for (const other of live) if (encloses(frame, other.parent)) markChain(other);
    let after: ReadSample;
    try {
      after = inventory.sample();
    } catch (error) {
      markChain(frame);
      collector.gap('failed-setup');
      collector.closeSpan(frame.span, 'failed');
      throw error;
    }
    const state = failed ? 'failed' : 'completed';
    const parent = frame.parent && live.has(frame.parent) ? frame.parent : undefined;
    if (
      parent &&
      frame.suspended &&
      diffSamples(inventory, frame.suspended, after).some((d) => d.count !== 0)
    )
      markChain(frame);
    if (frame.ambiguous) {
      // The outer probes ran beside it too: none of them can subtract its work.
      markChain(frame);
      collector.gap('overlapping-probe');
      collector.closeSpan(frame.span, state);
      return { span: frame.span, deltas: [], unmeasured, ambiguous: true };
    }
    const deltas: ReadDelta[] = [];
    for (const d of diffSamples(inventory, frame.before, after)) {
      const k = keyOf(d);
      const own = d.count - (frame.inner.get(k) ?? 0);
      if (d.count < 0 || own < 0 || frame.unknown.has(k)) {
        collector.gap('counter-reset');
        parent?.unknown.add(k);
        continue;
      }
      deltas.push({ ...d, count: own });
      collector.work(frame.span, d.counter, d.unit, own, { read: d.read });
      parent?.inner.set(k, (parent.inner.get(k) ?? 0) + d.count);
    }
    collector.closeSpan(frame.span, state);
    return { span: frame.span, deltas, unmeasured, ambiguous: false };
  };

  /** Records the work of `frame`, calls `onResult` and throws the error of `fn`, if any. */
  const settle = (
    frame: Frame,
    failure: { error: unknown } | undefined,
    onResult: ((r: ProbeResult) => void) | undefined
  ): void => {
    let result: ProbeResult;
    try {
      result = finish(frame, failure !== undefined);
      onResult?.(result);
    } catch (next) {
      throw both(failure, next);
    }
    if (failure) throw failure.error;
  };

  return {
    get open() {
      return mine.size;
    },
    run(action, input, fn, onResult) {
      const parent = current.getStore();
      // Sample before the span opens: a broken counter leaves no open span behind.
      const before = inventory.sample();
      const frame: Frame = {
        span: collector.openSpan(action, input),
        parent,
        before,
        inner: new Map(),
        unknown: new Set(),
        ambiguous: false,
      };
      for (const other of live)
        if (!encloses(other, parent)) {
          markChain(other);
          markChain(frame);
        }
      live.add(frame);
      mine.add(frame);
      let result: ReturnType<typeof fn>;
      try {
        result = current.run(frame, fn);
      } catch (error) {
        settle(frame, { error }, onResult);
        throw error; // `settle` threw already; this line only satisfies the type checker.
      }
      if (result instanceof Promise) {
        if (parent && live.has(parent)) {
          // A promise can outlive the caller's synchronous turn. Without
          // a producer-local reading, only an unchanged delta is certain.
          try {
            frame.suspended = inventory.sample();
          } catch {
            markChain(frame);
            collector.gap('failed-setup');
          }
        }
        return result.then(
          (value) => {
            settle(frame, undefined, onResult);
            return value;
          },
          (error: unknown) => {
            settle(frame, { error }, onResult);
            throw error;
          }
        ) as typeof result;
      }
      settle(frame, undefined, onResult);
      return result;
    },
  };
}
