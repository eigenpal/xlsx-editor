// Shared parts of the supervisor owner checks (workbook-action-performance tasks 1.2 and 1.3,
// server-workbook-calculation task 1.3). A check observes one subject in one state and gives an
// outcome code from fixed tokens and small counts. A code never holds an identifier, a path, a
// value or text from a run, so a report cannot echo private content.
import { createHash } from 'node:crypto';
import { getEventListeners } from 'node:events';
import type { Adapter, SubjectState } from '../../action-inventory/index.ts';

/** One executed observation of one subject. */
export interface Observation {
  /** The subject ID of the inventory. */
  readonly id: string;
  /** The stable check ID, prefixed `supervisor.`. */
  readonly check: string;
  readonly adapter: Adapter;
  readonly state: SubjectState;
  /** `positive` runs the normal path. `control` runs a refused or cancelled path of the same subject. */
  readonly role: 'positive' | 'control';
  /** The outcome code that the check requires, fixed before the run. */
  readonly expected: string;
  /** The outcome code that the check observed, or `error` when the check threw. */
  readonly actual: string;
  /** SHA-256 over the check ID and the canonical synthetic input of the check. */
  readonly inputDigest: string;
}

/** A facet value: a fixed token or a small count. */
export type Facet = string | number;

const TOKEN = /^[a-z0-9][a-z0-9-]{0,23}$/;
const OUTCOME = /^[a-z0-9][a-z0-9.\-]{0,63}$/;

/**
 * Joins facets, in the given order, as `key-value` parts with dots. Throws for a key or value
 * outside the fixed token grammar, and for a code that the evidence parser would refuse.
 */
export function code(facets: readonly (readonly [string, Facet])[]): string {
  const parts = facets.map(([key, value]) => {
    const text = typeof value === 'number' ? countToken(value) : value;
    if (!TOKEN.test(key) || !TOKEN.test(text)) throw new Error('facet outside the grammar');
    return `${key}-${text}`;
  });
  const out = parts.join('.');
  if (!OUTCOME.test(out)) throw new Error('outcome code outside the grammar');
  return out;
}

function countToken(n: number): string {
  if (!Number.isSafeInteger(n) || n < 0 || n > 9999) throw new Error('count outside the range');
  return String(n);
}

/** SHA-256 over the check ID and a canonical JSON of the synthetic input. */
export function inputDigest(check: string, input: unknown): string {
  return createHash('sha256').update(check).update('\0').update(canonical(input)).digest('hex');
}

/** JSON with sorted object keys, and byte arrays as their SHA-256. */
export function canonical(value: unknown): string {
  const walk = (v: unknown): unknown => {
    if (v instanceof Uint8Array) return { sha256: createHash('sha256').update(v).digest('hex') };
    if (Array.isArray(v)) return v.map(walk);
    if (v !== null && typeof v === 'object') {
      const out: Record<string, unknown> = {};
      for (const k of Object.keys(v).sort()) out[k] = walk((v as Record<string, unknown>)[k]);
      return out;
    }
    if (typeof v === 'function' || typeof v === 'symbol' || typeof v === 'bigint')
      throw new Error('input without a stable encoding');
    return v;
  };
  return JSON.stringify(walk(value));
}

/** The abort listeners that an event target holds now. */
export function abortListeners(target: EventTarget): readonly unknown[] {
  return getEventListeners(target, 'abort');
}

/**
 * Records the abort listeners that a call adds to a target, by identity. `held()` then counts
 * how many of those listeners the target still holds. Nothing here wraps or patches the target.
 */
export function listenerProbe(target: EventTarget) {
  let added: readonly unknown[] = [];
  return {
    /** Runs `fn` and records the listeners that it added. */
    around<T>(fn: () => T): T {
      const before = new Set(abortListeners(target));
      try {
        return fn();
      } finally {
        added = abortListeners(target).filter((f) => !before.has(f));
      }
    },
    get added(): number {
      return added.length;
    },
    held(): number {
      const now = new Set(abortListeners(target));
      return added.filter((f) => now.has(f)).length;
    },
  };
}

/** Records how a promise settles, without an unhandled rejection. */
export function settledOf<T>(promise: Promise<T>) {
  let state: { kind: 'pending' } | { kind: 'value'; value: T } | { kind: 'error'; text: string } = {
    kind: 'pending',
  };
  const done = promise.then(
    (value) => {
      state = { kind: 'value', value };
    },
    (error: unknown) => {
      state = { kind: 'error', text: error instanceof Error ? error.message : 'unknown' };
    }
  );
  return {
    done,
    get state() {
      return state;
    },
  };
}

/** Yields to the event loop `n` times, so queued timers and promise jobs run. */
export async function turns(n = 4): Promise<void> {
  for (let i = 0; i < n; i++) await new Promise<void>((r) => setTimeout(r, 0));
}

/** Waits until `pred` holds, at most `ms` of wall time. Returns false on timeout. */
export async function until(pred: () => boolean, ms = 3_000): Promise<boolean> {
  const end = performance.now() + ms;
  while (!pred()) {
    if (performance.now() > end) return false;
    await new Promise<void>((r) => setTimeout(r, 2));
  }
  return true;
}

/** The value of `promise`, or `undefined` when it does not settle within `ms`. */
export async function within<T>(promise: Promise<T>, ms = 500): Promise<T | undefined> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    return await Promise.race([
      promise,
      new Promise<undefined>((resolve) => {
        timer = setTimeout(() => resolve(undefined), ms);
      }),
    ]);
  } finally {
    clearTimeout(timer);
  }
}

/** Fixed synthetic bytes: `(i * 31 + seed) & 0xff`. */
export function syntheticBytes(length: number, seed: number): Uint8Array {
  if (!Number.isSafeInteger(length) || length < 0 || length > 4096) throw new RangeError('size');
  const out = new Uint8Array(length);
  for (let i = 0; i < length; i++) out[i] = (i * 31 + seed) & 0xff;
  return out;
}

/** The definition of one check, run by `runCase`. */
export interface CaseSpec {
  readonly id: string;
  readonly check: string;
  readonly adapter: Adapter;
  readonly state: SubjectState;
  readonly role: Observation['role'];
  readonly input: unknown;
  readonly expected: string;
  readonly run: () => Promise<string>;
}

/** The longest wall time of one check. A check past it gives `timeout`. */
export const CASE_LIMIT_MS = 5_000;

/** Runs one check. A throw gives the outcome `error` and a hang gives `timeout`, never a pass. */
export async function runCase(spec: CaseSpec): Promise<Observation> {
  let actual: string;
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    actual = await Promise.race([
      spec.run(),
      new Promise<string>((resolve) => {
        timer = setTimeout(() => resolve('timeout'), CASE_LIMIT_MS);
      }),
    ]);
  } catch {
    actual = 'error';
  } finally {
    clearTimeout(timer);
  }
  return {
    id: spec.id,
    check: spec.check,
    adapter: spec.adapter,
    state: spec.state,
    role: spec.role,
    expected: spec.expected,
    actual,
    inputDigest: inputDigest(spec.check, spec.input),
  };
}
