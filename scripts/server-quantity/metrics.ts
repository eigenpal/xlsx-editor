// The result shape of the manual quantity study and its check (server-workbook-calculation tasks
// 3.7 and 8.3; `openspec/changes/workbook-pro-modules/acceptance.md`, case `quantity.manual`).
// Development-only. A result holds its variant, fixed step codes, fixed outcome codes and bounded
// counts: no cell value, formula, address, digest, writer token or generation key.
// `copyQuantityRun` keeps only allowlisted strings and bounded counts, so a result can reach an
// evidence file, and it computes the verdict again from the copy.
import {
  EXPECTED_METRICS,
  EXPECTED_SEQUENCES,
  type ExpectedCounts,
  QUANTITY_VARIANTS,
  QUANTITY_COPY,
  type QuantityVariant,
} from './fixture';

export { QUANTITY_VARIANTS, type QuantityVariant };

/** The steps of each variant, in run order. */
export const QUANTITY_PLANS = Object.freeze({
  normal: Object.freeze([
    'input',
    'compose',
    'open',
    'page-stored',
    'calculate-initial',
    'page-initial',
    'edit',
    'retry',
    'page-edited',
    'page-old-generation',
    'calculate-edit',
    'page-calculated',
    'calculate-again',
    'page-second',
    'save',
    'undo',
    'calculate-undo',
    'page-undone',
    'redo',
    'calculate-redo',
    'page-redone',
    'close-first',
    'reopen',
    'page-reopened',
    'close-copy',
  ] as const),
  // The loss comes after a durable edit. The retry after the recovery answers from the receipt
  // window, and the first calculation of the new worker is cold.
  recover: Object.freeze([
    'input',
    'compose',
    'open',
    'page-stored',
    'calculate-initial',
    'page-initial',
    'edit',
    'worker-lost',
    'recover',
    'retry',
    'page-recovered',
    'page-old-generation',
    'calculate-edit',
    'page-calculated',
    'calculate-again',
    'page-second',
    'save',
    'undo',
    'calculate-undo',
    'page-undone',
    'redo',
    'calculate-redo',
    'page-redone',
    'close-first',
    'reopen',
    'page-reopened',
    'close-copy',
  ] as const),
});
export type QuantityStep = (typeof QUANTITY_PLANS)[QuantityVariant][number];

/** How a step ended. `bad-reply`: an answer that is not of its type; nothing after it runs. */
export const QUANTITY_OUTCOMES = [
  'ok',
  'refused',
  'bad-reply',
  'value-mismatch',
  'count-mismatch',
  'sequence-mismatch',
  'copy-mismatch',
  'deadline',
  'aborted',
  'threw',
] as const;
export type QuantityOutcome = (typeof QUANTITY_OUTCOMES)[number];

/** The counts of the study, each a safe integer of at least 0. */
export type QuantityMetrics = { readonly [K in keyof ExpectedCounts]: number } & {
  /** Result sequences that the study accepted, in order: at most `MAX_SEQUENCES`. */
  readonly resultSequences: readonly number[];
  /** View operations that began on a worker. */
  readonly viewOperations: number;
  /** The bytes of the saved copy, at most `QUANTITY_MAX_OUTPUT_BYTES`. */
  readonly savedBytes: number;
  /** 1 when the saved copy names current calculated values (`caches: 'current'`). */
  readonly savedCurrent: number;
};

export interface QuantityRun {
  readonly variant: QuantityVariant;
  /** The actual outcome of each step that ran, in order. The run stops at the first that is not ok. */
  readonly steps: readonly { readonly step: QuantityStep; readonly outcome: QuantityOutcome }[];
  readonly metrics: QuantityMetrics;
  /** Every step of the variant ran and is `ok`, and every fixed count matches. */
  readonly pass: boolean;
}

/** The fixed count keys, the same for each variant. */
const FIXED_KEYS = Object.keys(EXPECTED_METRICS.normal) as (keyof ExpectedCounts)[];

export const METRIC_KEYS = [...FIXED_KEYS, 'viewOperations', 'savedBytes', 'savedCurrent'] as const;

/** The most result sequences that a result keeps: one per calculation of the plan. */
export const MAX_SEQUENCES = 5;

/** The largest count that a result keeps. */
const MAX_COUNT = 2 ** 32 - 1;

export function emptyMetrics(): { -readonly [K in keyof QuantityMetrics]: QuantityMetrics[K] } {
  const out = Object.create(null) as Record<string, unknown>;
  for (const key of METRIC_KEYS) out[key] = 0;
  out.resultSequences = [];
  return out as never;
}

/** The fixed counts of the variant that differ from the acceptance plan, by key. */
export function metricMismatches(variant: QuantityVariant, m: QuantityMetrics): readonly string[] {
  const out: string[] = [];
  const want: ExpectedCounts = EXPECTED_METRICS[variant];
  for (const key of FIXED_KEYS) if (m[key] !== want[key]) out.push(key);
  const s = m.resultSequences;
  const seq = EXPECTED_SEQUENCES[variant];
  if (s.length !== seq.length || s.some((v, i) => v !== seq[i])) out.push('resultSequences');
  const reads = QUANTITY_PLANS[variant].filter((step) => step.startsWith('page-')).length;
  if (m.viewOperations !== reads) out.push('viewOperations');
  if (m.savedBytes !== QUANTITY_COPY.bytes) out.push('savedBytes');
  if (m.savedCurrent !== 1) out.push('savedCurrent');
  return Object.freeze(out);
}

/** The verdict over a run: all steps of its variant in order and `ok`, and no count mismatch. */
export function quantityPass(run: Omit<QuantityRun, 'pass'>): boolean {
  const plan: readonly string[] = QUANTITY_PLANS[run.variant] ?? [];
  return (
    plan.length > 0 &&
    run.steps.length === plan.length &&
    run.steps.every((s, i) => s.step === plan[i] && s.outcome === 'ok') &&
    metricMismatches(run.variant, run.metrics).length === 0
  );
}

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0 && v <= MAX_COUNT;

/**
 * A copy of a run with only the contract fields, or null. Only a known variant, the step codes of
 * that variant, allowlisted outcome codes, bounded lists and bounded counts pass; the verdict is
 * computed again from the copy.
 */
export function copyQuantityRun(x: unknown): QuantityRun | null {
  try {
    if (x === null || typeof x !== 'object') return null;
    const { variant, steps, metrics } = x as Record<string, unknown>;
    if (!(QUANTITY_VARIANTS as readonly unknown[]).includes(variant)) return null;
    const v = variant as QuantityVariant;
    const plan: readonly string[] = QUANTITY_PLANS[v];
    if (!Array.isArray(steps) || steps.length > plan.length) return null;
    const copied = steps.map((s: unknown) => {
      const { step, outcome } = (s ?? {}) as Record<string, unknown>;
      return typeof step === 'string' &&
        plan.includes(step) &&
        (QUANTITY_OUTCOMES as readonly unknown[]).includes(outcome)
        ? Object.freeze({ step: step as QuantityStep, outcome: outcome as QuantityOutcome })
        : null;
    });
    if (copied.some((s) => s === null) || metrics === null || typeof metrics !== 'object')
      return null;
    const source = metrics as Record<string, unknown>;
    const out = emptyMetrics() as Record<string, unknown>;
    for (const key of METRIC_KEYS) {
      const value = source[key];
      if (!isCount(value)) return null;
      out[key] = value;
    }
    const sequences = source.resultSequences;
    if (!Array.isArray(sequences) || sequences.length > MAX_SEQUENCES || !sequences.every(isCount))
      return null;
    out.resultSequences = Object.freeze([...sequences]);
    const run = {
      variant: v,
      steps: Object.freeze(copied as QuantityRun['steps'][number][]),
      metrics: Object.freeze(out) as unknown as QuantityMetrics,
    };
    return Object.freeze({ ...run, pass: quantityPass(run) });
  } catch {
    return null;
  }
}
