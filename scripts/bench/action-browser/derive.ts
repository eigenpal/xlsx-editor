// The derivation of the browser cache calibration's checks from the records of its report. The
// runner (`run.ts`) derives its checks with these functions, and the validator (`report.ts`)
// derives them again from a saved report's own records, so a report whose numbers do not give its
// verdicts is refused. Pure: no DOM, no browser.

import {
  chargeCheck,
  faultDetected,
  levelCheck,
  maxNoise,
  releaseChecks,
  REOPEN_SAMPLE_EVERY,
  reopenChecks,
  sharedChecks,
  STAGES,
  type Check,
  type Fault,
  type Growth,
  type SampleStage,
  type Stage,
} from './calibration.ts';
import type { FaultRecord, MemoryRecord } from './report.ts';

/** The samples of one session, by stage. */
export type Samples = ReadonlyMap<SampleStage, MemoryRecord>;

/** The growth of each ordered stage of a session. */
export const growthOf = (samples: Samples): Growth =>
  Object.fromEntries(STAGES.map((s) => [s, samples.get(s)?.growthBytes ?? Number.NaN])) as Growth;

/** The mean growth of each stage over sessions, in their order. */
export const meanGrowthOf = (growths: readonly Growth[]): Growth =>
  Object.fromEntries(
    STAGES.map((stage) => [stage, growths.reduce((a, g) => a + g[stage], 0) / growths.length])
  ) as Growth;

/** The total of a reading: the used heap and the array buffer storage. */
export const totalOf = (r: MemoryRecord): number => r.usedHeapBytes + r.backingStorageBytes;

/**
 * The checks of one enabled session against a reference growth: the charge of each stage, the
 * levels, the release at disposal, the reads, and the shared entry when the session has one. The
 * ids have no pair prefix. `paired` is the growth above the reference at each stage.
 */
export function stagedChecks(input: {
  readonly samples: Samples;
  readonly reference: Growth;
  readonly allowance: number;
  readonly entries: number;
  readonly totals: { readonly hits: number; readonly mismatches: number };
}): { checks: Check[]; paired: Growth } {
  const { samples, reference, allowance } = input;
  const growth = growthOf(samples);
  const paired = Object.fromEntries(
    STAGES.map((stage) => [stage, growth[stage] - reference[stage]])
  ) as Growth;
  const charge = (stage: Stage) => samples.get(stage)?.chargedBytes ?? Number.NaN;
  const checks: Check[] = [];
  for (const stage of ['fill', 'repeat', 'change', 'evict', 'evict-again', 'invalidate'] as const)
    checks.push(chargeCheck(`${stage}.charge`, paired[stage], charge(stage), allowance));
  checks.push(
    levelCheck(
      'repeat.level',
      paired.repeat - paired.fill,
      charge('repeat') - charge('fill'),
      allowance
    ),
    levelCheck(
      'evict.level',
      paired['evict-again'] - paired.evict,
      charge('evict-again') - charge('evict'),
      allowance
    )
  );
  const base = samples.get('baseline');
  const end = samples.get('dispose');
  const listeners = (r: MemoryRecord | undefined) => r?.listeners ?? Number.NaN;
  const probe = (r: MemoryRecord | undefined) =>
    r ? r.windowListeners + r.documentListeners : Number.NaN;
  checks.push(
    ...releaseChecks({
      id: 'dispose',
      pairedGrowth: paired.dispose,
      chargeBytes: charge('dispose'),
      allowanceBytes: allowance,
      listenerChange: listeners(end) - listeners(base),
      probeListenerChange: probe(end) - probe(base),
    })
  );
  const n = input.entries;
  const { hits, mismatches } = input.totals;
  checks.push(
    hits >= 2 * n
      ? { id: 'repeat.hits', outcome: 'pass', reason: 'hits', actual: hits, limit: 2 * n }
      : { id: 'repeat.hits', outcome: 'fail', reason: 'missing-hits', actual: hits, limit: 2 * n },
    mismatches === 0
      ? { id: 'reads.answers', outcome: 'pass', reason: 'equal', actual: 0, limit: 0 }
      : {
          id: 'reads.answers',
          outcome: 'fail',
          reason: 'hit-differs',
          actual: mismatches,
          limit: 0,
        }
  );
  const first = samples.get('shared-first');
  const last = samples.get('shared-last');
  if (first || last)
    checks.push(
      ...sharedChecks({
        aliveAfterFirst: first?.entryAlive ?? null,
        chargeAfterFirst: first?.chargedBytes ?? Number.NaN,
        aliveAfterLast: last?.entryAlive ?? null,
        chargeAfterLast: last?.chargedBytes ?? Number.NaN,
      })
    );
  return { checks, paired };
}

/** The same work in both settings of a pair: the same producer calls. */
export const sameWorkCheck = (id: string, enabled: number, bypassed: number): Check =>
  enabled === bypassed
    ? { id, outcome: 'pass', reason: 'equal', actual: enabled, limit: bypassed }
    : { id, outcome: 'fail', reason: 'work-differs', actual: enabled, limit: bypassed };

/** Whether same-setting sessions of the paired phase stay within the frozen allowance. */
export function noiseCheck(
  enabled: readonly Growth[],
  bypassed: readonly Growth[],
  allowance: number
): Check {
  const noise = Math.max(maxNoise(enabled), maxNoise(bypassed));
  return noise > allowance
    ? {
        id: 'noise.paired',
        outcome: 'incomplete',
        reason: 'noise-above-allowance',
        actual: noise,
        limit: allowance,
      }
    : {
        id: 'noise.paired',
        outcome: 'pass',
        reason: 'within-allowance',
        actual: noise,
        limit: allowance,
      };
}

/** The reopen checks of the samples of one reopen session, in sample order. */
export function reopenChecksOf(
  samples: readonly MemoryRecord[],
  cycles: number,
  allowance: number
): Check[] {
  const first = samples[0];
  const last = samples[samples.length - 1];
  const probe = (r: MemoryRecord | undefined) =>
    r ? r.windowListeners + r.documentListeners : Number.NaN;
  return reopenChecks({
    totals: samples.map(totalOf),
    every: REOPEN_SAMPLE_EVERY,
    chargeBytes: last?.chargedBytes ?? Number.NaN,
    allowanceBytes: allowance,
    listenerChange: Math.max(
      (last?.listeners ?? Number.NaN) - (first?.listeners ?? Number.NaN),
      probe(last) - probe(first)
    ),
    cycles,
    expectedSamples: Math.floor(cycles / REOPEN_SAMPLE_EVERY) + 1,
  });
}

/** The fault record of an injected fault: detected or not, and its failed reasons in order. */
export function faultRecordOf(fault: Fault, checks: readonly Check[]): FaultRecord {
  const failed = [...new Set(checks.filter((c) => c.outcome === 'fail').map((c) => c.reason))];
  return { id: fault, detected: faultDetected(fault, checks), reasons: failed.slice(0, 16) };
}

/** The check that records whether an injected fault was detected. */
export const faultCheck = (f: FaultRecord): Check =>
  f.detected
    ? { id: `fault.${f.id}`, outcome: 'pass', reason: 'detected', actual: 1, limit: 1 }
    : { id: `fault.${f.id}`, outcome: 'incomplete', reason: 'insensitive', actual: 0, limit: 1 };
