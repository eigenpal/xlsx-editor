// A synthetic calibrated report for the validator tests: small, made-up readings that follow the
// charge model, with every check derived by the runner's own functions (`derive.ts`). No value
// comes from a real run or a real browser. Each test changes one value and requires a refusal.

import {
  ALLOWANCE_RULE,
  allowanceDigest,
  CHARGE_METHOD,
  deriveAllowance,
  FIXTURE,
  fixtureDigestOf,
  generationsOf,
  insertedAt,
  overall,
  ownerCharge,
  readsOf,
  REOPEN_SAMPLE_EVERY,
  STAGES,
  type Check,
  type Growth,
  type SampleStage,
} from './calibration.ts';
import {
  faultCheck,
  faultRecordOf,
  growthOf,
  meanGrowthOf,
  noiseCheck,
  reopenChecksOf,
  sameWorkCheck,
  stagedChecks,
  type Samples,
} from './derive.ts';
import {
  checkRecord,
  REPORT_SCHEMA,
  REPORT_VERSION,
  requiredChecks,
  type CacheRecord,
  type FaultRecord,
  type MemoryRecord,
  type Report,
} from './report.ts';

export interface FixtureOptions {
  readonly pairs?: number;
  readonly cycles?: number;
  readonly entries?: number;
}

const LENGTH = 32;
const KEY_LENGTH = 41;
const LIMIT = 2_000;
const BACKING = 2_000_000;
const BASE_HEAP = 3_000_000;
const BROWSER = '1.2.3.4';

/** One sample's reading as a record, with the growth above `first`. */
function record(
  id: string,
  mode: 'enabled' | 'bypassed',
  stage: MemoryRecord['stage'],
  sample: number,
  total: number,
  firstTotal: number,
  charge: { bytes: number; entries: number },
  more: Partial<MemoryRecord> = {}
): MemoryRecord {
  return {
    case: id,
    mode,
    stage,
    sample,
    chargedBytes: charge.bytes,
    entries: charge.entries,
    usedHeapBytes: total - BACKING,
    backingStorageBytes: BACKING,
    growthBytes: total - firstTotal,
    pairedGrowthBytes: null,
    listeners: 18,
    windowListeners: 2,
    documentListeners: 1,
    nodes: 40,
    documents: 1,
    entryAlive: null,
    peakProcessBytes: 400_000_000,
    uncertaintyBytes: null,
    ...more,
  };
}

/** A complete calibrated report of `pairs` pairs and `cycles` reopen cycles. */
export function syntheticReport(options: FixtureOptions = {}): Report {
  const pairs = options.pairs ?? 2;
  const cycles = options.cycles ?? 100;
  const n = options.entries ?? 4_000;
  const workload = { textLength: LENGTH, entries: n, limit: LIMIT, keyLength: KEY_LENGTH };
  const noise = (k: number): Growth =>
    Object.fromEntries(STAGES.map((s) => [s, k * 100])) as Growth;
  const derived = deriveAllowance({
    enabled: [noise(0), noise(1), noise(3)],
    bypassed: [noise(0), noise(2), noise(1)],
    workload,
    browserVersion: BROWSER,
  });
  if (derived.status !== 'frozen') throw new Error('fixture: the allowance did not freeze');
  const allowance = derived.allowance;
  const a = allowance.allowanceBytes;

  const charge = (stage: SampleStage) => {
    const inserted = insertedAt(stage, n, LIMIT);
    if (inserted === null) return { bytes: 0, entries: 0 };
    const { young, old } = generationsOf(inserted, LIMIT);
    return { bytes: ownerCharge(inserted, LIMIT, LENGTH, KEY_LENGTH), entries: young + old };
  };
  const bypassedGrowth = (stage: number, jitter: number) => 1_000 * stage + jitter;

  /** A staged session: the bypassed growth, plus the charge above the baseline when enabled. */
  function session(
    id: string,
    mode: 'enabled' | 'bypassed',
    jitter: number,
    extra: (stage: SampleStage) => number = () => 0,
    more: (stage: SampleStage) => Partial<MemoryRecord> = () => ({})
  ): MemoryRecord[] {
    const stages: SampleStage[] = [
      ...STAGES,
      ...(mode === 'enabled' ? (['shared-first', 'shared-last'] as const) : []),
    ];
    const base = charge('baseline').bytes;
    return stages.map((stage, i) => {
      const c = mode === 'enabled' ? charge(stage) : { bytes: 0, entries: 0 };
      const added = mode === 'enabled' ? c.bytes - base : 0;
      const total =
        BASE_HEAP + BACKING + bypassedGrowth(i, i === 0 ? 0 : jitter) + added + extra(stage);
      const alive = stage === 'shared-first' ? true : stage === 'shared-last' ? false : null;
      return record(id, mode, stage, 0, total, BASE_HEAP + BACKING, c, {
        entryAlive: alive,
        uncertaintyBytes: a,
        ...more(stage),
      });
    });
  }

  const samplesOf = (records: MemoryRecord[]): Samples =>
    new Map(records.map((r) => [r.stage as SampleStage, r]));
  const reads = readsOf(n, LIMIT);
  const cacheOf = (id: string, mode: 'enabled' | 'bypassed'): CacheRecord =>
    mode === 'enabled'
      ? {
          case: id,
          owner: 'advance-cache',
          mode,
          limit: LIMIT,
          reads: reads.reads,
          hits: reads.hits,
          misses: reads.reads - reads.hits,
          admitted: reads.reads - reads.hits,
          bypassed: 0,
          producerCalls: reads.reads,
          mismatches: 0,
        }
      : {
          case: id,
          owner: 'advance-cache',
          mode,
          limit: LIMIT,
          reads: reads.reads,
          hits: 0,
          misses: 0,
          admitted: 0,
          bypassed: reads.reads,
          producerCalls: reads.reads,
          mismatches: 0,
        };
  const withPaired = (records: MemoryRecord[], paired: Growth) =>
    records.map((r) =>
      (STAGES as readonly string[]).includes(r.stage)
        ? { ...r, pairedGrowthBytes: paired[r.stage as keyof Growth] }
        : r
    );

  const memory: MemoryRecord[] = [];
  const cache: CacheRecord[] = [];
  const checks: Check[] = [
    { id: 'session.reload-guard', outcome: 'pass', reason: 'detected', actual: 1, limit: 1 },
  ];
  for (const face of ['sans', 'mono'])
    for (const [c, reason] of [
      ['cold', 'equal'],
      ['reused', 'equal'],
      ['reverse', 'equal'],
      ['after-eviction', 'equal'],
      ['hit', 'same-array'],
      ['kept', 'same-array'],
      ['evicted', 'new-array'],
      ['control', 'detected'],
    ] as const) {
      const zero = reason === 'equal';
      checks.push({
        id: `measurer.${face}.${c}`,
        outcome: 'pass',
        reason,
        actual: zero ? 0 : 1,
        limit: zero ? 0 : 1,
      });
    }
  const enabledGrowths: Growth[] = [];
  const bypassedGrowths: Growth[] = [];
  for (let p = 1; p <= pairs; p += 1) {
    const enabled = session(`pair${p}.enabled`, 'enabled', 10 * p);
    const bypassed = session(`pair${p}.bypassed`, 'bypassed', 20 * p);
    const ce = cacheOf(`pair${p}.enabled`, 'enabled');
    const cb = cacheOf(`pair${p}.bypassed`, 'bypassed');
    const result = stagedChecks({
      samples: samplesOf(enabled),
      reference: growthOf(samplesOf(bypassed)),
      allowance: a,
      entries: n,
      totals: ce,
    });
    checks.push(
      ...result.checks.map((c) => ({ ...c, id: `pair${p}.${c.id}` })),
      sameWorkCheck(`pair${p}.same-work`, ce.producerCalls, cb.producerCalls)
    );
    memory.push(...withPaired(enabled, result.paired), ...bypassed);
    cache.push(ce, cb);
    enabledGrowths.push(growthOf(samplesOf(enabled)));
    bypassedGrowths.push(growthOf(samplesOf(bypassed)));
  }
  checks.push(noiseCheck(enabledGrowths, bypassedGrowths, a));
  const reference = meanGrowthOf(bypassedGrowths);
  const faults: FaultRecord[] = [];
  const buffer = 2 * a + 64 * 1024;
  const after = (stage: SampleStage) => STAGES.indexOf(stage as never) >= 1;
  for (const [fault, extra, more] of [
    ['uncharged-buffer', (s: SampleStage) => (after(s) ? buffer : 0), () => ({})],
    [
      'pinned-listener',
      (s: SampleStage) => (s === 'dispose' ? a + 4_096 : 0),
      (s: SampleStage) => (s === 'dispose' ? { listeners: 19, windowListeners: 3 } : {}),
    ],
  ] as const) {
    const id = `fault.${fault}`;
    const records = session(id, 'enabled', 5, extra, more);
    const c = cacheOf(id, 'enabled');
    const result = stagedChecks({
      samples: samplesOf(records),
      reference,
      allowance: a,
      entries: n,
      totals: c,
    });
    faults.push(faultRecordOf(fault, result.checks));
    memory.push(...withPaired(records, result.paired));
    cache.push(c);
  }
  for (const [id, step, listener] of [
    ['reopen', 0, 0],
    ['fault.reopen-listener', 4_096, 1],
  ] as const) {
    const count = Math.floor(cycles / REOPEN_SAMPLE_EVERY) + 1;
    const first = BASE_HEAP + BACKING;
    const records = Array.from({ length: count }, (_, i) =>
      record(
        id,
        'enabled',
        'reopen',
        i,
        first + (i % 2) * 64 + i * step,
        first,
        { bytes: 0, entries: 0 },
        {
          listeners: 18 + i * listener,
          uncertaintyBytes: a,
        }
      )
    );
    memory.push(...records);
    const result = reopenChecksOf(records, cycles, a);
    if (id === 'reopen') checks.push(...result);
    else faults.push(faultRecordOf('reopen-listener', result));
  }
  for (const f of faults) checks.push(faultCheck(f));

  const order = new Map(requiredChecks(pairs).map((id, i) => [id, i]));
  checks.sort((x, y) => order.get(x.id)! - order.get(y.id)!);
  return {
    schema: REPORT_SCHEMA,
    version: REPORT_VERSION,
    run: {
      sourceRevision: '0123456',
      dirty: false,
      engine: 'chromium',
      browserVersion: BROWSER,
      instrumentation: 'calibration-page',
      fixture: 'synthetic-texts',
      fixtureDigest: fixtureDigestOf(LENGTH, n),
      seed: FIXTURE.seed,
      viewport: [FIXTURE.viewport[0], FIXTURE.viewport[1]] as [number, number],
      warmTexts: FIXTURE.warmTexts,
      textLength: LENGTH,
      keyLength: KEY_LENGTH,
      entries: n,
      limit: LIMIT,
      noiseSessions: 3,
      testPairs: pairs,
      cycles,
    },
    method: { id: CHARGE_METHOD.id, version: CHARGE_METHOD.version },
    allowance: {
      source: 'measured' as 'measured' | 'file' | 'none',
      bytes: a as number | null,
      maxNoiseBytes: allowance.maxNoiseBytes as number | null,
      enabledSessions: allowance.sessions.enabled,
      bypassedSessions: allowance.sessions.bypassed,
      digest: allowanceDigest(allowance) as string | null,
    },
    memory,
    cache,
    checks: checks.map(checkRecord),
    faults,
    outcome: overall(checks) as 'calibrated' | 'failed' | 'incomplete',
  };
}

export { ALLOWANCE_RULE };
