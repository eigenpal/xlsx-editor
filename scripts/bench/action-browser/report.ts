// The versioned report of the browser cache calibration, its validator, and the derivation of its
// checks from its own records. The runner derives its checks with the functions here and validates
// its own report before it prints it. A reader validates a saved report as untrusted data.
//
// The validator accepts only the listed fields, allowlisted identifiers, finite numbers or null,
// and bounded arrays. It refuses a run outside the caps (`CAPS`) before it builds any list from a
// number of the report. Each check must have a known id and one of the reasons of its id. A
// calibrated report must hold exactly the required checks, and every sample, read count and fault
// of the run. The validator then derives every check from the report's own memory and read
// records, with the same functions as the runner, and requires the same outcome, reason, actual
// and limit: a calibrated report whose numbers do not give its verdicts is refused.
//
// A report holds no text, path, stack trace, font name, workbook value, or user identity: the
// inputs are synthetic texts, named by a digest.

import {
  ALLOWANCE_KIND,
  ALLOWANCE_RULE,
  allowanceDigest,
  allowanceFor,
  CAPS,
  CHARGE_METHOD,
  FAILURE_CODES,
  FAULTS,
  fillChargeOf,
  FIXTURE,
  fixtureDigestOf,
  generationsOf,
  insertedAt,
  overall,
  ownerCharge,
  readsOf,
  REOPEN_SAMPLE_EVERY,
  STAGES,
  type Allowance,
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
  totalOf,
} from './derive.ts';
import { MAX_TEXT_LENGTH, MIN_TEXT_LENGTH } from './texts.ts';

export const REPORT_SCHEMA = 'xlsx-action-browser-calibration';
/** Version 2 keeps every reading: each stage, the shared releases and each reopen sample. */
export const REPORT_VERSION = 2;

/** The largest number of entries in one array of a report. */
export const MAX_RECORDS = 512;

/** The longest key of the calibration page above the text: `c`, a face id and a separator. */
const MAX_KEY_EXTRA = 66;

/** The identifier form of a case, check, reason or stage. */
const ID = /^[a-z0-9][a-z0-9.-]{0,79}$/;
const HEX = /^[0-9a-f]{7,64}$/;
const VERSION = /^[0-9]{1,4}(\.[0-9]{1,6}){0,3}$/;

/** The stage of a memory record: a session sample, or a sample of the reopen phase. */
export type RecordStage = SampleStage | 'reopen';

/** One memory reading of one session sample, with the charge of the page state at it. */
export interface MemoryRecord {
  readonly case: string;
  readonly mode: 'enabled' | 'bypassed';
  readonly stage: RecordStage;
  /** The ordinal of the sample within its case and stage: 0, or the reopen sample index. */
  readonly sample: number;
  readonly chargedBytes: number;
  readonly entries: number;
  readonly usedHeapBytes: number;
  readonly backingStorageBytes: number;
  /** The total above the first sample of the case: the baseline, or reopen sample 0. */
  readonly growthBytes: number;
  /** Growth above the paired reference at an ordered stage, else null. */
  readonly pairedGrowthBytes: number | null;
  readonly listeners: number;
  readonly windowListeners: number;
  readonly documentListeners: number;
  readonly nodes: number;
  readonly documents: number;
  /** Whether the watched shared entry is alive, at a shared release sample; else null. */
  readonly entryAlive: boolean | null;
  readonly peakProcessBytes: number;
  readonly uncertaintyBytes: number | null;
}

/** The read counts of the calibrated cache in one session, at its dispose sample. */
export interface CacheRecord {
  readonly case: string;
  readonly owner: 'advance-cache';
  readonly mode: 'enabled' | 'bypassed';
  readonly limit: number;
  readonly reads: number;
  readonly hits: number;
  readonly misses: number;
  readonly admitted: number;
  readonly bypassed: number;
  readonly producerCalls: number;
  readonly mismatches: number;
}

/** A check as the report holds it: a missing number is null. */
export interface CheckRecord {
  readonly id: string;
  readonly outcome: Check['outcome'];
  readonly reason: string;
  readonly actual: number | null;
  readonly limit: number | null;
}

export interface FaultRecord {
  readonly id: string;
  readonly detected: boolean;
  readonly reasons: readonly string[];
}

export interface Report {
  readonly schema: typeof REPORT_SCHEMA;
  readonly version: typeof REPORT_VERSION;
  readonly run: {
    readonly sourceRevision: string;
    readonly dirty: boolean;
    readonly engine: 'chromium';
    readonly browserVersion: string;
    readonly instrumentation: 'calibration-page';
    readonly fixture: 'synthetic-texts';
    readonly fixtureDigest: string;
    readonly seed: number;
    readonly viewport: readonly [number, number];
    readonly warmTexts: number;
    readonly textLength: number;
    /** The key length of the calibrated cache, or 0 when the run stopped before it was known. */
    readonly keyLength: number;
    readonly entries: number;
    readonly limit: number;
    readonly noiseSessions: number;
    readonly testPairs: number;
    readonly cycles: number;
  };
  readonly method: {
    readonly id: string;
    readonly version: number;
  };
  readonly allowance: {
    readonly source: 'measured' | 'file' | 'none';
    readonly bytes: number | null;
    readonly maxNoiseBytes: number | null;
    readonly enabledSessions: number;
    readonly bypassedSessions: number;
    readonly digest: string | null;
  };
  readonly memory: readonly MemoryRecord[];
  readonly cache: readonly CacheRecord[];
  readonly checks: readonly CheckRecord[];
  readonly faults: readonly FaultRecord[];
  readonly outcome: 'calibrated' | 'failed' | 'incomplete';
}

/** A check with a missing number turned into null, for JSON. */
export const checkRecord = (c: Check): CheckRecord => ({
  id: c.id,
  outcome: c.outcome,
  reason: c.reason,
  actual: Number.isFinite(c.actual) ? c.actual : null,
  limit: Number.isFinite(c.limit) ? c.limit : null,
});

// ---- The shape -----------------------------------------------------------------------------

type Rule =
  | 'id'
  | 'hex'
  | 'version'
  | 'boolean'
  | 'boolean?'
  | 'count'
  | 'count?'
  | 'number'
  | 'number?'
  | 'hex?'
  | readonly string[]
  | { readonly fields: Readonly<Record<string, Rule>> }
  | { readonly items: Rule; readonly max: number }
  | { readonly tuple: readonly Rule[] };

const RECORD_STAGES: readonly RecordStage[] = [...STAGES, 'shared-first', 'shared-last', 'reopen'];

const MEMORY: Rule = {
  fields: {
    case: 'id',
    mode: ['enabled', 'bypassed'],
    stage: RECORD_STAGES,
    sample: 'count',
    chargedBytes: 'count',
    entries: 'count',
    usedHeapBytes: 'count',
    backingStorageBytes: 'count',
    growthBytes: 'number',
    pairedGrowthBytes: 'number?',
    listeners: 'count',
    windowListeners: 'count',
    documentListeners: 'count',
    nodes: 'count',
    documents: 'count',
    entryAlive: 'boolean?',
    peakProcessBytes: 'count',
    uncertaintyBytes: 'count?',
  },
};

const CACHE: Rule = {
  fields: {
    case: 'id',
    owner: ['advance-cache'],
    mode: ['enabled', 'bypassed'],
    limit: 'count',
    reads: 'count',
    hits: 'count',
    misses: 'count',
    admitted: 'count',
    bypassed: 'count',
    producerCalls: 'count',
    mismatches: 'count',
  },
};

const REPORT: Rule = {
  fields: {
    schema: [REPORT_SCHEMA],
    version: [String(REPORT_VERSION)],
    run: {
      fields: {
        sourceRevision: 'hex',
        dirty: 'boolean',
        engine: ['chromium'],
        browserVersion: 'version',
        instrumentation: ['calibration-page'],
        fixture: ['synthetic-texts'],
        fixtureDigest: 'hex',
        seed: 'count',
        viewport: { tuple: ['count', 'count'] },
        warmTexts: 'count',
        textLength: 'count',
        keyLength: 'count',
        entries: 'count',
        limit: 'count',
        noiseSessions: 'count',
        testPairs: 'count',
        cycles: 'count',
      },
    },
    method: {
      fields: { id: [CHARGE_METHOD.id], version: 'count' },
    },
    allowance: {
      fields: {
        source: ['measured', 'file', 'none'],
        bytes: 'count?',
        maxNoiseBytes: 'count?',
        enabledSessions: 'count',
        bypassedSessions: 'count',
        digest: 'hex?',
      },
    },
    memory: { items: MEMORY, max: MAX_RECORDS },
    cache: { items: CACHE, max: MAX_RECORDS },
    checks: {
      items: {
        fields: {
          id: 'id',
          outcome: ['pass', 'fail', 'incomplete'],
          reason: 'id',
          actual: 'number?',
          limit: 'number?',
        },
      },
      max: MAX_RECORDS,
    },
    faults: {
      items: {
        fields: { id: 'id', detected: 'boolean', reasons: { items: 'id', max: 16 } },
      },
      max: 16,
    },
    outcome: ['calibrated', 'failed', 'incomplete'],
  },
};

const isList = (rule: Rule): rule is readonly string[] => Array.isArray(rule);

function validate(value: unknown, rule: Rule, at: string): void {
  const fail = (what: string): never => {
    throw new Error(`report: ${at} ${what}`);
  };
  if (isList(rule)) {
    const text = typeof value === 'number' ? String(value) : value;
    if (typeof text !== 'string' || !rule.includes(text)) fail('is not an allowed value');
    return;
  }
  if (typeof rule === 'string') {
    switch (rule) {
      case 'id':
        if (typeof value !== 'string' || !ID.test(value)) fail('is not an identifier');
        return;
      case 'hex':
      case 'hex?':
        if (rule === 'hex?' && value === null) return;
        if (typeof value !== 'string' || !HEX.test(value)) fail('is not a digest');
        return;
      case 'version':
        if (typeof value !== 'string' || !VERSION.test(value)) fail('is not a version');
        return;
      case 'boolean':
      case 'boolean?':
        if (rule === 'boolean?' && value === null) return;
        if (typeof value !== 'boolean') fail('is not a boolean');
        return;
      case 'count':
      case 'count?':
        if (rule === 'count?' && value === null) return;
        if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0)
          fail('is not a whole number');
        return;
      case 'number':
      case 'number?':
        if (rule === 'number?' && value === null) return;
        if (typeof value !== 'number' || !Number.isFinite(value)) fail('is not a finite number');
        return;
    }
  }
  if ('tuple' in rule) {
    if (!Array.isArray(value) || value.length !== rule.tuple.length) fail('has the wrong length');
    rule.tuple.forEach((r, i) => validate((value as unknown[])[i], r, `${at}[${i}]`));
    return;
  }
  if ('items' in rule) {
    if (!Array.isArray(value)) fail('is not a list');
    if ((value as unknown[]).length > rule.max) fail(`has more than ${rule.max} entries`);
    (value as unknown[]).forEach((v, i) => validate(v, rule.items, `${at}[${i}]`));
    return;
  }
  if (typeof value !== 'object' || value === null || Array.isArray(value)) fail('is not an object');
  const record = value as Record<string, unknown>;
  const fields = (rule as { readonly fields: Readonly<Record<string, Rule>> }).fields;
  for (const key of Object.keys(record))
    if (!Object.hasOwn(fields, key)) fail(`has an unknown field`);
  for (const [key, r] of Object.entries(fields)) {
    if (!Object.hasOwn(record, key)) fail(`has no ${key}`);
    validate(record[key], r, `${at}.${key}`);
  }
}

// ---- The check ids and their reasons -------------------------------------------------------

/** The reasons that a check may give for each outcome. */
interface Reasons {
  readonly pass: readonly string[];
  readonly fail: readonly string[];
  readonly incomplete: readonly string[];
}
const reasons = (pass: string[], fail: string[] = [], incomplete: string[] = []): Reasons => ({
  pass,
  fail,
  incomplete,
});

const STAGE_CHARGE = reasons(
  ['within-allowance'],
  ['uncharged-growth'],
  ['overcharged', 'missing-sample']
);
const LEVEL = reasons(['levelled-off'], ['still-growing'], ['missing-sample']);
const RELEASE_CHARGE = reasons(['released'], ['charge-after-release']);
const ADVANCE = reasons(['equal'], ['wrong-advance']);

/** The checks of one pair, after its `pair<n>.` prefix. */
const PAIR_CHECKS: Readonly<Record<string, Reasons>> = {
  'fill.charge': STAGE_CHARGE,
  'repeat.charge': STAGE_CHARGE,
  'change.charge': STAGE_CHARGE,
  'evict.charge': STAGE_CHARGE,
  'evict-again.charge': STAGE_CHARGE,
  'invalidate.charge': STAGE_CHARGE,
  'repeat.level': LEVEL,
  'evict.level': LEVEL,
  'dispose.charge': RELEASE_CHARGE,
  'dispose.memory': reasons(['released'], ['retained-after-release'], ['missing-sample']),
  'dispose.listeners': reasons(['released'], ['listener-retained'], ['missing-sample']),
  'repeat.hits': reasons(['hits'], ['missing-hits']),
  'reads.answers': reasons(['equal'], ['hit-differs']),
  'shared.first-release': reasons(['still-held'], ['released-too-early']),
  'shared.last-release': reasons(['released'], ['retained-after-release']),
  'shared.entry': reasons([], [], ['no-watched-entry']),
  'same-work': reasons(['equal'], ['work-differs']),
  'model.generations': reasons([], [], ['model-mismatch']),
};

/** The checks of each face of the measurer check, after `measurer.<face>.`. */
const MEASURER_CHECKS: Readonly<Record<string, Reasons>> = {
  cold: ADVANCE,
  reused: ADVANCE,
  reverse: ADVANCE,
  'after-eviction': ADVANCE,
  hit: reasons(['same-array'], ['no-hit']),
  kept: reasons(['same-array'], ['evicted-early']),
  evicted: reasons(['new-array'], ['not-evicted']),
  control: reasons(['detected'], ['insensitive']),
};

const OTHER_CHECKS: Readonly<Record<string, Reasons>> = {
  'session.reload-guard': reasons(['detected'], [...FAILURE_CODES, 'insensitive']),
  'noise.paired': reasons(['within-allowance'], [], ['noise-above-allowance']),
  allowance: reasons([], [], ['noise-too-high']),
  'reopen.charge': RELEASE_CHARGE,
  'reopen.memory': reasons(['levelled-off'], ['still-growing']),
  'reopen.trend': reasons(['levelled-off'], ['still-growing']),
  'reopen.listeners': reasons(['released'], ['listener-retained']),
  'reopen.samples': reasons([], [], ['missing-sample']),
  'run.stopped': reasons([], [], [...FAILURE_CODES]),
  'run.cleanup': reasons([], [], ['cleanup-failed']),
  ...Object.fromEntries(
    Object.keys(FAULTS).map((f) => [`fault.${f}`, reasons(['detected'], [], ['insensitive'])])
  ),
};

/** Every reason that a failed check of a fault session can give: a fault record's reasons. */
const FAULT_REASONS = new Set(
  [...Object.values(PAIR_CHECKS), ...Object.values(OTHER_CHECKS)].flatMap((r) => r.fail)
);

/** The reasons of a check id in a run of `testPairs` pairs, or null for an unknown id. */
function reasonsOf(id: string, testPairs: number): Reasons | null {
  const pair = /^pair([1-9])\.(.+)$/.exec(id);
  if (pair) {
    if (Number(pair[1]) > testPairs || !Object.hasOwn(PAIR_CHECKS, pair[2]!)) return null;
    return PAIR_CHECKS[pair[2]!]!;
  }
  const measurer = /^measurer\.(sans|mono)\.(.+)$/.exec(id);
  if (measurer)
    return Object.hasOwn(MEASURER_CHECKS, measurer[2]!) ? MEASURER_CHECKS[measurer[2]!]! : null;
  return Object.hasOwn(OTHER_CHECKS, id) ? OTHER_CHECKS[id]! : null;
}

/** Throws unless `testPairs` is within the caps: no list is built from a number outside them. */
function boundedPairs(testPairs: number): number {
  if (
    !Number.isSafeInteger(testPairs) ||
    testPairs < CAPS.testPairs.min ||
    testPairs > CAPS.testPairs.max
  )
    throw new Error(
      `report: run.testPairs is outside ${CAPS.testPairs.min} to ${CAPS.testPairs.max}`
    );
  return testPairs;
}

/** The checks that a calibrated report holds, exactly, by the run's pairs. */
export function requiredChecks(testPairs: number): string[] {
  const pairs = boundedPairs(testPairs);
  const ids = ['session.reload-guard', 'noise.paired'];
  for (const face of ['sans', 'mono'])
    for (const c of Object.keys(MEASURER_CHECKS)) ids.push(`measurer.${face}.${c}`);
  for (let pair = 1; pair <= pairs; pair += 1)
    for (const c of Object.keys(PAIR_CHECKS))
      if (c !== 'shared.entry' && c !== 'model.generations') ids.push(`pair${pair}.${c}`);
  for (const c of ['charge', 'memory', 'trend', 'listeners']) ids.push(`reopen.${c}`);
  for (const fault of Object.keys(FAULTS)) ids.push(`fault.${fault}`);
  return ids;
}

// ---- The cases of a run ----------------------------------------------------------------------

type CaseKind =
  | { readonly kind: 'staged'; readonly mode: 'enabled' | 'bypassed'; readonly shared: boolean }
  | { readonly kind: 'reopen' };

/** The staged fault cases, and the reopen fault case. */
const STAGED_FAULTS = ['uncharged-buffer', 'pinned-listener'] as const;
const REOPEN_CASES = ['reopen', 'fault.reopen-listener'] as const;

function caseKind(id: string, testPairs: number): CaseKind | null {
  const pair = /^pair([1-9])\.(enabled|bypassed)$/.exec(id);
  if (pair && Number(pair[1]) <= testPairs) {
    const mode = pair[2] as 'enabled' | 'bypassed';
    return { kind: 'staged', mode, shared: mode === 'enabled' };
  }
  if ((STAGED_FAULTS as readonly string[]).some((f) => id === `fault.${f}`))
    return { kind: 'staged', mode: 'enabled', shared: true };
  if ((REOPEN_CASES as readonly string[]).includes(id)) return { kind: 'reopen' };
  return null;
}

/** The stages and the samples that a case holds in a complete report. */
function expectedSamples(kind: CaseKind, cycles: number): { stage: RecordStage; sample: number }[] {
  if (kind.kind === 'reopen')
    return Array.from({ length: Math.floor(cycles / REOPEN_SAMPLE_EVERY) + 1 }, (_, i) => ({
      stage: 'reopen' as const,
      sample: i,
    }));
  const stages: RecordStage[] = [
    ...STAGES,
    ...(kind.shared ? (['shared-first', 'shared-last'] as const) : []),
  ];
  return stages.map((stage) => ({ stage, sample: 0 }));
}

/** The cache record cases of a complete report. */
function expectedCacheCases(testPairs: number): { case: string; mode: 'enabled' | 'bypassed' }[] {
  const out: { case: string; mode: 'enabled' | 'bypassed' }[] = [];
  for (let p = 1; p <= testPairs; p += 1)
    out.push(
      { case: `pair${p}.enabled`, mode: 'enabled' },
      { case: `pair${p}.bypassed`, mode: 'bypassed' }
    );
  for (const f of STAGED_FAULTS) out.push({ case: `fault.${f}`, mode: 'enabled' });
  return out;
}

// ---- The rules of a report -------------------------------------------------------------------

/** The frozen allowance that a report names, rebuilt from its fields, for its digest. */
function allowanceOfReport(report: Report): Allowance | null {
  const { run, allowance } = report;
  if (allowance.bytes === null || allowance.maxNoiseBytes === null || run.keyLength === 0)
    return null;
  const workload = {
    textLength: run.textLength,
    entries: run.entries,
    limit: run.limit,
    keyLength: run.keyLength,
  };
  return {
    kind: ALLOWANCE_KIND,
    method: { id: CHARGE_METHOD.id, version: CHARGE_METHOD.version },
    rule: ALLOWANCE_RULE,
    browserVersion: run.browserVersion,
    workload,
    allowanceBytes: allowance.bytes,
    maxNoiseBytes: allowance.maxNoiseBytes,
    sessions: { enabled: allowance.enabledSessions, bypassed: allowance.bypassedSessions },
    fillChargeBytes: fillChargeOf(workload),
  };
}

/** The run's fixed workload and caps, before any list is built from its numbers. */
function runBounds(report: Report): void {
  const fail = (what: string): never => {
    throw new Error(`report: ${what}`);
  };
  const { run, method, allowance } = report;
  const within = (name: string, v: number, r: { min: number; max: number }) => {
    if (v < r.min || v > r.max) fail(`run.${name} is outside ${r.min} to ${r.max}`);
  };
  boundedPairs(run.testPairs);
  within('cycles', run.cycles, CAPS.cycles);
  if (run.cycles % REOPEN_SAMPLE_EVERY !== 0)
    fail(`run.cycles is not a multiple of ${REOPEN_SAMPLE_EVERY}`);
  within('entries', run.entries, CAPS.entries);
  within('limit', run.limit, CAPS.limit);
  within('textLength', run.textLength, { min: MIN_TEXT_LENGTH, max: MAX_TEXT_LENGTH });
  if (run.keyLength !== 0)
    within('keyLength', run.keyLength, {
      min: run.textLength + 3,
      max: run.textLength + MAX_KEY_EXTRA,
    });
  if (run.seed !== FIXTURE.seed) fail('run.seed is not the seed of the fixture');
  if (run.warmTexts !== FIXTURE.warmTexts) fail('run.warmTexts is not the warmup of the fixture');
  if (run.viewport[0] !== FIXTURE.viewport[0] || run.viewport[1] !== FIXTURE.viewport[1])
    fail('run.viewport is not the viewport of the fixture');
  if (run.fixtureDigest !== fixtureDigestOf(run.textLength, run.entries))
    fail('run.fixtureDigest is not the digest of its fixture');
  if (method.version !== CHARGE_METHOD.version) fail('method.version is not this charge method');

  if (allowance.source === 'none') {
    if (
      allowance.bytes !== null ||
      allowance.maxNoiseBytes !== null ||
      allowance.digest !== null ||
      allowance.enabledSessions !== 0 ||
      allowance.bypassedSessions !== 0
    )
      fail('allowance has values with no source');
  } else {
    if (allowance.bytes === null || allowance.maxNoiseBytes === null || allowance.digest === null)
      fail('allowance has a source but no value');
    const sessions = [allowance.enabledSessions, allowance.bypassedSessions];
    if (sessions.some((n) => n < ALLOWANCE_RULE.minSessions || n > ALLOWANCE_RULE.maxSessions))
      fail('the allowance has a session count outside the rule');
    if (allowance.bytes !== allowanceFor(allowance.maxNoiseBytes!))
      fail('allowance.bytes is not what the rule gives for its noise');
    if (allowance.bytes! > ALLOWANCE_RULE.maxAllowanceBytes)
      fail('allowance.bytes is above the cap of the rule');
    const frozen = allowanceOfReport(report);
    if (frozen) {
      if (allowance.bytes! > ALLOWANCE_RULE.maxFillFraction * frozen.fillChargeBytes)
        fail('allowance.bytes is above the part of the fill charge that the rule allows');
      if (allowance.digest !== allowanceDigest(frozen))
        fail('allowance.digest is not the digest of its allowance');
    }
  }
  if (allowance.source === 'measured') {
    within('noiseSessions', run.noiseSessions, CAPS.noiseSessions);
    if (
      allowance.enabledSessions !== run.noiseSessions ||
      allowance.bypassedSessions !== run.noiseSessions
    )
      fail('the allowance sessions differ from the noise phase');
  } else if (run.noiseSessions !== 0) fail('run.noiseSessions is set with no measured allowance');
}

/** The read counts of a cache record must add up, whatever the outcome. */
function cacheArithmetic(c: CacheRecord, at: string): void {
  const fail = (what: string): never => {
    throw new Error(`report: ${at} ${what}`);
  };
  if (c.reads !== c.hits + c.misses + c.bypassed) fail('reads are not hits, misses and bypasses');
  if (c.producerCalls !== c.reads) fail('producer calls differ from reads');
  if (c.admitted > c.misses) fail('admits more than its misses');
  if (c.mismatches > c.hits) fail('has more mismatches than hits');
  if (c.mode === 'bypassed' && c.hits + c.misses + c.admitted + c.mismatches > 0)
    fail('is bypassed but used its cache');
  if (c.mode === 'enabled' && c.bypassed > 0) fail('is enabled but bypassed reads');
}

const sampleKey = (m: { case: string; stage: string; sample: number }) =>
  `${m.case}|${m.stage}|${m.sample}`;

/** The rules that a schema cannot express, for every report. */
function semantics(report: Report): void {
  const fail = (what: string): never => {
    throw new Error(`report: ${what}`);
  };
  runBounds(report);
  const { run, allowance } = report;

  // Each check: a known id, once, with a reason of its id and outcome.
  const ids = new Set<string>();
  report.checks.forEach((c, i) => {
    if (ids.has(c.id)) fail('checks has a repeated id');
    ids.add(c.id);
    const r = reasonsOf(c.id, run.testPairs);
    if (!r) fail(`checks[${i}] has an unknown id`);
    if (!r![c.outcome].includes(c.reason))
      fail(`checks[${i}] has a reason that its id never gives`);
  });
  const recomputed = overall(
    report.checks.map((c) => ({
      ...c,
      actual: c.actual ?? Number.NaN,
      limit: c.limit ?? Number.NaN,
    }))
  );
  if (report.outcome !== recomputed) fail(`outcome is not the outcome of its checks`);

  // Each fault: known, once, with reasons that a failed check can give, and its own check.
  const faultIds = new Set<string>();
  for (const f of report.faults) {
    if (!Object.hasOwn(FAULTS, f.id)) fail('faults has an unknown fault');
    if (faultIds.has(f.id)) fail('faults has a repeated id');
    faultIds.add(f.id);
    if (new Set(f.reasons).size !== f.reasons.length) fail(`fault ${f.id} repeats a reason`);
    if (f.reasons.some((r) => !FAULT_REASONS.has(r))) fail(`fault ${f.id} has an unknown reason`);
    const own = report.checks.find((c) => c.id === `fault.${f.id}`);
    if (own && (own.outcome === 'pass') !== f.detected)
      fail(`check fault.${f.id} disagrees with its fault`);
  }

  // Each read record: a known case of the run, once, that adds up.
  const reads = new Set<string>();
  report.cache.forEach((c, i) => {
    const kind = caseKind(c.case, run.testPairs);
    if (!kind || kind.kind !== 'staged' || kind.mode !== c.mode)
      fail(`cache[${i}] is not a case of the run`);
    if (reads.has(c.case)) fail('cache has a repeated case');
    reads.add(c.case);
    if (c.limit !== run.limit) fail(`cache[${i}] has another limit than the run`);
    cacheArithmetic(c, `cache[${i}]`);
  });

  // Each memory record: a known sample of a known case, once, whose growth is its own reading
  // above the first sample of its case.
  const samples = new Map<string, MemoryRecord>();
  report.memory.forEach((m, i) => {
    const kind = caseKind(m.case, run.testPairs);
    if (!kind) fail(`memory[${i}] is not a case of the run`);
    if (kind!.kind === 'staged' ? kind!.mode !== m.mode : m.mode !== 'enabled')
      fail(`memory[${i}] has another setting than its case`);
    if (
      !expectedSamples(kind!, run.cycles).some((e) => e.stage === m.stage && e.sample === m.sample)
    )
      fail(`memory[${i}] is not a sample of its case`);
    const key = sampleKey(m);
    if (samples.has(key)) fail('memory has a repeated sample');
    samples.set(key, m);
    const shared = m.stage === 'shared-first' || m.stage === 'shared-last';
    if (!shared && m.entryAlive !== null)
      fail(`memory[${i}] has an entry state outside a shared release`);
    if (m.mode === 'bypassed' && (m.chargedBytes !== 0 || m.entries !== 0))
      fail(`memory[${i}] is bypassed but has a charge`);
    if ((m.mode === 'bypassed' || shared || m.stage === 'reopen') && m.pairedGrowthBytes !== null)
      fail(`memory[${i}] has a paired growth with no pair`);
    // A real reading always sees the page: a heap, its nodes, its document and the process.
    if (m.usedHeapBytes === 0 || m.nodes === 0 || m.documents === 0 || m.peakProcessBytes === 0)
      fail(`memory[${i}] has a reading with no heap, node, document or process`);
    if (m.uncertaintyBytes !== allowance.bytes)
      fail(`memory[${i}] has another uncertainty than the allowance`);
  });
  for (const m of report.memory) {
    const first = samples.get(
      sampleKey({ case: m.case, stage: m.stage === 'reopen' ? 'reopen' : 'baseline', sample: 0 })
    );
    if (!first) fail(`memory has no first sample of ${m.case}`);
    if (m.growthBytes !== totalOf(m) - totalOf(first!))
      fail(`a sample of ${m.case} has a growth that its reading does not give`);
    if (m.peakProcessBytes !== first!.peakProcessBytes)
      fail(`the samples of ${m.case} differ in their process peak`);
  }

  if (report.outcome === 'calibrated') calibrated(report, samples);
}

/** A calibrated report: complete, and every check follows from its records. */
function calibrated(report: Report, samples: ReadonlyMap<string, MemoryRecord>): void {
  const fail = (what: string): never => {
    throw new Error(`report: ${what}`);
  };
  const { run, allowance } = report;
  const required = requiredChecks(run.testPairs);
  const byId = new Map(report.checks.map((c) => [c.id, c]));
  for (const id of required) if (!byId.has(id)) fail(`a calibrated report has no check ${id}`);
  if (report.checks.length !== required.length)
    fail('a calibrated report has a check that is not required');
  if (allowance.source === 'none' || allowance.bytes === null)
    fail('a calibrated report has no allowance');
  if (run.keyLength === 0) fail('a calibrated report has no key length');
  for (const fault of Object.keys(FAULTS))
    if (!report.faults.some((f) => f.id === fault && f.detected))
      fail(`a calibrated report has no detected fault ${fault}`);
  if (report.faults.length !== Object.keys(FAULTS).length)
    fail('a calibrated report has another fault');
  const a = allowance.bytes!;
  const n = run.entries;

  // Every sample of every case, and nothing else.
  const cases: { id: string; kind: CaseKind }[] = [];
  for (let p = 1; p <= run.testPairs; p += 1)
    for (const mode of ['enabled', 'bypassed'] as const)
      cases.push({ id: `pair${p}.${mode}`, kind: caseKind(`pair${p}.${mode}`, run.testPairs)! });
  for (const f of STAGED_FAULTS)
    cases.push({ id: `fault.${f}`, kind: caseKind(`fault.${f}`, run.testPairs)! });
  for (const id of REOPEN_CASES) cases.push({ id, kind: { kind: 'reopen' } });
  let expectedCount = 0;
  const sessionOf = new Map<string, Map<SampleStage, MemoryRecord>>();
  for (const c of cases) {
    const session = new Map<SampleStage, MemoryRecord>();
    for (const e of expectedSamples(c.kind, run.cycles)) {
      expectedCount += 1;
      const m = samples.get(sampleKey({ case: c.id, stage: e.stage, sample: e.sample }));
      if (!m) fail(`a calibrated report has no ${e.stage} sample ${e.sample} of ${c.id}`);
      if (e.stage !== 'reopen') session.set(e.stage, m!);
      // The charge of each sample is the charge of the one owner that the runner made live.
      const inserted =
        c.kind.kind === 'staged' && c.kind.mode === 'enabled' && e.stage !== 'reopen'
          ? insertedAt(e.stage, n, run.limit)
          : null;
      const charge =
        inserted === null ? 0 : ownerCharge(inserted, run.limit, run.textLength, run.keyLength);
      const { young, old } =
        inserted === null ? { young: 0, old: 0 } : generationsOf(inserted, run.limit);
      if (m!.chargedBytes !== charge || m!.entries !== young + old)
        fail(`the ${e.stage} sample of ${c.id} has another charge than its owner`);
    }
    sessionOf.set(c.id, session);
  }
  if (report.memory.length !== expectedCount) fail('a calibrated report has another sample');

  // The read counts of every session, which the run fixes.
  const expectedReads = readsOf(n, run.limit);
  const cacheOf = new Map(report.cache.map((c) => [c.case, c]));
  const cacheCases = expectedCacheCases(run.testPairs);
  if (report.cache.length !== cacheCases.length)
    fail('a calibrated report has another read record');
  for (const e of cacheCases) {
    const c = cacheOf.get(e.case);
    if (!c) fail(`a calibrated report has no reads of ${e.case}`);
    if (c!.reads !== expectedReads.reads)
      fail(`${e.case} made another number of reads than the run`);
    if (e.mode === 'enabled') {
      if (c!.hits !== expectedReads.hits || c!.admitted !== c!.misses || c!.mismatches !== 0)
        fail(`${e.case} did not admit, hit, or answer as the run reads`);
    } else if (c!.bypassed !== c!.reads) fail(`${e.case} did not bypass each read`);
  }

  // Every check again, from the records.
  const derived: Check[] = [];
  const expectPaired = (id: string, paired: Growth) => {
    for (const stage of STAGES)
      if (sessionOf.get(id)!.get(stage)!.pairedGrowthBytes !== paired[stage])
        fail(`the ${stage} sample of ${id} has a paired growth that its pair does not give`);
  };
  const enabledGrowths: Growth[] = [];
  const bypassedGrowths: Growth[] = [];
  for (let p = 1; p <= run.testPairs; p += 1) {
    const enabled = sessionOf.get(`pair${p}.enabled`)!;
    const bypassed = sessionOf.get(`pair${p}.bypassed`)!;
    const c = cacheOf.get(`pair${p}.enabled`)!;
    const result = stagedChecks({
      samples: enabled,
      reference: growthOf(bypassed),
      allowance: a,
      entries: n,
      totals: { hits: c.hits, mismatches: c.mismatches },
    });
    expectPaired(`pair${p}.enabled`, result.paired);
    derived.push(
      ...result.checks.map((x) => ({ ...x, id: `pair${p}.${x.id}` })),
      sameWorkCheck(
        `pair${p}.same-work`,
        c.producerCalls,
        cacheOf.get(`pair${p}.bypassed`)!.producerCalls
      )
    );
    enabledGrowths.push(growthOf(enabled));
    bypassedGrowths.push(growthOf(bypassed));
  }
  derived.push(noiseCheck(enabledGrowths, bypassedGrowths, a));
  const reference = meanGrowthOf(bypassedGrowths);
  const faults: FaultRecord[] = [];
  for (const f of STAGED_FAULTS) {
    const c = cacheOf.get(`fault.${f}`)!;
    const result = stagedChecks({
      samples: sessionOf.get(`fault.${f}`)!,
      reference,
      allowance: a,
      entries: n,
      totals: { hits: c.hits, mismatches: c.mismatches },
    });
    expectPaired(`fault.${f}`, result.paired);
    faults.push(faultRecordOf(f, result.checks));
  }
  const reopen = (id: string) =>
    Array.from({ length: Math.floor(run.cycles / REOPEN_SAMPLE_EVERY) + 1 }, (_, i) =>
      samples.get(sampleKey({ case: id, stage: 'reopen', sample: i }))!
    );
  derived.push(...reopenChecksOf(reopen('reopen'), run.cycles, a));
  faults.push(
    faultRecordOf('reopen-listener', reopenChecksOf(reopen('fault.reopen-listener'), run.cycles, a))
  );
  for (const f of faults) {
    const recorded = report.faults.find((r) => r.id === f.id)!;
    if (recorded.detected !== f.detected || recorded.reasons.join(',') !== f.reasons.join(','))
      fail(`fault ${f.id} is not what its samples give`);
    derived.push(faultCheck(f));
  }
  for (const d of derived) {
    const want = checkRecord(d);
    const got = byId.get(d.id);
    if (
      !got ||
      got.outcome !== want.outcome ||
      got.reason !== want.reason ||
      got.actual !== want.actual ||
      got.limit !== want.limit
    )
      fail(`check ${d.id} is not what its records give`);
  }
  // The checks that no record holds the input of: each passed, with its fixed numbers.
  for (const c of report.checks) {
    const fixed = c.id.startsWith('measurer.') || c.id === 'session.reload-guard';
    if (!fixed) continue;
    const zero = /\.(cold|reused|reverse|after-eviction)$/.test(c.id);
    if (c.actual !== (zero ? 0 : 1) || c.limit !== (zero ? 0 : 1))
      fail(`check ${c.id} has other numbers than its pass`);
  }
}

/** Validates a report from untrusted JSON, and returns it typed, or throws with the reason. */
export function validateReport(value: unknown): Report {
  validate(value, REPORT, 'report');
  if ((value as { version: unknown }).version !== REPORT_VERSION)
    throw new Error('report: report.version is not the number of this version');
  semantics(value as Report);
  return value as Report;
}
