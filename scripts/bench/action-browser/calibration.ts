// The pure part of the browser cache calibration: the versioned charge method of the advance
// cache, the frozen noise allowance, the verdict of each stage, and the checks of a report. It has
// no DOM and no browser, so `calibration.test.ts` runs every verdict on synthetic readings,
// including each injected fault, at its exact boundary.
//
// The contract is `openspec/changes/workbook-action-performance/diagnostics.md`, "Calibrate
// browser memory": a charge estimates the cost of retaining an entry, the allowance comes from
// repeated sessions with the same cache setting and is frozen before the paired comparison, and
// growth above the charge plus the allowance fails. An insensitive control, unbounded variance or a
// missing sample leaves the calibration incomplete. Nothing here raises an allowance to pass.

import { createHash } from 'node:crypto';

/** One cache setting of a session. */
export type CacheMode = 'enabled' | 'bypassed';

/** The ordered stages of one calibration session. */
export const STAGES = [
  'baseline',
  'fill',
  'repeat',
  'change',
  'evict',
  'evict-again',
  'invalidate',
  'dispose',
] as const;
export type Stage = (typeof STAGES)[number];

/**
 * The charge method of an `AdvanceCache<Float64Array>` entry, version 1, for a browser engine
 * whose heap compresses pointers to 4 bytes. Each constant comes from paired, equally warmed
 * sessions on synthetic texts of several lengths, before and after eviction:
 *
 * - `entryObjectBytes`: the typed array, its buffer object and the entry's own references: the
 *   paired used heap of each entry, less the key and the map slots, at every text length.
 * - The key is one flat string: a 12-byte header and one byte for each character, rounded up to 4
 *   bytes. The engine stores equal string keys once, so a key equal to another holder's key
 *   shares its storage, and it adds to this cache only when the other holder drops it. The
 *   calibration page gives its keys their own content (`calibratedKey`), so each key belongs to
 *   the calibrated cache alone, and this charge applies from the admission.
 * - A payload of more than 64 bytes lives in array buffer storage, 8 bytes for each character. A
 *   payload of 64 bytes or less lives on the heap with an 8-byte header.
 * - A `Map` holds 3 slots for each entry of its capacity and 1 slot for each 2 entries, plus a
 *   header. Its capacity doubles from 4 when it is full, and it never shrinks without deletions.
 */
export const CHARGE_METHOD = Object.freeze({
  id: 'advance-cache-entry',
  version: 1,
  profile: Object.freeze({ engine: 'chromium', slotBytes: 4 }),
  entryObjectBytes: 112,
  stringHeaderBytes: 12,
  stringAlignment: 4,
  onHeapPayloadLimit: 64,
  onHeapHeaderBytes: 8,
  mapHeaderSlots: 5,
  mapObjectBytes: 16,
  minMapCapacity: 4,
});

/** The bytes of one payload of `length` advances. */
export function payloadBytes(length: number): number {
  const bytes = 8 * length;
  return bytes <= CHARGE_METHOD.onHeapPayloadLimit
    ? bytes + CHARGE_METHOD.onHeapHeaderBytes
    : bytes;
}

/** The bytes of one flat one-byte key string of `keyLength` characters. */
export function keyBytes(keyLength: number): number {
  const a = CHARGE_METHOD.stringAlignment;
  return Math.ceil((CHARGE_METHOD.stringHeaderBytes + keyLength) / a) * a;
}

/**
 * The charge of one entry, without its map slots: a text of `length` characters under a key of
 * `keyLength` characters.
 */
export const entryBytes = (length: number, keyLength: number): number =>
  CHARGE_METHOD.entryObjectBytes + keyBytes(keyLength) + payloadBytes(length);

/** The capacity of a `Map` that holds `count` entries after insertions only. */
export function mapCapacity(count: number): number {
  let capacity = CHARGE_METHOD.minMapCapacity;
  while (capacity < count) capacity *= 2;
  return capacity;
}

/** The charge of a `Map` container that holds `count` entries after insertions only. */
export function mapBytes(count: number): number {
  const capacity = mapCapacity(count);
  const slots = CHARGE_METHOD.mapHeaderSlots + capacity / 2 + capacity * 3;
  return slots * CHARGE_METHOD.profile.slotBytes + CHARGE_METHOD.mapObjectBytes;
}

/**
 * The generations of an `AdvanceCache` after `inserted` insertions of new keys and no hit in the
 * old generation: the young map fills to half the limit, then becomes the old map. The runner
 * checks the sum against the size that the real cache reports.
 */
export function generationsOf(inserted: number, limit: number): { young: number; old: number } {
  const generation = Math.max(1, Math.floor(limit / 2));
  if (inserted <= generation) return { young: inserted, old: 0 };
  return { young: ((inserted - 1) % generation) + 1, old: generation };
}

/**
 * The charge of one live owner: its entries and its two maps. The old map keeps the capacity that
 * it had as the young map, when it held a full generation.
 */
export function ownerCharge(
  inserted: number,
  limit: number,
  length: number,
  keyLength: number
): number {
  const { young, old } = generationsOf(inserted, limit);
  const generation = Math.max(1, Math.floor(limit / 2));
  const oldMap = old === 0 ? mapBytes(0) : mapBytes(generation);
  return (young + old) * entryBytes(length, keyLength) + mapBytes(young) + oldMap;
}

/** The key length of the calibration page: `c`, the face id, a separator and the text. */
export const calibratedKeyLength = (faceId: string, length: number): number =>
  1 + faceId.length + 1 + length;

/** The reopen cycles between two memory samples. A run takes whole multiples of it. */
export const REOPEN_SAMPLE_EVERY = 10;

/**
 * The hard caps of a run. The runner refuses options outside them, and the report validator
 * refuses a report outside them before it builds any list from its numbers.
 */
export const CAPS = Object.freeze({
  entries: Object.freeze({ min: 500, max: 9_000 }),
  noiseSessions: Object.freeze({ min: 3, max: 8 }),
  testPairs: Object.freeze({ min: 2, max: 6 }),
  cycles: Object.freeze({ min: 100, max: 300 }),
  /** The measurer's cache limit, read from its source. */
  limit: Object.freeze({ min: 2, max: 1_000_000 }),
});

/** The fixed workload of every run: seeds, warm texts, viewport and read counts. */
export const FIXTURE = Object.freeze({
  /** The seeds of the synthetic text sets: calibration, warmup and the measurer check. */
  seed: 7,
  warmSeed: 99,
  checkSeed: 11,
  warmTexts: 3_000,
  viewport: Object.freeze([800, 600] as const),
  /** The texts that two readers share in the shared entry check. */
  sharedReads: 500,
  /** The reads of each reopen cycle. */
  reopenReads: 200,
});

const sha256 = (value: unknown): string =>
  createHash('sha256').update(JSON.stringify(value)).digest('hex');

/** The digest of the synthetic fixture of a run. */
export const fixtureDigestOf = (length: number, entries: number): string =>
  sha256({
    SEED: FIXTURE.seed,
    WARM_SEED: FIXTURE.warmSeed,
    CHECK_SEED: FIXTURE.checkSeed,
    length,
    entries,
  });

/** The digest of a frozen allowance, over all of its fields in their fixed order. */
export const allowanceDigest = (a: Allowance): string => sha256(a);

/** The stages of a session sample: the ordered stages, then the shared entry releases. */
export type SampleStage = Stage | 'shared-first' | 'shared-last';

/**
 * The insertions of the one live owner at each sample of an enabled session, or null when no
 * owner lives. The runner reads in this order (`run.ts`, `stagedSession`): fill `n` texts,
 * repeat them twice, change to `n` new texts, evict with `limit` more, evict again with a half
 * generation, release and refill another owner with `n / 2`, release it, then share an owner of
 * `FIXTURE.sharedReads` texts and release each reference.
 */
export function insertedAt(stage: SampleStage, entries: number, limit: number): number | null {
  const generation = Math.floor(limit / 2);
  switch (stage) {
    case 'baseline':
      return 0;
    case 'fill':
    case 'repeat':
      return entries;
    case 'change':
      return 2 * entries;
    case 'evict':
      return 2 * entries + limit;
    case 'evict-again':
      return 2 * entries + limit + generation;
    case 'invalidate':
      return Math.floor(entries / 2);
    case 'shared-first':
      return FIXTURE.sharedReads;
    case 'dispose':
    case 'shared-last':
      return null;
  }
}

/** The reads of one session up to its dispose sample, and the hits of an enabled one. */
export function readsOf(entries: number, limit: number): { reads: number; hits: number } {
  const reads =
    entries + 2 * entries + entries + limit + Math.floor(limit / 2) + Math.floor(entries / 2);
  return { reads, hits: 2 * entries };
}

/** The frozen settings of the noise allowance. They never change to make a check pass. */
export const ALLOWANCE_RULE = Object.freeze({
  /** The allowance is this multiple of the largest same-setting difference. */
  factor: 2,
  /**
   * The smallest allowance, in bytes. Sessions that are not warmed the same way differ by their
   * compiled code and feedback, so a smaller allowance would test the warmup, not the cache.
   */
  floorBytes: 16 * 1024,
  /** The fewest and the most sessions of each setting in the noise phase. */
  minSessions: CAPS.noiseSessions.min,
  maxSessions: CAPS.noiseSessions.max,
  /** An allowance above this part of the fill charge hides the expected difference. */
  maxFillFraction: 0.25,
  /** The largest allowance at any workload, in bytes. */
  maxAllowanceBytes: 1024 * 1024,
});

/** The allowance of the rule for a largest same-setting difference of `noise` bytes. */
export const allowanceFor = (noise: number): number =>
  Math.max(ALLOWANCE_RULE.floorBytes, Math.ceil(ALLOWANCE_RULE.factor * noise));

/** The workload that an allowance belongs to. Another workload measures its own noise. */
export interface AllowanceWorkload {
  readonly textLength: number;
  readonly entries: number;
  readonly limit: number;
  readonly keyLength: number;
}

/** The fill charge of a workload: the entries of the fill stage in one owner. */
export const fillChargeOf = (w: AllowanceWorkload): number =>
  ownerCharge(w.entries, w.limit, w.textLength, w.keyLength);

export const ALLOWANCE_KIND = 'cache-calibration-allowance';

/**
 * A frozen allowance: its value, the evidence that produced it, and everything it is bound to: the
 * charge method, the rule, the browser version and the workload.
 */
export interface Allowance {
  readonly kind: typeof ALLOWANCE_KIND;
  readonly method: { readonly id: string; readonly version: number };
  readonly rule: typeof ALLOWANCE_RULE;
  readonly browserVersion: string;
  readonly workload: AllowanceWorkload;
  readonly allowanceBytes: number;
  readonly maxNoiseBytes: number;
  readonly sessions: { readonly enabled: number; readonly bypassed: number };
  readonly fillChargeBytes: number;
}

/** The result of the noise phase: a frozen allowance, or the reason it is missing. */
export type AllowanceResult =
  | { readonly status: 'frozen'; readonly allowance: Allowance }
  | { readonly status: 'incomplete'; readonly reason: string; readonly maxNoiseBytes?: number };

/** The growth of each stage above the baseline, for one session. */
export type Growth = Readonly<Record<Stage, number>>;

const finite = (n: number): boolean => typeof n === 'number' && Number.isFinite(n);

/** The largest difference between two sessions of the same setting, over every stage. */
export function maxNoise(sessions: readonly Growth[]): number {
  let worst = 0;
  for (let i = 0; i < sessions.length; i += 1)
    for (let j = i + 1; j < sessions.length; j += 1)
      for (const stage of STAGES)
        worst = Math.max(worst, Math.abs(sessions[i]![stage] - sessions[j]![stage]));
  return worst;
}

/** Whether an allowance fits the caps of the rule for a fill charge. */
const withinCaps = (allowanceBytes: number, fillChargeBytes: number): boolean =>
  allowanceBytes <= ALLOWANCE_RULE.maxFillFraction * fillChargeBytes &&
  allowanceBytes <= ALLOWANCE_RULE.maxAllowanceBytes;

/**
 * Derives the allowance from repeated sessions of each setting. Too few or too many sessions, a
 * value that is not finite, or noise that hides the expected difference leaves it incomplete.
 */
export function deriveAllowance(input: {
  readonly enabled: readonly Growth[];
  readonly bypassed: readonly Growth[];
  readonly workload: AllowanceWorkload;
  readonly browserVersion: string;
}): AllowanceResult {
  const { enabled, bypassed, workload } = input;
  const counts = [enabled.length, bypassed.length];
  if (counts.some((n) => n < ALLOWANCE_RULE.minSessions || n > ALLOWANCE_RULE.maxSessions))
    return {
      status: 'incomplete',
      reason: `the noise phase needs ${ALLOWANCE_RULE.minSessions} to ${ALLOWANCE_RULE.maxSessions} sessions of each setting`,
    };
  for (const g of [...enabled, ...bypassed])
    for (const stage of STAGES)
      if (!finite(g[stage])) return { status: 'incomplete', reason: 'a growth is not finite' };
  const fillChargeBytes = fillChargeOf(workload);
  if (!finite(fillChargeBytes) || fillChargeBytes <= 0)
    return { status: 'incomplete', reason: 'the fill charge is not positive' };
  const noise = Math.max(maxNoise(enabled), maxNoise(bypassed));
  const allowanceBytes = allowanceFor(noise);
  if (!withinCaps(allowanceBytes, fillChargeBytes))
    return {
      status: 'incomplete',
      reason: 'the noise hides the expected difference: repeat with more entries',
      maxNoiseBytes: noise,
    };
  return {
    status: 'frozen',
    allowance: Object.freeze({
      kind: ALLOWANCE_KIND,
      method: Object.freeze({ id: CHARGE_METHOD.id, version: CHARGE_METHOD.version }),
      rule: ALLOWANCE_RULE,
      browserVersion: input.browserVersion,
      workload: Object.freeze({ ...workload }),
      allowanceBytes,
      maxNoiseBytes: noise,
      sessions: Object.freeze({ enabled: enabled.length, bypassed: bypassed.length }),
      fillChargeBytes,
    }),
  };
}

/** The fields of a record, exactly: each listed field, and no other. */
function exactRecord(
  value: unknown,
  keys: readonly string[],
  what: string
): Record<string, unknown> {
  if (typeof value !== 'object' || value === null || Array.isArray(value))
    throw new Error(`allowance: ${what} is not an object`);
  const record = value as Record<string, unknown>;
  for (const k of Object.keys(record))
    if (!keys.includes(k)) throw new Error(`allowance: ${what} has an unknown field`);
  for (const k of keys)
    if (!Object.hasOwn(record, k)) throw new Error(`allowance: ${what} has no ${k}`);
  return record;
}

const wholeNumber = (n: unknown): n is number =>
  typeof n === 'number' && Number.isSafeInteger(n) && n >= 0;

/**
 * Reads a frozen allowance from untrusted JSON, or throws with the reason. The allowance must
 * belong to this charge method, this rule, this browser version and this workload. Its value must
 * be exactly what the rule gives for its recorded noise, within the caps, so an edited value or a
 * value from another workload is refused.
 */
export function readAllowance(
  value: unknown,
  expected: { readonly browserVersion: string; readonly workload: AllowanceWorkload }
): Allowance {
  const v = exactRecord(
    value,
    [
      'kind',
      'method',
      'rule',
      'browserVersion',
      'workload',
      'allowanceBytes',
      'maxNoiseBytes',
      'sessions',
      'fillChargeBytes',
    ],
    'the file'
  );
  if (v.kind !== ALLOWANCE_KIND) throw new Error('allowance: not an allowance');
  const method = exactRecord(v.method, ['id', 'version'], 'the method');
  if (method.id !== CHARGE_METHOD.id || method.version !== CHARGE_METHOD.version)
    throw new Error('allowance: made with another charge method');
  const rule = exactRecord(v.rule, Object.keys(ALLOWANCE_RULE), 'the rule');
  for (const [k, ruleValue] of Object.entries(ALLOWANCE_RULE))
    if (rule[k] !== ruleValue) throw new Error('allowance: made with another rule');
  if (v.browserVersion !== expected.browserVersion)
    throw new Error('allowance: made with another browser version; measure it again');
  const workload = exactRecord(v.workload, Object.keys(expected.workload), 'the workload');
  for (const [k, w] of Object.entries(expected.workload))
    if (workload[k] !== w) throw new Error('allowance: made for another workload');
  const sessions = exactRecord(v.sessions, ['enabled', 'bypassed'], 'the sessions');
  for (const n of [sessions.enabled, sessions.bypassed])
    if (!wholeNumber(n) || n < ALLOWANCE_RULE.minSessions || n > ALLOWANCE_RULE.maxSessions)
      throw new Error('allowance: a session count is outside the rule');
  if (![v.allowanceBytes, v.maxNoiseBytes, v.fillChargeBytes].every(wholeNumber))
    throw new Error('allowance: a value is not a whole number of bytes');
  const fillChargeBytes = fillChargeOf(expected.workload);
  if (v.fillChargeBytes !== fillChargeBytes || fillChargeBytes <= 0)
    throw new Error('allowance: the fill charge does not match the workload');
  const maxNoiseBytes = v.maxNoiseBytes as number;
  if (v.allowanceBytes !== allowanceFor(maxNoiseBytes))
    throw new Error('allowance: the value is not what the rule gives for its noise');
  if (!withinCaps(v.allowanceBytes as number, fillChargeBytes))
    throw new Error('allowance: above the caps of the rule');
  return Object.freeze({
    kind: ALLOWANCE_KIND,
    method: Object.freeze({ id: CHARGE_METHOD.id, version: CHARGE_METHOD.version }),
    rule: ALLOWANCE_RULE,
    browserVersion: expected.browserVersion,
    workload: Object.freeze({ ...expected.workload }),
    allowanceBytes: v.allowanceBytes as number,
    maxNoiseBytes,
    sessions: Object.freeze({
      enabled: sessions.enabled as number,
      bypassed: sessions.bypassed as number,
    }),
    fillChargeBytes,
  });
}

/** The outcome of one check. */
export type Outcome = 'pass' | 'fail' | 'incomplete';

/** One check: what it measured, the limit, and why it failed. */
export interface Check {
  readonly id: string;
  readonly outcome: Outcome;
  readonly reason: string;
  readonly actual: number;
  readonly limit: number;
}

const check = (
  id: string,
  outcome: Outcome,
  reason: string,
  actual: number,
  limit: number
): Check => ({ id, outcome, reason, actual, limit });

/**
 * The charge check of one stage: the paired growth may not exceed the charge plus the allowance.
 * Equality passes. A paired growth far below the charge marks the method as overcharged, which
 * would hide a leak, so the calibration is incomplete.
 */
export function chargeCheck(
  id: string,
  pairedGrowth: number,
  chargeBytes: number,
  allowanceBytes: number,
  modelTolerance = 0.05
): Check {
  if (![pairedGrowth, chargeBytes, allowanceBytes].every(finite))
    return check(id, 'incomplete', 'missing-sample', Number.NaN, Number.NaN);
  const upper = chargeBytes + allowanceBytes;
  if (pairedGrowth > upper) return check(id, 'fail', 'uncharged-growth', pairedGrowth, upper);
  const lower = chargeBytes - allowanceBytes - modelTolerance * chargeBytes;
  if (pairedGrowth < lower) return check(id, 'incomplete', 'overcharged', pairedGrowth, lower);
  return check(id, 'pass', 'within-allowance', pairedGrowth, upper);
}

/** Whether observed memory levels off between two samples with the same charge change. */
export function levelCheck(
  id: string,
  growthChange: number,
  chargeChange: number,
  allowanceBytes: number
): Check {
  if (![growthChange, chargeChange, allowanceBytes].every(finite))
    return check(id, 'incomplete', 'missing-sample', Number.NaN, Number.NaN);
  const excess = growthChange - chargeChange;
  return excess > allowanceBytes
    ? check(id, 'fail', 'still-growing', excess, allowanceBytes)
    : check(id, 'pass', 'levelled-off', excess, allowanceBytes);
}

/** After the last release: no charge, growth within the allowance, no extra listener. */
export function releaseChecks(input: {
  readonly id: string;
  readonly pairedGrowth: number;
  readonly chargeBytes: number;
  readonly allowanceBytes: number;
  readonly listenerChange: number;
  readonly probeListenerChange: number;
}): Check[] {
  const { id, pairedGrowth, chargeBytes, allowanceBytes } = input;
  const out: Check[] = [];
  out.push(
    chargeBytes === 0
      ? check(`${id}.charge`, 'pass', 'released', chargeBytes, 0)
      : check(`${id}.charge`, 'fail', 'charge-after-release', chargeBytes, 0)
  );
  if (!finite(pairedGrowth))
    out.push(check(`${id}.memory`, 'incomplete', 'missing-sample', Number.NaN, allowanceBytes));
  else
    out.push(
      pairedGrowth > allowanceBytes
        ? check(`${id}.memory`, 'fail', 'retained-after-release', pairedGrowth, allowanceBytes)
        : check(`${id}.memory`, 'pass', 'released', pairedGrowth, allowanceBytes)
    );
  const listeners = Math.max(input.listenerChange, input.probeListenerChange);
  out.push(
    !finite(listeners)
      ? check(`${id}.listeners`, 'incomplete', 'missing-sample', Number.NaN, 0)
      : listeners > 0
        ? check(`${id}.listeners`, 'fail', 'listener-retained', listeners, 0)
        : check(`${id}.listeners`, 'pass', 'released', listeners, 0)
  );
  return out;
}

/**
 * The reopen check: after `cycles` reopen cycles, the charge is zero, the growth from the first
 * sample after the warm cycles to the last stays within the allowance, and so does the trend of
 * the last half of the samples, projected over the whole run.
 */
export function reopenChecks(input: {
  readonly totals: readonly number[];
  readonly every: number;
  readonly chargeBytes: number;
  readonly allowanceBytes: number;
  readonly listenerChange: number;
  readonly cycles: number;
  readonly expectedSamples: number;
}): Check[] {
  const { totals, allowanceBytes } = input;
  if (totals.length !== input.expectedSamples || !totals.every(finite))
    return [
      check('reopen.samples', 'incomplete', 'missing-sample', totals.length, input.expectedSamples),
    ];
  const first = totals[1]!;
  const last = totals[totals.length - 1]!;
  const tail = totals.slice(Math.floor(totals.length / 2));
  const slope = slopeOf(tail) / input.every;
  const projected = slope * input.cycles;
  return [
    input.chargeBytes === 0
      ? check('reopen.charge', 'pass', 'released', input.chargeBytes, 0)
      : check('reopen.charge', 'fail', 'charge-after-release', input.chargeBytes, 0),
    last - first > allowanceBytes
      ? check('reopen.memory', 'fail', 'still-growing', last - first, allowanceBytes)
      : check('reopen.memory', 'pass', 'levelled-off', last - first, allowanceBytes),
    projected > allowanceBytes
      ? check('reopen.trend', 'fail', 'still-growing', projected, allowanceBytes)
      : check('reopen.trend', 'pass', 'levelled-off', projected, allowanceBytes),
    input.listenerChange > 0
      ? check('reopen.listeners', 'fail', 'listener-retained', input.listenerChange, 0)
      : check('reopen.listeners', 'pass', 'released', input.listenerChange, 0),
  ];
}

/** The least-squares slope of `ys` over their indexes. */
export function slopeOf(ys: readonly number[]): number {
  const n = ys.length;
  if (n < 2) return 0;
  const mx = (n - 1) / 2;
  const my = ys.reduce((a, b) => a + b, 0) / n;
  let num = 0;
  let den = 0;
  for (let i = 0; i < n; i += 1) {
    num += (i - mx) * (ys[i]! - my);
    den += (i - mx) ** 2;
  }
  return num / den;
}

/** The shared entry check: alive after the first release, collected after the last. */
export function sharedChecks(input: {
  readonly aliveAfterFirst: boolean | null;
  readonly chargeAfterFirst: number;
  readonly aliveAfterLast: boolean | null;
  readonly chargeAfterLast: number;
}): Check[] {
  const { aliveAfterFirst, aliveAfterLast, chargeAfterFirst, chargeAfterLast } = input;
  if (aliveAfterFirst === null || aliveAfterLast === null)
    return [check('shared.entry', 'incomplete', 'no-watched-entry', 0, 1)];
  return [
    aliveAfterFirst && chargeAfterFirst > 0
      ? check('shared.first-release', 'pass', 'still-held', chargeAfterFirst, 0)
      : check('shared.first-release', 'fail', 'released-too-early', chargeAfterFirst, 0),
    !aliveAfterLast && chargeAfterLast === 0
      ? check('shared.last-release', 'pass', 'released', chargeAfterLast, 0)
      : check('shared.last-release', 'fail', 'retained-after-release', chargeAfterLast, 0),
  ];
}

/** The faults that the run injects, and the checks that each one must fail. */
export const FAULTS = Object.freeze({
  'uncharged-buffer': Object.freeze({ check: 'fill.charge', reason: 'uncharged-growth' }),
  'pinned-listener': Object.freeze({ check: 'dispose', reason: 'retained-after-release' }),
  'reopen-listener': Object.freeze({ check: 'reopen', reason: 'still-growing' }),
} as const);
export type Fault = keyof typeof FAULTS;

/**
 * Whether an injected fault was detected: at least one check whose id starts with the fault's
 * check fails with its reason. A pinned listener must also fail the listener check.
 */
export function faultDetected(fault: Fault, checks: readonly Check[]): boolean {
  const { check: prefix, reason } = FAULTS[fault];
  const failed = (p: string, r: string) =>
    checks.some((c) => c.id.startsWith(p) && c.outcome === 'fail' && c.reason === r);
  if (!failed(prefix, reason)) return false;
  if (fault === 'pinned-listener') return failed('dispose.listeners', 'listener-retained');
  if (fault === 'reopen-listener') return failed('reopen.listeners', 'listener-retained');
  return true;
}

/** The overall outcome: any failure fails, then any gap leaves the calibration incomplete. */
export function overall(checks: readonly Check[]): 'calibrated' | 'failed' | 'incomplete' {
  if (checks.length === 0) return 'incomplete';
  if (checks.some((c) => c.outcome === 'fail')) return 'failed';
  if (checks.some((c) => c.outcome === 'incomplete')) return 'incomplete';
  return 'calibrated';
}

/**
 * Why a run stopped. A command-line failure prints only this code: no message of the browser or
 * the page, no path and no stack trace.
 */
export const FAILURE_CODES = [
  'browser-unavailable',
  'page-unavailable',
  'page-reloaded',
  'page-error',
  'step-timeout',
  'watchdog-stopped',
  'allowance-invalid',
  'allowance-write',
  'cleanup-failed',
  'reopen-idle',
  'internal',
] as const;
export type FailureCode = (typeof FAILURE_CODES)[number];

/** A stopped run, with its code. */
export class CalibrationError extends Error {
  constructor(readonly code: FailureCode) {
    super(`calibration stopped: ${code}`);
  }
}

/**
 * A cleanup that failed: a browser, a page server or a session that did not close. `prior` is the
 * code of the failure that the cleanup followed, or null when the work itself succeeded, so
 * neither failure hides the other.
 */
export class CleanupError extends CalibrationError {
  constructor(readonly prior: FailureCode | null) {
    super('cleanup-failed');
  }
}

/** The code of any error: a `CalibrationError` keeps its own, a timeout is a step timeout. */
export function failureCode(error: unknown): FailureCode {
  if (error instanceof CalibrationError) return error.code;
  if (error instanceof Error && error.name === 'TimeoutError') return 'step-timeout';
  return 'internal';
}

/**
 * Runs `work`, then every cleanup in order, each even when an earlier one fails. A failed cleanup
 * throws a `CleanupError` that keeps the code of the work's own failure, if any. With no cleanup
 * failure, the work's result or failure stays as it is.
 */
export async function withCleanup<T>(
  work: () => Promise<T>,
  cleanups: readonly (() => Promise<unknown> | unknown)[]
): Promise<T> {
  let failure: { error: unknown } | null = null;
  let value: T | undefined;
  try {
    value = await work();
  } catch (error) {
    failure = { error };
  }
  let cleanupFailed = false;
  for (const cleanup of cleanups)
    try {
      await cleanup();
    } catch {
      cleanupFailed = true;
    }
  if (cleanupFailed) {
    const prior = failure ? failureCode(failure.error) : null;
    // A cleanup error that the work raised keeps its own prior failure.
    throw new CleanupError(
      failure?.error instanceof CleanupError ? (failure.error.prior ?? prior) : prior
    );
  }
  if (failure) throw failure.error;
  return value as T;
}
