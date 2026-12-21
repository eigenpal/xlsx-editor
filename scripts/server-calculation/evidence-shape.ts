// The strict reader of one case record of the workbook study evidence (server-workbook-calculation
// task 2.2). Development-only. ECMA-376 is silent on server evidence.
//
// A record of the file is attacker-controlled data until it is read here. Every object must have
// exactly its keys, and every field its type; nothing is defaulted, coerced or guessed. A record
// that fails is never checked further: its gaps name only fixed paths (a key of this file, or a
// list index), never a key or a value from the file. Lists are bounded before they are read.
import { own, rec } from '../server-limits/json';
import { type Activation, OPEN_READING_KEYS } from './activations';
import { COUNT_KEYS, MAX_ACTIVATIONS, OPEN_WORK_KEYS, type WorkbookCaseId } from './cases';
import type { CasePreflight, WorkbookCaseRecord } from './evidence';
import type { ExerciseResult, ExerciseStep } from './exercise-types';
import type { OutsideSample } from './observations';
import { WORKBOOK_PROFILE } from './profile';
import { TELEMETRY_KEYS, type Telemetry } from './telemetry';

export const RECORD_KEYS = [
  'case',
  'preflight',
  'samples',
  'exercise',
  'fault',
  'eventsDropped',
  'telemetry',
  'activations',
  'activationFaults',
  'supervisorClose',
  'launches',
  'reap',
  'workerGroupsLeft',
  'storeRemoved',
] as const;
export const SAMPLE_KEYS = [
  'step',
  'tMicros',
  'workerGroups',
  'limits',
  'groupNumber',
  'memoryCurrentBytes',
  'memoryPeakBytes',
  'oomKill',
  'cpuUsageMicros',
  'pidsCurrent',
  'workOomKills',
] as const;
export const LIMIT_KEYS = [
  'memoryMaxBytes',
  'swapMaxBytes',
  'cpuQuotaMicros',
  'cpuPeriodMicros',
  'pidsMax',
] as const;
export const CLOSE_KEYS = [
  'residents',
  'jobsCancelled',
  'unverifiedCleanups',
  'sessionsRetained',
  'retainedStorageBytes',
  'heldSlots',
] as const;
const PREFLIGHT_KEYS = ['controllers', 'reaped'] as const;
const EXERCISE_KEYS = ['case', 'steps', 'counts', 'pass'] as const;
const STEP_KEYS = ['step', 'outcome'] as const;

/** The longest list of steps, controllers or counts that a record may hold. */
const MAX_STEPS = 16;
const MAX_CONTROLLERS = 8;
const MAX_COUNT_ENTRIES = 2 * COUNT_KEYS.length;
/** The longest code string of a record. */
const MAX_CODE = 64;

type Rec = Readonly<Record<string, unknown>>;

const isCount = (v: unknown): v is number =>
  typeof v === 'number' && Number.isSafeInteger(v) && v >= 0;
const isCode = (v: unknown): v is string => typeof v === 'string' && v.length <= MAX_CODE;
const countOrNull = (v: unknown) => v === null || isCount(v);

/** True when `r` has exactly `keys` as own keys. */
function exact(r: Rec | null, keys: readonly string[]): r is Rec {
  if (r === null) return false;
  const have = Object.keys(r);
  return (
    have.length === keys.length && keys.every((k) => Object.prototype.hasOwnProperty.call(r, k))
  );
}

/** A bounded array, or null. */
const list = (v: unknown, max: number): unknown[] | null =>
  Array.isArray(v) && v.length <= max ? v : null;

/** The paths that failed, or the typed record. */
export type ShapeResult =
  | { readonly ok: true; readonly record: WorkbookCaseRecord }
  | { readonly ok: false; readonly fields: readonly string[] };

function readPreflight(v: unknown, bad: (f: string) => void): CasePreflight | null {
  if (v === null) return null;
  const p = rec(v);
  const controllers = list(own(p, 'controllers'), MAX_CONTROLLERS);
  if (
    !exact(p, PREFLIGHT_KEYS) ||
    controllers === null ||
    !controllers.every(isCode) ||
    !isCode(p.reaped)
  ) {
    bad('preflight');
    return null;
  }
  return { controllers: controllers as string[], reaped: p.reaped };
}

function readSample(v: unknown, i: number, bad: (f: string) => void): OutsideSample | null {
  const s = rec(v);
  const limits = own(s, 'limits');
  const l = rec(limits);
  const limitsOk =
    limits === null || (exact(l, LIMIT_KEYS) && LIMIT_KEYS.every((k) => countOrNull(l[k])));
  if (
    !exact(s, SAMPLE_KEYS) ||
    !isCode(s.step) ||
    !isCount(s.tMicros) ||
    !limitsOk ||
    !SAMPLE_KEYS.slice(4).every((k) => countOrNull(s[k])) ||
    !countOrNull(s.workerGroups)
  ) {
    bad(`samples.${i}`);
    return null;
  }
  return s as unknown as OutsideSample;
}

function readExercise(v: unknown, bad: (f: string) => void): ExerciseResult | null {
  if (v === null) return null;
  const x = rec(v);
  const steps = list(own(x, 'steps'), MAX_STEPS);
  const counts = rec(own(x, 'counts'));
  const stepsOk =
    steps !== null &&
    steps.every((s) => {
      const r = rec(s);
      return exact(r, STEP_KEYS) && isCode(r.step) && isCode(r.outcome);
    });
  const countKeys = counts === null ? [] : Object.keys(counts);
  const countsOk =
    counts !== null &&
    countKeys.length <= MAX_COUNT_ENTRIES &&
    countKeys.every((k) => typeof counts[k] === 'number');
  if (
    !exact(x, EXERCISE_KEYS) ||
    !isCode(x.case) ||
    !stepsOk ||
    !countsOk ||
    typeof x.pass !== 'boolean'
  ) {
    bad('exercise');
    return null;
  }
  return {
    case: x.case as WorkbookCaseId,
    steps: steps as ExerciseStep[],
    counts: counts as Record<string, number>,
    pass: x.pass,
  };
}

const ACTIVATION_KEYS = ['mode', 'work', 'open', 'views'] as const;

/** Activations keep fractional elapsed times and whole counts. Missing readings stay null. */
function readActivations(v: unknown, bad: (f: string) => void): Activation[] {
  const items = list(v, MAX_ACTIVATIONS);
  if (items === null) {
    bad('activations');
    return [];
  }
  return items.flatMap((item, i) => {
    const a = rec(item);
    const work = rec(own(a, 'work'));
    const open = rec(own(a, 'open'));
    if (
      !exact(a, ACTIVATION_KEYS) ||
      !isCode(a.mode) ||
      !isCount(a.views) ||
      !exact(work, OPEN_WORK_KEYS) ||
      !OPEN_WORK_KEYS.every((k) => isCount(work[k])) ||
      !exact(open, OPEN_READING_KEYS) ||
      !OPEN_READING_KEYS.every((k) => {
        const value = open[k];
        return k === 'elapsedMs' && value !== null
          ? typeof value === 'number' &&
              Number.isFinite(value) &&
              value >= 0 &&
              value < Number.MAX_SAFE_INTEGER
          : countOrNull(value);
      })
    ) {
      bad(`activations.${i}`);
      return [];
    }
    return [a as unknown as Activation];
  });
}

/** Read one record strictly. `id` is the case that the caller already matched. */
export function readCaseRecord(raw: unknown, id: WorkbookCaseId): ShapeResult {
  const fields: string[] = [];
  const bad = (f: string) => {
    if (!fields.includes(f)) fields.push(f);
  };
  const r = rec(raw);
  if (!exact(r, RECORD_KEYS)) return { ok: false, fields: ['record'] };
  if (r.case !== id) bad('case');
  const preflight = readPreflight(r.preflight, bad);
  const rawSamples = list(r.samples, WORKBOOK_PROFILE.maxSamples);
  if (rawSamples === null) bad('samples');
  const samples = (rawSamples ?? []).map((s, i) => readSample(s, i, bad));
  const exercise = readExercise(r.exercise, bad);
  if (r.fault !== null && !isCode(r.fault)) bad('fault');
  if (!isCount(r.eventsDropped)) bad('eventsDropped');
  const t = rec(r.telemetry);
  if (!exact(t, TELEMETRY_KEYS) || !TELEMETRY_KEYS.every((k) => isCount(t[k]))) bad('telemetry');
  const activations = readActivations(r.activations, bad);
  if (!isCount(r.activationFaults)) bad('activationFaults');
  const close = rec(r.supervisorClose);
  if (
    r.supervisorClose !== null &&
    (!exact(close, CLOSE_KEYS) || !CLOSE_KEYS.every((k) => isCount(close[k])))
  )
    bad('supervisorClose');
  if (!countOrNull(r.launches)) bad('launches');
  if (!isCode(r.reap)) bad('reap');
  if (!countOrNull(r.workerGroupsLeft)) bad('workerGroupsLeft');
  if (typeof r.storeRemoved !== 'boolean') bad('storeRemoved');
  if (fields.length > 0) return { ok: false, fields };
  return {
    ok: true,
    record: {
      case: id,
      preflight,
      samples: samples as OutsideSample[],
      exercise,
      fault: r.fault as string | null,
      eventsDropped: r.eventsDropped as number,
      telemetry: t as Telemetry,
      activations,
      activationFaults: r.activationFaults as number,
      supervisorClose: close as Record<string, number> | null,
      launches: r.launches as number | null,
      reap: r.reap as string,
      workerGroupsLeft: r.workerGroupsLeft as number | null,
      storeRemoved: r.storeRemoved as boolean,
    },
  };
}
