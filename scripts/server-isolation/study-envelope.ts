// The fixed study kinds and the per-run study configuration of the guarded host launcher
// (server-workbook-calculation tasks 1.4, 2.2 and 2.3; workbook-formulas task 7.1).
// Development-only.
// ECMA-376 is silent on server resources: design section 6 of server-workbook-calculation,
// "Resource limits and failure containment", makes them project decisions.
//
// A study is a synthetic, trusted validation run: a fixed supervisor entry and a fixed payload
// from this repository, in a fresh private namespace, inside the design section 6 envelope.
// The kind table below is the only way to name one. The launcher takes a kind name, never a
// path, a module or a callback.
//
// The study supervisor reads its configuration with `readStudyConfig`. The configuration pins
// the gate, the payload and the system call profile (through the executor configuration), the
// limits profile, the commit, the image and Node.js, and it names the only outputs of the run.
// This module imports only Node.js built-ins and the executor configuration check, so a study
// supervisor bundle can include it.
import { basename, dirname, join } from 'node:path';
import {
  type LinuxExecutorConfigInput,
  validateExecutorConfig,
} from '../../packages/server/src/isolation/config';
import { readRegularFile } from './bounded-read';

const GiB = 1024 ** 3;

/** A fresh study namespace: `xstu` and six lowercase letters or digits. */
export const STUDY_NAMESPACE = /^xstu[a-z0-9]{6}$/;
/** The schema of the per-run study configuration. */
export const STUDY_CONFIG_SCHEMA = 'server-study-config/1';
/** Largest study configuration that a supervisor reads. */
export const MAX_STUDY_CONFIG_BYTES = 64 * 1024;
/** Largest result file of a study: the same cap as the probe result file. */
export const MAX_STUDY_RESULTS_BYTES = 256 * 1024;
/** Largest evidence file of a study. */
export const MAX_STUDY_EVIDENCE_BYTES = 1024 * 1024;
/** Largest system call profile that the launcher hashes. */
export const MAX_SECCOMP_BYTES = 1024 * 1024;
/** The fixed output names of one run. Nothing else may stay in the run directory. */
export const STUDY_OUTPUTS = Object.freeze({
  results: 'results.json',
  evidence: 'evidence.json',
  store: 'study-store.bin',
  config: 'study-config.json',
});

export interface SliceSpec {
  readonly memoryBytes: number;
  readonly cpuQuotaMicros: number;
  readonly tasks: number;
}

/**
 * The run envelope of design section 6, with exact limits: the namespace slice and the work
 * slice that holds every worker slice. The probe uses the same values.
 */
export const DESIGN_ENVELOPE = Object.freeze({
  parent: Object.freeze({ memoryBytes: 4 * GiB, cpuQuotaMicros: 400_000, tasks: 512 }),
  work: Object.freeze({ memoryBytes: 2 * GiB, cpuQuotaMicros: 200_000, tasks: 160 }),
});

/** The cgroup v2 period that the service manager writes with a per-second quota. */
export const CPU_PERIOD_MICROS = 100_000;

/** The kernel values that a slice of `spec` must show, read from outside the group. */
export function expectedSliceFiles(spec: SliceSpec): Readonly<Record<SliceFile, string>> {
  return {
    'memory.max': String(spec.memoryBytes),
    'memory.swap.max': '0',
    'cpu.max': `${spec.cpuQuotaMicros} ${CPU_PERIOD_MICROS}`,
    'pids.max': String(spec.tasks),
  };
}
export const SLICE_FILES = ['memory.max', 'memory.swap.max', 'cpu.max', 'pids.max'] as const;
export type SliceFile = (typeof SLICE_FILES)[number];

export interface AvailableStudyKind {
  readonly available: true;
  /** Repository-relative source of the study supervisor entry. */
  readonly supervisor: string;
  /** Repository-relative source of the trusted payload. It exports `run`. */
  readonly payload: string;
  /** Repository-relative module that exports `PROFILE_ID` and `profileSha256()`. */
  readonly profileModule: string;
  /** Repository-relative module that exports `CASE_IDS`, the fixed synthetic case list. */
  readonly catalogModule: string;
  readonly profileId: string;
  readonly evidenceSchema: string;
  /** The fixed synthetic cases, in catalog order. A case outside it is refused. */
  readonly cases: readonly string[];
  /**
   * Every run needs every case, and a request for a subset is refused before any host change.
   * The formula study needs it: its slowdown pass repeats the windows of its normal pass, and its
   * evidence check requires both passes in order.
   */
  readonly completeCases?: true;
  /** Keep the test-only worker meter in the bundles. */
  readonly testMeter: boolean;
  /** Wall-clock limit of the supervisor scope. */
  readonly timeoutMs: number;
}

/** Each study names a built-in supervisor, payload and measured profile. */
export const STUDY_KINDS = Object.freeze({
  limits: Object.freeze({
    available: true,
    supervisor: 'scripts/server-limits/study.ts',
    payload: 'scripts/server-limits/payload.ts',
    profileModule: 'scripts/server-limits/profile.ts',
    catalogModule: 'scripts/server-limits/cases.ts',
    profileId: 'server-limits/design-6/1',
    evidenceSchema: 'server-limits-evidence/1',
    cases: Object.freeze([
      'memory',
      'cpu',
      'cancel-ack',
      'cancel-timeout',
      'queue',
      'second-session',
      'cleanup',
      'refusal',
      'capacity',
    ]),
    testMeter: true,
    timeoutMs: 900_000,
  } satisfies AvailableStudyKind),
  formula: Object.freeze({
    available: true,
    supervisor: 'scripts/bench/calc-graph/study.ts',
    payload: 'scripts/bench/calc-graph/payload.ts',
    profileModule: 'scripts/bench/calc-graph/profile.ts',
    catalogModule: 'scripts/bench/calc-graph/cases.ts',
    profileId: 'calc-graph/design-d6/2',
    evidenceSchema: 'calc-graph-evidence/2',
    cases: Object.freeze(['normal', 'slowdown-4x']),
    completeCases: true,
    testMeter: true,
    timeoutMs: 600_000,
  } satisfies AvailableStudyKind),
  // Server-workbook-calculation task 2.2: open and read a small synthetic workbook through the
  // production supervisor and payload. The payload is the production build: no test meter.
  workbook: Object.freeze({
    available: true,
    supervisor: 'scripts/server-calculation/study.ts',
    payload: 'packages/server/src/supervisor/payload-workbook.ts',
    profileModule: 'scripts/server-calculation/profile.ts',
    catalogModule: 'scripts/server-calculation/cases.ts',
    profileId: 'server-calculation/open-read/1',
    evidenceSchema: 'server-calculation-evidence/5',
    cases: Object.freeze(['stored-values', 'read-pages', 'owner-refusal', 'recover', 'revocation']),
    testMeter: false,
    timeoutMs: 600_000,
  } satisfies AvailableStudyKind),
  // Server-workbook-calculation tasks 2.3 and 2.4: edit, replay, recover and save a small
  // synthetic workbook through the production supervisor of editable sessions and the writer
  // payload, and reopen a delivered copy on a new worker. It keeps the
  // pinned limits profile of the workbook study, so both studies run in the same envelope.
  writer: Object.freeze({
    available: true,
    supervisor: 'scripts/server-writer/study.ts',
    payload: 'packages/server/src/supervisor/payload-writer.ts',
    profileModule: 'scripts/server-calculation/profile.ts',
    catalogModule: 'scripts/server-writer/cases.ts',
    profileId: 'server-calculation/open-read/1',
    evidenceSchema: 'server-writer-evidence/2',
    cases: Object.freeze([
      'edit-receipts',
      'history',
      'owner-refusal',
      'revocation',
      'recover',
      'save-unchanged',
      'save-stale',
      'save-history',
    ]),
    testMeter: false,
    timeoutMs: 600_000,
  } satisfies AvailableStudyKind),
  // Manual calculation and recovery share a profile, a payload and one sealed report.
  connected: Object.freeze({
    available: true,
    supervisor: 'scripts/server-connected/study.ts',
    payload: 'packages/server/src/supervisor/payload-writer.ts',
    profileModule: 'scripts/server-calculation/profile.ts',
    catalogModule: 'scripts/server-connected/cases.ts',
    profileId: 'server-calculation/open-read/1',
    evidenceSchema: 'server-connected-session/1',
    cases: Object.freeze(['connected-manual']),
    completeCases: true,
    testMeter: false,
    timeoutMs: 720_000,
  } satisfies AvailableStudyKind),
  quantity: Object.freeze({
    available: true,
    supervisor: 'scripts/server-quantity/study.ts',
    payload: 'packages/server/src/supervisor/payload-writer.ts',
    profileModule: 'scripts/server-calculation/profile.ts',
    catalogModule: 'scripts/server-quantity/cases.ts',
    profileId: 'server-calculation/open-read/1',
    evidenceSchema: 'server-quantity-evidence/1',
    cases: Object.freeze(['quantity-manual', 'quantity-recover']),
    completeCases: true,
    testMeter: false,
    timeoutMs: 600_000,
  } satisfies AvailableStudyKind),
});
export type StudyKind = keyof typeof STUDY_KINDS;

/**
 * The kinds whose launcher report seals the SHA-256 of the evidence bytes that the run collected
 * (`evidenceSha256`). Their acceptance compares it with the evidence file, so a report never
 * stands for the evidence of another run of the same build.
 */
export const SEALED_EVIDENCE_KINDS: readonly StudyKind[] = Object.freeze([
  'workbook',
  'writer',
  'quantity',
]);

export const isStudyKind = (name: unknown): name is StudyKind =>
  typeof name === 'string' && Object.prototype.hasOwnProperty.call(STUDY_KINDS, name);

/** The kind entry when it is complete, else null. */
export function availableKind(kind: StudyKind): AvailableStudyKind | null {
  return isStudyKind(kind) ? STUDY_KINDS[kind] : null;
}

/**
 * Why a case request is refused, or null: a repeated case or one outside the kind list is
 * unknown; a subset of a kind with `completeCases` is incomplete. No request means every case.
 */
export function caseRefusal(
  spec: AvailableStudyKind,
  requested: readonly string[]
): 'cases-unknown' | 'cases-incomplete' | null {
  if (requested.length === 0) return null;
  if (new Set(requested).size !== requested.length) return 'cases-unknown';
  if (!requested.every((c) => spec.cases.includes(c))) return 'cases-unknown';
  if (spec.completeCases === true && requested.length !== spec.cases.length)
    return 'cases-incomplete';
  return null;
}

/**
 * The requested cases, returned in catalog order. No request means every case. Null refuses the
 * request (`caseRefusal`).
 */
export function selectCases(
  spec: AvailableStudyKind,
  requested: readonly string[]
): readonly string[] | null {
  if (caseRefusal(spec, requested) !== null) return null;
  if (requested.length === 0) return [...spec.cases];
  return spec.cases.filter((c) => requested.includes(c));
}

export interface StudyPins {
  readonly commit: string;
  readonly seccompSha256: string;
  readonly gateBundleSha256: string;
  readonly payloadBundleSha256: string;
  readonly imageId: string;
  readonly node: string;
}

const HEX64 = /^[0-9a-f]{64}$/;
export const PIN_FORMATS: Readonly<Record<keyof StudyPins, RegExp>> = Object.freeze({
  commit: /^[0-9a-f]{40}$/,
  seccompSha256: HEX64,
  gateBundleSha256: HEX64,
  payloadBundleSha256: HEX64,
  imageId: /^sha256:[0-9a-f]{64}$/,
  node: /^v24\.\d+\.\d+$/,
});

export interface SliceReading {
  readonly unit: string;
  readonly limits: SliceSpec;
  /** The kernel files of the slice, as the launcher read them from outside before launch. */
  readonly files: Readonly<Record<SliceFile, string>>;
}

export interface StudyRunConfig {
  readonly schema: typeof STUDY_CONFIG_SCHEMA;
  readonly kind: StudyKind;
  readonly cases: readonly string[];
  readonly executor: LinuxExecutorConfigInput;
  readonly profile: { readonly id: string; readonly sha256: string };
  readonly pins: StudyPins;
  readonly envelope: { readonly parent: SliceReading; readonly work: SliceReading };
  readonly outputs: { readonly results: string; readonly evidence: string; readonly store: string };
  readonly limits: {
    readonly resultsBytes: number;
    readonly evidenceBytes: number;
    readonly timeoutMs: number;
  };
}

/** The output paths of a run directory. */
export function studyOutputs(work: string): StudyRunConfig['outputs'] {
  return {
    results: join(work, STUDY_OUTPUTS.results),
    evidence: join(work, STUDY_OUTPUTS.evidence),
    store: join(work, 'state', STUDY_OUTPUTS.store),
  };
}

/** Build the per-run configuration. `checkStudyConfig` accepts exactly what this returns. */
export function makeStudyConfig(parts: {
  readonly kind: StudyKind;
  readonly spec: AvailableStudyKind;
  readonly cases: readonly string[];
  readonly executor: LinuxExecutorConfigInput;
  readonly profile: StudyRunConfig['profile'];
  readonly pins: StudyPins;
  readonly envelope: StudyRunConfig['envelope'];
  readonly work: string;
}): StudyRunConfig {
  return {
    schema: STUDY_CONFIG_SCHEMA,
    kind: parts.kind,
    cases: [...parts.cases],
    executor: parts.executor,
    profile: { id: parts.profile.id, sha256: parts.profile.sha256 },
    pins: { ...parts.pins },
    envelope: parts.envelope,
    outputs: studyOutputs(parts.work),
    limits: {
      resultsBytes: MAX_STUDY_RESULTS_BYTES,
      evidenceBytes: MAX_STUDY_EVIDENCE_BYTES,
      timeoutMs: parts.spec.timeoutMs,
    },
  };
}

type Rec = Readonly<Record<string, unknown>>;
const rec = (v: unknown): Rec | null =>
  v !== null && typeof v === 'object' && !Array.isArray(v) ? (v as Rec) : null;
const exactKeys = (r: Rec | null, keys: readonly string[]): r is Rec =>
  r !== null &&
  Object.keys(r).length === keys.length &&
  keys.every((k) => Object.prototype.hasOwnProperty.call(r, k));
const sameSpec = (a: Rec | null, b: SliceSpec): boolean =>
  exactKeys(a, ['memoryBytes', 'cpuQuotaMicros', 'tasks']) &&
  a.memoryBytes === b.memoryBytes &&
  a.cpuQuotaMicros === b.cpuQuotaMicros &&
  a.tasks === b.tasks;

export type StudyConfigProblem =
  | 'unreadable'
  | 'malformed'
  | 'schema'
  | 'kind'
  | 'cases'
  | 'executor'
  | 'namespace'
  | 'profile'
  | 'pins'
  | 'envelope'
  | 'outputs'
  | 'limits';

/** Check a parsed study configuration. Fixed codes only: no input value reaches the result. */
export function checkStudyConfig(
  value: unknown
): { ok: true; value: StudyRunConfig } | { ok: false; reason: StudyConfigProblem } {
  const top = rec(value);
  const keys = [
    'schema',
    'kind',
    'cases',
    'executor',
    'profile',
    'pins',
    'envelope',
    'outputs',
    'limits',
  ];
  if (!exactKeys(top, keys)) return { ok: false, reason: 'malformed' };
  if (top.schema !== STUDY_CONFIG_SCHEMA) return { ok: false, reason: 'schema' };
  const spec = isStudyKind(top.kind) ? availableKind(top.kind) : null;
  if (spec === null) return { ok: false, reason: 'kind' };
  const cases = top.cases;
  if (
    !Array.isArray(cases) ||
    cases.length === 0 ||
    !cases.every((c) => typeof c === 'string') ||
    selectCases(spec, cases)?.join('\n') !== cases.join('\n')
  )
    return { ok: false, reason: 'cases' };
  const executor = validateExecutorConfig(top.executor);
  if (!executor.ok) return { ok: false, reason: 'executor' };
  if (!STUDY_NAMESPACE.test(executor.value.namespace)) return { ok: false, reason: 'namespace' };
  const profile = rec(top.profile);
  if (
    !exactKeys(profile, ['id', 'sha256']) ||
    profile.id !== spec.profileId ||
    typeof profile.sha256 !== 'string' ||
    !HEX64.test(profile.sha256)
  )
    return { ok: false, reason: 'profile' };
  const pins = rec(top.pins);
  const pinNames = Object.keys(PIN_FORMATS) as (keyof StudyPins)[];
  if (
    !exactKeys(pins, pinNames) ||
    !pinNames.every((k) => typeof pins[k] === 'string' && PIN_FORMATS[k].test(pins[k] as string))
  )
    return { ok: false, reason: 'pins' };
  // The pins and the executor configuration name the same files and image.
  const ex = executor.value;
  if (
    pins.seccompSha256 !== ex.seccompProfile.sha256 ||
    pins.gateBundleSha256 !== ex.gateBundle.sha256 ||
    pins.payloadBundleSha256 !== ex.payloadBundle.sha256 ||
    pins.imageId !== ex.imageId
  )
    return { ok: false, reason: 'pins' };
  const env = rec(top.envelope);
  if (!exactKeys(env, ['parent', 'work'])) return { ok: false, reason: 'envelope' };
  const ns = ex.namespace;
  for (const [part, unit] of [
    ['parent', `${ns}.slice`],
    ['work', `${ns}-work.slice`],
  ] as const) {
    const r = rec(env[part]);
    const want = DESIGN_ENVELOPE[part];
    const files = rec(r?.files ?? null);
    const expected = expectedSliceFiles(want);
    if (
      !exactKeys(r, ['unit', 'limits', 'files']) ||
      r.unit !== unit ||
      !sameSpec(rec(r.limits), want) ||
      !exactKeys(files, SLICE_FILES) ||
      !SLICE_FILES.every((f) => files[f] === expected[f])
    )
      return { ok: false, reason: 'envelope' };
  }
  // The outputs sit in one run directory with fixed names; the store sits in its state directory.
  const out = rec(top.outputs);
  if (!exactKeys(out, ['results', 'evidence', 'store'])) return { ok: false, reason: 'outputs' };
  if (
    typeof out.results !== 'string' ||
    typeof out.evidence !== 'string' ||
    typeof out.store !== 'string'
  )
    return { ok: false, reason: 'outputs' };
  const work = dirname(out.results);
  const want = studyOutputs(work);
  if (
    basename(work) !== ns ||
    out.results !== want.results ||
    out.evidence !== want.evidence ||
    out.store !== want.store ||
    dirname(out.store) !== ex.stateDir
  )
    return { ok: false, reason: 'outputs' };
  const lim = rec(top.limits);
  if (
    !exactKeys(lim, ['resultsBytes', 'evidenceBytes', 'timeoutMs']) ||
    lim.resultsBytes !== MAX_STUDY_RESULTS_BYTES ||
    lim.evidenceBytes !== MAX_STUDY_EVIDENCE_BYTES ||
    lim.timeoutMs !== spec.timeoutMs
  )
    return { ok: false, reason: 'limits' };
  return { ok: true, value: top as unknown as StudyRunConfig };
}

/** Read and check the study configuration file: bounded, regular, not a link. */
export function readStudyConfig(
  path: string
): { ok: true; value: StudyRunConfig } | { ok: false; reason: StudyConfigProblem } {
  const read = readRegularFile(path, MAX_STUDY_CONFIG_BYTES);
  if (!read.ok) return { ok: false, reason: 'unreadable' };
  let parsed: unknown;
  try {
    parsed = JSON.parse(read.bytes.toString('utf8'));
  } catch {
    return { ok: false, reason: 'malformed' };
  }
  return checkStudyConfig(parsed);
}

export type StudyEvidenceProblem = 'malformed' | 'schema' | 'profile' | 'pins';

/**
 * The launcher part of the evidence check: the evidence names this kind's schema, the verified
 * profile and exactly the pins of this run. The kind's own checker decides acceptance.
 */
export function checkStudyEvidence(
  value: unknown,
  expected: Pick<StudyRunConfig, 'profile' | 'pins'> & { readonly schema: string }
): { ok: true } | { ok: false; reason: StudyEvidenceProblem } {
  const top = rec(value);
  if (top === null) return { ok: false, reason: 'malformed' };
  if (top.schema !== expected.schema) return { ok: false, reason: 'schema' };
  const profile = rec(top.profile);
  if (profile?.id !== expected.profile.id || profile?.sha256 !== expected.profile.sha256)
    return { ok: false, reason: 'profile' };
  const pins = rec(top.pins);
  for (const k of Object.keys(PIN_FORMATS) as (keyof StudyPins)[])
    if (pins?.[k] !== expected.pins[k]) return { ok: false, reason: 'pins' };
  return { ok: true };
}

export interface StudyResultsCheck {
  readonly ok: boolean;
  readonly reason: 'cases-mismatch' | 'case-failed' | null;
  readonly passed: number;
  readonly total: number;
  readonly expected: number;
}

/** Exactly the requested cases, in order, and each one passed. */
export function checkStudyResults(
  rows: readonly { readonly case: string; readonly pass: boolean }[],
  cases: readonly string[]
): StudyResultsCheck {
  const passed = rows.filter((r) => r.pass).length;
  const base = { passed, total: rows.length, expected: cases.length };
  if (rows.length !== cases.length || rows.some((r, i) => r.case !== cases[i]))
    return { ok: false, reason: 'cases-mismatch', ...base };
  if (passed !== rows.length) return { ok: false, reason: 'case-failed', ...base };
  return { ok: true, reason: null, ...base };
}
