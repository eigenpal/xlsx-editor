// The supervisor side of the workbook open and read study (server-workbook-calculation task 2.2;
// design section 6 for the worker group and its cleanup). Development-only. ECMA-376 is silent on
// server resources.
//
// Each case runs with a new executor of the design profile (no lowering), an empty file store of
// the profile layout and one production supervisor that the exercise composes through the rig.
// The study owns the boundary: it checks the executor preflight, reads the worker groups from
// outside at each step that the exercise names, holds the case deadline, records the events and
// the supervisor close report, and always closes the supervisor, reaps the namespace and removes
// the store, even after a failure. A case that did not leave the namespace clean ends the study:
// the namespace is never reused. The study never retries a case.
import { createHash } from 'node:crypto';
import { existsSync } from 'node:fs';
import { writeFile } from 'node:fs/promises';
import { performance } from 'node:perf_hooks';
import { validateExecutorConfig } from '../../packages/server/src/isolation/config';
import { LinuxExecutor } from '../../packages/server/src/isolation/executor';
import {
  createNodeCgroupFs,
  createNodeHostRunner,
  nodeClock,
  nodeScheduler,
} from '../../packages/server/src/isolation/node-host';
import { createNodeStagingFiles } from '../../packages/server/src/isolation/staging';
import type { ResidencyEvent } from '../../packages/server/src/residency/manager-types';
import { FileRegionStore, layoutFor } from '../../packages/server/src/residency/region-store';
import { resolveSupervisorLimits } from '../../packages/server/src/supervisor/limits';
import {
  type ProductionSupervisorOptions,
  createProductionSupervisor,
} from '../../packages/server/src/supervisor/linux-port';
import type { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import { readRegularFile } from '../server-isolation/bounded-read';
import { type StudyRunConfig, readStudyConfig } from '../server-isolation/study-envelope';
import { createCgroupOutsideProbe } from '../server-limits/outside';
import {
  ACTIVATION_PLAN,
  CASE_IDS,
  CASE_STEPS,
  COUNT_KEYS,
  OUTCOME_CODES,
  SAMPLE_PLAN,
  type WorkbookCaseId,
} from './cases';
import {
  type CasePreflight,
  EVIDENCE_SCHEMA,
  type WorkbookCaseRecord,
  caseReusable,
  evaluateWorkbookEvidence,
  resultRows,
} from './evidence';
import { type Exercise, type ExerciseResult, type ExerciseRig } from './exercise-types';
import {
  type Observer,
  type ObserverSource,
  createObserver,
  liveObserverSource,
} from './observations';
import { PROFILE_ID, WORKBOOK_PROFILE, profileSha256 } from './profile';
import { summarizeActivations } from './activations';
import { summarizeTelemetry } from './telemetry';
import { createLossGate } from './worker-loss';

const MAX_PIN_BYTES = 64 * 1024 * 1024;

/** The hooks that the study adds to every composed supervisor. */
type Hooks = Pick<
  ProductionSupervisorOptions,
  'handoff' | 'onIntakeOpen' | 'onEvent' | 'onResidencyEvent'
>;

/** The live parts of one case. Tests supply fakes; the study binds them to one executor. */
export interface CaseParts {
  /** `executor.open()`: its preflight, or null when it refused. */
  open(): Promise<CasePreflight | null>;
  /** Create the store and the outside reads. Null when either is unusable. */
  prepare(): Promise<ObserverSource | null>;
  /** `createProductionSupervisor` over the executor, the store and the profile limits. */
  compose(hooks: Hooks): { ok: true; value: WorkbookSupervisor } | { ok: false; reason: string };
  launches(): number;
  /** `executor.close()`: the reap code. */
  closeExecutor(): Promise<string>;
  /** Worker groups left, read from outside, or null when unreadable. */
  workerGroupsLeft(): Promise<number | null>;
  /** Dispose the store. True when its file is gone. */
  disposeStore(): Promise<boolean>;
  /** The planned loss of the case (`LossGate.loseWorker`). */
  loseWorker(): Promise<void>;
  /** Monotonic microseconds. */
  now(): number;
}

/** The most steps that a copied result keeps: one more than the longest case, so a long list fails. */
const MAX_COPIED_STEPS = 1 + Math.max(...CASE_IDS.map((c) => CASE_STEPS[c].length));

/**
 * A copy of an exercise result with only the contract fields, bounded, and only allowlisted
 * strings: a case ID, a step of this case, an outcome code and a count key. Any other string
 * becomes '', which the evidence check refuses; its text never reaches a file.
 */
function copyResult(id: WorkbookCaseId, x: ExerciseResult): ExerciseResult {
  const steps = CASE_STEPS[id];
  const pick = (list: readonly string[], v: unknown) =>
    typeof v === 'string' && list.includes(v) ? v : '';
  const counts: Record<string, number> = Object.create(null);
  let n = 0;
  for (const [k, v] of Object.entries(x.counts ?? {})) {
    if (++n > COUNT_KEYS.length + 1) break;
    counts[pick(COUNT_KEYS, k)] =
      typeof v === 'number' && Number.isSafeInteger(v) && v >= 0 ? v : -1;
  }
  return {
    case: pick(CASE_IDS, x.case) as WorkbookCaseId,
    steps: (Array.isArray(x.steps) ? x.steps.slice(0, MAX_COPIED_STEPS) : []).map((s) => ({
      step: pick(steps, s?.step),
      outcome: pick(OUTCOME_CODES, s?.outcome),
    })),
    counts,
    pass: x.pass === true,
  };
}

/** The bounds of one case. The study passes `WORKBOOK_PROFILE`; tests pass smaller ones. */
export interface CaseBounds {
  readonly caseDeadlineMs: number;
  readonly maxSamples: number;
  readonly maxEvents: number;
}

/** The depth of a kept event. A supervisor event is at most two objects deep. */
const MAX_EVENT_DEPTH = 4;

/**
 * A private copy of one received event, frozen at every level. Plain data only: an event that
 * cannot be copied, or that is deeper than `MAX_EVENT_DEPTH`, is not kept (`null`).
 */
function frozenCopy<T>(e: T): T | null {
  let copy: T;
  try {
    copy = structuredClone(e);
  } catch {
    return null;
  }
  const freeze = (v: unknown, depth: number): boolean => {
    if (v === null || typeof v !== 'object') return true;
    if (depth >= MAX_EVENT_DEPTH) return false;
    for (const x of Object.values(v)) if (!freeze(x, depth + 1)) return false;
    Object.freeze(v);
    return true;
  };
  return freeze(copy, 0) ? copy : null;
}

/**
 * One event recording of a case. The recorded list stays private to the study: the exercise
 * reads a frozen list of frozen copies, so it can neither add, remove nor change a recorded
 * event, and the summaries read only what the supervisor sent.
 */
class EventRecording<T> {
  readonly #list: T[] = [];
  #view: readonly T[] | null = null;
  push(e: T): void {
    this.#list.push(e);
    this.#view = null;
  }
  /** The recorded events, for the summaries of the study. */
  get recorded(): readonly T[] {
    return this.#list;
  }
  /** A frozen copy of the list, for the exercise. Its events are the frozen private copies. */
  get view(): readonly T[] {
    return (this.#view ??= Object.freeze([...this.#list]));
  }
}

/** The worker opens of a case, paired from its kept events (`activations.ts`). */
function activationFields(events: readonly SupervisorEvent[]) {
  const { activations, faults } = summarizeActivations(events);
  return { activations, activationFaults: faults };
}

// The outside reading must fall in the lifetime of the expected ready worker. The
// discovery probe checks group identity separately, without publishing any host names.
function sampleWindow(
  id: WorkbookCaseId,
  step: string,
  launches: number,
  events: readonly SupervisorEvent[]
) {
  const plan = ACTIVATION_PLAN[id];
  const index = step === 'load' ? 0 : plan.length - 1;
  if (launches !== index + 1) return false;
  const ready = events.filter((e) => e.kind === 'worker-ready');
  const current = ready[index];
  if (!current || ready.length !== launches) return false;
  const worker = current.worker;
  let views = 0;
  let active = 0;
  for (const e of events) {
    if (!('worker' in e) || e.worker !== worker) continue;
    if (e.kind === 'worker-retired') return false;
    if (e.kind === 'operation-began') active++;
    if (e.kind === 'operation-ended') {
      active--;
      if (e.command === 'view' && e.end === 'completed') views++;
    }
  }
  return active === 0 && views === (step === 'load' ? 0 : plan[index]!.views);
}

/** Run one case and always clean up. A failure becomes a fixed fault code in the record. */
export async function runCase(
  id: WorkbookCaseId,
  parts: CaseParts,
  exercise: Exercise,
  profile: CaseBounds = WORKBOOK_PROFILE
): Promise<WorkbookCaseRecord> {
  const start = parts.now();
  // One budget for the whole case, from its start: preparation, the exercise and the cleanup.
  const deadlineAt = start + profile.caseDeadlineMs * 1000;
  const late = () => parts.now() > deadlineAt;
  const events = new EventRecording<SupervisorEvent>();
  const residencyEvents = new EventRecording<ResidencyEvent>();
  let eventsDropped = 0;
  let windowFaults = 0;
  // One bound for the supervisor and residency events together. Each kept event is a frozen
  // private copy, so neither the sender nor the exercise can change it later. An event that
  // cannot be copied counts as dropped, which refuses the case.
  let eventsKept = 0;
  const keep =
    <T>(list: EventRecording<T>) =>
    (e: T) => {
      const copy = eventsKept < profile.maxEvents ? frozenCopy(e) : null;
      if (copy !== null) {
        eventsKept++;
        list.push(copy);
      } else eventsDropped++;
    };
  let preflight: CasePreflight | null = null;
  let observer: Observer | null = null;
  let supervisor: WorkbookSupervisor | null = null;
  let composeFailed = false;
  let result: ExerciseResult | null = null;
  let fault: string | null = null;
  let supervisorClose: Record<string, number> | null = null;
  let reap = 'not-closed';
  let workerGroupsLeft: number | null = null;
  let storeRemoved = false;
  const controller = new AbortController();
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    preflight = await parts.open();
    const source = preflight === null ? null : await parts.prepare();
    if (preflight === null) fault = 'activation';
    else if (source === null) fault = 'prepare';
    else if (late()) fault = 'deadline';
    else {
      const obs = createObserver(
        source,
        () => parts.now() - start,
        profile.maxSamples,
        SAMPLE_PLAN[id].map(([step]) => step)
      );
      observer = obs;
      let composed = false;
      const rig: ExerciseRig = {
        caseId: id,
        compose(options) {
          if (composed) throw new Error('compose-twice');
          composed = true;
          const made = parts.compose({
            ...(options.handoff === undefined ? {} : { handoff: options.handoff }),
            ...(options.onIntakeOpen === undefined ? {} : { onIntakeOpen: options.onIntakeOpen }),
            onEvent: keep(events),
            onResidencyEvent: keep(residencyEvents),
          });
          if (!made.ok) {
            composeFailed = true;
            throw new Error('compose');
          }
          supervisor = made.value;
          return made.value;
        },
        get events() {
          return events.view;
        },
        get residencyEvents() {
          return residencyEvents.view;
        },
        launches: () => parts.launches(),
        async sample(step) {
          const start = events.recorded.length;
          const ready = sampleWindow(id, step, parts.launches(), events.recorded);
          const sample = await obs.sample(step);
          if (
            !ready ||
            events.recorded.length !== start ||
            !sampleWindow(id, step, parts.launches(), events.recorded)
          )
            windowFaults++;
          return sample;
        },
        now: () => parts.now() - start,
        loseWorker: () =>
          supervisor === null ? Promise.reject(new Error('loss-none')) : parts.loseWorker(),
        signal: controller.signal,
      };
      // The race ends when the remaining budget is spent; the `finally` below aborts the signal
      // before any cleanup.
      const remainingMs = Math.max(0, Math.ceil((deadlineAt - parts.now()) / 1000));
      const deadline = new Promise<'deadline'>((resolve) => {
        timer = setTimeout(() => resolve('deadline'), remainingMs);
      });
      const outcome = await Promise.race([
        exercise(rig).then(
          (r) => ({ r }),
          () => 'threw' as const
        ),
        deadline,
      ]);
      if (outcome === 'deadline') fault = 'deadline';
      else if (outcome === 'threw') fault = composeFailed ? 'compose' : 'exercise-threw';
      else result = copyResult(id, outcome.r);
      // A result or a failure that arrives after the budget is late, whatever it says.
      if (late()) fault = 'deadline';
      if (fault === null && supervisor === null) fault = 'not-composed';
    }
  } catch {
    fault ??= 'harness';
  } finally {
    clearTimeout(timer);
    controller.abort();
    // Cleanup continues after any failure. The namespace is never reused after a failed close.
    try {
      const s = supervisor as WorkbookSupervisor | null;
      if (s !== null) supervisorClose = { ...(await s.close()) };
    } catch {
      fault ??= 'close';
    } finally {
      try {
        reap = await parts.closeExecutor();
        workerGroupsLeft = await parts.workerGroupsLeft();
      } catch {
        fault ??= 'reap';
      } finally {
        storeRemoved = await parts.disposeStore().catch(() => false);
      }
    }
  }
  // The cleanup always finishes, but a cleanup that ends after the budget fails the case.
  if (late()) fault ??= 'cleanup-late';
  const summary = activationFields(events.recorded);
  return {
    case: id,
    preflight,
    samples: observer === null ? [] : [...(observer as Observer).samples],
    exercise: result,
    fault,
    eventsDropped,
    // Only counts under fixed codes leave the case: no event text, ordinal or time.
    telemetry: summarizeTelemetry(events.recorded, residencyEvents.recorded),
    activations: summary.activations,
    activationFaults: summary.activationFaults + windowFaults,
    supervisorClose,
    launches: parts.launches(),
    reap,
    workerGroupsLeft,
    storeRemoved,
  };
}

/** The live parts of one case: a new executor of the design profile and an empty store. */
export function liveParts(config: StudyRunConfig, id: WorkbookCaseId): CaseParts {
  const resolved = validateExecutorConfig(config.executor);
  const limits = resolveSupervisorLimits(WORKBOOK_PROFILE.supervisor);
  if (!resolved.ok || !limits.ok) throw new Error('workbook-config');
  const executor = new LinuxExecutor(resolved.value, {
    host: createNodeHostRunner(resolved.value),
    cgroupFs: createNodeCgroupFs(),
    files: createNodeStagingFiles(),
    clock: nodeClock,
    scheduler: nodeScheduler,
    arch: process.arch,
  });
  const path = config.outputs.store;
  const namespace = resolved.value.namespace;
  // The supervisor gets the forwarding executor; the study keeps open, close and the reads.
  const gate = createLossGate(executor, id);
  let store: FileRegionStore | undefined;
  return {
    async open() {
      const opened = await executor.open();
      return opened.ok
        ? { controllers: [...opened.value.controllers], reaped: opened.value.reaped }
        : null;
    },
    async prepare() {
      const source = liveObserverSource(namespace, executor.workDir);
      if (source === null) return null;
      const residency = limits.value.residency;
      store = await FileRegionStore.create(path, layoutFor(residency), residency.ioChunkBytes);
      return source;
    },
    compose(hooks) {
      if (store === undefined) return { ok: false, reason: 'store' };
      // The raw profile limits: the supervisor resolves them and owns transport and own.
      return createProductionSupervisor({
        executor: gate.executor,
        store,
        limits: WORKBOOK_PROFILE.supervisor,
        sessionFormat: 'workbook',
        measureWorkbookOpen: true,
        ...hooks,
      });
    },
    launches: () => executor.snapshot().launchRequests,
    loseWorker: () => gate.loseWorker(),
    closeExecutor: () => executor.close(),
    async workerGroupsLeft() {
      const probe = createCgroupOutsideProbe({ namespace, workDir: executor.workDir });
      const groups = probe === null ? null : await probe.workerGroups();
      return groups === null ? null : groups.length;
    },
    async disposeStore() {
      await store?.dispose();
      return !existsSync(path);
    },
    now: () => Math.floor(performance.now() * 1000),
  };
}

/** The pins of the configuration, computed again from the bytes of each pinned file. */
export function pinsMatch(config: StudyRunConfig): boolean {
  const hash = (path: string) => {
    const read = readRegularFile(path, MAX_PIN_BYTES);
    return read.ok ? createHash('sha256').update(read.bytes).digest('hex') : null;
  };
  const ex = config.executor;
  return (
    hash(ex.seccompProfile.path) === config.pins.seccompSha256 &&
    hash(ex.gateBundle.path) === config.pins.gateBundleSha256 &&
    hash(ex.payloadBundle.path) === config.pins.payloadBundleSha256 &&
    ex.imageId === config.pins.imageId &&
    config.pins.node === process.version
  );
}

/** The evidence file and the result rows of a study, from its case records. */
export function studyRecords(
  header: Pick<StudyRunConfig, 'profile' | 'pins'>,
  cases: readonly string[],
  records: readonly WorkbookCaseRecord[]
) {
  const evidence = {
    schema: EVIDENCE_SCHEMA,
    profile: header.profile,
    pins: header.pins,
    cases: records,
  };
  const check = evaluateWorkbookEvidence(evidence, { ...header.pins });
  const rows = resultRows(cases, check.gaps);
  return {
    evidence: { ...evidence, verdicts: check },
    rows,
    accepted: check.accepted && rows.every((r) => r.pass),
  };
}

async function writeOnce(path: string, value: unknown, limit: number): Promise<void> {
  const bytes = Buffer.from(JSON.stringify(value));
  if (bytes.length > limit) throw new Error('workbook-output');
  await writeFile(path, bytes, { flag: 'wx', mode: 0o600 });
}

/** Refuse a configuration that this supervisor cannot run, before any case starts. */
export function configRefused(config: StudyRunConfig): boolean {
  const { profile, outputs } = config;
  return (
    config.kind !== 'workbook' ||
    profile.id !== PROFILE_ID ||
    profile.sha256 !== profileSha256() ||
    config.executor.profile !== undefined ||
    config.cases.some((c) => !(CASE_IDS as readonly string[]).includes(c)) ||
    existsSync(outputs.evidence) ||
    existsSync(outputs.results) ||
    !pinsMatch(config)
  );
}

export async function runWorkbookStudy(
  file: string,
  exercise: Exercise,
  partsFor: (config: StudyRunConfig, id: WorkbookCaseId) => CaseParts = liveParts
): Promise<boolean> {
  const read = readStudyConfig(file);
  if (!read.ok) return false;
  const config = read.value;
  if (configRefused(config)) return false;
  const records: WorkbookCaseRecord[] = [];
  for (const id of CASE_IDS) {
    if (!config.cases.includes(id)) continue;
    const record = await runCase(id, partsFor(config, id), exercise);
    records.push(record);
    // A case that did not close and clean up ends the study: the namespace is not reused.
    if (!caseReusable(record)) break;
  }
  const out = studyRecords(config, config.cases, records);
  await writeOnce(config.outputs.evidence, out.evidence, config.limits.evidenceBytes);
  await writeOnce(config.outputs.results, out.rows, config.limits.resultsBytes);
  return out.accepted;
}
