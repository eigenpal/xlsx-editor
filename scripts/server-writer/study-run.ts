// The supervisor side of the isolated writer study (server-workbook-calculation task 2.3; design
// section 6 for the worker group and its cleanup). Development-only. ECMA-376 is silent on server
// resources.
//
// This is the case runner of the workbook study (`scripts/server-calculation/study-run.ts`) for
// editable sessions. It keeps the same boundary and the same pinned profile: each case runs with
// a new executor of the design profile (no lowering), an empty file store of the profile layout
// and one production supervisor with `sessionFormat: 'editable'` and the writer payload. The
// study checks the executor preflight, reads the worker groups from outside at each step that
// the exercise names, holds the case deadline, records the events and the supervisor close
// report, and always closes the supervisor, reaps the namespace and removes the store, even
// after a failure. A case that did not leave the namespace clean ends the study. The study never
// retries a case.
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
import { createProductionSupervisor } from '../../packages/server/src/supervisor/linux-port';
import type { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry';
import { type StudyRunConfig, readStudyConfig } from '../server-isolation/study-envelope';
import { createCgroupOutsideProbe } from '../server-limits/outside';
import {
  type Observer,
  createObserver,
  liveObserverSource,
} from '../server-calculation/observations';
import { PROFILE_ID, WORKBOOK_PROFILE, profileSha256 } from '../server-calculation/profile';
import { type CaseBounds, type CaseParts, pinsMatch } from '../server-calculation/study-run';
import { summarizeTelemetry } from '../server-calculation/telemetry';
import { createLossGate } from '../server-calculation/worker-loss';
import {
  ACTIVATION_PLAN,
  CASE_IDS,
  CASE_STEPS,
  COUNT_KEYS,
  OUTCOME_CODES,
  SAMPLE_PLAN,
  type WriterCaseId,
} from './cases';
import {
  EVIDENCE_SCHEMA,
  type WriterCaseRecord,
  caseReusable,
  evaluateWriterEvidence,
} from './evidence';
import { resultRows } from '../server-calculation/evidence';
import { expectedEvents, generalEvent, sequenceFaults, summarizeWriterActivations } from './events';
import type { WriterExercise, WriterResult, WriterRig } from './exercise-types';

/** The most steps that a copied result keeps: one more than the longest case, so a long list fails. */
const MAX_COPIED_STEPS = 1 + Math.max(...CASE_IDS.map((c) => CASE_STEPS[c].length));

/**
 * A copy of an exercise result with only the contract fields, bounded, and only allowlisted
 * strings: a case ID, a step of this case, an outcome code and a count key. Any other string
 * becomes '', which the evidence check refuses; its text never reaches a file.
 */
function copyResult(id: WriterCaseId, x: WriterResult): WriterResult {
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
    case: pick(CASE_IDS, x.case) as WriterCaseId,
    steps: (Array.isArray(x.steps) ? x.steps.slice(0, MAX_COPIED_STEPS) : []).map((s) => ({
      step: pick(steps, s?.step),
      outcome: pick(OUTCOME_CODES, s?.outcome),
    })),
    counts,
    pass: x.pass === true,
  };
}

/** The depth of a kept event. A supervisor event is at most two objects deep. */
const MAX_EVENT_DEPTH = 4;

/** A private copy of one event, frozen at every level, or null when it cannot be copied. */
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

/** The recorded events of a case. The exercise reads only a frozen list of frozen copies. */
class EventRecording<T> {
  readonly #list: T[] = [];
  #view: readonly T[] | null = null;
  push(e: T): void {
    this.#list.push(e);
    this.#view = null;
  }
  get recorded(): readonly T[] {
    return this.#list;
  }
  get view(): readonly T[] {
    return (this.#view ??= Object.freeze([...this.#list]));
  }
}

/**
 * The completed client operations that the current worker must have served at each outside
 * reading: none at the load or right after a reopen; at the recovery reading, the retried write
 * and no page; before the close, the whole plan of the last worker.
 */
function windowWork(id: WriterCaseId, step: string): { views: number; writes: number } {
  const plan = ACTIVATION_PLAN[id];
  if (step === 'load' || step === 'reopen') return { views: 0, writes: 0 };
  if (step === 'recover') return { views: 0, writes: 1 };
  const last = plan[plan.length - 1]!;
  return { views: last.views, writes: last.writes };
}

/** The outside reading must fall in the life of the expected ready and idle worker. */
function sampleWindow(
  id: WriterCaseId,
  step: string,
  launches: number,
  events: readonly SupervisorEvent[]
) {
  const plan = ACTIVATION_PLAN[id];
  const index = step === 'load' ? 0 : plan.length - 1;
  if (launches !== index + 1) return false;
  // The full sequence is checked separately. Fix the sample's position in it too.
  // A finished write job can still have a confirmation outstanding.
  const sequence = expectedEvents(id);
  // The load and a reopen read the worker right after it became ready.
  const boundary =
    step === 'load' || step === 'reopen'
      ? sequence.findIndex((e) => e.kind === 'worker-ready' && e.worker === launches) + 1
      : step === 'recover'
        ? sequence.findIndex(
            (e) => e.kind === 'operation-began' && e.worker === launches && e.command === 'view'
          )
        : sequence.length - 1;
  if (events.length !== boundary) return false;
  const ready = events.filter((e) => e.kind === 'worker-ready');
  const current = ready[index];
  if (!current || ready.length !== launches) return false;
  const worker = current.worker;
  const want = windowWork(id, step);
  let views = 0;
  let writes = 0;
  let active = 0;
  for (const e of events) {
    if (!('worker' in e) || e.worker !== worker) continue;
    if (e.kind === 'worker-retired') return false;
    if (e.kind === 'operation-began') active++;
    if (e.kind === 'operation-ended') {
      active--;
      if (e.end === 'completed' && e.command === 'view') views++;
      if (e.end === 'completed' && e.command === 'write') writes++;
    }
  }
  return active === 0 && views === want.views && writes === want.writes;
}

/** Run one case and always clean up. A failure becomes a fixed fault code in the record. */
export async function runWriterCase(
  id: WriterCaseId,
  parts: CaseParts,
  exercise: WriterExercise,
  profile: CaseBounds = WORKBOOK_PROFILE
): Promise<WriterCaseRecord> {
  const start = parts.now();
  const deadlineAt = start + profile.caseDeadlineMs * 1000;
  const late = () => parts.now() > deadlineAt;
  const events = new EventRecording<SupervisorEvent>();
  const residencyEvents = new EventRecording<ResidencyEvent>();
  let eventsDropped = 0;
  let windowFaults = 0;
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
  let preflight: WriterCaseRecord['preflight'] = null;
  let observer: Observer | null = null;
  let supervisor: WorkbookSupervisor | null = null;
  let composeFailed = false;
  let result: WriterResult | null = null;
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
      const rig: WriterRig = {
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
          const before = events.recorded.length;
          const ready = sampleWindow(id, step, parts.launches(), events.recorded);
          const sample = await obs.sample(step);
          if (
            !ready ||
            events.recorded.length !== before ||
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
      if (late()) fault = 'deadline';
      if (fault === null && supervisor === null) fault = 'not-composed';
    }
  } catch {
    fault ??= 'harness';
  } finally {
    clearTimeout(timer);
    controller.abort();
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
  if (late()) fault ??= 'cleanup-late';
  const summary = summarizeWriterActivations(events.recorded);
  return {
    case: id,
    preflight,
    samples: observer === null ? [] : [...(observer as Observer).samples],
    exercise: result,
    fault,
    eventsDropped,
    telemetry: summarizeTelemetry(events.recorded.filter(generalEvent), residencyEvents.recorded),
    activations: summary.activations,
    activationFaults: summary.faults + sequenceFaults(id, events.recorded) + windowFaults,
    supervisorClose,
    launches: parts.launches(),
    reap,
    workerGroupsLeft,
    storeRemoved,
  };
}

/** The live parts of one case: a new executor of the design profile and an empty store. */
export function liveWriterParts(config: StudyRunConfig, id: WriterCaseId): CaseParts {
  const resolved = validateExecutorConfig(config.executor);
  const limits = resolveSupervisorLimits(WORKBOOK_PROFILE.supervisor);
  if (!resolved.ok || !limits.ok) throw new Error('writer-config');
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
  // The gate allows its one planned loss only in `recover`. Every other case maps to a case of
  // the gate that refuses a loss.
  const gate = createLossGate(executor, id === 'recover' ? 'recover' : 'stored-values');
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
      // The raw profile limits of the workbook study: the supervisor resolves them, and its
      // editable sessions need the journal and receipt regions that this layout holds.
      return createProductionSupervisor({
        executor: gate.executor,
        store,
        limits: WORKBOOK_PROFILE.supervisor,
        sessionFormat: 'editable',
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

/** The evidence file and the result rows of a study, from its case records. */
export function writerStudyRecords(
  header: Pick<StudyRunConfig, 'profile' | 'pins'>,
  cases: readonly string[],
  records: readonly WriterCaseRecord[]
) {
  const evidence = {
    schema: EVIDENCE_SCHEMA,
    profile: header.profile,
    pins: header.pins,
    cases: records,
  };
  const check = evaluateWriterEvidence(evidence, { ...header.pins });
  const rows = resultRows(cases, check.gaps);
  return {
    evidence: { ...evidence, verdicts: check },
    rows,
    accepted: check.accepted && rows.every((r) => r.pass),
  };
}

async function writeOnce(path: string, value: unknown, limit: number): Promise<void> {
  const bytes = Buffer.from(JSON.stringify(value));
  if (bytes.length > limit) throw new Error('writer-output');
  await writeFile(path, bytes, { flag: 'wx', mode: 0o600 });
}

/** Refuse a configuration that this supervisor cannot run, before any case starts. */
export function configRefused(config: StudyRunConfig, pins = pinsMatch): boolean {
  const { profile, outputs } = config;
  return (
    config.kind !== 'writer' ||
    profile.id !== PROFILE_ID ||
    profile.sha256 !== profileSha256() ||
    config.executor.profile !== undefined ||
    config.cases.some((c) => !(CASE_IDS as readonly string[]).includes(c)) ||
    existsSync(outputs.evidence) ||
    existsSync(outputs.results) ||
    !pins(config)
  );
}

export async function runWriterStudy(
  file: string,
  exercise: WriterExercise,
  partsFor: (config: StudyRunConfig, id: WriterCaseId) => CaseParts = liveWriterParts
): Promise<boolean> {
  const read = readStudyConfig(file);
  if (!read.ok) return false;
  const config = read.value;
  if (configRefused(config)) return false;
  const records: WriterCaseRecord[] = [];
  for (const id of CASE_IDS) {
    if (!config.cases.includes(id)) continue;
    const record = await runWriterCase(id, partsFor(config, id), exercise);
    records.push(record);
    // A case that did not close and clean up ends the study: the namespace is not reused.
    if (!caseReusable(record)) break;
  }
  const out = writerStudyRecords(config, config.cases, records);
  await writeOnce(config.outputs.evidence, out.evidence, config.limits.evidenceBytes);
  await writeOnce(config.outputs.results, out.rows, config.limits.resultsBytes);
  return out.accepted;
}
