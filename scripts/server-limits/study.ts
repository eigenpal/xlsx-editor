// Supervisor entry of the local nine-case resource study. The host launcher bundles it as
// study.mjs and starts it inside the verified run scope (server-workbook-calculation 1.4).
// The studies use only fixed synthetic inputs. Each failure case starts with a new executor,
// empty store and lowered worker limit. The enclosing process checks cleanup again after exit.
import { existsSync, realpathSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { unlink, writeFile } from 'node:fs/promises';
import { validateExecutorConfig } from '../../packages/server/src/isolation/config';
import { LinuxExecutor } from '../../packages/server/src/isolation/executor';
import {
  createNodeCgroupFs,
  createNodeHostRunner,
  nodeClock,
  nodeScheduler,
} from '../../packages/server/src/isolation/node-host';
import { createNodeStagingFiles } from '../../packages/server/src/isolation/staging';
import { FileRegionStore } from '../../packages/server/src/residency/region-store';
import {
  type SliceReading,
  type StudyRunConfig,
  readStudyConfig,
} from '../server-isolation/study-envelope';
import { CASE_IDS, CASE_OWNERS, type CaseId } from './cases';
import { EVIDENCE_SCHEMA, caseRowGaps, preflightGaps } from './case-check';
import {
  LIMITS_EXECUTOR_LOWERING,
  PRODUCED_CASES,
  PRODUCERS,
  caseStoreLayout,
  createLiveRig,
  liveEvidenceRow,
  type LiveCaseRig,
  type ProducedCaseId,
} from './failure-cases';
import type { Rec } from './json';
import { createNodeProducerDeps } from './node-deps';
import { createCgroupOutsideProbe, createFileSentinel, type GroupLimitsReading } from './outside';
import { buildPart, pinCheck, resultRows } from './part';
import { REDUCED_WORKER_MEMORY_BYTES } from './payload';
import { readPins, runLimitsProducer } from './producer';
import { PROFILE_ID, profileSha256 } from './profile';

type Config = StudyRunConfig;

/** Preserve the kernel readings. The profile states what to expect, never what was measured. */
function sliceValues({ files }: SliceReading) {
  return {
    memoryMax: files['memory.max'],
    swapMax: files['memory.swap.max'],
    cpuMax: files['cpu.max'],
    pidsMax: files['pids.max'],
  };
}

export function checkedLimits(
  reading: GroupLimitsReading,
  config: Config,
  controllers: readonly string[],
  reaped: string
): Rec | null {
  const { memoryMaxBytes, swapMaxBytes, cpuQuotaMicros, cpuPeriodMicros, pidsMax } = reading;
  if (memoryMaxBytes !== REDUCED_WORKER_MEMORY_BYTES) return null;
  const preflight = {
    parent: sliceValues(config.envelope.parent),
    work: sliceValues(config.envelope.work),
    worker: {
      memoryMax: String(memoryMaxBytes),
      swapMax: String(swapMaxBytes),
      cpuMax: String(cpuQuotaMicros) + ' ' + String(cpuPeriodMicros),
      pidsMax: String(pidsMax),
    },
    controllers: [...controllers],
    reaped,
  };
  return preflightGaps(preflight, true).length === 0 ? preflight : null;
}

interface FailureResult {
  readonly row: Rec;
  readonly preflight: Rec | null;
}

async function failureCase(config: Config, id: ProducedCaseId): Promise<FailureResult> {
  const resolved = validateExecutorConfig({
    ...config.executor,
    profile: LIMITS_EXECUTOR_LOWERING,
  });
  const layout = caseStoreLayout(id);
  if (!resolved.ok || !layout) throw new Error('limits-config');
  let rig: LiveCaseRig | undefined;
  const executor = new LinuxExecutor(resolved.value, {
    onWorkerMeter: (r) => rig?.onWorkerMeter(r),
    host: createNodeHostRunner(resolved.value),
    cgroupFs: createNodeCgroupFs(),
    files: createNodeStagingFiles(),
    clock: nodeClock,
    scheduler: nodeScheduler,
    arch: process.arch,
  });
  const opened = await executor.open();
  if (!opened.ok) throw new Error('limits-activation');
  const path = config.outputs.store;
  const marker = path + '.prior';
  let store: FileRegionStore | undefined;
  let ownsMarker = false;
  try {
    const outside = createCgroupOutsideProbe({
      namespace: resolved.value.namespace,
      workDir: executor.workDir,
    });
    if (!outside) throw new Error('limits-outside');
    store = await FileRegionStore.create(path, layout, 64 * 1024);
    const sentinel = id === 'memory' ? await createFileSentinel(marker) : null;
    if (id === 'memory' && !sentinel) throw new Error('limits-sentinel');
    ownsMarker = sentinel !== null;
    const created = createLiveRig({
      caseId: id,
      executor,
      store,
      outside,
      ...(sentinel ? { sentinel } : {}),
    });
    if (!created.ok) throw new Error('limits-rig');
    rig = created.rig;
    const result = await PRODUCERS[id](rig);
    const raw = liveEvidenceRow(result);
    if (!raw || raw.id !== id) throw new Error('limits-provenance');
    const readings = result.observedLimits.map((r) =>
      checkedLimits(r, config, opened.value.controllers, opened.value.reaped)
    );
    const verified =
      readings.length === (id === 'second-session' ? 2 : 1) && readings.every(Boolean);
    const data = { ...raw, steps: result.steps, observedLimits: result.observedLimits };
    const accepted = verified && raw.outcome === 'pass' && caseRowGaps(id, data).length === 0;
    return {
      preflight: verified ? readings[0]! : null,
      row: { ...data, outcome: raw.outcome === 'skipped' ? 'skipped' : accepted ? 'pass' : 'fail' },
    };
  } finally {
    // Cleanup continues even if a diagnostic reader or an executor close fails. Never reuse
    // this namespace in the study after any cleanup failure.
    try {
      await rig?.finish();
    } finally {
      try {
        if ((await executor.close()) !== 'clean') throw new Error('limits-reap');
      } finally {
        try {
          await store?.dispose();
        } finally {
          if (ownsMarker) await unlink(marker);
        }
        if (existsSync(path)) throw new Error('limits-store');
      }
    }
  }
}

async function writeOnce(path: string, value: unknown, limit: number): Promise<void> {
  const bytes = Buffer.from(JSON.stringify(value));
  if (bytes.length > limit) throw new Error('limits-output');
  await writeFile(path, bytes, { flag: 'wx', mode: 0o600 });
}

/** Join the two result sets in the order of the requested cases. A subset remains diagnostic. */
export function rowsFor(cases: readonly string[], parts: readonly Rec[]) {
  return cases.map((name) => {
    const owner = CASE_IDS.includes(name as CaseId) ? CASE_OWNERS[name as CaseId] : null;
    const matches = parts.filter((part) => part.owner === owner);
    if (!owner || matches.length !== 1) return { case: name, pass: false };
    return resultRows(matches[0]!, [name])[0]!;
  });
}

export async function runStudy(file: string): Promise<boolean> {
  const read = readStudyConfig(file);
  if (!read.ok) return false;
  const config = read.value;
  const { pins, profile, cases, outputs } = config;
  if (
    config.kind !== 'limits' ||
    profile.id !== PROFILE_ID ||
    profile.sha256 !== profileSha256() ||
    config.executor.profile !== undefined ||
    pins.node !== process.version ||
    existsSync(outputs.evidence) ||
    existsSync(outputs.results)
  )
    return false;
  const deps = createNodeProducerDeps({
    executor: config.executor,
    storePath: outputs.store,
    commit: pins.commit,
  });
  if (!deps.ok) return false;
  const checked = pinCheck(pins, await readPins(deps.value));
  if (!Object.values(checked).every((v) => v === 'match')) return false;
  const parts: Rec[] = [];
  if (cases.some((id) => CASE_OWNERS[id as CaseId] === 'limits-producer')) {
    const result = await runLimitsProducer(deps.value);
    parts.push(buildPart(result, { profile, pins }));
    if (result.reaps.some((r) => r !== 'clean') || existsSync(outputs.store)) return false;
  }
  const failures = PRODUCED_CASES.filter((id) => cases.includes(id));
  if (failures.length > 0) {
    const rows: Rec[] = [];
    let preflight: Rec | null = null;
    for (const id of failures) {
      const result = await failureCase(config, id);
      rows.push(result.row);
      if (!result.preflight) break;
      preflight = result.preflight;
    }
    parts.push({
      schema: EVIDENCE_SCHEMA,
      owner: 'failure-producer',
      profile,
      pins,
      pinCheck: checked,
      preflight,
      supervisorReap: 'clean',
      cases: rows,
    });
  }
  const results = rowsFor(cases, parts);
  await writeOnce(
    outputs.evidence,
    { schema: EVIDENCE_SCHEMA, profile, pins, parts },
    config.limits.evidenceBytes
  );
  await writeOnce(outputs.results, results, config.limits.resultsBytes);
  return results.every((r) => r.pass);
}

// The entry point is the fixed bundle from the host launcher. Importing the module runs no job.
if (process.argv[1] && realpathSync(process.argv[1]) === fileURLToPath(import.meta.url)) {
  try {
    process.exitCode = process.argv.length === 3 && (await runStudy(process.argv[2]!)) ? 0 : 1;
  } catch {
    process.exitCode = 1;
  }
}
