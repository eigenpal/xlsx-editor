// The launcher runs this supervisor in the workbook study scope. Each case owns a new
// executor, writer and store. A recovery replaces only the worker of the edited workbook.
import { existsSync, realpathSync } from 'node:fs';
import { writeFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import type { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import { resultRows, supervisorClean } from '../server-calculation/evidence';
import { PROFILE_ID, WORKBOOK_PROFILE, profileSha256 } from '../server-calculation/profile';
import { type CaseParts, pinsMatch } from '../server-calculation/study-run';
import { type StudyRunConfig, readStudyConfig } from '../server-isolation/study-envelope';
import { liveWriterParts } from '../server-writer/study-run';
import { CASE_IDS, EVIDENCE_SCHEMA, type QuantityCaseId } from './cases';
import { checkQuantityEvidence } from './evidence';
import { copyQuantityRun, type QuantityRun } from './metrics';
import { runQuantityFixture } from './run';

export function quantityConfigRefused(config: StudyRunConfig, pins = pinsMatch): boolean {
  const { profile, outputs } = config;
  return (
    config.kind !== 'quantity' ||
    profile.id !== PROFILE_ID ||
    profile.sha256 !== profileSha256() ||
    config.executor.profile !== undefined ||
    config.cases.length !== CASE_IDS.length ||
    !CASE_IDS.every((id, i) => config.cases[i] === id) ||
    existsSync(outputs.evidence) ||
    existsSync(outputs.results) ||
    !pins(config)
  );
}

export async function runQuantityCase(id: QuantityCaseId, parts: CaseParts) {
  const start = parts.now();
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), WORKBOOK_PROFILE.caseDeadlineMs);
  let preflight: Awaited<ReturnType<CaseParts['open']>> = null;
  let run: QuantityRun | null = null;
  let supervisor: WorkbookSupervisor | null = null;
  let supervisorClose: Awaited<ReturnType<WorkbookSupervisor['close']>> | null = null;
  let reap = 'not-closed';
  let groupsLeft: number | null = null;
  let disposed = false;
  let fault: string | null = null;
  let launches = 0;
  try {
    preflight = await parts.open();
    if (
      preflight?.reaped !== 'clean' ||
      preflight.controllers.length !== 3 ||
      !['cpu', 'memory', 'pids'].every((c) => preflight!.controllers.includes(c))
    )
      fault = 'activation';
    else if (!(await parts.prepare())) fault = 'prepare';
    else if (controller.signal.aborted) fault = 'deadline';
    else {
      run = copyQuantityRun(
        await runQuantityFixture(
          {
            compose(hooks) {
              const made = parts.compose(hooks);
              if (made.ok) supervisor = made.value;
              return made;
            },
            now: () => parts.now(),
            launches: () => parts.launches(),
            loseWorker: () => parts.loseWorker(),
          },
          { recover: id === 'quantity-recover', signal: controller.signal }
        )
      );
      if (run === null) fault = 'exercise';
    }
  } catch {
    fault = 'harness';
  } finally {
    controller.abort();
    clearTimeout(timer);
    try {
      const current = supervisor as WorkbookSupervisor | null;
      // The exercise also closes its session owners on early exit. Close is idempotent.
      if (current !== null) supervisorClose = { ...(await current.close()) };
      launches = parts.launches();
    } catch {
      fault ??= 'close';
    }
    try {
      reap = await parts.closeExecutor();
      groupsLeft = await parts.workerGroupsLeft();
    } catch {
      fault ??= 'reap';
    }
    try {
      disposed = await parts.disposeStore();
    } catch {
      fault ??= 'dispose';
    }
  }
  const elapsedUs = parts.now() - start;
  if (elapsedUs > WORKBOOK_PROFILE.caseDeadlineMs * 1000) fault ??= 'deadline';
  return {
    id,
    preflight,
    run,
    supervisorClose,
    reap,
    groupsLeft,
    disposed,
    elapsedUs,
    launches,
    fault,
  };
}

async function writeOnce(path: string, value: unknown, limit: number) {
  const bytes = Buffer.from(JSON.stringify(value));
  if (bytes.length > limit) throw new Error('quantity-output');
  await writeFile(path, bytes, { flag: 'wx', mode: 0o600 });
}

export async function runQuantityStudy(file: string) {
  const read = readStudyConfig(file);
  if (!read.ok || quantityConfigRefused(read.value)) return false;
  const config = read.value;
  const cases: Awaited<ReturnType<typeof runQuantityCase>>[] = [];
  for (const id of CASE_IDS) {
    const record = await runQuantityCase(
      id,
      liveWriterParts(config, id === 'quantity-recover' ? 'recover' : 'history')
    );
    cases.push(record);
    if (
      !record.disposed ||
      record.groupsLeft !== 0 ||
      record.reap !== 'clean' ||
      !supervisorClean(record.supervisorClose && { ...record.supervisorClose })
    )
      break;
  }
  const evidence = { schema: EVIDENCE_SCHEMA, profile: config.profile, pins: config.pins, cases };
  const check = checkQuantityEvidence(evidence, config.pins);
  const rows = resultRows(CASE_IDS, check.gaps);
  await writeOnce(config.outputs.evidence, evidence, config.limits.evidenceBytes);
  await writeOnce(config.outputs.results, rows, config.limits.resultsBytes);
  return check.accepted && rows.every((r) => r.pass);
}

if (process.argv[1] && realpathSync(process.argv[1]) === fileURLToPath(import.meta.url)) {
  try {
    process.exitCode =
      process.argv.length === 3 && (await runQuantityStudy(process.argv[2]!)) ? 0 : 1;
  } catch {
    process.exitCode = 1;
  }
}
