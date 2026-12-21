// A single, opt-in manual session, inside the writer study envelope.
// Only the synthetic quantity workbook is available. These counters describe
// the session and cleanup. They do not qualify a calculation mode.
import { existsSync, realpathSync } from 'node:fs';
import { writeFile } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';
import type { WorkbookSupervisor } from '../../packages/server/src/supervisor/supervisor';
import { supervisorClean } from '../server-calculation/evidence';
import { PROFILE_ID, profileSha256 } from '../server-calculation/profile';
import { type CaseParts, pinsMatch } from '../server-calculation/study-run';
import { readStudyConfig, type StudyRunConfig } from '../server-isolation/study-envelope';
import { liveWriterParts } from '../server-writer/study-run';
import { API_PORT, CASE_IDS, ORIGIN, SCHEMA, SESSION_MS } from './cases';
import { connectItems } from './session';

export function acceptsSession(config: StudyRunConfig, pins = pinsMatch) {
  return (
    config.kind === 'connected' &&
    config.profile.id === PROFILE_ID &&
    config.profile.sha256 === profileSha256() &&
    config.executor.profile === undefined &&
    config.cases.length === 1 &&
    config.cases[0] === CASE_IDS[0] &&
    !existsSync(config.outputs.evidence) &&
    !existsSync(config.outputs.results) &&
    pins(config)
  );
}

export async function serve(
  parts: CaseParts,
  options: { origin: string; port: number; signal: AbortSignal; ready?: (url: string) => void }
) {
  let supervisor: WorkbookSupervisor | null = null;
  let session: Awaited<ReturnType<typeof connectItems>> | null = null;
  let clean = false,
    disposed = false,
    groupsLeft: number | null = null,
    reap = 'not-closed',
    detached = false;
  let fault: string | null = null;
  let phase = 'preflight';
  const signal = options.signal;
  let end!: () => void;
  const ended = new Promise<void>((resolve) => {
    end = resolve;
  });
  signal.addEventListener('abort', end, { once: true });
  try {
    const pre = await parts.open();
    if (
      pre?.reaped !== 'clean' ||
      pre.controllers.length !== 3 ||
      !['cpu', 'memory', 'pids'].every((c) => pre.controllers.includes(c))
    )
      throw Error();
    phase = 'prepare';
    if (signal.aborted || !(await parts.prepare())) throw Error();
    phase = 'compose';
    const result = parts.compose({ handoff: async () => ({ kind: 'handed-off' }) });
    if (!result.ok) throw Error();
    supervisor = result.value;
    phase = 'open';
    if (signal.aborted) throw Error();
    session = await connectItems(supervisor, {
      allowedOrigin: options.origin,
      port: options.port,
      onDetach: () => {
        detached = true;
        end();
      },
    });
    phase = 'wait';
    options.ready?.(session.url);
    if (!signal.aborted) await ended;
    if (!detached) fault = 'expired';
  } catch {
    fault = phase;
  } finally {
    signal.removeEventListener('abort', end);
    try {
      await session?.close();
    } catch {
      fault ??= 'close-session';
    }
    try {
      if (supervisor) clean = supervisorClean({ ...(await supervisor.close()) });
    } catch {
      fault ??= 'close-supervisor';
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
  const counters = session?.counters() ?? null;
  const launches = parts.launches();
  const pass =
    fault === null &&
    detached &&
    clean &&
    disposed &&
    groupsLeft === 0 &&
    reap === 'clean' &&
    launches > 0 &&
    counters?.attaches === 1 &&
    counters.channels > 0 &&
    counters.delivered > 0 &&
    counters.sends > 0 &&
    counters.saveFaults === 0;
  return { pass, fault, launches, detached, clean, disposed, groupsLeft, reap, counters };
}

async function writeOnce(path: string, value: unknown, limit: number) {
  const bytes = Buffer.from(JSON.stringify(value));
  if (bytes.length > limit) throw Error('output-limit');
  await writeFile(path, bytes, { flag: 'wx', mode: 0o600 });
}

export async function runSession(file: string) {
  const read = readStudyConfig(file);
  if (!read.ok || !acceptsSession(read.value)) return false;
  const config = read.value;
  const signal = AbortSignal.timeout(SESSION_MS);
  const record = await serve(liveWriterParts(config, 'history'), {
    port: API_PORT,
    origin: ORIGIN,
    signal,
  });
  const evidence = {
    schema: SCHEMA,
    profile: config.profile,
    pins: config.pins,
    cases: [{ id: CASE_IDS[0], ...record }],
  };
  await writeOnce(config.outputs.evidence, evidence, config.limits.evidenceBytes);
  await writeOnce(
    config.outputs.results,
    [{ case: CASE_IDS[0], pass: record.pass }],
    config.limits.resultsBytes
  );
  return record.pass;
}
if (process.argv[1] && realpathSync(process.argv[1]) === fileURLToPath(import.meta.url)) {
  try {
    process.exitCode = process.argv.length === 3 && (await runSession(process.argv[2]!)) ? 0 : 1;
  } catch {
    process.exitCode = 1;
  }
}
