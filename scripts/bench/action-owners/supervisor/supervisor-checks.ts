// Executed checks of `WorkbookSupervisor.close` (server-workbook-calculation task 1.3, design
// section 6). Each check composes the production supervisor with `createProductionSupervisor`
// over the real `LinuxExecutor` and the real worker gate, on the isolation owner's trusted
// in-memory host (`FakeWorld`), with a real `FileRegionStore` over one 16 KiB temporary file. The
// payload is `capsuleRun` with one trusted synthetic `compute` that waits for its abort signal.
// Nothing starts a process or reads host state. Time is the process clock with tiny budgets.
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  FAST,
  FakeWorld,
  makeExecutor,
  testConfig,
} from '../../../../packages/server/src/isolation/__tests__/fake-host.ts';
import type { LinuxExecutor } from '../../../../packages/server/src/isolation/executor.ts';
import {
  FileRegionStore,
  layoutFor,
} from '../../../../packages/server/src/residency/region-store.ts';
import { capsuleRun } from '../../../../packages/server/src/supervisor/capsule-payload.ts';
import { createProductionSupervisor } from '../../../../packages/server/src/supervisor/linux-port.ts';
import type { WorkbookSupervisor } from '../../../../packages/server/src/supervisor/supervisor.ts';
import type { SupervisorCloseReport } from '../../../../packages/server/src/supervisor/supervisor-types.ts';
import { code, runCase, until, type Observation } from './observe.ts';
import { TINY_RESIDENCY, tinyProfile } from './region-checks.ts';
import { SUPERVISOR_CLOSE } from './subjects.ts';
import { loadedIdentity } from './harness.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const SUPERVISOR_IDENTITY = loadedIdentity('supervisor');

const MIB = 1024 * 1024;

/** Trusted lower limits: the tiny residency profile and small reservations. */
export const SUPERVISOR_LIMITS = Object.freeze({
  residency: TINY_RESIDENCY,
  supervisor: {
    residentReserveBytes: 4 * MIB,
    echoOverheadBytes: 64 * 1024,
    computeBytes: 2 * MIB,
  },
});

const KEY = Object.freeze({ tenant: 1, workbook: 11, session: 101 });
/** The compute revision that waits for its abort signal, at most `WAIT_CAP_MS`. */
const WAIT = 2;
const WAIT_CAP_MS = 2_000;
const STEP_WAIT_MS = 2_000;

export interface Composition {
  readonly world: FakeWorld;
  readonly executor: LinuxExecutor;
  readonly supervisor: WorkbookSupervisor;
  /** Closes the supervisor. A fault control substitutes a close that does not shut down. */
  close: () => Promise<SupervisorCloseReport>;
  dispose(): Promise<string>;
}

/** The closing step of a check. The checks call the real `close`. */
export type CloseStep = (supervisor: WorkbookSupervisor) => Promise<SupervisorCloseReport>;
const realClose: CloseStep = (supervisor) => supervisor.close();

/** A trusted handoff that confirms every release: no acknowledged edit exists in these runs. */
const confirm = async () => ({ kind: 'handed-off' as const });

async function compose(
  closeStep: CloseStep,
  groupRemains = false,
  handoff = false
): Promise<Composition> {
  const world = new FakeWorld();
  world.faults.payload = {
    run: capsuleRun({
      compute: async ({ revision, signal }) => {
        if (revision !== WAIT) return;
        await new Promise<void>((resolve) => {
          if (signal.aborted) return resolve();
          const timer = setTimeout(resolve, WAIT_CAP_MS);
          (timer as { unref?: () => void }).unref?.();
          signal.addEventListener(
            'abort',
            () => {
              clearTimeout(timer);
              resolve();
            },
            { once: true }
          );
        });
      },
    }),
  };
  if (groupRemains) world.faults.sliceStays = true;
  const executor = makeExecutor(world, testConfig(FAST));
  const opened = await executor.open();
  if (!opened.ok) throw new Error('executor');
  const dir = await mkdtemp(join(tmpdir(), 'xlsx-supervisor-check-'));
  const profile = tinyProfile();
  const store = await FileRegionStore.create(
    join(dir, 'regions.bin'),
    layoutFor(profile),
    profile.ioChunkBytes
  );
  const created = createProductionSupervisor({
    executor,
    store,
    limits: SUPERVISOR_LIMITS,
    ...(handoff ? { handoff: confirm } : {}),
  });
  if (!created.ok) throw new Error('supervisor');
  const supervisor = created.value;
  return {
    world,
    executor,
    supervisor,
    close: () => closeStep(supervisor),
    async dispose() {
      await supervisor.close();
      world.faults.sliceStays = false;
      const reap = await executor.close();
      await store.dispose();
      await rm(dir, { recursive: true, force: true });
      return reap;
    },
  };
}

function report(r: SupervisorCloseReport) {
  return [
    ['res', r.residents],
    ['jobs', r.jobsCancelled],
    ['unver', r.unverifiedCleanups],
  ] as const;
}

/** A resident worker runs one compute when the supervisor closes. */
export async function closeActive(closeStep: CloseStep = realClose) {
  const c = await compose(closeStep);
  let disposed = false;
  try {
    const opened = await c.supervisor.open(KEY);
    if (!opened.ok) return code([['open', opened.reason]]);
    const ends: { cause: string; shutdown: boolean }[] = [];
    c.supervisor.submit({
      kind: 'compute',
      ...KEY,
      request: 1,
      revision: WAIT,
      sink: { ended: (e) => ends.push({ cause: e.cause, shutdown: e.shutdown }) },
    });
    const running = await until(
      () => c.supervisor.counters().supervisor.activeOperations === 1,
      STEP_WAIT_MS
    );
    if (!running) return code([['running', 'no']]);
    const r = await c.close();
    const end =
      ends.length === 1
        ? ends[0]!
        : { cause: ends.length === 0 ? 'none' : 'many', shutdown: false };
    const workers = c.world.containers.size;
    const reap = await c.dispose();
    disposed = true;
    return code([
      ...report(r),
      ['end', end.cause],
      ['shut', end.shutdown ? 'yes' : 'no'],
      ['w', workers],
      ['reap', reap],
    ]);
  } finally {
    if (!disposed) await c.dispose();
  }
}

/**
 * One idle resident session. With a confirmed handoff, close releases everything. Without a
 * handoff, residency refuses the release: the session keeps its durable state (4 KiB) and only
 * the worker slot is released.
 */
export async function closeHandoff(closeStep: CloseStep, handoff: boolean) {
  const c = await compose(closeStep, false, handoff);
  let disposed = false;
  try {
    const opened = await c.supervisor.open(KEY);
    if (!opened.ok) return code([['open', opened.reason]]);
    const r = await c.close();
    const workers = c.world.containers.size;
    const reap = await c.dispose();
    disposed = true;
    const kib = r.retainedStorageBytes % 1024 === 0 ? r.retainedStorageBytes / 1024 : 'partial';
    return code([
      ['res', r.residents],
      ['keep', r.sessionsRetained],
      ['kib', kib],
      ['slots', r.heldSlots],
      ['w', workers],
      ['reap', reap],
    ]);
  } finally {
    if (!disposed) await c.dispose();
  }
}

/** No session: close has nothing to cancel or stop. */
export async function closeIdle(closeStep: CloseStep = realClose) {
  const c = await compose(closeStep);
  let disposed = false;
  try {
    const r = await c.close();
    const launches = c.world.released.length;
    const reap = await c.dispose();
    disposed = true;
    return code([...report(r), ['launch', launches], ['reap', reap]]);
  } finally {
    if (!disposed) await c.dispose();
  }
}

/** The worker group stays after the worker exits: close counts an unverified cleanup. */
export async function closeGroupRemains(closeStep: CloseStep = realClose) {
  const c = await compose(closeStep, true);
  try {
    const opened = await c.supervisor.open(KEY);
    if (!opened.ok) return code([['open', opened.reason]]);
    return code(report(await c.close()));
  } finally {
    await c.dispose();
  }
}

/**
 * A second close after a close that stopped one resident worker. Close publishes one shared
 * report, so the second call returns the same promise and report and starts nothing.
 */
export async function closeAgain(closeStep: CloseStep = realClose) {
  const c = await compose(closeStep, false, true);
  try {
    const opened = await c.supervisor.open(KEY);
    if (!opened.ok) return code([['open', opened.reason]]);
    const first = c.close();
    const shared = await first;
    const launches = c.world.released.length;
    const second = c.close();
    const again = await second;
    const submit = c.supervisor.submit({
      kind: 'compute',
      ...KEY,
      request: 2,
      revision: WAIT,
      sink: { ended: () => undefined },
    });
    const reopened = await c.supervisor.open(KEY);
    return code([
      ['promise', second === first ? 'same' : 'new'],
      ['report', again === shared ? 'same' : 'new'],
      ['submit', submit.ok ? 'accepted' : submit.reason],
      ['open', reopened.ok ? 'accepted' : reopened.reason],
      ['launch', c.world.released.length === launches ? 'same' : 'more'],
    ]);
  } finally {
    await c.dispose();
  }
}

interface SupervisorCase {
  readonly check: string;
  readonly state: Observation['state'];
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (closeStep: CloseStep) => Promise<string>;
}

const CLOSE = 'supervisor.workbook-supervisor.close';

export const SUPERVISOR_CASES: readonly SupervisorCase[] = [
  {
    check: `${CLOSE}.active.running`,
    state: 'active',
    role: 'positive',
    expected: 'res-1.jobs-1.unver-0.end-cancelled.shut-yes.w-0.reap-clean',
    body: closeActive,
  },
  {
    check: `${CLOSE}.active.handed-off`,
    state: 'active',
    role: 'positive',
    expected: 'res-1.keep-0.kib-0.slots-0.w-0.reap-clean',
    body: (step) => closeHandoff(step, true),
  },
  {
    check: `${CLOSE}.active.handoff-refused`,
    state: 'active',
    role: 'control',
    expected: 'res-1.keep-1.kib-4.slots-0.w-0.reap-clean',
    body: (step) => closeHandoff(step, false),
  },
  {
    check: `${CLOSE}.active.idle`,
    state: 'active',
    role: 'control',
    expected: 'res-0.jobs-0.unver-0.launch-0.reap-clean',
    body: closeIdle,
  },
  {
    check: `${CLOSE}.active.group-remains`,
    state: 'active',
    role: 'control',
    expected: 'res-1.jobs-0.unver-1',
    body: closeGroupRemains,
  },
  {
    check: `${CLOSE}.disposed.again`,
    state: 'disposed',
    role: 'positive',
    expected: 'promise-same.report-same.submit-closed.open-closed.launch-same',
    body: closeAgain,
  },
];

export async function supervisorChecks(
  closeStep: CloseStep = realClose,
  cases: readonly SupervisorCase[] = SUPERVISOR_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases) {
    out.push(
      await runCase({
        id: SUPERVISOR_CLOSE,
        check: k.check,
        adapter: 'core',
        state: k.state,
        role: k.role,
        input: {
          harness: 'fake-world-production',
          source: SUPERVISOR_IDENTITY.digest,
          profile: 'fast',
          limits: SUPERVISOR_LIMITS,
          key: KEY,
          revision: WAIT,
          handoff: k.check.endsWith('.handed-off') || k.check.endsWith('.disposed.again'),
          check: k.check,
        },
        expected: k.expected,
        run: () => k.body(closeStep),
      })
    );
  }
  return out;
}
