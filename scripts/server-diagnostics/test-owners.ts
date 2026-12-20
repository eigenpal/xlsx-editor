// Tiny runs of the real supervisor boundary owners, for the tests of this folder. Each owner is
// the production class: admission, the executor counters, the supervisor telemetry, the
// residency manager and the transport budget. The doubles are the owners' own test doubles
// (a manual clock, a proven isolation profile, an in-memory region store and fake hooks). No
// process starts, no host state is read and every input is synthetic. Test-side only.

import {
  ManualClock,
  PROVEN,
  calc,
  edit,
} from '../../packages/server/src/admission/__tests__/admission-fixtures.ts';
import { AdmissionController } from '../../packages/server/src/admission/controller.ts';
import { IsolationCounters, emptyJobRecord } from '../../packages/server/src/isolation/counters.ts';
import {
  FakeHooks,
  MemoryRegionStore,
  key,
  tinyProfile,
} from '../../packages/server/src/residency/__tests__/doubles.ts';
import { ResidencyManager } from '../../packages/server/src/residency/manager.ts';
import { layoutFor } from '../../packages/server/src/residency/region-store.ts';
import { StorageLedger } from '../../packages/server/src/residency/storage-ledger.ts';
import { SupervisorTelemetry } from '../../packages/server/src/supervisor/telemetry.ts';
import { InFlightBudget } from '../../packages/server/src/transport/budget.ts';

/**
 * Admission over one proven worker: a running calculation that a client cancels, a queued
 * calculation that a client cancels, and an edit that completes. Returns the controller and the
 * job ordinals.
 */
export function admissionRun(): {
  admission: AdmissionController;
  cancelledRunning: number;
  cancelledQueued: number;
  completed: number;
} {
  const clock = new ManualClock();
  const admission = new AdmissionController({ clock });
  if (!admission.registerWorker(1, PROVEN).ok) throw new Error('worker refused');
  const submit = (request: Parameters<AdmissionController['submit']>[0]): number => {
    const r = admission.submit(request);
    if (!r.ok) throw new Error(`refused: ${r.reason}`);
    return r.job;
  };
  const running = submit(calc({ request: 1 }));
  admission.dispatch();
  clock.advance(5);
  // A second calculation of another workbook waits behind the first on the same worker.
  const queued = submit(calc({ request: 2, workbook: 2, session: 2 }));
  admission.cancel(queued);
  admission.cancel(running);
  clock.advance(3);
  admission.finish(running, 1, { outcome: 'cancelled', cpuMicros: 700 });
  const done = submit(edit({ request: 3 }));
  admission.dispatch();
  clock.advance(2);
  admission.finish(done, 1, { outcome: 'completed', cpuMicros: 300 });
  return { admission, cancelledRunning: running, cancelledQueued: queued, completed: done };
}

/** Executor counters after one completed run and one launch timeout, as the executor counts. */
export function isolationRun(): IsolationCounters {
  const c = new IsolationCounters();
  c.launchRequests = 2;
  c.releases = 1;
  c.slotsPeak = 2;
  c.bump(c.refusals, 'launch-timeout');
  c.bump(c.kills, 'launch-timeout');
  c.bump(c.exits, 'completed');
  c.bump(c.cleanups, 'verified');
  c.bump(c.cleanups, 'verified');
  c.finish({
    ...emptyJobRecord(1, 1),
    worker: 1,
    state: 'cleaned',
    phase: 'finishing',
    attribution: 'completed',
    cleanup: 'verified',
    launchMs: 12.5,
    runMs: 40.25,
    cpuMicros: 9_000,
    memoryPeakBytes: 64 * 1024 * 1024,
    oomKills: 0,
    pidsPeak: 3,
    pidsMaxEvents: 0,
    cpuThrottled: 0,
    result: 41,
    stdoutBytes: 120,
  });
  c.finish({
    ...emptyJobRecord(2, 1),
    worker: 2,
    state: 'refused',
    refusal: 'launch-timeout',
    kill: 'launch-timeout',
    cleanup: 'verified',
  });
  return c;
}

/** A residency manager over the residency test doubles, with an event sink. */
export function residencyManager(onEvent?: (event: unknown) => void): ResidencyManager {
  const profile = tinyProfile();
  const ledger = new StorageLedger(new MemoryRegionStore(layoutFor(profile)), profile.ioChunkBytes);
  return new ResidencyManager({
    profile,
    ledger,
    hooks: new FakeHooks(),
    now: () => 0,
    ...(onEvent === undefined ? {} : { onEvent }),
  });
}

/** Activates one session, then evicts it: real residency counters and events. */
export async function residencyRun(onEvent?: (event: unknown) => void): Promise<ResidencyManager> {
  const manager = residencyManager(onEvent);
  const activated = await manager.activate(key(1));
  if (!activated.ok) throw new Error(`activation refused: ${activated.reason}`);
  // An eviction of a session that does not exist refuses with a fixed reason.
  await manager.evict(key(9).session);
  const evicted = await manager.evict(key(1).session);
  if (!evicted.ok) throw new Error(`eviction refused: ${evicted.reason}`);
  return manager;
}

/** A transport budget with one charged and released reservation and one refusal. */
export function transportRun(): InFlightBudget {
  const budget = new InFlightBudget(1024);
  const r = budget.reserve(512);
  if (!r.ok) throw new Error('reservation refused');
  r.value.charge(256);
  r.value.discharge(256);
  r.value.release();
  budget.reserve(4096);
  return budget;
}

/**
 * Supervisor telemetry that matches `admissionRun`: three submissions, three accepted jobs, two
 * starts, one cancel sent and three ended jobs.
 */
export function supervisorTelemetry(sink?: (event: never) => void): SupervisorTelemetry {
  const t = new SupervisorTelemetry(sink as never);
  t.add('submitted', 3);
  t.add('accepted', 3);
  t.add('starts', 2);
  t.add('cancelsSent');
  t.add('jobsEnded', 3);
  t.residents(1);
  return t;
}

/** The shape of `WorkbookSupervisor.counters()`, built from the owners above. */
export async function supervisorCounters(): Promise<{
  counters: {
    supervisor: ReturnType<SupervisorTelemetry['snapshot']>;
    admission: ReturnType<AdmissionController['counters']>;
    residency: ReturnType<ResidencyManager['counters']>;
    transport: ReturnType<InFlightBudget['counters']>;
  };
  records: ReturnType<AdmissionController['records']>;
}> {
  const { admission } = admissionRun();
  const residency = await residencyRun();
  return {
    counters: {
      supervisor: supervisorTelemetry().snapshot({
        residents: 1,
        activeOperations: 0,
        jobs: 0,
        unconfirmedReclaims: 0,
      }),
      admission: admission.counters(),
      residency: residency.counters(),
      transport: transportRun().counters(),
    },
    records: admission.records(),
  };
}
