// Fault controls of the supervisor owner checks. Each control runs one fixed check against a
// harness-only double that has one genuine defect, and the check must observe another outcome
// than it expects. A control that the check does not detect is an error of the run: the check
// could then pass for broken code. No tracked source changes; every double lives here.
import type { Capsule } from '../../../../packages/server/src/supervisor/capsule.ts';
import type { PayloadControl } from '../../../../packages/server/src/isolation/gate.ts';
import { CAPSULE_CASES, capsuleChecks, type CapsuleUnderTest } from './capsule-checks.ts';
import { GATE_CASES, gateChecks } from './gate-checks.ts';
import { listenerProbe, type Observation } from './observe.ts';
import { REGION_CASES, realStore, regionChecks, type StoreFactory } from './region-checks.ts';
import { SUPERVISOR_CASES, supervisorChecks, type CloseStep } from './supervisor-checks.ts';
import { LINK_CASES, workerLinkChecks, type CloseOf } from './worker-link-checks.ts';
import { loadedIdentity } from './harness.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const FAULTS_IDENTITY = loadedIdentity('faults');

export interface FaultResult {
  /** The constant name of the control. */
  readonly control: string;
  readonly adapter: 'core' | 'server';
  /** True when the check observed another outcome than it expects. */
  readonly detected: boolean;
}

const pick = <T extends { check: string }>(cases: readonly T[], check: string): T[] => {
  const found = cases.filter((k) => k.check === check);
  if (found.length !== 1) throw new Error('fault control names no single check');
  return found;
};

const detected = (o: readonly Observation[]) => o.length === 1 && o[0]!.actual !== o[0]!.expected;

/** The operation forwards no abort: the capsule never sees the gate's cancellation. */
const dropsAbort = (real: Capsule): CapsuleUnderTest => ({
  operation: (op) => real.operation({ ...op, signal: new AbortController().signal }),
  close: () => real.close(),
  counters: () => real.counters(),
  closed: real.closed,
});

/** The operation keeps one listener on the gate's signal after it ends. */
const pinsListener = (real: Capsule): CapsuleUnderTest => ({
  operation: (op) => {
    op.signal.addEventListener('abort', () => undefined);
    return real.operation(op);
  },
  close: () => real.close(),
  counters: () => real.counters(),
  closed: real.closed,
});

/** `close` does nothing. */
const ignoresClose = (real: Capsule): CapsuleUnderTest => ({
  operation: (op) => real.operation(op),
  close: () => undefined,
  counters: () => real.counters(),
  closed: real.closed,
});

/** A payload run that registers for operations and ignores the payload signal. */
const deafRun = (control: PayloadControl): Promise<number> =>
  new Promise<number>(() => {
    control.operations(async () => 0);
  });

/**
 * A store whose dispose keeps the file and stays usable. `release` closes the real stores after
 * the control, so the double leaks no file handle.
 */
function keepsFile() {
  const made: Awaited<ReturnType<StoreFactory>>[] = [];
  const make: StoreFactory = async (path) => {
    const real = await realStore(path);
    made.push(real);
    return {
      write: (...a) => real.write(...a),
      read: (...a) => real.read(...a),
      sync: () => real.sync(),
      check: () => real.check(),
      dispose: async () => undefined,
    };
  };
  const release = async () => {
    for (const real of made.splice(0)) await real.dispose().catch(() => undefined);
  };
  return { make, release };
}

/** A close step that reports a shutdown without one. */
const reportsOnly: CloseStep = async () => ({
  residents: 1,
  jobsCancelled: 1,
  unverifiedCleanups: 0,
  sessionsRetained: 0,
  retainedStorageBytes: 0,
  heldSlots: 0,
});

/** A link close that does nothing. */
const linkCloseIgnored: CloseOf = () => () => undefined;

/** The listener probe separates a released listener from a pinned one. */
function probeControl(): boolean {
  const pinned = new AbortController();
  const a = listenerProbe(pinned.signal);
  a.around(() => pinned.signal.addEventListener('abort', () => undefined));
  const released = new AbortController();
  const b = listenerProbe(released.signal);
  const listener = () => undefined;
  b.around(() => released.signal.addEventListener('abort', listener));
  released.signal.removeEventListener('abort', listener);
  return a.added === 1 && a.held() === 1 && b.added === 1 && b.held() === 0;
}

/**
 * Runs the fault controls of the selected adapters. A run without `server` skips the controls
 * of server-adapter checks, as it skips the checks themselves.
 */
export async function faultControls(include: (adapter: 'core' | 'server') => boolean) {
  const out: FaultResult[] = [];
  const add = (control: string, adapter: 'core' | 'server', ok: boolean) =>
    out.push({ control, adapter, detected: ok });
  add('listener-probe', 'core', probeControl());
  add(
    'capsule-close-ignored',
    'core',
    detected(
      await capsuleChecks(
        () => true,
        ignoresClose,
        pick(CAPSULE_CASES, 'supervisor.capsule.close.active.waiting')
      )
    )
  );
  const keeps = keepsFile();
  try {
    add(
      'region-dispose-keeps-file',
      'core',
      detected(
        await regionChecks(
          keeps.make,
          pick(REGION_CASES, 'supervisor.region-store.dispose.active.after-io')
        )
      )
    );
  } finally {
    await keeps.release();
  }
  add(
    'supervisor-close-report-only',
    'core',
    detected(
      await supervisorChecks(
        reportsOnly,
        pick(SUPERVISOR_CASES, 'supervisor.workbook-supervisor.close.active.running')
      )
    )
  );
  add(
    'worker-link-close-ignored',
    'core',
    detected(
      await workerLinkChecks(
        linkCloseIgnored,
        pick(LINK_CASES, 'supervisor.worker-link.close.active.local')
      )
    )
  );
  if (include('server')) {
    add(
      'operation-drops-abort',
      'server',
      detected(
        await capsuleChecks(
          () => true,
          dropsAbort,
          pick(CAPSULE_CASES, 'supervisor.capsule.operation.active.cancel')
        )
      )
    );
    add(
      'run-drops-abort',
      'server',
      detected(
        await capsuleChecks(
          () => true,
          dropsAbort,
          pick(CAPSULE_CASES, 'supervisor.capsule.run.active.cancel')
        )
      )
    );
    add(
      'operation-pins-listener',
      'server',
      detected(
        await capsuleChecks(
          () => true,
          pinsListener,
          pick(CAPSULE_CASES, 'supervisor.capsule.operation.active.pre-aborted')
        )
      )
    );
    add(
      'capsule-run-deaf',
      'server',
      detected(
        await gateChecks(() => deafRun, pick(GATE_CASES, 'supervisor.capsule-run.active.input-end'))
      )
    );
  }
  return out;
}
