// One listener for a busy calculation. Read the actual signal after each transition.
// The timer and listener own the same callback. No global method is patched.
import type { CalculationAccessResult } from '../../../../packages/server/src/workbook-access/types.ts';
import {
  bindWorkbookConnection,
  type BindingFacade,
} from '../../../../packages/server/src/workbook-connection/binding/binding.ts';
import type {
  BridgeHostMessage,
  CalculateMessage,
} from '../../../../packages/server/src/workbook-connection/contract.ts';
import { abortListeners } from '../supervisor/observe.ts';
import { Clock, detect, generation, observe, trials, type Observation } from './common.ts';

const busy: CalculationAccessResult = { ok: false, failure: 'busy', stage: 'execution' };
const success = (revision: number): CalculationAccessResult => ({
  ok: true,
  value: {
    generation,
    revision,
    resultSequence: 4,
    writerToken: 2,
    diagnostic: null,
    joined: false,
    run: 'dirty',
    counts: {
      current: 1,
      errors: 0,
      unsupported: 0,
      missing: 0,
      participants: 0,
      evaluations: 1,
      passes: 1,
      steps: 1,
      visits: 1,
      invalidated: 0,
      reused: 0,
      held: 0,
    },
  },
});

type Fault = 'none' | 'miss-listener' | 'keep-listener' | 'skip-dispose' | 'keep-timer';

function setup(fault: Fault, reuse = false) {
  const clock = new Clock(fault === 'keep-timer', reuse);
  const signals: AbortSignal[] = [];
  const sent: BridgeHostMessage[] = [];
  const revisions: number[] = [];
  const answers: CalculationAccessResult[] = [];
  let grants = 0;
  const edits: BindingFacade = {
    read: async () => {
      throw new Error('unexpected-read');
    },
    write: async () => {
      throw new Error('unexpected-write');
    },
    calculate: async (_handle, _token, input) => {
      if (
        !input ||
        typeof input !== 'object' ||
        !('signal' in input) ||
        !(input.signal instanceof AbortSignal) ||
        !('revision' in input) ||
        typeof input.revision !== 'number'
      )
        throw new Error('bad-request');
      const signal = input.signal;
      if (!signals.length) {
        if (fault === 'miss-listener') signal.addEventListener = () => {};
        if (fault === 'keep-listener') signal.removeEventListener = () => {};
      }
      revisions.push(input.revision);
      signals.push(signal);
      return answers.shift() ?? busy;
    },
  };
  const binding = bindWorkbookConnection({
    edits,
    handle: { session: 'session', generation },
    generation,
    revision: 1,
    sheets: ['S'],
    mode: 'manual',
    grant: () => {
      grants++;
      return 'local';
    },
    send: (m) => {
      sent.push(m);
    },
    scheduler: clock,
  });
  const bridge = binding.bridge;
  const calculate = async (revision: number) => {
    const request: CalculateMessage = {
      kind: 'calculate',
      generation,
      revision,
      scope: { kind: 'workbook' },
    };
    bridge.receive(request);
    await bridge.settled();
  };
  const states = () => sent.flatMap((m) => (m.kind === 'calculation' ? [m.state] : []));
  return {
    clock,
    signals,
    revisions,
    binding,
    bridge,
    calculate,
    states,
    answers,
    grants: () => grants,
  };
}

const active = {
  listeners: 1,
  sameCallback: true,
  pending: 1,
  waits: [250],
  states: ['queued', 'calculating'],
  calls: 1,
};
const inactive = {
  listeners: 0,
  pending: 0,
  calls: 2,
  attempts: 1,
  states: ['queued', 'calculating', 'current'],
};
const reopened = { distinct: true, previous: 0, listeners: 1, pending: 1, calls: 3, retry: 2 };
const disposed = { listeners: 0, previous: 0, aborted: true, pending: 0, calls: 3, peak: 1 };
const bindingActive = {
  pendingBefore: 1,
  aborted: true,
  pending: 0,
  waits: [250, 250],
  refusals: 1,
  calculations: 2,
  releases: 1,
};
const bindingDisposed = {
  revisions: [1, 1, 1],
  grants: 3,
  runs: 2,
  states: ['queued', 'calculating', 'current', 'queued', 'calculating'],
  pending: 0,
  retries: 2,
  listeners: 0,
};

export async function bindingRun(fault: Fault = 'none'): Promise<Observation[]> {
  const { binding, bridge, clock, signals, revisions, states, calculate, answers, grants } =
    setup(fault);
  const out: Observation[] = [];
  try {
    answers.push(busy, success(1), busy);
    await calculate(1);
    const first = signals[0]!;
    const old = clock.callback();
    out.push(
      observe('listener', 'server', 'active', active, {
        listeners: abortListeners(first).length,
        sameCallback: abortListeners(first)[0] === old,
        pending: clock.pending.size,
        waits: [...clock.delays],
        states: states(),
        calls: revisions.length,
      })
    );
    clock.fire();
    await bridge.settled();
    out.push(
      observe('listener', 'server', 'inactive', inactive, {
        listeners: abortListeners(first).length,
        pending: clock.pending.size,
        calls: revisions.length,
        attempts: binding.counters().calculationRetries,
        states: states(),
      })
    );
    await calculate(1);
    const second = signals.at(-1)!;
    const pending = clock.callback();
    old();
    await bridge.settled();
    out.push(
      observe('listener', 'server', 'reopened', reopened, {
        distinct: first !== second && old !== pending,
        previous: abortListeners(first).length,
        listeners: abortListeners(second).length,
        pending: clock.pending.size,
        calls: revisions.length,
        retry: binding.counters().calculationRetries,
      })
    );
    const pendingBefore = clock.pending.size;
    if (fault !== 'skip-dispose') binding.dispose();
    await bridge.settled();
    const counts = binding.counters();
    out.push(
      observe('binding', 'core', 'active', bindingActive, {
        pendingBefore,
        aborted: second.aborted,
        pending: clock.pending.size,
        waits: [...clock.delays],
        refusals: counts.calculationRefusals,
        calculations: counts.calculations,
        releases: clock.clears,
      })
    );
    if (fault !== 'skip-dispose') binding.dispose();
    pending();
    old();
    await calculate(1);
    out.push(
      observe('listener', 'server', 'disposed', disposed, {
        listeners: abortListeners(second).length,
        previous: abortListeners(first).length,
        aborted: second.aborted,
        pending: clock.pending.size,
        calls: revisions.length,
        peak: clock.peak,
      })
    );
    out.push(
      observe('binding', 'core', 'disposed', bindingDisposed, {
        revisions,
        grants: grants(),
        runs: bridge.counters().runs,
        states: states(),
        pending: clock.pending.size,
        retries: binding.counters().calculationRetries,
        listeners: abortListeners(second).length,
      })
    );
  } finally {
    binding.dispose();
    await bridge.settled();
    clock.pending.clear();
  }
  return out;
}

// A revision invalidates a pending wait. Force the old callback into a newer wait, also when
// the scheduler recycles its numeric handle. No obsolete wait owns the new slot.
export async function revisionRun(reuse: boolean) {
  const { binding, bridge, clock, signals, revisions, states, calculate, answers } = setup(
    'none',
    reuse
  );
  try {
    answers.push(busy, busy, busy, success(2));
    await calculate(1);
    const old = clock.callback();
    bridge.observe({ revision: 2 });
    await bridge.settled();
    const retired = {
      aborted: signals[0]!.aborted,
      live: abortListeners(signals[0]!).length,
      timers: clock.pending.size,
    };
    await calculate(2);
    old();
    await bridge.settled();
    const survived = clock.pending.size;
    if (clock.pending.size) clock.fire();
    await bridge.settled();
    if (clock.pending.size) clock.fire();
    await bridge.settled();
    return {
      retired,
      survived,
      revisions,
      delays: clock.delays,
      states: states(),
      timers: clock.pending.size,
      listeners: abortListeners(signals.at(-1)!).length,
    };
  } finally {
    binding.dispose();
    await bridge.settled();
  }
}
export const revisionExpected: Awaited<ReturnType<typeof revisionRun>> = {
  retired: { aborted: true, live: 0, timers: 0 },
  survived: 1,
  revisions: [1, 2, 2, 2],
  delays: [250, 250, 500],
  states: ['queued', 'calculating', 'queued', 'calculating', 'current'],
  timers: 0,
  listeners: 0,
};

export async function bindingTrials() {
  const out = trials();
  const base = await bindingRun();
  const missed = await bindingRun('miss-listener');
  const held = await bindingRun('keep-listener');
  const skip = await bindingRun('skip-dispose');
  const timer = await bindingRun('keep-timer');
  out.observations.push(...base);
  for (const reuse of [false, true])
    out.observations.push(
      observe(
        'listener',
        'server',
        'reopened',
        revisionExpected,
        await revisionRun(reuse),
        reuse ? 'recycled' : 'revision'
      )
    );
  out.controls.push(
    detect(base, missed, 'miss-abort', 'listener', 'active', 'listeners'),
    detect(base, held, 'retain-after-timeout', 'listener', 'inactive', 'listeners'),
    detect(base, held, 'retain-on-reopen', 'listener', 'reopened', 'previous'),
    detect(base, skip, 'omit-abort', 'listener', 'disposed', 'aborted'),
    detect(base, timer, 'retain-timer', 'binding', 'active', 'pending'),
    detect(base, skip, 'run-after-disposal', 'binding', 'disposed', 'grants')
  );
  return out;
}
