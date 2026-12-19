// Executed checks of the worker capsule (server-workbook-calculation task 1.3, design section 6):
// the abort listener of `CapsuleState.operation`, the abort listener of `CapsuleState.#run`, and
// `CapsuleState.close`. Each check starts the real capsule with `startCapsule` over an in-memory
// byte link pair, with a real transport initiator on the other side and a manual clock. It calls
// `Capsule.operation` exactly as the gate's operation handler does, with an abort signal that the
// check owns, so the listeners on that signal belong to the capsule alone.
//
// States of a consumer site: `active` aborts while the capsule waits or works; `inactive` aborts
// after the operation ended; `reopened` runs a later operation after an ended one; `disposed`
// aborts after `close()`. In `inactive` and `disposed` a late abort must have no effect, and the
// capsule must hold none of the listeners that it added: a listener left attached after its
// scope ended is a fault (workbook-action-performance diagnostics, "Pane" and retained memory).
import { InFlightBudget } from '../../../../packages/server/src/transport/budget.ts';
import { createManualClock } from '../../../../packages/server/src/transport/clock.ts';
import { createTransportConnection } from '../../../../packages/server/src/transport/connection.ts';
import type { TransportConnection } from '../../../../packages/server/src/transport/connection-parts.ts';
import {
  resolveTransportLimits,
  type TransportLimits,
  type TransportLimitsInput,
} from '../../../../packages/server/src/transport/limits.ts';
import {
  createMemoryLinkPair,
  type MemoryLinkPair,
} from '../../../../packages/server/src/transport/memory-link.ts';
import {
  startCapsule,
  type Capsule,
  type CapsuleHandlers,
} from '../../../../packages/server/src/supervisor/capsule.ts';
import type { CommandKind } from '../../../../packages/server/src/supervisor/codes.ts';
import {
  COMMAND_CHANNEL,
  decodeReply,
  encodeRequest,
  validateCommandMetadata,
} from '../../../../packages/server/src/supervisor/metadata.ts';
import {
  code,
  listenerProbe,
  runCase,
  settledOf,
  within,
  type CaseSpec,
  type Observation,
} from './observe.ts';
import { CAPSULE_CLOSE, CAPSULE_EXEC, CAPSULE_OPERATION } from './subjects.ts';
import { loadedIdentity } from './harness.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const CAPSULE_IDENTITY = loadedIdentity('capsule');

/** Tiny transport limits: 16-byte pages, two open exchanges. */
export const CAPSULE_LIMITS: TransportLimitsInput = Object.freeze({
  maxPageBytes: 16,
  maxMetadataBytes: 32,
  maxOpenExchanges: 2,
  blockedReceiverMs: 1_000,
  cancelAckMs: 250,
  channels: {
    job: { pageBytes: 16, windowPages: 2, maxBodyBytes: 4_096 },
    edit: { pageBytes: 16, windowPages: 1, maxBodyBytes: 512 },
    diagnostic: { pageBytes: 8, windowPages: 1, maxBodyBytes: 256 },
  },
});

/** The compute revision that returns at once, and the one that waits for its abort signal. */
const QUICK = 1;
const WAIT = 2;
/** The longest wait of a waiting handler, so a fault cannot hang the run. */
const WAIT_CAP_MS = 2_000;

function limits(): TransportLimits {
  const r = resolveTransportLimits(CAPSULE_LIMITS);
  if (!r.ok) throw new Error('limits');
  return r.value;
}

/** The capsule members that a check calls. A fault control substitutes a double. */
export type CapsuleUnderTest = Pick<Capsule, 'operation' | 'close' | 'counters' | 'closed'>;

export interface CapsuleHarness {
  capsule: CapsuleUnderTest;
  readonly client: TransportConnection;
  readonly link: MemoryLinkPair;
  /** The abort signal that each handler call received, in call order. */
  readonly handlerSignals: AbortSignal[];
  dispose(): Promise<void>;
}

/** Trusted synthetic handlers: `compute` returns at once or waits for its abort signal. */
function handlers(log: AbortSignal[]): CapsuleHandlers {
  return {
    compute: async ({ revision, signal }) => {
      log.push(signal);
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
  };
}

export type Substitute = (real: Capsule) => CapsuleUnderTest;

export async function capsuleHarness(substitute?: Substitute): Promise<CapsuleHarness> {
  const transport = limits();
  const clock = createManualClock();
  const link = createMemoryLinkPair();
  const handlerSignals: AbortSignal[] = [];
  const started = startCapsule({
    link: link.b,
    limits: transport,
    clock,
    handlers: handlers(handlerSignals),
  });
  if (!started.ok) throw new Error('capsule');
  const client = createTransportConnection({
    role: 'initiator',
    link: link.a,
    limits: transport,
    budget: new InFlightBudget(),
    clock,
    validateMetadata: validateCommandMetadata,
  });
  if (!client.ok) throw new Error('client');
  await link.settle();
  const real = started.value;
  return {
    capsule: substitute ? substitute(real) : real,
    client: client.value,
    link,
    handlerSignals,
    async dispose() {
      real.close();
      client.value.close();
      await link.settle();
    },
  };
}

/** Sends one command of operation ordinal `op`, attempt 1, with no reply body. */
function send(h: CapsuleHarness, command: CommandKind, op: number, revision: number) {
  const metadata = encodeRequest({ command, op, attempt: 1, revision, replyMaxBytes: 0 });
  if (metadata === undefined) throw new Error('metadata');
  const exchange = h.client.request({ channel: COMMAND_CHANNEL[command], metadata });
  if (!exchange.ok) throw new Error('request');
  let reply = 'pending';
  const done = exchange.value.reply.then((r) => {
    if (!r.ok) {
      reply = r.reason;
      return;
    }
    const meta = decodeReply(r.value.metadata);
    reply = meta === undefined ? 'invalid' : meta.status === 'ok' ? 'ok' : meta.status;
    r.value.discard();
  });
  return {
    done,
    get reply() {
      return reply;
    },
  };
}

/** The token of an operation's settled state. */
function endOf(state: ReturnType<typeof settledOf<number>>['state']): string {
  if (state.kind === 'pending') return 'pending';
  if (state.kind === 'value')
    return state.value === 0 ? 'ok' : state.value === 1 ? 'refused' : 'other';
  switch (state.text) {
    case 'cancelled':
      return 'cancelled';
    case 'capsule closed':
      return 'closed';
    case 'duplicate operation':
      return 'duplicate';
    case 'operation table full':
      return 'full';
    case 'failed':
      return 'failed';
    default:
      return 'other';
  }
}

function operation(h: CapsuleHarness, job: number, signal: AbortSignal) {
  const probe = listenerProbe(signal);
  const op = settledOf(probe.around(() => h.capsule.operation({ job, attempt: 1, signal })));
  return { probe, op };
}

/** Everything that a late event could change: capsule counters and the peer's received frames. */
function effects(h: CapsuleHarness): string {
  return JSON.stringify([h.capsule.counters(), h.client.counters().framesReceived]);
}

const settle = async (h: CapsuleHarness) => {
  await h.link.settle();
};

// ---- CapsuleState.operation ---------------------------------------------------------------------

export async function operationActiveCancel(h: CapsuleHarness, preAborted: boolean) {
  const abort = new AbortController();
  if (preAborted) abort.abort();
  const { probe, op } = operation(h, 11, abort.signal);
  abort.abort();
  await settle(h);
  return code([
    ['end', endOf(op.state)],
    ['added', probe.added],
    ['unpaired', h.capsule.counters().unpaired],
  ]);
}

export async function operationInactive(h: CapsuleHarness) {
  const abort = new AbortController();
  const { probe, op } = operation(h, 21, abort.signal);
  const request = send(h, 'compute', 21, QUICK);
  await settle(h);
  await Promise.race([op.done, settle(h)]);
  await settle(h);
  // Retention counts after the scope ended and before the late event: a `once` listener leaves
  // the signal when the event fires, so a later count proves nothing.
  const held = probe.held();
  const before = effects(h);
  abort.abort();
  await settle(h);
  return code([
    ['end', endOf(op.state)],
    ['reply', request.reply],
    ['effect', effects(h) === before ? 'none' : 'changed'],
    ['held', held],
  ]);
}

export async function operationReopened(h: CapsuleHarness) {
  const first = new AbortController();
  const ended = operation(h, 31, first.signal);
  send(h, 'compute', 31, QUICK);
  await settle(h);
  const next = new AbortController();
  const { op } = operation(h, 32, next.signal);
  first.abort();
  await settle(h);
  const prior = op.state.kind === 'pending' && ended.op.state.kind === 'value' ? 'none' : 'changed';
  next.abort();
  await settle(h);
  return code([
    ['prior', prior],
    ['end', endOf(op.state)],
    ['unpaired', h.capsule.counters().unpaired],
  ]);
}

export async function operationDisposed(h: CapsuleHarness) {
  const abort = new AbortController();
  const { probe, op } = operation(h, 41, abort.signal);
  h.capsule.close();
  await settle(h);
  const held = probe.held();
  const before = effects(h);
  abort.abort();
  await settle(h);
  const effect = effects(h) === before ? 'none' : 'changed';
  const next = operation(h, 42, new AbortController().signal);
  await within(next.op.done);
  return code([
    ['end', endOf(op.state)],
    ['effect', effect],
    ['held', held],
    ['next', endOf(next.op.state)],
    ['next-added', next.probe.added],
  ]);
}

// ---- CapsuleState.#run -------------------------------------------------------------------------

const aborted = (signal: AbortSignal | undefined) =>
  signal === undefined ? 'none' : signal.aborted ? 'aborted' : 'clear';

export async function runActiveCancel(h: CapsuleHarness, preAborted: boolean) {
  const request = send(h, 'compute', 51, WAIT);
  await settle(h);
  const abort = new AbortController();
  if (preAborted) abort.abort();
  const { op } = operation(h, 51, abort.signal);
  await settle(h);
  const calls = h.handlerSignals.length;
  abort.abort();
  await settle(h);
  await Promise.race([op.done, settle(h)]);
  await settle(h);
  return code([
    ['calls', calls],
    ['handler', aborted(h.handlerSignals[0])],
    ['end', endOf(op.state)],
    ['reply', request.reply],
  ]);
}

export async function runInactive(h: CapsuleHarness) {
  const request = send(h, 'compute', 53, QUICK);
  await settle(h);
  const abort = new AbortController();
  const { probe, op } = operation(h, 53, abort.signal);
  await settle(h);
  await Promise.race([op.done, settle(h)]);
  await settle(h);
  const held = probe.held();
  const before = effects(h);
  abort.abort();
  await settle(h);
  return code([
    ['end', endOf(op.state)],
    ['reply', request.reply],
    ['effect', effects(h) === before ? 'none' : 'changed'],
    ['handler', aborted(h.handlerSignals[0])],
    ['held', held],
  ]);
}

export async function runReopened(h: CapsuleHarness) {
  send(h, 'compute', 54, QUICK);
  await settle(h);
  const first = new AbortController();
  const ended = operation(h, 54, first.signal);
  await settle(h);
  const request = send(h, 'compute', 55, WAIT);
  await settle(h);
  const next = new AbortController();
  const { op } = operation(h, 55, next.signal);
  await settle(h);
  first.abort();
  await settle(h);
  const prior =
    ended.op.state.kind === 'value' && aborted(h.handlerSignals[1]) === 'clear'
      ? 'none'
      : 'changed';
  next.abort();
  await settle(h);
  await Promise.race([op.done, settle(h)]);
  await settle(h);
  return code([
    ['prior', prior],
    ['handler', aborted(h.handlerSignals[1])],
    ['end', endOf(op.state)],
    ['reply', request.reply],
  ]);
}

export async function runDisposed(h: CapsuleHarness) {
  send(h, 'compute', 56, WAIT);
  await settle(h);
  const abort = new AbortController();
  const { probe, op } = operation(h, 56, abort.signal);
  await settle(h);
  h.capsule.close();
  await settle(h);
  await Promise.race([op.done, settle(h)]);
  await settle(h);
  const held = probe.held();
  const before = effects(h);
  abort.abort();
  await settle(h);
  return code([
    ['handler', aborted(h.handlerSignals[0])],
    ['end', endOf(op.state)],
    ['effect', effects(h) === before ? 'none' : 'changed'],
    ['held', held],
  ]);
}

// ---- CapsuleState.close ------------------------------------------------------------------------

export async function closeActive(h: CapsuleHarness) {
  const waiting = operation(h, 61, new AbortController().signal);
  const request = send(h, 'compute', 62, QUICK);
  await settle(h);
  h.capsule.close();
  await settle(h);
  await within(request.done);
  const record = await within(h.capsule.closed);
  const next = operation(h, 63, new AbortController().signal);
  await within(next.op.done);
  return code([
    ['wait', endOf(waiting.op.state)],
    ['req', request.reply],
    ['why', record?.reason ?? 'none'],
    ['next', endOf(next.op.state)],
  ]);
}

export async function closePeerFirst(h: CapsuleHarness) {
  const waiting = operation(h, 64, new AbortController().signal);
  h.client.close();
  await settle(h);
  const record = await within(h.capsule.closed);
  const before = endOf(waiting.op.state);
  let closeOk = 'ok';
  try {
    h.capsule.close();
  } catch {
    closeOk = 'threw';
  }
  await settle(h);
  const next = operation(h, 65, new AbortController().signal);
  await within(next.op.done);
  return code([
    ['wait', before],
    ['why', record?.reason ?? 'none'],
    ['close', closeOk],
    ['next', endOf(next.op.state)],
  ]);
}

export async function closeDisposed(h: CapsuleHarness) {
  h.capsule.close();
  await settle(h);
  const record = await within(h.capsule.closed);
  const counters = JSON.stringify(h.capsule.counters());
  let again = 'ok';
  try {
    h.capsule.close();
  } catch {
    again = 'threw';
  }
  await settle(h);
  const recordAgain = await within(h.capsule.closed);
  const count = JSON.stringify(h.capsule.counters()) === counters ? 'same' : 'changed';
  const next = operation(h, 66, new AbortController().signal);
  await within(next.op.done);
  return code([
    ['again', again],
    ['count', count],
    ['record', record !== undefined && recordAgain === record ? 'same' : 'changed'],
    ['why', record?.reason ?? 'none'],
    ['next', endOf(next.op.state)],
  ]);
}

// ---- The fixed cases ---------------------------------------------------------------------------

type Body = (h: CapsuleHarness) => Promise<string>;

interface CapsuleCase {
  readonly id: string;
  readonly check: string;
  readonly adapter: 'core' | 'server';
  readonly state: Observation['state'];
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: Body;
}

const OP = 'supervisor.capsule.operation';
const RUN = 'supervisor.capsule.run';
const CLOSE = 'supervisor.capsule.close';

export const CAPSULE_CASES: readonly CapsuleCase[] = [
  {
    id: CAPSULE_OPERATION,
    check: `${OP}.active.cancel`,
    adapter: 'server',
    state: 'active',
    role: 'positive',
    expected: 'end-cancelled.added-1.unpaired-1',
    body: (h) => operationActiveCancel(h, false),
  },
  {
    id: CAPSULE_OPERATION,
    check: `${OP}.active.pre-aborted`,
    adapter: 'server',
    state: 'active',
    role: 'control',
    expected: 'end-cancelled.added-0.unpaired-1',
    body: (h) => operationActiveCancel(h, true),
  },
  {
    id: CAPSULE_OPERATION,
    check: `${OP}.inactive.late-abort`,
    adapter: 'server',
    state: 'inactive',
    role: 'positive',
    expected: 'end-ok.reply-ok.effect-none.held-0',
    body: operationInactive,
  },
  {
    id: CAPSULE_OPERATION,
    check: `${OP}.reopened.cancel`,
    adapter: 'server',
    state: 'reopened',
    role: 'positive',
    expected: 'prior-none.end-cancelled.unpaired-1',
    body: operationReopened,
  },
  {
    id: CAPSULE_OPERATION,
    check: `${OP}.disposed.close`,
    adapter: 'server',
    state: 'disposed',
    role: 'positive',
    expected: 'end-closed.effect-none.held-0.next-closed.next-added-0',
    body: operationDisposed,
  },
  {
    id: CAPSULE_EXEC,
    check: `${RUN}.active.cancel`,
    adapter: 'server',
    state: 'active',
    role: 'positive',
    expected: 'calls-1.handler-aborted.end-cancelled.reply-refused',
    body: (h) => runActiveCancel(h, false),
  },
  {
    id: CAPSULE_EXEC,
    check: `${RUN}.active.pre-aborted`,
    adapter: 'server',
    state: 'active',
    role: 'control',
    expected: 'calls-0.handler-none.end-cancelled.reply-refused',
    body: (h) => runActiveCancel(h, true),
  },
  {
    id: CAPSULE_EXEC,
    check: `${RUN}.inactive.late-abort`,
    adapter: 'server',
    state: 'inactive',
    role: 'positive',
    expected: 'end-ok.reply-ok.effect-none.handler-clear.held-0',
    body: runInactive,
  },
  {
    id: CAPSULE_EXEC,
    check: `${RUN}.reopened.cancel`,
    adapter: 'server',
    state: 'reopened',
    role: 'positive',
    expected: 'prior-none.handler-aborted.end-cancelled.reply-refused',
    body: runReopened,
  },
  {
    id: CAPSULE_EXEC,
    check: `${RUN}.disposed.close`,
    adapter: 'server',
    state: 'disposed',
    role: 'positive',
    expected: 'handler-aborted.end-cancelled.effect-none.held-0',
    body: runDisposed,
  },
  {
    id: CAPSULE_CLOSE,
    check: `${CLOSE}.active.waiting`,
    adapter: 'core',
    state: 'active',
    role: 'positive',
    expected: 'wait-closed.req-connection-closed.why-local-close.next-closed',
    body: closeActive,
  },
  {
    id: CAPSULE_CLOSE,
    check: `${CLOSE}.active.peer-first`,
    adapter: 'core',
    state: 'active',
    role: 'control',
    expected: 'wait-closed.why-peer-close.close-ok.next-closed',
    body: closePeerFirst,
  },
  {
    id: CAPSULE_CLOSE,
    check: `${CLOSE}.disposed.again`,
    adapter: 'core',
    state: 'disposed',
    role: 'positive',
    expected: 'again-ok.count-same.record-same.why-local-close.next-closed',
    body: closeDisposed,
  },
];

/** The canonical input of a capsule case: its limits, ordinals and revisions are in the body. */
const capsuleInput = (k: CapsuleCase) => ({
  harness: 'capsule-memory-link',
  source: CAPSULE_IDENTITY.digest,
  limits: CAPSULE_LIMITS,
  revisions: { quick: QUICK, wait: WAIT },
  waitCapMs: WAIT_CAP_MS,
  check: k.check,
});

/** Runs the capsule cases, each on a fresh harness. `include` selects by adapter. */
export async function capsuleChecks(
  include: (adapter: 'core' | 'server') => boolean,
  substitute?: Substitute,
  cases: readonly CapsuleCase[] = CAPSULE_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases) {
    if (!include(k.adapter)) continue;
    const spec: CaseSpec = {
      id: k.id,
      check: k.check,
      adapter: k.adapter,
      state: k.state,
      role: k.role,
      input: capsuleInput(k),
      expected: k.expected,
      run: async () => {
        const h = await capsuleHarness(substitute);
        try {
          return await k.body(h);
        } finally {
          await h.dispose();
        }
      },
    };
    out.push(await runCase(spec));
  }
  return out;
}
