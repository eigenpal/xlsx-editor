// Executed checks of the command sink copy of `WorkbookSupervisor.submit` (server task 2.2,
// design section 6): `snapshotSink` reads the `ended`, `view` and `reply` methods of a command
// sink once and calls each on the sink through the intrinsic (`Reflect.apply`). Each check runs
// the real supervisor over the in-process fake executor of the supervisor tests (`harness`), with
// a manual clock and in-memory links, and submits one trusted synthetic `echo` of 4 generated
// bytes to an opaque session. No process starts, and no file is written.
//
// The sink counts the calls of its methods that ran on the sink and the reads of its `ended`. An
// own `call` property on each method throws and counts: the copy must not use it. The control
// gives a sink without `ended`, and one whose `ended` getter throws: the supervisor refuses both
// as `invalid-command` and calls nothing.
//
// The host gate answer (`gateAllows`): only `true` allows. A promise answer is denied, and its
// rejection is observed through the intrinsic `then`; a thenable of another kind is denied, and
// its own `then` runs once on it. The checks call `gateAllows` with trusted synthetic answers: the
// read facade's gate answers a boolean, so no supervised read reaches these two calls.
import { bytes, harness } from '../../../../packages/server/src/supervisor/__tests__/fakes.ts';
import type { CommandSink } from '../../../../packages/server/src/supervisor/supervisor.ts';
import { gateAllows } from '../../../../packages/server/src/supervisor/wiring.ts';
import { loadedAddedIdentity } from './added-harness.ts';
import { code, runCase, type Observation } from './observe.ts';
import { COMMAND_SINK, GATE_PROMISE, GATE_THENABLE } from './added-subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const COMMAND_IDENTITY = loadedAddedIdentity('command');

const KEY = Object.freeze({ tenant: 1, workbook: 11, session: 101 });
const ECHO_BYTES = 4;
const PUMP_ROUNDS = 20;
const PUMP_STEP_MS = 50;

/** How a check gives its sink to `submit`. A fault control passes a copy of its methods. */
export type SinkStep = (sink: object) => object;
export const realSink: SinkStep = (sink) => sink;

/** A sink whose methods count their calls on the sink. `reply` reads and releases the body. */
function countedSink() {
  const n = { reads: 0, ended: 0, endedBound: 0, reply: 0, replyBound: 0, viaCall: 0 };
  let cause = 'none';
  const viaCall = () => {
    n.viaCall += 1;
    throw new Error('call');
  };
  const sink: Record<string, unknown> = {};
  const ended = function (this: unknown, end: { cause: string }) {
    n.ended += 1;
    if (this === sink) n.endedBound += 1;
    cause = end.cause;
  };
  const reply = async function (
    this: unknown,
    r: Parameters<NonNullable<CommandSink['reply']>>[0]
  ) {
    n.reply += 1;
    if (this === sink) n.replyBound += 1;
    for (let i = 0; i <= ECHO_BYTES; i++) {
      const read = await r.body.next();
      if (read.kind !== 'page') return;
      read.page.release();
    }
  };
  Object.defineProperty(ended, 'call', { value: viaCall });
  Object.defineProperty(reply, 'call', { value: viaCall });
  Object.defineProperty(sink, 'ended', {
    get: () => ((n.reads += 1), ended),
    enumerable: true,
  });
  sink.reply = reply;
  return {
    sink,
    n,
    get cause() {
      return cause;
    },
  };
}

async function opened() {
  const h = harness();
  const opening = h.supervisor.open(KEY);
  await h.exec.flush();
  const result = await opening;
  if (!result.ok) throw new Error('open');
  return h;
}

/** An echo: `ended` read once, then `reply` and `ended` each called once, on the sink. */
export async function sinkBound(step: SinkStep = realSink) {
  const h = await opened();
  try {
    const s = countedSink();
    const sent = h.supervisor.submit({
      kind: 'echo',
      ...KEY,
      request: 1,
      revision: 1,
      body: bytes(ECHO_BYTES),
      sink: step(s.sink) as CommandSink,
    });
    if (!sent.ok) return code([['submit', sent.reason]]);
    for (let i = 0; i < PUMP_ROUNDS && s.n.ended === 0; i++) await h.advance(PUMP_STEP_MS);
    const n = s.n;
    return code([
      ['end', s.cause],
      ['reads', n.reads],
      ['ended', n.ended],
      ['reply', n.reply],
      // Every call of both methods ran on the sink.
      ['bound', n.ended === n.endedBound && n.reply === n.replyBound ? 'yes' : 'no'],
      ['via-call', n.viaCall],
    ]);
  } finally {
    await h.supervisor.close();
  }
}

/** A sink without `ended`, and one whose `ended` getter throws: refused, and nothing called. */
export async function sinkRefused() {
  const h = await opened();
  try {
    let calls = 0;
    const submit = (sink: object, request: number) => {
      const sent = h.supervisor.submit({
        kind: 'echo',
        ...KEY,
        request,
        revision: request,
        body: bytes(ECHO_BYTES),
        sink: sink as CommandSink,
      });
      return sent.ok ? 'accepted' : sent.reason;
    };
    const missing = submit({ reply: () => void (calls += 1) }, 1);
    const throwing = submit(
      {
        get ended(): never {
          throw new Error('getter');
        },
        reply: () => void (calls += 1),
      },
      2
    );
    await h.advance(PUMP_STEP_MS);
    return code([
      ['missing', missing],
      ['throws', throwing],
      ['calls', calls],
    ]);
  } finally {
    await h.supervisor.close();
  }
}

// ---- The answer of a host gate (`gateAllows`) ------------------------------------------------

/**
 * Counts unhandled rejections while it runs. Under the test runner, an unhandled rejection also
 * fails the run on its own.
 */
async function unhandledDuring(run: () => void): Promise<number> {
  let seen = 0;
  const count = () => void (seen += 1);
  process.on('unhandledRejection', count);
  try {
    run();
    await new Promise<void>((resolve) => setImmediate(resolve));
    await new Promise<void>((resolve) => setImmediate(resolve));
  } finally {
    process.off('unhandledRejection', count);
  }
  return seen;
}

const answerOf = (allowed: boolean) => (allowed ? 'allowed' : 'denied');

/**
 * A gate that answers with a promise is denied, also for a promise of `true`. A rejection is
 * observed through the intrinsic `then`, so it stays handled; an own `then` on the promise is not
 * used.
 */
export async function gatePromise() {
  let own = 0;
  let resolved = true;
  let rejected = true;
  const unhandled = await unhandledDuring(() => {
    resolved = gateAllows(() => Promise.resolve(true) as unknown as boolean);
    const failing = Promise.reject(new Error('gate'));
    Object.defineProperty(failing, 'then', { value: () => void (own += 1) });
    rejected = gateAllows(() => failing as unknown as boolean);
  });
  return code([
    ['resolved', answerOf(resolved)],
    ['rejected', answerOf(rejected)],
    ['unhandled', unhandled],
    ['own-then', own],
  ]);
}

/** How a check gives its thenable to the gate. A fault control strips its `then`. */
export type ThenableStep = (thenable: object) => object;
export const realThenable: ThenableStep = (thenable) => thenable;

/**
 * A gate that answers with a thenable of another kind is denied, and its `then` runs once, on the
 * thenable, with no fulfilment handler and a rejection handler.
 */
export async function gateThenable(step: ThenableStep = realThenable) {
  const n = { then: 0, bound: 0, args: 0 };
  const thenable = {
    then(this: unknown, onFulfilled: unknown, onRejected: unknown) {
      n.then += 1;
      if (this === thenable) n.bound += 1;
      if (onFulfilled === null && typeof onRejected === 'function') n.args += 1;
    },
  };
  const allowed = gateAllows(() => step(thenable) as unknown as boolean);
  return code([
    ['answer', answerOf(allowed)],
    ['then', n.then],
    ['bound', n.bound],
    ['args', n.args],
  ]);
}

/** Plain answers: only `true` allows; a throw, a throwing `then` getter and `1` deny, with no call. */
export async function gatePlain() {
  let reads = 0;
  const getter = {
    get then(): never {
      reads += 1;
      throw new Error('then');
    },
  };
  return code([
    ['true', answerOf(gateAllows(() => true))],
    [
      'throws',
      answerOf(
        gateAllows(() => {
          throw new Error('gate');
        })
      ),
    ],
    ['getter', answerOf(gateAllows(() => getter as unknown as boolean))],
    ['one', answerOf(gateAllows(() => 1 as unknown as boolean))],
    ['reads', reads],
  ]);
}

interface CommandCase {
  readonly id: string;
  readonly check: string;
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (step: SinkStep) => Promise<string>;
}

const K = 'supervisor.command-sink';

const G = 'supervisor.gate-answer';

export const COMMAND_CASES: readonly CommandCase[] = [
  {
    id: COMMAND_SINK,
    check: `${K}.active.bound`,
    role: 'positive',
    expected: 'end-completed.reads-1.ended-1.reply-1.bound-yes.via-call-0',
    body: sinkBound,
  },
  {
    id: COMMAND_SINK,
    check: `${K}.active.refused`,
    role: 'control',
    expected: 'missing-invalid-command.throws-invalid-command.calls-0',
    body: () => sinkRefused(),
  },
  {
    id: GATE_PROMISE,
    check: `${G}.active.promise`,
    role: 'positive',
    expected: 'resolved-denied.rejected-denied.unhandled-0.own-then-0',
    body: () => gatePromise(),
  },
  {
    id: GATE_PROMISE,
    check: `${G}.active.plain-promise`,
    role: 'control',
    expected: 'true-allowed.throws-denied.getter-denied.one-denied.reads-1',
    body: () => gatePlain(),
  },
  {
    id: GATE_THENABLE,
    check: `${G}.active.thenable`,
    role: 'positive',
    expected: 'answer-denied.then-1.bound-1.args-1',
    body: () => gateThenable(),
  },
  {
    id: GATE_THENABLE,
    check: `${G}.active.plain-thenable`,
    role: 'control',
    expected: 'true-allowed.throws-denied.getter-denied.one-denied.reads-1',
    body: () => gatePlain(),
  },
];

/** Runs the command sink cases. */
export async function commandChecks(
  step: SinkStep = realSink,
  cases: readonly CommandCase[] = COMMAND_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases) {
    out.push(
      await runCase({
        id: k.id,
        check: k.check,
        adapter: 'server',
        state: 'active',
        role: k.role,
        input: {
          harness: 'supervisor-fake-executor',
          source: COMMAND_IDENTITY.digest,
          bytes: bytes(ECHO_BYTES),
          check: k.check,
        },
        expected: k.expected,
        run: () => k.body(step),
      })
    );
  }
  return out;
}
