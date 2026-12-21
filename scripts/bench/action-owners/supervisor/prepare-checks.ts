// Executed checks of the write preparation (server task 2.3; server design sections 2 and 6).
// Each check calls the real `prepareWrite` of `packages/server/src/supervisor/writer-prepare.ts`
// with a synthetic port that records each submit and cancel, a real `AbortController`, and a reply
// that the real write codec encodes (`encodeWriteReply`, a definite refusal at the revision). The
// abort listeners are counted by identity through Node's listener list (`listenerProbe`), so
// nothing patches the signal. No worker, timer or file is used.
//
// A queued write adds one abort listener, which cancels the write at the port, and removes it when
// the job ends. States of the listener: `active` aborts while the write is queued; `inactive`
// aborts after the write ended; `reopened` runs a second write on the same signal after the first
// ended, and the abort cancels only the second; `disposed` starts a write on a signal that is
// already aborted, which cancels at once. The controls are a submit that the supervisor refuses
// and an outcome other than `queued`, which add no listener, and the revision guard: a completed
// answer at another revision is discarded unread and fails the write.
import { replayBody } from '../../../../packages/server/src/supervisor/replay-body.ts';
import type {
  CommandSink,
  SubmitResult,
  SupervisorCommand,
} from '../../../../packages/server/src/supervisor/supervisor-types.ts';
import {
  prepareWrite,
  type Preparation,
  type PreparePort,
} from '../../../../packages/server/src/supervisor/writer-prepare.ts';
import type { WriteRequest } from '../../../../packages/server/src/supervisor/writer-types.ts';
import { encodeWriteReply } from '../../../../packages/server/src/workbook-wire/write.ts';
import { code, listenerProbe, runCase, turns, type Observation } from './observe.ts';
import { loadedWriterIdentity } from './writer-harness.ts';
import { PREPARE_LISTENER } from './writer-subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const PREPARE_IDENTITY = loadedWriterIdentity('writer');

/** The committed revision of every write. */
export const REVISION = 3;
const SESSION = 7;
const GENERATION = '00112233445566778899aabbccddeeff';
const META = new Uint8Array(28);

/** The steps that a check takes. A fault control substitutes one with a harness-only defect. */
export interface PrepareSteps {
  /** The signal that the write request carries. */
  signal(own: AbortSignal): AbortSignal;
}
export const REAL_STEPS: PrepareSteps = Object.freeze({ signal: (own: AbortSignal) => own });

type Submit = SubmitResult;
const QUEUED: Submit = Object.freeze({ ok: true, outcome: 'queued', intake: 'open' });

/** A port that records each submit and cancel, and holds the sink of the last submit. */
function port(result: Submit = QUEUED) {
  const cancelled: number[] = [];
  let submits = 0;
  let command: SupervisorCommand<'write'> | undefined;
  const p: PreparePort = {
    submit(c) {
      submits += 1;
      command = c;
      return result;
    },
    cancel(_session, request) {
      cancelled.push(request);
    },
  };
  return {
    port: p,
    get submits() {
      return submits;
    },
    cancelled,
    /** Runs the start check of the last submit, as the runner does right before the operation. */
    start(): boolean {
      const c = command as { checkExecution?: () => boolean } | undefined;
      return c?.checkExecution?.() === true;
    },
    get sink(): CommandSink | undefined {
      return (command as { sink?: CommandSink } | undefined)?.sink;
    },
  };
}

/** A reply body of a definite refusal at `revision`, with a count of its discards. */
function refusalBody(revision: number) {
  const bytes = encodeWriteReply({ kind: 'refused', code: 'stale-revision', revision });
  if (bytes === null) throw new Error('synthetic reply refused');
  const body = replayBody('edit', META, [bytes]);
  let discards = 0;
  return {
    body: {
      ...body,
      discard: () => {
        discards += 1;
        body.discard();
      },
    },
    get discards() {
      return discards;
    },
  };
}

function request(signal: AbortSignal, requestId: number): WriteRequest {
  return {
    tenant: 1,
    workbook: 2,
    session: SESSION,
    request: requestId,
    generation: GENERATION,
    bytes: new Uint8Array([1, 2, 3]),
    signal,
    checkExecution: () => true,
    checkCommit: () => true,
  } as unknown as WriteRequest;
}

const END_OK = { cause: 'completed', invalidationsRetained: false, shutdown: false } as const;
const END_CANCELLED = {
  cause: 'cancelled',
  invalidationsRetained: false,
  shutdown: false,
} as const;

/** Ends a write with an answer at `revision`, as the supervisor run does. */
function complete(sink: CommandSink | undefined, revision: number) {
  const reply = refusalBody(revision);
  void sink?.reply?.({ status: 'ok', reason: 'none', revision, body: reply.body } as never);
  sink?.ended(END_OK as never);
  return reply;
}

const outcome = (r: Preparation): string => (r.ok ? `ok-${r.reply.kind}` : r.reason);

/** Abort while queued and started: the listener cancels the write, which ends `cancelled`. */
async function abortQueued(steps: PrepareSteps): Promise<string> {
  const ctl = new AbortController();
  const fake = port();
  const probe = listenerProbe(ctl.signal);
  const pending = probe.around(() =>
    prepareWrite(fake.port, request(steps.signal(ctl.signal), 11), REVISION, () => true)
  );
  const started = fake.start();
  ctl.abort();
  await turns(1);
  fake.sink?.ended(END_CANCELLED as never);
  const r = await pending;
  return code([
    ['added', probe.added],
    ['started', started ? 'yes' : 'no'],
    ['cancels', fake.cancelled.length],
    ['result', outcome(r)],
    ['held', probe.held()],
  ]);
}

/** Abort after the write ended: the listener is gone, and nothing is cancelled. */
async function abortAfterEnd(steps: PrepareSteps): Promise<string> {
  const ctl = new AbortController();
  const fake = port();
  const probe = listenerProbe(ctl.signal);
  const pending = probe.around(() =>
    prepareWrite(fake.port, request(steps.signal(ctl.signal), 12), REVISION, () => true)
  );
  fake.start();
  complete(fake.sink, REVISION);
  const r = await pending;
  ctl.abort();
  await turns(1);
  return code([
    ['added', probe.added],
    ['result', outcome(r)],
    ['cancels', fake.cancelled.length],
    ['held', probe.held()],
  ]);
}

/** A second write on the same signal after the first ended: the abort cancels only the second. */
async function secondOnSignal(steps: PrepareSteps): Promise<string> {
  const ctl = new AbortController();
  const first = port();
  const probe = listenerProbe(ctl.signal);
  const one = probe.around(() =>
    prepareWrite(first.port, request(steps.signal(ctl.signal), 21), REVISION, () => true)
  );
  first.start();
  complete(first.sink, REVISION);
  const r1 = await one;
  const second = port();
  const probe2 = listenerProbe(ctl.signal);
  const two = probe2.around(() =>
    prepareWrite(second.port, request(steps.signal(ctl.signal), 22), REVISION, () => true)
  );
  second.start();
  ctl.abort();
  await turns(1);
  second.sink?.ended(END_CANCELLED as never);
  const r2 = await two;
  return code([
    ['first', outcome(r1)],
    ['a', first.cancelled.length],
    ['b', second.cancelled.length],
    ['which', second.cancelled[0] === 22 ? 'second' : 'none'],
    ['second', outcome(r2)],
    ['held', probe.held() + probe2.held()],
  ]);
}

/** A signal that is already aborted: the write is cancelled at once, and never starts. */
async function abortedBefore(steps: PrepareSteps): Promise<string> {
  const ctl = new AbortController();
  ctl.abort();
  const fake = port();
  const probe = listenerProbe(ctl.signal);
  const pending = probe.around(() =>
    prepareWrite(fake.port, request(steps.signal(ctl.signal), 31), REVISION, () => true)
  );
  const cancels = fake.cancelled.length;
  fake.sink?.ended(END_CANCELLED as never);
  const r = await pending;
  return code([
    ['added', probe.added],
    ['cancels', cancels],
    ['result', outcome(r)],
    ['started', !r.ok && r.started ? 'yes' : 'no'],
    ['held', probe.held()],
  ]);
}

/** Control: a submit that the supervisor refuses adds no listener. */
async function submitRefused(): Promise<string> {
  const ctl = new AbortController();
  const fake = port({
    ok: false,
    reason: 'session-busy',
    admission: 'none',
    residency: 'none',
  } as Submit);
  const probe = listenerProbe(ctl.signal);
  const r = await probe.around(() =>
    prepareWrite(fake.port, request(ctl.signal, 41), REVISION, () => true)
  );
  ctl.abort();
  return code([
    ['added', probe.added],
    ['result', outcome(r)],
    ['cancels', fake.cancelled.length],
  ]);
}

/** Control: a coalesced outcome is not a write of its own, and adds no listener. */
async function notQueued(): Promise<string> {
  const ctl = new AbortController();
  const fake = port({ ok: true, outcome: 'coalesced', intake: 'open' } as Submit);
  const probe = listenerProbe(ctl.signal);
  const r = await probe.around(() =>
    prepareWrite(fake.port, request(ctl.signal, 42), REVISION, () => true)
  );
  return code([
    ['added', probe.added],
    ['result', outcome(r)],
    ['submits', fake.submits],
  ]);
}

/** Control: an answer at another revision is discarded unread and fails the write. */
async function otherRevision(): Promise<string> {
  const ctl = new AbortController();
  const fake = port();
  const probe = listenerProbe(ctl.signal);
  const pending = probe.around(() =>
    prepareWrite(fake.port, request(ctl.signal, 43), REVISION, () => true)
  );
  const started = fake.start();
  const reply = complete(fake.sink, REVISION + 1);
  const r = await pending;
  return code([
    ['started', started ? 'yes' : 'no'],
    ['result', outcome(r)],
    ['discards', reply.discards],
    ['held', probe.held()],
  ]);
}

export interface PrepareCase {
  readonly check: string;
  readonly state: 'active' | 'inactive' | 'reopened' | 'disposed';
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (steps: PrepareSteps) => Promise<string>;
}

const P = 'supervisor.writer-prepare.listener';

export const PREPARE_CASES: readonly PrepareCase[] = [
  {
    check: `${P}.active.abort-queued`,
    state: 'active',
    role: 'positive',
    expected: 'added-1.started-yes.cancels-1.result-aborted.held-0',
    body: abortQueued,
  },
  {
    check: `${P}.inactive.after-end`,
    state: 'inactive',
    role: 'positive',
    expected: 'added-1.result-ok-refused.cancels-0.held-0',
    body: abortAfterEnd,
  },
  {
    check: `${P}.reopened.second-write`,
    state: 'reopened',
    role: 'positive',
    expected: 'first-ok-refused.a-0.b-1.which-second.second-aborted.held-0',
    body: secondOnSignal,
  },
  {
    check: `${P}.disposed.aborted-before`,
    state: 'disposed',
    role: 'positive',
    expected: 'added-1.cancels-1.result-aborted.started-no.held-0',
    body: abortedBefore,
  },
  {
    check: `${P}.active.submit-refused`,
    state: 'active',
    role: 'control',
    expected: 'added-0.result-session-busy.cancels-0',
    body: () => submitRefused(),
  },
  {
    check: `${P}.active.not-queued`,
    state: 'active',
    role: 'control',
    expected: 'added-0.result-invalid-command.submits-1',
    body: () => notQueued(),
  },
  {
    check: `${P}.active.other-revision`,
    state: 'active',
    role: 'control',
    expected: 'started-yes.result-write-failed.discards-1.held-0',
    body: () => otherRevision(),
  },
];

/** Runs the write preparation checks. A fault control passes other steps or a subset. */
export async function prepareChecks(
  steps: PrepareSteps = REAL_STEPS,
  cases: readonly PrepareCase[] = PREPARE_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases)
    out.push(
      await runCase({
        id: PREPARE_LISTENER,
        check: k.check,
        adapter: 'server',
        state: k.state,
        role: k.role,
        input: {
          harness: 'writer-prepare-port',
          source: PREPARE_IDENTITY.digest,
          revision: REVISION,
          check: k.check,
        },
        expected: k.expected,
        run: () => k.body(steps),
      })
    );
  return out;
}
