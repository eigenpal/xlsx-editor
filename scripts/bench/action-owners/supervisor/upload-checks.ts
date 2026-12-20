// Executed checks of the upload deadline and the input source of a workbook open (server task
// 2.2, design section 2, item 1: "Stream the file once into bounded storage"). Each check calls
// the real `UploadDeadline`, `describeInput` and `openSource` of
// `packages/server/src/supervisor/workbook-io.ts` with a manual clock, a real `AbortController`
// and a synthetic in-memory source. The abort listeners are counted by identity through Node's
// listener list (`listenerProbe`), so nothing patches the signal. No timer, process or file is
// used.
//
// The deadline adds one abort listener when it is made. Its `dispose` cancels the deadline timer
// and removes that listener. States of the listener: `active` aborts while a step runs;
// `inactive` aborts after the deadline was disposed; `reopened` runs a new deadline on a new
// signal after an aborted one; `disposed` makes a deadline on a signal that is already aborted.
// The deadline also reads the real abort state and the clock before a step starts, when it
// settles and at each `refusal` read, so an abort after `dispose` still ends a step that settles
// later. The checks tell the two apart by when the step settles.
//
// `openSource` calls the host factory on the source object, then the iterator's `next` and
// `return` on the iterator, each through the intrinsic (`Reflect.apply`).
import {
  createManualClock,
  type ManualClock,
} from '../../../../packages/server/src/transport/clock.ts';
import {
  describeInput,
  ENDED,
  openSource,
  UploadDeadline,
  type InputDescriptor,
} from '../../../../packages/server/src/supervisor/workbook-io.ts';
import { loadedAddedIdentity } from './added-harness.ts';
import { code, listenerProbe, runCase, type Observation } from './observe.ts';
import {
  OPEN_SOURCE,
  OPEN_SOURCE_NEXT,
  OPEN_SOURCE_RETURN,
  UPLOAD_DISPOSE,
  UPLOAD_LISTENER,
} from './added-subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const UPLOAD_IDENTITY = loadedAddedIdentity('upload');

/** The deadline of every check, in manual clock milliseconds. */
export const DEADLINE_MS = 100;

/** How a check ends a deadline. A fault control substitutes a step that skips the dispose. */
export type DisposeStep = (deadline: UploadDeadline) => void;
export const realDispose: DisposeStep = (deadline) => deadline.dispose();

/** A deadline on a manual clock, with its abort controller and the probe of its listener. */
function made(signal?: AbortSignal) {
  const clock: ManualClock = createManualClock(0);
  const controller = new AbortController();
  const target = signal ?? controller.signal;
  const probe = listenerProbe(target);
  const deadline = probe.around(() => new UploadDeadline(clock, DEADLINE_MS, target));
  return { clock, controller, probe, deadline };
}

/** A step that runs until the check releases it. Counts its calls. */
function gate<T>(value: T) {
  let release: () => void = () => undefined;
  let calls = 0;
  const work = () => {
    calls += 1;
    return new Promise<T>((resolve) => {
      release = () => resolve(value);
    });
  };
  return {
    work,
    release: () => release(),
    get calls() {
      return calls;
    },
  };
}

const stepOf = (v: unknown) => (v === ENDED ? 'ended' : v === 7 ? 'value' : 'other');
const refusalOf = (d: UploadDeadline) =>
  d.refusal === null ? 'none' : d.refusal === 'closed' ? 'closed' : 'incomplete';
const flush = () => new Promise<void>((resolve) => setImmediate(resolve));

// ---- `UploadDeadline.dispose` ------------------------------------------------------------------

/**
 * Dispose while a step runs: no timer and no listener stays. A later abort then wakes nothing: the
 * step stays pending until its work settles. Only then does the deadline read the real abort
 * state, and the step ends. A kept listener would end the step at once, before its work settles.
 */
export async function disposePending(step: DisposeStep = realDispose) {
  const d = made();
  const g = gate(7);
  let settled = false;
  const running = d.deadline.run(g.work).then((v) => ((settled = true), v));
  await flush();
  step(d.deadline);
  d.controller.abort();
  d.clock.advance(DEADLINE_MS * 2);
  await flush();
  const early = settled;
  g.release();
  return code([
    ['early', early ? 'yes' : 'no'],
    ['step', stepOf(await running)],
    ['refusal', refusalOf(d.deadline)],
    ['held', d.probe.held()],
    ['timers', d.clock.pending],
  ]);
}

/** Dispose twice after an abort: each call is safe, and the ended deadline runs no step. */
export async function disposeTwice(step: DisposeStep = realDispose) {
  const d = made();
  d.controller.abort();
  const g = gate(7);
  const result = await d.deadline.run(g.work);
  step(d.deadline);
  step(d.deadline);
  return code([
    ['step', stepOf(result)],
    ['work', g.calls],
    ['refusal', refusalOf(d.deadline)],
    ['held', d.probe.held()],
    ['timers', d.clock.pending],
  ]);
}

/** A deadline that ends by time holds its listener until dispose. */
export async function timeoutThenDispose(step: DisposeStep = realDispose) {
  const d = made();
  const g = gate(7);
  const running = d.deadline.run(g.work);
  await flush();
  d.clock.advance(DEADLINE_MS);
  const result = await running;
  const held = d.probe.held();
  step(d.deadline);
  return code([
    ['step', stepOf(result)],
    ['refusal', refusalOf(d.deadline)],
    ['held', held],
    ['after', d.probe.held()],
    ['timers', d.clock.pending],
  ]);
}

// ---- The abort listener of the `UploadDeadline` constructor ------------------------------------

/** An abort while a step runs ends the step at once. The listener fires once and is gone. */
export async function abortRunning(step: DisposeStep = realDispose) {
  const d = made();
  const g = gate(7);
  const running = d.deadline.run(g.work);
  await flush();
  d.controller.abort();
  const result = await running;
  const held = d.probe.held();
  step(d.deadline);
  g.release();
  return code([
    ['step', stepOf(result)],
    ['refusal', refusalOf(d.deadline)],
    ['work', g.calls],
    ['held', held],
    ['timers', d.clock.pending],
  ]);
}

/**
 * An abort after dispose reaches no listener. The step had ended with its value; the refusal reads
 * the real abort state, so it reports `closed`.
 */
export async function abortAfterDispose(step: DisposeStep = realDispose) {
  const d = made();
  const g = gate(7);
  const running = d.deadline.run(g.work);
  await flush();
  g.release();
  const result = await running;
  step(d.deadline);
  d.controller.abort();
  return code([
    ['step', stepOf(result)],
    ['refusal', refusalOf(d.deadline)],
    ['added', d.probe.added],
    ['held', d.probe.held()],
  ]);
}

/** A new deadline on a new signal after an aborted one: the old listener ends nothing new. */
export async function newAfterAbort(step: DisposeStep = realDispose) {
  const first = made();
  first.controller.abort();
  step(first.deadline);
  const second = made();
  const g = gate(7);
  const running = second.deadline.run(g.work);
  await flush();
  first.controller.abort();
  g.release();
  const result = await running;
  step(second.deadline);
  return code([
    ['first', refusalOf(first.deadline)],
    ['second', stepOf(result)],
    ['refusal', refusalOf(second.deadline)],
    ['held', first.probe.held() + second.probe.held()],
  ]);
}

/** A signal aborted before the deadline: closed at once, and the listener stays until dispose. */
export async function abortedBefore(step: DisposeStep = realDispose) {
  const controller = new AbortController();
  controller.abort();
  const d = made(controller.signal);
  const g = gate(7);
  const result = await d.deadline.run(g.work);
  const held = d.probe.held();
  step(d.deadline);
  return code([
    ['step', stepOf(result)],
    ['refusal', refusalOf(d.deadline)],
    ['work', g.calls],
    ['held', held],
    ['after', d.probe.held()],
  ]);
}

// ---- `openSource`: the reflective call of the host iterator factory ----------------------------

/** A source object whose factory records its receiver. Yields one chunk of 3 bytes. */
function countedSource() {
  let calls = 0;
  let bound = 0;
  const chunks = {
    [Symbol.asyncIterator](this: unknown) {
      calls += 1;
      if (this === chunks) bound += 1;
      return (async function* () {
        yield new Uint8Array(3);
      })();
    },
  };
  return {
    chunks,
    get calls() {
      return calls;
    },
    get bound() {
      return bound;
    },
  };
}

/** The factory runs once, on the source object, and the iterator gives the chunk. */
export async function sourceOpens() {
  const s = countedSource();
  const described = describeInput({ declaredBytes: 3, chunks: s.chunks });
  if (!described) return code([['input', 'none']]);
  const iterator = openSource(described);
  if (!iterator) return code([['source', 'none']]);
  const first = await iterator.next();
  const length = first.done ? 0 : (first.value as Uint8Array).length;
  return code([
    ['source', 'ok'],
    ['calls', s.calls],
    ['bound', s.bound],
    ['next', length],
  ]);
}

/** A factory that throws, gives no object, or gives no `next` makes no source. */
export async function sourceRefused() {
  const of = (iterate: () => unknown) => {
    const described = describeInput({
      declaredBytes: 3,
      chunks: { [Symbol.asyncIterator]: iterate },
    });
    if (!described) return 'input-none';
    return openSource(described) === undefined ? 'none' : 'ok';
  };
  return code([
    [
      'throws',
      of(() => {
        throw new Error('locked');
      }),
    ],
    ['value', of(() => 1)],
    ['next', of(() => ({ next: 1 }))],
  ]);
}

/**
 * A source whose iterator counts the calls of its `next` and `return` that ran on the iterator. An
 * own `call` property on each method throws and counts: `openSource` must call them through the
 * intrinsic. `hasReturn` false gives an iterator without `return`.
 */
function methodSource(hasReturn = true) {
  const n = { next: 0, nextBound: 0, returns: 0, returnBound: 0, viaCall: 0 };
  const viaCall = () => {
    n.viaCall += 1;
    throw new Error('call');
  };
  const chunks = {
    [Symbol.asyncIterator]() {
      const iterator: Record<string, unknown> = {};
      const next = function (this: unknown) {
        n.next += 1;
        if (this === iterator) n.nextBound += 1;
        return Promise.resolve({ done: false, value: new Uint8Array(3) });
      };
      const ret = function (this: unknown) {
        n.returns += 1;
        if (this === iterator) n.returnBound += 1;
        return Promise.resolve({ done: true, value: undefined });
      };
      Object.defineProperty(next, 'call', { value: viaCall });
      Object.defineProperty(ret, 'call', { value: viaCall });
      iterator.next = next;
      if (hasReturn) iterator.return = ret;
      return iterator;
    },
  };
  return { chunks, n };
}

/** How a check gives the read input to `openSource`. A fault control wraps the iterator. */
export type SourceStep = (input: InputDescriptor) => InputDescriptor;
export const realSource: SourceStep = (input) => input;

/** Two pulls and an end: each `next` and the `return` run on the host iterator. */
export async function sourceMethods(source: SourceStep = realSource) {
  const s = methodSource();
  const described = describeInput({ declaredBytes: 3, chunks: s.chunks });
  if (!described) return code([['input', 'none']]);
  const iterator = openSource(source(described));
  if (!iterator) return code([['source', 'none']]);
  await iterator.next();
  await iterator.next();
  const end = await iterator.return!();
  const n = s.n;
  return code([
    ['next', n.next],
    ['nbound', n.next === n.nextBound ? 'yes' : 'no'],
    ['returns', n.returns],
    ['rbound', n.returns === n.returnBound ? 'yes' : 'no'],
    ['end', end.done ? 'done' : 'open'],
    ['via-call', n.viaCall],
  ]);
}

/** An iterator without `return`: the end calls nothing and still reports done. */
export async function sourceNoReturn() {
  const s = methodSource(false);
  const described = describeInput({ declaredBytes: 3, chunks: s.chunks });
  if (!described) return code([['input', 'none']]);
  const iterator = openSource(described);
  if (!iterator) return code([['source', 'none']]);
  await iterator.next();
  const end = await iterator.return!();
  return code([
    ['next', s.n.next],
    ['returns', s.n.returns],
    ['end', end.done ? 'done' : 'open'],
    ['via-call', s.n.viaCall],
  ]);
}

// ---- The fixed cases ---------------------------------------------------------------------------

interface UploadCase {
  readonly id: string;
  readonly check: string;
  readonly adapter: 'core' | 'server';
  readonly state: Observation['state'];
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (step: DisposeStep) => Promise<string>;
}

const D = 'supervisor.upload-deadline';

export const UPLOAD_CASES: readonly UploadCase[] = [
  {
    id: UPLOAD_DISPOSE,
    check: `${D}.dispose.active.pending`,
    adapter: 'core',
    state: 'active',
    role: 'positive',
    expected: 'early-no.step-ended.refusal-closed.held-0.timers-0',
    body: disposePending,
  },
  {
    id: UPLOAD_DISPOSE,
    check: `${D}.dispose.disposed.twice`,
    adapter: 'core',
    state: 'disposed',
    role: 'positive',
    expected: 'step-ended.work-0.refusal-closed.held-0.timers-0',
    body: disposeTwice,
  },
  {
    id: UPLOAD_DISPOSE,
    check: `${D}.dispose.active.timeout`,
    adapter: 'core',
    state: 'active',
    role: 'control',
    expected: 'step-ended.refusal-incomplete.held-1.after-0.timers-0',
    body: timeoutThenDispose,
  },
  {
    id: UPLOAD_LISTENER,
    check: `${D}.listener.active.abort`,
    adapter: 'server',
    state: 'active',
    role: 'positive',
    expected: 'step-ended.refusal-closed.work-1.held-0.timers-0',
    body: abortRunning,
  },
  {
    id: UPLOAD_LISTENER,
    check: `${D}.listener.inactive.after-dispose`,
    adapter: 'server',
    state: 'inactive',
    role: 'positive',
    expected: 'step-value.refusal-closed.added-1.held-0',
    body: abortAfterDispose,
  },
  {
    id: UPLOAD_LISTENER,
    check: `${D}.listener.reopened.new-signal`,
    adapter: 'server',
    state: 'reopened',
    role: 'positive',
    expected: 'first-closed.second-value.refusal-none.held-0',
    body: newAfterAbort,
  },
  {
    id: UPLOAD_LISTENER,
    check: `${D}.listener.disposed.aborted-before`,
    adapter: 'server',
    state: 'disposed',
    role: 'positive',
    expected: 'step-ended.refusal-closed.work-0.held-1.after-0',
    body: abortedBefore,
  },
  {
    id: UPLOAD_LISTENER,
    check: `${D}.listener.active.timeout`,
    adapter: 'server',
    state: 'active',
    role: 'control',
    expected: 'step-ended.refusal-incomplete.held-1.after-0.timers-0',
    body: timeoutThenDispose,
  },
  {
    id: OPEN_SOURCE,
    check: 'supervisor.open-source.active.factory',
    adapter: 'server',
    state: 'active',
    role: 'positive',
    expected: 'source-ok.calls-1.bound-1.next-3',
    body: sourceOpens,
  },
  {
    id: OPEN_SOURCE,
    check: 'supervisor.open-source.active.refused',
    adapter: 'server',
    state: 'active',
    role: 'control',
    expected: 'throws-none.value-none.next-none',
    body: sourceRefused,
  },
  {
    id: OPEN_SOURCE_NEXT,
    check: 'supervisor.open-source.active.next-bound',
    adapter: 'server',
    state: 'active',
    role: 'positive',
    expected: 'next-2.nbound-yes.returns-1.rbound-yes.end-done.via-call-0',
    body: () => sourceMethods(),
  },
  {
    id: OPEN_SOURCE_RETURN,
    check: 'supervisor.open-source.active.return-bound',
    adapter: 'server',
    state: 'active',
    role: 'positive',
    expected: 'next-2.nbound-yes.returns-1.rbound-yes.end-done.via-call-0',
    body: () => sourceMethods(),
  },
  {
    id: OPEN_SOURCE_NEXT,
    check: 'supervisor.open-source.active.next-no-return',
    adapter: 'server',
    state: 'active',
    role: 'control',
    expected: 'next-1.returns-0.end-done.via-call-0',
    body: sourceNoReturn,
  },
  {
    id: OPEN_SOURCE_RETURN,
    check: 'supervisor.open-source.active.return-absent',
    adapter: 'server',
    state: 'active',
    role: 'control',
    expected: 'next-1.returns-0.end-done.via-call-0',
    body: sourceNoReturn,
  },
];

/** Runs the upload cases. `include` selects by adapter. */
export async function uploadChecks(
  include: (adapter: 'core' | 'server') => boolean,
  step: DisposeStep = realDispose,
  cases: readonly UploadCase[] = UPLOAD_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases) {
    if (!include(k.adapter)) continue;
    out.push(
      await runCase({
        id: k.id,
        check: k.check,
        adapter: k.adapter,
        state: k.state,
        role: k.role,
        input: {
          harness: 'upload-deadline-manual-clock',
          source: UPLOAD_IDENTITY.digest,
          deadlineMs: DEADLINE_MS,
          check: k.check,
        },
        expected: k.expected,
        run: () => k.body(step),
      })
    );
  }
  return out;
}
