// Executed checks of the abort listener of `guardUpload` (server task 2.2, design section 2,
// item 1: "Stream the file once into bounded storage"). Each check calls the real `guardUpload`
// of `packages/server/src/workbook-access/upload.ts` over a synthetic in-memory host source, with
// a real `AbortController`. The abort listeners are counted by identity through Node's listener
// list (`listenerProbe`), so nothing patches the signal. No process, file or timer of the product
// is used; a pending pull is bounded by a short wall-time wait.
//
// The guard adds one abort listener for the whole upload. Its effect: stop a pending pull at once
// and return the host iterator. `finish` removes it. States: `active` aborts while a pull waits;
// `inactive` aborts after the upload ended and was finished; `reopened` guards a new upload on a
// new signal after an aborted one; `disposed` guards an upload on a signal that is already
// aborted.
//
// `setUp` reads the host iterator's `return` and `next` once and calls each on the iterator
// through the intrinsic (`Reflect.apply`). A host iterator counts the calls whose receiver is the
// iterator, and an own `call` property on each method counts any call through it. The control is
// an iterator with `return` and no `next`: the setup releases it once and the upload fails.
import {
  guardUpload,
  type UploadRefusal,
} from '../../../../packages/server/src/workbook-access/upload.ts';
import {
  code,
  listenerProbe,
  runCase,
  syntheticBytes,
  within,
  type Observation,
} from '../supervisor/observe.ts';
import { loadedIdentity } from './harness.ts';
import { UPLOAD_GUARD, UPLOAD_NEXT, UPLOAD_RETURN } from './subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const UPLOAD_IDENTITY = loadedIdentity('upload');

const BYTES = syntheticBytes(10, 3);
const FIRST = 7;
const MAX_CHUNK = 8;
/** The wall time that a pending pull may take before the check reports it pending. */
const PENDING_MS = 50;

/** The signal that the guard listens to. A fault control gives it a signal that never fires. */
export type SignalOf = (controller: AbortController) => AbortSignal;
export const realSignal: SignalOf = (controller) => controller.signal;

/**
 * A host source over `chunks`. When `wait` is set, the pull after the chunks waits until the
 * guard returns the host iterator. Counts factory calls, pulls and returns.
 */
function hostSource(chunks: readonly Uint8Array[], wait = false) {
  let factory = 0;
  let pulls = 0;
  let returns = 0;
  let wake: ((r: IteratorResult<Uint8Array>) => void) | null = null;
  const source: AsyncIterable<Uint8Array> = {
    [Symbol.asyncIterator]: () => {
      factory += 1;
      let at = 0;
      return {
        next: () => {
          pulls += 1;
          if (at < chunks.length) return Promise.resolve({ done: false, value: chunks[at++]! });
          if (!wait) return Promise.resolve({ done: true, value: undefined });
          return new Promise<IteratorResult<Uint8Array>>((resolve) => {
            wake = resolve;
          });
        },
        return: () => {
          returns += 1;
          wake?.({ done: true, value: undefined });
          return Promise.resolve({ done: true, value: undefined });
        },
      };
    },
  };
  return {
    source,
    get factory() {
      return factory;
    },
    get pulls() {
      return pulls;
    },
    get returns() {
      return returns;
    },
  };
}

const parts = () => [BYTES.subarray(0, FIRST), BYTES.subarray(FIRST)];
const none = (): UploadRefusal | null => null;

/** A guard over a host source, with the probe of its listener on the controller's signal. */
function guarded(
  host: ReturnType<typeof hostSource>,
  controller: AbortController,
  signalOf: SignalOf,
  check: () => UploadRefusal | null = none
) {
  const probe = listenerProbe(controller.signal);
  const guard = probe.around(() =>
    guardUpload(host.source, BYTES.length, MAX_CHUNK, check, () => undefined, signalOf(controller))
  );
  const iterator = guard.upload.chunks[Symbol.asyncIterator]();
  return { guard, iterator, probe };
}

/** Pulls until the end, at most 8 pulls. Gives the chunk count, or the stop. */
async function drain(iterator: AsyncIterator<Uint8Array>) {
  let chunks = 0;
  try {
    for (let i = 0; i < 8; i++) {
      const r = await iterator.next();
      if (r.done) return { chunks, end: 'done' };
      chunks += 1;
    }
    return { chunks, end: 'open' };
  } catch {
    return { chunks, end: 'stopped' };
  }
}

const refusalOf = (r: UploadRefusal | null) => (r === null ? 'none' : r.failure);

/** An abort while a pull waits on the host stops it at once and returns the host iterator. */
export async function guardActive(signalOf: SignalOf = realSignal) {
  const controller = new AbortController();
  const host = hostSource([BYTES.subarray(0, FIRST)], true);
  const g = guarded(host, controller, signalOf);
  await g.iterator.next();
  const waiting = g.iterator.next().then(
    () => 'value',
    () => 'stopped'
  );
  controller.abort();
  const pull = (await within(waiting, PENDING_MS)) ?? 'pending';
  const held = g.probe.held();
  g.guard.finish();
  return code([
    ['pull', pull],
    ['refusal', refusalOf(g.guard.refusal())],
    ['returns', host.returns],
    ['held', held],
  ]);
}

/** An abort after the upload ended and was finished reaches no listener. */
export async function guardInactive(signalOf: SignalOf = realSignal) {
  const controller = new AbortController();
  const host = hostSource(parts());
  const g = guarded(host, controller, signalOf);
  const read = await drain(g.iterator);
  g.guard.finish();
  controller.abort();
  return code([
    ['chunks', read.chunks],
    ['complete', g.guard.complete() ? 'yes' : 'no'],
    ['refusal', refusalOf(g.guard.refusal())],
    ['returns', host.returns],
    ['held', g.probe.held()],
  ]);
}

/** A new upload on a new signal after an aborted one completes; the old abort ends nothing new. */
export async function guardReopened(signalOf: SignalOf = realSignal) {
  const first = new AbortController();
  const old = guarded(hostSource(parts(), true), first, signalOf);
  first.abort();
  const stopped = await drain(old.iterator);
  old.guard.finish();
  const second = new AbortController();
  const host = hostSource(parts());
  const g = guarded(host, second, signalOf);
  first.abort();
  const read = await drain(g.iterator);
  g.guard.finish();
  return code([
    ['first', stopped.end === 'stopped' ? refusalOf(old.guard.refusal()) : 'open'],
    ['second', read.end],
    ['complete', g.guard.complete() ? 'yes' : 'no'],
    ['held', old.probe.held() + g.probe.held()],
  ]);
}

/** A signal aborted before the guard: no factory call and no pull; the listener stays to finish. */
export async function guardDisposed(signalOf: SignalOf = realSignal) {
  const controller = new AbortController();
  controller.abort();
  const host = hostSource(parts());
  const g = guarded(host, controller, signalOf);
  await drain(g.iterator);
  const held = g.probe.held();
  g.guard.finish();
  return code([
    ['factory', host.factory],
    ['pulls', host.pulls],
    ['refusal', refusalOf(g.guard.refusal())],
    ['held', held],
    ['after', g.probe.held()],
  ]);
}

/** Refusals without an abort: an empty chunk, a host fault, and a check that refuses. */
export async function guardRefusals(signalOf: SignalOf = realSignal) {
  const run = async (host: ReturnType<typeof hostSource>, check = none) => {
    const g = guarded(host, new AbortController(), signalOf, check);
    await drain(g.iterator);
    g.guard.finish();
    return refusalOf(g.guard.refusal());
  };
  const faulty = hostSource([]);
  const broken: AsyncIterable<Uint8Array> = {
    [Symbol.asyncIterator]: () => ({ next: () => Promise.reject(new Error('host')) }),
  };
  let checks = 0;
  return code([
    ['empty', await run(hostSource([new Uint8Array(0)]))],
    ['fault', await run({ ...faulty, source: broken })],
    [
      'check',
      await run(hostSource(parts()), () =>
        ++checks > 1 ? { failure: 'revoked', stage: 'staging' } : null
      ),
    ],
  ]);
}

// ---- The host iterator calls of `setUp` ---------------------------------------------------------

/**
 * A host iterator that counts the calls of its `next` and `return`, and the calls that ran on the
 * iterator itself. An own `call` property on each method throws and counts: the guard must call
 * them through the intrinsic. `next` gives the chunks, then waits until `return` runs.
 */
function receiverSource(chunks: readonly Uint8Array[], methods: 'both' | 'return-only' = 'both') {
  const n = { factory: 0, next: 0, nextBound: 0, returns: 0, returnBound: 0, viaCall: 0 };
  let wake: ((r: IteratorResult<Uint8Array>) => void) | null = null;
  const viaCall = () => {
    n.viaCall += 1;
    throw new Error('call');
  };
  const source: AsyncIterable<Uint8Array> = {
    [Symbol.asyncIterator]: () => {
      n.factory += 1;
      let at = 0;
      const iterator: Record<string, unknown> = {};
      const next = function (this: unknown) {
        n.next += 1;
        if (this === iterator) n.nextBound += 1;
        if (at < chunks.length) return Promise.resolve({ done: false, value: chunks[at++]! });
        return new Promise<IteratorResult<Uint8Array>>((resolve) => {
          wake = resolve;
        });
      };
      const ret = function (this: unknown) {
        n.returns += 1;
        if (this === iterator) n.returnBound += 1;
        wake?.({ done: true, value: undefined });
        return Promise.resolve({ done: true, value: undefined });
      };
      Object.defineProperty(next, 'call', { value: viaCall });
      Object.defineProperty(ret, 'call', { value: viaCall });
      if (methods === 'both') iterator.next = next;
      iterator.return = ret;
      return iterator as unknown as AsyncIterator<Uint8Array>;
    },
  };
  return { source, n };
}

/** A guard over a receiver source on a fresh controller. */
function receiverGuard(source: AsyncIterable<Uint8Array>, controller: AbortController) {
  const guard = guardUpload(
    source,
    BYTES.length,
    MAX_CHUNK,
    none,
    () => undefined,
    controller.signal
  );
  return { guard, iterator: guard.upload.chunks[Symbol.asyncIterator]() };
}

/**
 * A pull, then an abort while the next pull waits: each `next` runs on the host iterator, and the
 * abort runs its `return` once, on the iterator too.
 */
export async function setUpBound(signalOf: SignalOf = realSignal) {
  const controller = new AbortController();
  const host = receiverSource([BYTES.subarray(0, FIRST)]);
  const guard = guardUpload(
    host.source,
    BYTES.length,
    MAX_CHUNK,
    none,
    () => undefined,
    signalOf(controller)
  );
  const iterator = guard.upload.chunks[Symbol.asyncIterator]();
  await iterator.next();
  const waiting = iterator.next().then(
    () => 'value',
    () => 'stopped'
  );
  controller.abort();
  const pull = (await within(waiting, PENDING_MS)) ?? 'pending';
  guard.finish();
  const n = host.n;
  return code([
    ['pull', pull],
    ['next', n.next],
    ['bound', n.next === n.nextBound ? 'yes' : 'no'],
    ['returns', n.returns],
    ['rbound', n.returns === n.returnBound ? 'yes' : 'no'],
    ['via-call', n.viaCall],
  ]);
}

/**
 * A host iterator with `return` and no `next`: the setup fails after the factory, releases the
 * iterator once with the iterator as receiver, and the upload ends as `upload-failed`.
 */
export async function setUpNoNext() {
  const host = receiverSource([BYTES], 'return-only');
  const g = receiverGuard(host.source, new AbortController());
  const read = await drain(g.iterator);
  g.guard.finish();
  const n = host.n;
  return code([
    ['end', read.end],
    ['refusal', refusalOf(g.guard.refusal())],
    ['next', n.next],
    ['returns', n.returns],
    ['rbound', n.returns === n.returnBound ? 'yes' : 'no'],
  ]);
}

// ---- The fixed cases ---------------------------------------------------------------------------

interface UploadCase {
  readonly ids: readonly string[];
  readonly check: string;
  readonly state: Observation['state'];
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (signalOf: SignalOf) => Promise<string>;
}

const G = 'workbook-read.upload-guard';
const SET_UP = 'workbook-read.upload-setup';

export const UPLOAD_CASES: readonly UploadCase[] = [
  {
    ids: [UPLOAD_GUARD],
    check: `${G}.active.abort-pending`,
    state: 'active',
    role: 'positive',
    expected: 'pull-stopped.refusal-session-closed.returns-1.held-0',
    body: guardActive,
  },
  {
    ids: [UPLOAD_GUARD],
    check: `${G}.active.refusals`,
    state: 'active',
    role: 'control',
    expected: 'empty-upload-chunk-empty.fault-upload-failed.check-revoked',
    body: guardRefusals,
  },
  {
    ids: [UPLOAD_GUARD],
    check: `${G}.inactive.after-finish`,
    state: 'inactive',
    role: 'positive',
    expected: 'chunks-2.complete-yes.refusal-none.returns-0.held-0',
    body: guardInactive,
  },
  {
    ids: [UPLOAD_GUARD],
    check: `${G}.reopened.new-signal`,
    state: 'reopened',
    role: 'positive',
    expected: 'first-session-closed.second-done.complete-yes.held-0',
    body: guardReopened,
  },
  {
    ids: [UPLOAD_GUARD],
    check: `${G}.disposed.aborted-before`,
    state: 'disposed',
    role: 'positive',
    expected: 'factory-0.pulls-0.refusal-session-closed.held-1.after-0',
    body: guardDisposed,
  },
  {
    ids: [UPLOAD_NEXT, UPLOAD_RETURN],
    check: `${SET_UP}.active.bound`,
    state: 'active',
    role: 'positive',
    expected: 'pull-stopped.next-2.bound-yes.returns-1.rbound-yes.via-call-0',
    body: setUpBound,
  },
  {
    ids: [UPLOAD_NEXT, UPLOAD_RETURN],
    check: `${SET_UP}.active.no-next`,
    state: 'active',
    role: 'control',
    expected: 'end-stopped.refusal-upload-failed.next-0.returns-1.rbound-yes',
    body: () => setUpNoNext(),
  },
];

/** Runs the upload guard cases. */
export async function uploadChecks(
  signalOf: SignalOf = realSignal,
  cases: readonly UploadCase[] = UPLOAD_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases) {
    for (const id of k.ids)
      out.push(
        await runCase({
          id,
          check: k.check,
          adapter: 'server',
          state: k.state,
          role: k.role,
          input: {
            harness: 'upload-guard-memory-source',
            source: UPLOAD_IDENTITY.digest,
            bytes: BYTES,
            first: FIRST,
            maxChunk: MAX_CHUNK,
            check: k.check,
          },
          expected: k.expected,
          run: () => k.body(signalOf),
        })
      );
  }
  return out;
}
