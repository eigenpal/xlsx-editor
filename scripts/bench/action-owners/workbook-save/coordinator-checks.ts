// Executed checks of the abort listeners of a supervised save (server task 2.4; design section 5,
// "Save and recovery", and section 6, one save slot). Each check uses the writer host of the
// server tests (`supervisor/__tests__/writer-host.ts`): the real supervisor in `editable` format,
// the production writer handlers inside the capsule of the fake executor, the real admission,
// residency, transport and journal, a memory region store and a manual clock. No worker process,
// file or timer of the host is used. Only the small synthetic workbook of the host.
//
// A check calls `supervisor.save` with its own base signal and gate callbacks. The coordinator
// joins the base signal with its own shutdown signal (`AbortSignal.any`) for the lifetime of the
// save, and the three listeners listen to that joined signal. The base signal itself holds no
// listener: `held` and `listening` count the listeners on it, and any one is a leak. An abort of
// the base signal reaches the listeners only through the join. The three listeners:
//
// - `SaveCoordinator.#acquire` listens while the save waits for the one save slot, and leaves the
//   queue on an abort.
// - `saveOperation` listens while the worker job runs, and cancels the job (`cancels.client`).
// - `deliverCopy` of the supervisor listens while the copy waits in the slot, and releases the slot
//   on an abort, before any pull.
//
// States, per listener: `active` aborts during its phase; `inactive` aborts after its phase ended;
// `reopened` aborts in the phase of a second save of the same session; `disposed` closes the
// session (`closeSession`) during or after its phase. The counts are read outside the code under
// check: the listeners that the host signal holds (`getEventListeners`), the slot counters of the
// residency, and the cancel counters of admission.
//
// The joined signal also stays observable at the last delivery check: a host that cancels inside
// its grant check of the last chunk, after the slot was released, gets `aborted`, not the chunk.
import {
  editCommand,
  writerBook,
  writerHost,
  WRITER_KEY,
  type WriterHost,
  type WriterKey,
} from '../../../../packages/server/src/supervisor/__tests__/writer-host.ts';
import type {
  SaveRequest,
  SaveResult,
} from '../../../../packages/server/src/supervisor/save-types.ts';
import { abortListeners, code, runCase, type Observation } from '../supervisor/observe.ts';
import { loadedIdentity } from './harness.ts';
import { CO_ACQUIRE, SAVE_DELIVERY, SAVE_OP } from './subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const COORDINATOR_IDENTITY = loadedIdentity('coordinator');

/** The second session of a queue check. */
const SECOND: WriterKey = Object.freeze({ tenant: 8, workbook: 80, session: 802 });

/** The steps of a check. A fault control substitutes one with a harness-only defect. */
export interface CoordinatorSteps {
  /** Aborts the host signal of a save. */
  abort(controller: AbortController): void;
  /** Closes a session of the supervisor. */
  close(host: WriterHost, session: number): Promise<unknown>;
}
export const REAL_STEPS: CoordinatorSteps = Object.freeze({
  abort: (controller: AbortController) => controller.abort(),
  close: (host: WriterHost, session: number) => host.settle(host.supervisor.closeSession(session)),
});

/** A session at revision 2: open, then one accepted edit. Its writer generation. */
async function session(host: WriterHost, key: WriterKey): Promise<string> {
  const opened = await host.open(writerBook(), key);
  if (!opened.ok || !opened.value.writerGeneration) throw new Error('the session does not open');
  const generation = opened.value.writerGeneration;
  const written = await host.write(
    editCommand({ generation, requestId: 1, baseRevision: 1, cells: [['A1', 3]] }),
    generation,
    key
  );
  if (!written.ok) throw new Error('the edit is refused');
  return generation;
}

interface Gates {
  readonly execution?: () => void;
  readonly publication?: boolean;
  readonly delivery?: boolean;
  /** Runs at each delivery check of the grant, in place of `delivery`. */
  readonly onDelivery?: () => boolean;
}

function request(
  host: WriterHost,
  key: WriterKey,
  generation: string,
  signal: AbortSignal,
  gates: Gates = {}
): SaveRequest {
  return {
    ...key,
    generation,
    request: host.nextRequest(),
    revision: 2,
    signal,
    kind: 'plain',
    unattended: false,
    maxOutputBytes: 4096,
    checkExecution: () => {
      gates.execution?.();
      return true;
    },
    checkPublication: () => gates.publication ?? true,
    checkDelivery: () => (gates.onDelivery ? gates.onDelivery() : (gates.delivery ?? true)),
  };
}

/** The slot counters: granted and released saves, and the saves that waited. */
function slots(host: WriterHost) {
  const r = host.supervisor.counters().residency;
  return { granted: r.savesGranted, released: r.savesReleased, queued: r.savesQueued };
}

/** The job cancels that a client asked for. */
const cancels = (host: WriterHost) => host.supervisor.counters().admission.cancels.client;

/** Pulls a copy to its end: `complete`, or the fixed code that ended it. */
async function pull(host: WriterHost, result: SaveResult): Promise<string> {
  if (!result.ok) return 'none';
  const it = result.delivery.chunks[Symbol.asyncIterator]();
  try {
    for (let i = 0; i < 64; i += 1) {
      const step = await host.settle(it.next());
      if (step.done) return 'complete';
    }
    return 'too-long';
  } catch (error) {
    const text = error instanceof Error ? error.message : '';
    return /^[a-z-]{1,24}$/.test(text) ? text : 'failed';
  }
}

/** A whole first save of a session: `complete` when its copy was read to its end. */
async function firstSave(host: WriterHost, key: WriterKey, generation: string): Promise<string> {
  const r = await host.settle(
    host.supervisor.save(request(host, key, generation, new AbortController().signal))
  );
  return pull(host, r);
}

const why = (r: SaveResult) => (r.ok ? 'ok' : r.reason);
const yes = (v: boolean) => (v ? 'yes' : 'no');

/** Closes the supervisor: `clean` when no resident, job or slot is left. */
async function closed(host: WriterHost): Promise<string> {
  const report = await host.settle(host.supervisor.close());
  return report.heldSlots === 0 && report.jobsCancelled === 0 && report.unverifiedCleanups === 0
    ? 'clean'
    : 'held';
}

/** The host signal aborts inside the execution check of the worker job. */
async function abortAtExecution(steps: CoordinatorSteps, second: boolean): Promise<string> {
  const host = writerHost();
  const g = await session(host, WRITER_KEY);
  if (second) {
    const first = await firstSave(host, WRITER_KEY, g);
    if (first !== 'complete') return code([['first', first]]);
  }
  const ctl = new AbortController();
  const r = await host.settle(
    host.supervisor.save(
      request(host, WRITER_KEY, g, ctl.signal, { execution: () => steps.abort(ctl) })
    )
  );
  const s = slots(host);
  return code([
    ['result', why(r)],
    ['cancels', cancels(host)],
    ['released', s.released],
    ['held', abortListeners(ctl.signal).length],
    ['end', await closed(host)],
  ]);
}

/** The host signal aborts while the copy waits in the slot, before any pull. */
async function abortInDelivery(steps: CoordinatorSteps, second: boolean): Promise<string> {
  const host = writerHost();
  const g = await session(host, WRITER_KEY);
  if (second) {
    const first = await firstSave(host, WRITER_KEY, g);
    if (first !== 'complete') return code([['first', first]]);
  }
  const ctl = new AbortController();
  const r = await host.settle(host.supervisor.save(request(host, WRITER_KEY, g, ctl.signal)));
  const listening = abortListeners(ctl.signal).length;
  const before = slots(host).released;
  steps.abort(ctl);
  await host.advance(100);
  const freed = slots(host).released - before;
  return code([
    ['listening', listening],
    ['freed', freed],
    ['pull', await pull(host, r)],
    ['cancels', cancels(host)],
    ['end', await closed(host)],
  ]);
}

/** The session closes while the copy waits in the slot; the host signal aborts after the close. */
async function closeInDelivery(steps: CoordinatorSteps): Promise<string> {
  const host = writerHost();
  const g = await session(host, WRITER_KEY);
  const ctl = new AbortController();
  const r = await host.settle(host.supervisor.save(request(host, WRITER_KEY, g, ctl.signal)));
  const before = slots(host).released;
  const closing = steps.close(host, WRITER_KEY.session);
  await host.advance(100);
  const freed = slots(host).released - before;
  const p = await pull(host, r);
  await closing;
  const held = abortListeners(ctl.signal).length;
  steps.abort(ctl);
  return code([
    ['freed', freed],
    ['pull', p],
    ['held', held],
    ['cancels', cancels(host)],
    ['end', await closed(host)],
  ]);
}

/**
 * A holds the slot with an unread copy; B waits for it. `end` ends B's wait: an abort of B's
 * signal, a close of B's session, or nothing (A's copy is read first). `second`: A has saved and
 * read a copy before, and A's second save waits while B holds the slot.
 */
async function queued(
  steps: CoordinatorSteps,
  end: 'abort' | 'close' | 'read-holder',
  second: boolean
): Promise<string> {
  const host = writerHost();
  const ga = await session(host, WRITER_KEY);
  const gb = await session(host, SECOND);
  const [holderKey, holderGen, waiterKey, waiterGen] = second
    ? [SECOND, gb, WRITER_KEY, ga]
    : [WRITER_KEY, ga, SECOND, gb];
  if (second) {
    const first = await firstSave(host, WRITER_KEY, ga);
    if (first !== 'complete') return code([['first', first]]);
  }
  const holder = await host.settle(
    host.supervisor.save(request(host, holderKey, holderGen, new AbortController().signal))
  );
  const ctl = new AbortController();
  const waiting = host.supervisor.save(request(host, waiterKey, waiterGen, ctl.signal));
  let settled = false;
  void waiting.then(() => (settled = true));
  for (let i = 0; i < 10; i += 1) await host.advance(50);
  const queuedNow = slots(host).queued;
  const waited = !settled;
  let holderPull = 'unread';
  if (end === 'abort') steps.abort(ctl);
  else if (end === 'close') void steps.close(host, waiterKey.session);
  else holderPull = await pull(host, holder);
  // At most 1 s of clock time: a wait that does not end is recorded as `waiting`, and the holder's
  // copy is read so that the waiting save can end.
  let w: SaveResult | undefined;
  void waiting.then((r) => (w = r));
  for (let i = 0; i < 20 && w === undefined; i += 1) await host.advance(50);
  const result = w === undefined ? 'waiting' : why(w);
  const heldBySlot = slots(host).granted - slots(host).released;
  if (holderPull === 'unread') holderPull = await pull(host, holder);
  await pull(host, w ?? (await host.settle(waiting)));
  return code([
    ['waited', yes(waited && queuedNow > 0)],
    ['result', result],
    ['slot', heldBySlot > 0 ? 'held' : 'free'],
    ['holder', holderPull],
    ['end', await closed(host)],
  ]);
}

/** A whole save and copy, then a late abort of the host signal; `close` closes the session first. */
async function lateAbort(steps: CoordinatorSteps, close: boolean): Promise<string> {
  const host = writerHost();
  const g = await session(host, WRITER_KEY);
  const ctl = new AbortController();
  const r = await host.settle(host.supervisor.save(request(host, WRITER_KEY, g, ctl.signal)));
  const p = await pull(host, r);
  const held = abortListeners(ctl.signal).length;
  if (close) await steps.close(host, WRITER_KEY.session);
  steps.abort(ctl);
  await host.advance(100);
  const s = slots(host);
  return code([
    ['pull', p],
    ['held', held],
    ['cancels', cancels(host)],
    ['released', s.released],
    ['end', await closed(host)],
  ]);
}

/**
 * The base signal aborts inside the grant check of the last chunk, after the copy was read whole
 * and the slot was released. The chunks that left before it, and the end of the pull, count.
 */
async function abortAtFinalCheck(steps: CoordinatorSteps): Promise<string> {
  const host = writerHost();
  const g = await session(host, WRITER_KEY);
  const ctl = new AbortController();
  let before = -1;
  const onDelivery = () => {
    if (before >= 0 && slots(host).released > before) steps.abort(ctl);
    return true;
  };
  const r = await host.settle(
    host.supervisor.save(request(host, WRITER_KEY, g, ctl.signal, { onDelivery }))
  );
  if (!r.ok) return code([['result', why(r)]]);
  before = slots(host).released;
  const it = r.delivery.chunks[Symbol.asyncIterator]();
  let chunks = 0;
  let end = 'too-long';
  try {
    for (let i = 0; i < 64; i += 1) {
      const step = await host.settle(it.next());
      if (step.done) {
        end = 'complete';
        break;
      }
      chunks += 1;
    }
  } catch (error) {
    const text = error instanceof Error ? error.message : '';
    end = /^[a-z-]{1,24}$/.test(text) ? text : 'failed';
  }
  return code([
    ['chunks', chunks],
    ['pull', end],
    ['freed', slots(host).released - before],
    ['held', abortListeners(ctl.signal).length],
    ['end', await closed(host)],
  ]);
}

/** Control: a refused gate at publication or at delivery, with no abort. */
async function gateRefused(at: 'publication' | 'delivery'): Promise<string> {
  const host = writerHost();
  const g = await session(host, WRITER_KEY);
  const ctl = new AbortController();
  const r = await host.settle(
    host.supervisor.save(request(host, WRITER_KEY, g, ctl.signal, { [at]: false }))
  );
  const p = await pull(host, r);
  return code([
    ['result', why(r)],
    ['pull', p],
    ['cancels', cancels(host)],
    ['held', abortListeners(ctl.signal).length],
    ['end', await closed(host)],
  ]);
}

export interface CoordinatorCase {
  readonly check: string;
  /** Each subject that the case reaches, with the state that it observes there. */
  readonly ids: readonly (readonly [string, Observation['state']])[];
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (steps: CoordinatorSteps) => Promise<string>;
}

const C = 'workbook-save.coordinator';

// Each outcome is counted by hand. A reopened case first saves and reads one whole copy, and it
// ends with `first-<code>` when that copy is not complete. One save takes the slot once
// (`released` counts its release),
// a cancel of the running job counts once in `cancels`, and the copy of the synthetic workbook
// takes three pulls. `held` and `listening` count the abort listeners on the base signal: none,
// since the coordinator joins it (`AbortSignal.any`) and adds no listener of its own.
export const COORDINATOR_CASES: readonly CoordinatorCase[] = [
  {
    // The abort reaches the joined signal; `saveOperation` cancels the job once. The slot wait
    // had ended: its listener is gone.
    check: `${C}.abort-execution`,
    ids: [
      [SAVE_OP, 'active'],
      [CO_ACQUIRE, 'inactive'],
    ],
    role: 'positive',
    expected: 'result-aborted.cancels-1.released-1.held-0.end-clean',
    body: (steps) => abortAtExecution(steps, false),
  },
  {
    // The base signal holds no listener during the delivery; its abort reaches the joined signal,
    // which frees the slot before any pull, and the pull is refused. The job had ended: no cancel.
    check: `${C}.abort-delivery`,
    ids: [
      [SAVE_DELIVERY, 'active'],
      [SAVE_OP, 'inactive'],
    ],
    role: 'positive',
    expected: 'listening-0.freed-1.pull-aborted.cancels-0.end-clean',
    body: (steps) => abortInDelivery(steps, false),
  },
  {
    // B waits while A holds the slot; B's abort ends the wait while A still holds the slot.
    check: `${C}.abort-queued`,
    ids: [[CO_ACQUIRE, 'active']],
    role: 'positive',
    expected: 'waited-yes.result-aborted.slot-held.holder-complete.end-clean',
    body: (steps) => queued(steps, 'abort', false),
  },
  {
    // A whole save: every listener is gone before the late abort, which changes nothing.
    check: `${C}.late-abort`,
    ids: [
      [CO_ACQUIRE, 'inactive'],
      [SAVE_OP, 'inactive'],
      [SAVE_DELIVERY, 'inactive'],
    ],
    role: 'positive',
    expected: 'pull-complete.held-0.cancels-0.released-1.end-clean',
    body: (steps) => lateAbort(steps, false),
  },
  {
    // A second save of the session after a whole first one: its job is cancelled once.
    check: `${C}.reopened-execution`,
    ids: [[SAVE_OP, 'reopened']],
    role: 'positive',
    expected: 'result-aborted.cancels-1.released-2.held-0.end-clean',
    body: (steps) => abortAtExecution(steps, true),
  },
  {
    check: `${C}.reopened-delivery`,
    ids: [[SAVE_DELIVERY, 'reopened']],
    role: 'positive',
    expected: 'listening-0.freed-1.pull-aborted.cancels-0.end-clean',
    body: (steps) => abortInDelivery(steps, true),
  },
  {
    // A's second save waits while B holds the slot, and its abort ends the wait.
    check: `${C}.reopened-queued`,
    ids: [[CO_ACQUIRE, 'reopened']],
    role: 'positive',
    expected: 'waited-yes.result-aborted.slot-held.holder-complete.end-clean',
    body: (steps) => queued(steps, 'abort', true),
  },
  {
    // The close aborts the shutdown signal of the join: the slot is freed before any pull. The
    // later abort of the base signal changes nothing.
    check: `${C}.close-delivery`,
    ids: [[SAVE_DELIVERY, 'disposed']],
    role: 'positive',
    expected: 'freed-1.pull-aborted.held-0.cancels-0.end-clean',
    body: (steps) => closeInDelivery(steps),
  },
  {
    // The close of B's session ends B's wait while A still holds the slot.
    check: `${C}.close-queued`,
    ids: [[CO_ACQUIRE, 'disposed']],
    role: 'positive',
    expected: 'waited-yes.result-aborted.slot-held.holder-complete.end-clean',
    body: (steps) => queued(steps, 'close', false),
  },
  {
    // A whole save, then a close, then the host abort: no job is left to cancel.
    check: `${C}.close-after`,
    ids: [[SAVE_OP, 'disposed']],
    role: 'positive',
    expected: 'pull-complete.held-0.cancels-0.released-1.end-clean',
    body: (steps) => lateAbort(steps, true),
  },
  {
    // Control: the publication gate refuses with no abort. The job ran whole: no cancel.
    check: `${C}.publication-refused`,
    ids: [
      [SAVE_OP, 'active'],
      [CO_ACQUIRE, 'active'],
    ],
    role: 'control',
    expected: 'result-aborted.pull-none.cancels-0.held-0.end-clean',
    body: () => gateRefused('publication'),
  },
  {
    // Control: the delivery gate refuses with no abort: the pull is refused as revoked.
    check: `${C}.delivery-refused`,
    ids: [[SAVE_DELIVERY, 'active']],
    role: 'control',
    expected: 'result-ok.pull-revoked.cancels-0.held-0.end-clean',
    body: () => gateRefused('delivery'),
  },
  {
    // Control: the base signal aborts inside the grant check of the last chunk, after the slot
    // was released: two chunks left, the last one is withheld as `aborted`. The listener had
    // gone with the release; the joined signal still holds the abort.
    check: `${C}.abort-final-check`,
    ids: [[SAVE_DELIVERY, 'active']],
    role: 'control',
    expected: 'chunks-2.pull-aborted.freed-1.held-0.end-clean',
    body: (steps) => abortAtFinalCheck(steps),
  },
  {
    // Control: A's copy is read first: the slot frees and B's save gets it.
    check: `${C}.queue-served`,
    ids: [[CO_ACQUIRE, 'active']],
    role: 'control',
    expected: 'waited-yes.result-ok.slot-held.holder-complete.end-clean',
    body: (steps) => queued(steps, 'read-holder', false),
  },
];

/** Runs the coordinator checks. A fault control passes other steps or a subset of the cases. */
export async function coordinatorChecks(
  steps: CoordinatorSteps = REAL_STEPS,
  cases: readonly CoordinatorCase[] = COORDINATOR_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases)
    for (const [id, state] of k.ids)
      out.push(
        await runCase({
          id,
          check: k.check,
          adapter: 'server',
          state,
          role: k.role,
          input: {
            harness: 'supervisor-writer-host',
            source: COORDINATOR_IDENTITY.digest,
            check: k.check,
          },
          expected: k.expected,
          run: () => k.body(steps),
        })
      );
  return out;
}
