// The session harness of the supervised read checks (`read-checks.ts`): a real host authority, a
// real `WorkbookSupervisor` over the supervisor owner's in-process fake executor, the real
// `attachWorkbookReads` facade over a forwarding view of the supervisor that counts its calls,
// and host uploads that count their calls. No process starts, and no file is written.
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createHostAuthority } from '../../../../packages/server/src/authority/authority.ts';
import { harness } from '../../../../packages/server/src/supervisor/__tests__/fakes.ts';
import type { WorkbookSupervisor } from '../../../../packages/server/src/supervisor/supervisor.ts';
import { attachWorkbookReads } from '../../../../packages/server/src/workbook-access/supervised-reads.ts';
import { workbookHandlers } from '../../../../packages/server/src/workbook/handlers.ts';
import type { ViewQuery } from '../../../../packages/server/src/workbook/protocol.ts';
import { snapshotReader } from '../../../../packages/server/src/workbook/snapshot-reader.ts';

export const ROOT = join(import.meta.dir, '../../../..');
export const ITEMS_PATH = 'fixtures/items/items-manual.xlsx';
export const HANDLER_LIMITS = Object.freeze({ maxInputBytes: 4096, maxPageBytes: 512 });
const PUMP_ROUNDS = 50;
export const PUMP_STEP_MS = 50;
export const RESIDENCY = Object.freeze({ idleStorageBytes: 4096 });
/** The clock time after a worker crash, so the supervisor sees the loss. */
const LOSS_MS = 100;

/** The first page of the whole grid of sheet 0, at most `maxCells` cells, at revision 1. */
export const query = (maxCells: number, revision = 1): ViewQuery => ({
  revision,
  generation: 0,
  area: { r0: 0, c0: 0, r1: 1_048_575, c1: 16_383 },
  sheet: 0,
  maxCells,
  after: null,
});

/**
 * A forwarding view of the supervisor that counts `cancel`, `open`, `closeSession` and
 * `isReleased` calls, and keeps the session of the last open. It counts the calls of the host
 * gates (`checkExecution`) that the facade gives each open and each view command: it passes a
 * gate that calls the facade's gate with no receiver, as the supervisor does, and gives its
 * answer or its throw unchanged. A fault control or a control case substitutes a step that drops
 * the cancel, the close, the release answer, the open signal or a gate. A case can also run a
 * hook as an open or a view command reaches the supervisor.
 */
export type CancelStep = (
  supervisor: WorkbookSupervisor,
  session: number,
  request: number
) => boolean;
export type CloseStep = (
  supervisor: WorkbookSupervisor,
  session: number
) => ReturnType<WorkbookSupervisor['closeSession']>;
export type ReleasedStep = (supervisor: WorkbookSupervisor, session: number) => boolean;
export interface ViewSteps {
  readonly cancel: CancelStep;
  readonly close: CloseStep;
  readonly released: ReleasedStep;
  /** Replaces the signal of each open. Absent: the open request passes as it is. */
  readonly signal?: (signal: AbortSignal | undefined) => AbortSignal | undefined;
  /** Replaces the counted gate of each open, or of each view command. Absent: it passes. */
  readonly openGate?: GateStep;
  readonly viewGate?: GateStep;
}
export type Gate = () => boolean;
export type GateStep = (gate: Gate | undefined) => Gate | undefined;
export const REAL_STEPS: ViewSteps = Object.freeze<ViewSteps>({
  cancel: (supervisor, session, request) => supervisor.cancel(session, request),
  close: (supervisor, session) => supervisor.closeSession(session),
  released: (supervisor, session) => supervisor.isReleased(session),
});

type OpenRequest = Parameters<WorkbookSupervisor['open']>[0];
type Command = Parameters<WorkbookSupervisor['submit']>[0];

function counted(supervisor: WorkbookSupervisor, steps: ViewSteps) {
  let cancels = 0;
  let closes = 0;
  let opens = 0;
  let checks = 0;
  let session = 0;
  const gates = { open: 0, view: 0 };
  /** Hooks of a case: they run as an open or a view command reaches the supervisor. */
  const hooks = { open: () => undefined as void, submit: () => undefined as void };
  const countedGate = (gate: Gate | undefined, kind: 'open' | 'view'): Gate | undefined =>
    gate === undefined
      ? undefined
      : () => {
          gates[kind] += 1;
          return Reflect.apply(gate, undefined, []) as boolean;
        };
  const view = new Proxy(supervisor, {
    get(target, property) {
      if (property === 'cancel')
        return (id: number, request: number) => {
          cancels += 1;
          return steps.cancel(target, id, request);
        };
      if (property === 'closeSession')
        return (id: number) => {
          closes += 1;
          return steps.close(target, id);
        };
      if (property === 'isReleased')
        return (id: number) => {
          checks += 1;
          return steps.released(target, id);
        };
      if (property === 'open')
        return (request: OpenRequest) => {
          opens += 1;
          session = request.session;
          hooks.open();
          const swap = steps.signal;
          const gate = countedGate(request.checkExecution, 'open');
          return target.open({
            ...request,
            ...(swap ? { signal: swap(request.signal) } : {}),
            checkExecution: steps.openGate ? steps.openGate(gate) : gate,
          });
        };
      if (property === 'submit')
        return (command: Command) => {
          hooks.submit();
          const gate = countedGate(command.checkExecution, 'view');
          return target.submit({
            ...command,
            checkExecution: steps.viewGate ? steps.viewGate(gate) : gate,
          });
        };
      const value = Reflect.get(target, property, target);
      return typeof value === 'function' ? value.bind(target) : value;
    },
  });
  return {
    view,
    get cancels() {
      return cancels;
    },
    get closes() {
      return closes;
    },
    get opens() {
      return opens;
    },
    get checks() {
      return checks;
    },
    /** The session of the last open that reached the supervisor. */
    get session() {
      return session;
    },
    /** Calls of the open gates and of the view gates. */
    gates,
    hooks,
  };
}

/**
 * A host upload that gives its first 7 bytes, then waits until the facade returns it. Counts the
 * returns of the host iterator.
 */
export function stalledUpload(bytes: Uint8Array) {
  let sent = false;
  let returns = 0;
  let wake: ((r: IteratorResult<Uint8Array>) => void) | null = null;
  const chunks: AsyncIterable<Uint8Array> = {
    [Symbol.asyncIterator]: () => ({
      next: () => {
        if (!sent) {
          sent = true;
          return Promise.resolve({ done: false, value: bytes.subarray(0, 7) });
        }
        return new Promise<IteratorResult<Uint8Array>>((resolve) => {
          wake = resolve;
        });
      },
      return: () => {
        returns += 1;
        wake?.({ done: true, value: undefined });
        return Promise.resolve({ done: true, value: undefined });
      },
    }),
  };
  return {
    chunks,
    get returns() {
      return returns;
    },
  };
}

/**
 * A host upload whose factory counts its calls and the calls that ran on the upload object. An
 * own `call` property on the factory throws and counts: the facade must call the factory through
 * the intrinsic, never through it.
 */
export function countedFactory(bytes: Uint8Array) {
  let calls = 0;
  let bound = 0;
  let viaCall = 0;
  const chunks = {
    [Symbol.asyncIterator]: function (this: unknown) {
      calls += 1;
      if (this === chunks) bound += 1;
      return (async function* () {
        yield bytes;
      })();
    },
  };
  Object.defineProperty(chunks[Symbol.asyncIterator], 'call', {
    value: () => {
      viaCall += 1;
      throw new Error('call');
    },
  });
  return {
    chunks,
    get calls() {
      return calls;
    },
    get bound() {
      return bound;
    },
    get viaCall() {
      return viaCall;
    },
  };
}

const HOUR_MS = 60 * 60 * 1000;
const NOW_MS = 1_000_000;

/** A host authority with one tenant, one document and one read grant. */
function authority() {
  let n = 0;
  const host = createHostAuthority({
    clock: { now: () => NOW_MS },
    random: () => `r${(n += 1).toString().padStart(6, '0')}`,
  });
  const tenant = 'tenant-a';
  const document = host.registerDocument(tenant);
  if (!document.ok) throw new Error('document');
  const grant = host.issueGrant({
    tenant,
    principal: 'user-1',
    scope: { document: document.value, operations: ['workbook.read'] },
    expiresAt: NOW_MS + HOUR_MS,
  });
  if (!grant.ok) throw new Error('grant');
  return { host, tenant, document: document.value, token: grant.value.token };
}

export async function start(steps: ViewSteps) {
  const bytes = new Uint8Array(readFileSync(join(ROOT, ITEMS_PATH)));
  const a = authority();
  const token = a.token;
  // The idle region holds the revision 1 checkpoint of the fixture upload.
  const h = harness(
    () => workbookHandlers(snapshotReader, HANDLER_LIMITS),
    { sessionFormat: 'workbook', handoff: async () => ({ kind: 'handed-off' }) },
    RESIDENCY
  );
  const sup = counted(h.supervisor, steps);
  const access = attachWorkbookReads(a.host, sup.view);
  /** Delivers in-memory bytes until `result` settles, at most `PUMP_ROUNDS` rounds. */
  async function pump<T>(result: Promise<T>): Promise<T | undefined> {
    let done = false;
    const finish = () => {
      done = true;
    };
    void result.then(finish, finish);
    // Each round advances the manual clock, for the memory reading after a load.
    for (let i = 0; i < PUMP_ROUNDS && !done; i++) await h.advance(PUMP_STEP_MS);
    return done ? result : undefined;
  }
  const input = (
    chunks: AsyncIterable<Uint8Array> = (async function* () {
      yield bytes;
    })(),
    declaredBytes = bytes.length
  ) => ({
    token,
    document: a.document,
    tenant: a.tenant,
    principal: 'user-1',
    upload: { declaredBytes, chunks },
  });
  async function open() {
    const opened = await pump(access.open(input()));
    if (!opened?.ok) throw new Error('open');
    return opened.value.handle;
  }
  // Completed operations count the open (the upload load) as one, then each view.
  const ends = () => h.supervisor.counters().supervisor.operationEnds;
  async function end(): Promise<string> {
    await pump(access.dispose());
    const report = await pump(h.supervisor.close());
    const clean =
      report !== undefined &&
      report.unverifiedCleanups === 0 &&
      report.sessionsRetained === 0 &&
      report.heldSlots === 0 &&
      access.counters().sessionsOpen === 0 &&
      a.host.counters().activeDecisions === 0;
    return clean ? 'yes' : 'no';
  }
  /** Loses the worker of the session, as the fake executor reports a crash. */
  async function crash() {
    h.exec.workers[0]!.crash();
    await h.advance(LOSS_MS);
  }
  /** View operations that began, by the supervisor events. */
  const viewsBegan = () =>
    h.events.filter((e) => e.kind === 'operation-began' && e.command === 'view').length;
  /** The `workbook-opened` events, in order. */
  const opened = () => h.events.flatMap((e) => (e.kind === 'workbook-opened' ? [e] : []));
  const supervisorCounters = () => h.supervisor.counters().supervisor;
  return {
    a,
    h,
    access,
    token,
    sup,
    pump,
    open,
    input,
    crash,
    viewsBegan,
    opened,
    supervisorCounters,
    ends,
    end,
    bytes,
  };
}

/**
 * The token of a read result. `session-closed` reads `closed` and `session-released` reads
 * `released`, to keep codes short.
 */
export const resultOf = (r: { ok: boolean; failure?: string } | undefined) =>
  r === undefined
    ? 'pending'
    : r.ok
      ? 'page'
      : r.failure === 'session-closed'
        ? 'closed'
        : r.failure === 'session-released'
          ? 'released'
          : (r.failure ?? 'failed');

export const yes = (v: boolean) => (v ? 'yes' : 'no');

/** A started read session: the facade, the supervisor harness and their counters. */
export type ReadSession = Awaited<ReturnType<typeof start>>;

/** Workers that the fake executor started in the run, the lost ones included. */
export const startsOf = (s: ReadSession) => s.h.exec.workers.length;
