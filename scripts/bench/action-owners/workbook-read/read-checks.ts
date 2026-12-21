// Executed checks of the supervised read facade (server task 2.2, design sections 2 and 6): the
// abort listener of `submitView`, the activation listener of `WorkbookSupervisor.open`, the
// counts that a worker open reports, the host upload factory call of `parseOpen`, and the release
// check of `createWorkbookReadAccess`. Each check attaches the real `attachWorkbookReads` adapter
// to a real `WorkbookSupervisor` that runs the real capsule, workbook handlers and snapshot
// reader through the supervisor owner's in-process fake executor (`harness`), with a manual clock
// and in-memory links. A grant comes from the real host authority, with a fixed clock and
// counting identities. The upload is the committed generated fixture
// `fixtures/items/items-manual.xlsx`. No process starts, and no file is written.
//
// The facade gives every read of a session the session's abort signal, and `submitView` adds
// one listener per submitted view. Its only effect is `supervisor.cancel`. So a check counts the
// cancel calls through a forwarding view of the supervisor: a listener that fires after its read
// ended, or after a refused submit, shows as an extra call. States: `active` closes the session
// while a view runs; `inactive` closes it after the view ended; `reopened` reads in a new
// session after a closed one; `disposed` disposes the facade with a view in flight.
//
// An activation (the first open, or the restore of a session after a worker loss) follows the
// same signal for the time of `supervisor.open`, through a private follower signal. Its effect
// stays inside the supervisor: it stops a waiting upload, or closes the session that the
// activation made resident, and the open answers `aborted`. So a check counts the supervisor's
// `aborted` refusals, and the closes that reach the view. States: `active` closes a session
// while its restore runs; `inactive` closes it after the open ended; `reopened` restores a session
// after a worker loss and reads on; `disposed` disposes the facade while the upload of an open
// waits on the host. Before a retry, the facade checks the grant at `execution` again: a revoked
// grant stops the read before any view starts.
//
// An activation that the abort reaches before its worker starts launches nothing: the
// supervisor's last check (`admit`) refuses it, and the stored session stays for the facade's
// close. One that the abort reaches after the start makes the session resident, and the
// supervisor closes it itself. The two cases show both, by the workers that start and the closes
// that reach the view.
//
// The host gates: the facade gives each open and each view command its execution check
// (`checkExecution`). The supervisor calls an open's gate right before a worker starts, and a
// view's gate right before the operation begins. A grant revoked after the facade's own check
// then starts no worker and no view. The controls take the gate off and show the work that it
// stops.
//
// The owner release call: with an owner table full, the facade asks the backend whether it forgot
// an owner without a session (`owner-checks.ts`). The real supervisor answers: it forgets a
// closed owner, and remembers one whose identity a session still holds.
//
// The open counts are compared with an independent read of the same bytes (`package-route.ts`),
// never with a pinned number.
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import {
  OPEN_FRAME_BYTES,
  type ViewQuery,
} from '../../../../packages/server/src/workbook/protocol.ts';
import { code, runCase, type Observation } from '../supervisor/observe.ts';
import { loadedIdentity } from './harness.ts';
import {
  admitAllowed,
  admitNoGate,
  admitRevoked,
  gateAllowed,
  gateNoGate,
  gateRevoked,
  releaseActive,
  releaseCheckThrows,
  releaseDisposed,
  releaseInactive,
  releaseReopened,
} from './facade-checks.ts';
import {
  ownerBound,
  ownerCompetitor,
  ownerForgot,
  ownerHeld,
  ownerNoCheck,
} from './owner-checks.ts';
import { COUNT_FIELDS, routeCounts, sameCounts, type RouteCounts } from './package-route.ts';
import {
  countedFactory,
  HANDLER_LIMITS,
  ITEMS_PATH,
  PUMP_STEP_MS,
  query,
  REAL_STEPS,
  RESIDENCY,
  resultOf,
  ROOT,
  stalledUpload,
  start,
  startsOf,
  yes,
  type ReadSession,
  type ViewSteps,
} from './read-session.ts';
import {
  ACCESS_RELEASE,
  OPEN_CAPTURE,
  OPEN_CHECK,
  OPEN_FACTORY,
  OPEN_LISTEN,
  HOST_GATE,
  OWNER_FORGOTTEN,
  SUBMIT_VIEW,
} from './subjects.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const READ_IDENTITY = loadedIdentity('read');

/** A view runs when its session closes: one cancel, and no view operation completes. */
export async function readActive(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    const reading = s.access.read(handle, s.token, query(4));
    const closing = s.access.close(handle);
    const read = await s.pump(reading);
    await s.pump(closing);
    return code([
      ['read', resultOf(read)],
      ['cancels', s.sup.cancels],
      ['done', s.ends().completed],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/**
 * A submit that the supervisor refuses adds no listener: the session closes in the supervisor,
 * past the facade, while its close is still underway, so the facade sees no release and submits.
 */
export async function readRefused(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    const closing = s.h.supervisor.closeSession(s.sup.session);
    const read = await s.pump(s.access.read(handle, s.token, query(4)));
    await s.pump(closing);
    await s.pump(s.access.close(handle));
    return code([
      ['read', resultOf(read)],
      ['busy', s.supervisorCounters().refusals['session-busy']],
      ['cancels', s.sup.cancels],
      ['views', s.viewsBegan()],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/** A view ended before its session closes: the close cancels nothing. */
export async function readInactive(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    const read = await s.pump(s.access.read(handle, s.token, query(4)));
    const cells = read?.ok && read.value.page.ok ? read.value.page.cells.length : 0;
    await s.pump(s.access.close(handle));
    return code([
      ['read', resultOf(read)],
      ['cells', cells],
      ['cancels', s.sup.cancels],
      ['done', s.ends().completed],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/** After a closed session with an ended view, a new session reads and its close cancels once. */
export async function readReopened(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const first = await s.open();
    await s.pump(s.access.read(first, s.token, query(4)));
    await s.pump(s.access.close(first));
    const prior = s.sup.cancels;
    const second = await s.open();
    const done = await s.pump(s.access.read(second, s.token, query(13)));
    const cells = done?.ok && done.value.page.ok ? done.value.page.cells.length : 0;
    const reading = s.access.read(second, s.token, query(4));
    const closing = s.access.close(second);
    const read = await s.pump(reading);
    await s.pump(closing);
    return code([
      ['prior', prior],
      ['cells', cells],
      ['read', resultOf(read)],
      ['cancels', s.sup.cancels],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/** Dispose with a view in flight cancels it once; a later read and close cancel nothing. */
export async function readDisposed(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    const reading = s.access.read(handle, s.token, query(4));
    const disposing = s.access.dispose();
    const read = await s.pump(reading);
    await s.pump(disposing);
    const cancels = s.sup.cancels;
    const after = await s.pump(s.access.read(handle, s.token, query(4)));
    await s.pump(s.access.close(handle));
    return code([
      ['read', resultOf(read)],
      ['cancels', cancels],
      ['after', resultOf(after)],
      ['late', s.sup.cancels - cancels],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/** Refusals that the supervisor answered `aborted`: a host abort that the activation listener saw. */
const abortedOf = (s: ReadSession) => s.supervisorCounters().refusals.aborted;

/**
 * A session closes while its restore after a worker loss waits to launch: the listener sees the
 * abort, the supervisor's last check before a worker starts (`admit`) refuses the launch, and no
 * worker starts. The stored session stays for its holder: the facade's close finds it held and
 * closes it through the backend, once.
 */
export async function activateActive(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    await s.crash();
    const opens = s.sup.opens;
    const reading = s.access.read(handle, s.token, query(4));
    // One turn: the read reaches its restore, which waits on the fake executor.
    await Promise.resolve();
    const closing = s.access.close(handle);
    const read = await s.pump(reading);
    await s.pump(closing);
    return code([
      ['read', resultOf(read)],
      ['opens', s.sup.opens - opens],
      ['starts', startsOf(s)],
      ['abort', abortedOf(s)],
      ['closes', s.sup.closes],
      ['views', s.viewsBegan()],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/**
 * The same close, once the restore's worker started: the listener sees the abort after the last
 * check, the supervisor closes the session that the restore made resident, and the facade's close
 * finds it released and calls no close. Against `activateActive`, this shows where its close
 * comes from: a launch that the abort stopped before a worker.
 */
export async function activateLaunched(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    await s.crash();
    const opens = s.sup.opens;
    let closing: Promise<unknown> = Promise.resolve();
    const startResident = s.h.exec.startResident.bind(s.h.exec);
    s.h.exec.startResident = (spec) => {
      const worker = startResident(spec);
      closing = s.access.close(handle);
      return worker;
    };
    const read = await s.pump(s.access.read(handle, s.token, query(4)));
    await s.pump(closing);
    return code([
      ['read', resultOf(read)],
      ['opens', s.sup.opens - opens],
      ['starts', startsOf(s)],
      ['abort', abortedOf(s)],
      ['closes', s.sup.closes],
      ['views', s.viewsBegan()],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/** A close after the open ended: the listener is gone, and only the backend close acts. */
export async function activateInactive(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    const before = s.sup.closes;
    await s.pump(s.access.close(handle));
    return code([
      ['opens', s.sup.opens],
      ['before', before],
      ['aborted', abortedOf(s)],
      ['closes', s.sup.closes],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/**
 * A worker loss between pages: one restore with its own listener, the rest of the cells, and at
 * the end one backend close that no listener answers.
 */
export async function activateReopened(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    let cells = 0;
    let after: ViewQuery['after'] = null;
    for (let i = 0; i < 8; i++) {
      const r: Awaited<ReturnType<typeof s.access.read>> | undefined = await s.pump(
        s.access.read(handle, s.token, { ...query(4), after })
      );
      if (!r?.ok || !r.value.page.ok) break;
      cells += r.value.page.cells.length;
      after = r.value.page.next;
      if (i === 0) await s.crash();
      if (after === null) break;
    }
    await s.pump(s.access.close(handle));
    return code([
      ['cells', cells],
      ['opens', s.sup.opens],
      ['aborted', abortedOf(s)],
      ['closes', s.sup.closes],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/**
 * Dispose while the upload of an open waits on the host: the listener stops the upload, the open
 * answers `aborted`, and the host iterator is returned once.
 */
export async function activateDisposed(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const upload = stalledUpload(s.bytes);
    const opening = s.access.open(s.input(upload.chunks));
    // The rounds deliver the first chunk; the second pull then waits on the host.
    for (let i = 0; i < 4; i++) await s.h.advance(PUMP_STEP_MS);
    const disposing = s.access.dispose();
    const opened = await s.pump(opening);
    await s.pump(disposing);
    const refusals = s.supervisorCounters().refusals;
    return code([
      ['open', resultOf(opened)],
      ['aborted', refusals.aborted],
      ['incomplete', refusals['input-incomplete']],
      ['closes', s.sup.closes],
      ['returns', upload.returns],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/** A grant revoked while the session restores: the retry check stops it before any view. */
export async function activateRevoked(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    await s.crash();
    const startResident = s.h.exec.startResident.bind(s.h.exec);
    s.h.exec.startResident = (spec) => {
      const worker = startResident(spec);
      s.a.host.revokeGrant(s.token);
      return worker;
    };
    const read = await s.pump(s.access.read(handle, s.token, query(4)));
    const stage = read && !read.ok && 'stage' in read ? String(read.stage) : 'none';
    return code([
      ['read', resultOf(read)],
      ['stage', stage],
      ['aborted', abortedOf(s)],
      ['views', s.viewsBegan()],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

// ---- Open counts --------------------------------------------------------------------------------

/** The fields of a `workbook-opened` count record: the route's fields and `temporaryBytes`. */
const WORK_FIELDS = [...COUNT_FIELDS, 'temporaryBytes'].sort();

type OpenedEvent = ReturnType<ReadSession['opened']>[number];

/** Whether one event's counts equal the route's, with the temporary bytes that the route gives. */
function workOf(event: OpenedEvent | undefined, route: RouteCounts | null): boolean {
  if (event === undefined || route === null) return false;
  const keys = Object.keys(event.work).sort();
  return (
    keys.length === WORK_FIELDS.length &&
    keys.every((k, i) => k === WORK_FIELDS[i]) &&
    sameCounts(event.work, route) &&
    event.work.temporaryBytes ===
      OPEN_FRAME_BYTES + route.compressedBytes + route.expandedBytes + route.peakXmlDecodeBytes
  );
}

/**
 * A new open reports the counts of the upload once, with the counts of an independent read of the
 * same bytes. The host summary carries none.
 */
export async function openCountsNew(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const route = routeCounts(s.bytes);
    const opened = await s.pump(s.access.open(s.input()));
    if (!opened?.ok) return code([['open', resultOf(opened)]]);
    const reports = s.opened();
    const events = s.supervisorCounters().events;
    return code([
      ['mode', reports[0]?.mode ?? 'none'],
      ['counts', yes(reports.length === 1 && workOf(reports[0], route))],
      ['host', yes('work' in opened.value.summary)],
      ['opens', events.opens],
      ['failed', events.opensFailed],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/** A read after a worker loss opens the stored upload again: a second report, the same counts. */
export async function openCountsRecover(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const route = routeCounts(s.bytes);
    const handle = await s.open();
    await s.crash();
    const read = await s.pump(s.access.read(handle, s.token, query(13)));
    const reports = s.opened();
    const events = s.supervisorCounters().events;
    return code([
      ['read', resultOf(read)],
      ['mode', reports[1]?.mode ?? 'none'],
      ['counts', yes(reports.length === 2 && reports.every((r) => workOf(r, route)))],
      ['opens', events.opens],
      ['failed', events.opensFailed],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/** Bytes that are no package: the worker open fails, and no open reports counts. */
const NOT_A_PACKAGE = new Uint8Array(64).fill(0x41);

export async function openCountsRefused(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    // The independent route refuses the same bytes, or the control proves nothing.
    if (routeCounts(NOT_A_PACKAGE) !== null) return code([['route', 'reads']]);
    const chunks = (async function* () {
      yield NOT_A_PACKAGE;
    })();
    const opened = await s.pump(s.access.open(s.input(chunks, NOT_A_PACKAGE.length)));
    const events = s.supervisorCounters().events;
    return code([
      ['open', resultOf(opened)],
      ['reports', s.opened().length],
      ['opens', events.opens],
      ['failed', events.opensFailed],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

// ---- The upload factory -------------------------------------------------------------------------

/** The facade calls the host's upload factory once, on the upload object, never through `call`. */
export async function factoryBound(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const upload = countedFactory(s.bytes);
    const opened = await s.pump(s.access.open(s.input(upload.chunks)));
    return code([
      ['open', opened?.ok ? 'ok' : resultOf(opened)],
      ['calls', upload.calls],
      ['bound', upload.bound],
      ['via-call', upload.viaCall],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/** An upload whose factory is no function: refused before any call and before the supervisor. */
export async function factoryMissing(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const chunks = { [Symbol.asyncIterator]: 1 } as unknown as AsyncIterable<Uint8Array>;
    const opened = await s.pump(s.access.open(s.input(chunks)));
    return code([
      ['open', resultOf(opened)],
      ['opens', s.sup.opens],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

interface ReadCase {
  readonly ids: readonly string[];
  readonly check: string;
  readonly state: Observation['state'];
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (steps: ViewSteps) => Promise<string>;
}

const VIEW = 'workbook-read.submit-view';
const ACT = 'workbook-read.activate';
const OPEN = 'workbook-read.open-counts';
const FACTORY = 'workbook-read.open-factory';
const RELEASE = 'workbook-read.release';
const GATE = 'workbook-read.host-gate';
const OWNER = 'workbook-read.owner-release';
const OPENED = [OPEN_CHECK, OPEN_CAPTURE];

export const READ_CASES: readonly ReadCase[] = [
  {
    ids: [SUBMIT_VIEW],
    check: `${VIEW}.active.close-in-flight`,
    state: 'active',
    role: 'positive',
    expected: 'read-closed.cancels-1.done-1.clean-yes',
    body: readActive,
  },
  {
    ids: [SUBMIT_VIEW],
    check: `${VIEW}.active.refused-submit`,
    state: 'active',
    role: 'control',
    expected: 'read-busy.busy-1.cancels-0.views-0.clean-yes',
    body: readRefused,
  },
  {
    ids: [SUBMIT_VIEW],
    check: `${VIEW}.inactive.close-after-end`,
    state: 'inactive',
    role: 'positive',
    expected: 'read-page.cells-4.cancels-0.done-2.clean-yes',
    body: readInactive,
  },
  {
    ids: [SUBMIT_VIEW],
    check: `${VIEW}.reopened.new-session`,
    state: 'reopened',
    role: 'positive',
    expected: 'prior-0.cells-13.read-closed.cancels-1.clean-yes',
    body: readReopened,
  },
  {
    ids: [SUBMIT_VIEW],
    check: `${VIEW}.disposed.in-flight`,
    state: 'disposed',
    role: 'positive',
    expected: 'read-closed.cancels-1.after-closed.late-0.clean-yes',
    body: readDisposed,
  },
  {
    ids: [OPEN_LISTEN],
    check: `${ACT}.active.close-restoring`,
    state: 'active',
    role: 'positive',
    expected: 'read-closed.opens-1.starts-1.abort-1.closes-1.views-0.clean-yes',
    body: activateActive,
  },
  {
    ids: [OPEN_LISTEN],
    check: `${ACT}.active.close-launched`,
    state: 'active',
    role: 'control',
    expected: 'read-closed.opens-1.starts-2.abort-1.closes-0.views-0.clean-yes',
    body: activateLaunched,
  },
  {
    ids: [OPEN_LISTEN],
    check: `${ACT}.active.revoked-restoring`,
    state: 'active',
    role: 'control',
    expected: 'read-revoked.stage-execution.aborted-0.views-0.clean-yes',
    body: activateRevoked,
  },
  {
    ids: [OPEN_LISTEN],
    check: `${ACT}.inactive.close-after-open`,
    state: 'inactive',
    role: 'positive',
    expected: 'opens-1.before-0.aborted-0.closes-1.clean-yes',
    body: activateInactive,
  },
  {
    ids: [OPEN_LISTEN],
    check: `${ACT}.reopened.worker-loss`,
    state: 'reopened',
    role: 'positive',
    expected: 'cells-13.opens-2.aborted-0.closes-1.clean-yes',
    body: activateReopened,
  },
  {
    ids: [OPEN_LISTEN],
    check: `${ACT}.disposed.upload-waiting`,
    state: 'disposed',
    role: 'positive',
    expected: 'open-closed.aborted-1.incomplete-0.closes-0.returns-1.clean-yes',
    body: activateDisposed,
  },
  {
    ids: OPENED,
    check: `${OPEN}.active.new`,
    state: 'active',
    role: 'positive',
    expected: 'mode-new.counts-yes.host-no.opens-1.failed-0.clean-yes',
    body: openCountsNew,
  },
  {
    ids: OPENED,
    check: `${OPEN}.active.recover`,
    state: 'active',
    role: 'positive',
    expected: 'read-page.mode-recover.counts-yes.opens-2.failed-0.clean-yes',
    body: openCountsRecover,
  },
  {
    ids: OPENED,
    check: `${OPEN}.active.not-a-package`,
    state: 'active',
    role: 'control',
    expected: 'open-backend-failed.reports-0.opens-0.failed-1.clean-yes',
    body: openCountsRefused,
  },
  {
    ids: [OPEN_FACTORY],
    check: `${FACTORY}.active.bound`,
    state: 'active',
    role: 'positive',
    expected: 'open-ok.calls-1.bound-1.via-call-0.clean-yes',
    body: factoryBound,
  },
  {
    ids: [OPEN_FACTORY],
    check: `${FACTORY}.active.not-a-function`,
    state: 'active',
    role: 'control',
    expected: 'open-invalid-request.opens-0.clean-yes',
    body: factoryMissing,
  },
  {
    ids: [HOST_GATE],
    check: `${GATE}.active.open-allowed`,
    state: 'active',
    role: 'positive',
    expected: 'open-ok.gates-1.denied-0.starts-1.clean-yes',
    body: admitAllowed,
  },
  {
    ids: [HOST_GATE],
    check: `${GATE}.active.open-revoked`,
    state: 'active',
    role: 'positive',
    expected: 'read-revoked.gates-1.denied-1.starts-1.views-0.clean-yes',
    body: admitRevoked,
  },
  {
    ids: [HOST_GATE],
    check: `${GATE}.active.open-no-gate`,
    state: 'active',
    role: 'control',
    expected: 'read-revoked.gates-0.denied-0.starts-2.views-0.clean-yes',
    body: () => admitNoGate(),
  },
  {
    ids: [HOST_GATE],
    check: `${GATE}.active.view-allowed`,
    state: 'active',
    role: 'positive',
    expected: 'read-page.gates-1.views-1.done-2.clean-yes',
    body: gateAllowed,
  },
  {
    ids: [HOST_GATE],
    check: `${GATE}.active.view-revoked`,
    state: 'active',
    role: 'positive',
    expected: 'read-revoked.gates-1.views-0.done-1.clean-yes',
    body: gateRevoked,
  },
  {
    ids: [HOST_GATE],
    check: `${GATE}.active.view-no-gate`,
    state: 'active',
    role: 'control',
    expected: 'read-revoked.gates-0.views-1.done-2.clean-yes',
    body: () => gateNoGate(),
  },
  {
    ids: [OWNER_FORGOTTEN],
    check: `${OWNER}.active.forgot`,
    state: 'active',
    role: 'positive',
    expected: 'open-ok.asks-1.bound-1.frozen-yes.forgot-1.tenant-same.doc-new',
    body: () => ownerForgot(),
  },
  {
    ids: [OWNER_FORGOTTEN],
    check: `${OWNER}.active.held`,
    state: 'active',
    role: 'positive',
    expected: 'first-limit-exceeded.then-ok.asks-2.forgot-1.refused-1',
    body: () => ownerHeld(),
  },
  {
    ids: [OWNER_FORGOTTEN],
    check: `${OWNER}.active.competitor`,
    state: 'active',
    role: 'positive',
    expected: 'busy-limit-exceeded.quiet-0.open-ok.asks-2.forgot-2.tenant-new',
    body: () => ownerCompetitor(),
  },
  {
    ids: [OWNER_FORGOTTEN],
    check: `${OWNER}.active.bound`,
    state: 'active',
    role: 'positive',
    expected: 'docs-full.open-limit-exceeded.asks-bound.forgot-0',
    body: () => ownerBound(),
  },
  {
    ids: [OWNER_FORGOTTEN],
    check: `${OWNER}.active.no-check`,
    state: 'active',
    role: 'control',
    expected: 'open-limit-exceeded.asks-0.forgot-0.refused-1',
    body: () => ownerNoCheck(),
  },
  {
    ids: [ACCESS_RELEASE],
    check: `${RELEASE}.active.released-close`,
    state: 'active',
    role: 'positive',
    expected: 'close-released.held-no.conf-1.backend-0.closes-0.clean-yes',
    body: releaseActive,
  },
  {
    ids: [ACCESS_RELEASE],
    check: `${RELEASE}.active.held-close`,
    state: 'active',
    role: 'positive',
    expected: 'close-ok.held-yes.conf-0.backend-1.closes-1.clean-yes',
    body: releaseInactive,
  },
  {
    ids: [ACCESS_RELEASE],
    check: `${RELEASE}.active.released-sweep`,
    state: 'active',
    role: 'positive',
    expected: 'open-ok.new-yes.cells-13.old-released.conf-1.backend-0.clean-yes',
    body: releaseReopened,
  },
  {
    ids: [ACCESS_RELEASE],
    check: `${RELEASE}.active.released-dispose`,
    state: 'active',
    role: 'positive',
    expected: 'conf-1.backend-0.closes-0.clean-yes',
    body: releaseDisposed,
  },
  {
    ids: [ACCESS_RELEASE],
    check: `${RELEASE}.active.check-throws`,
    state: 'active',
    role: 'control',
    expected: 'close-ok.held-no.conf-0.backend-1.closes-1.clean-yes',
    body: releaseCheckThrows,
  },
];

export async function readChecks(
  steps: ViewSteps = REAL_STEPS,
  cases: readonly ReadCase[] = READ_CASES
): Promise<Observation[]> {
  const fixtureBytes = new Uint8Array(readFileSync(join(ROOT, ITEMS_PATH)));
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
            harness: 'supervised-reads-fake-executor',
            source: READ_IDENTITY.digest,
            fixture: fixtureBytes,
            limits: HANDLER_LIMITS,
            residency: RESIDENCY,
            check: k.check,
          },
          expected: k.expected,
          run: () => k.body(steps),
        })
      );
  }
  return out;
}
