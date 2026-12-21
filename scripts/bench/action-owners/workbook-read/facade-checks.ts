// Executed checks of the facade's calls into its backend and of the supervisor's host gates
// (server task 2.2, design sections 2 and 6), over the same session harness as `read-checks.ts`.
// `read-checks.ts` lists the cases.
//
// The release check: the facade asks the backend `isReleased` before a close, after a refused
// close and in a sweep. The host gates: the facade gives each open and each view command its
// execution check, and the supervisor calls it right before a worker starts or a view begins.
import { code } from '../supervisor/observe.ts';
import {
  query,
  REAL_STEPS,
  resultOf,
  start,
  startsOf,
  yes,
  type ReadSession,
  type ViewSteps,
} from './read-session.ts';

// ---- The host gates ------------------------------------------------------------------------------

/** Launches that the supervisor's last check refused for a denied host gate. */
const deniedOf = (s: ReadSession) => s.supervisorCounters().refusals['execution-denied'];

/** A new open: the supervisor calls the facade's gate once, right before the worker starts. */
export async function admitAllowed(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const opened = await s.pump(s.access.open(s.input()));
    return code([
      ['open', opened?.ok ? 'ok' : resultOf(opened)],
      ['gates', s.sup.gates.open],
      ['denied', deniedOf(s)],
      ['starts', startsOf(s)],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/**
 * A grant revoked as the restore after a worker loss reaches the supervisor, after the facade's
 * own check: the gate answers no at the launch, and no worker starts.
 */
export async function admitRevoked(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    await s.crash();
    const gates = s.sup.gates.open;
    s.sup.hooks.open = () => void s.a.host.revokeGrant(s.token);
    const read = await s.pump(s.access.read(handle, s.token, query(4)));
    return code([
      ['read', resultOf(read)],
      ['gates', s.sup.gates.open - gates],
      ['denied', deniedOf(s)],
      ['starts', startsOf(s)],
      ['views', s.viewsBegan()],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/** The same revocation with the gate taken off the open: a worker starts for a revoked grant. */
export const admitNoGate = () => admitRevoked({ ...REAL_STEPS, openGate: () => undefined });

/** A view: the supervisor calls the facade's gate once, right before the operation begins. */
export async function gateAllowed(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    const read = await s.pump(s.access.read(handle, s.token, query(4)));
    return code([
      ['read', resultOf(read)],
      ['gates', s.sup.gates.view],
      ['views', s.viewsBegan()],
      ['done', s.ends().completed],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/**
 * A grant revoked as the view command reaches the supervisor, after the facade's own check: the
 * gate answers no before the operation begins, and no view starts.
 */
export async function gateRevoked(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    s.sup.hooks.submit = () => void s.a.host.revokeGrant(s.token);
    const read = await s.pump(s.access.read(handle, s.token, query(4)));
    return code([
      ['read', resultOf(read)],
      ['gates', s.sup.gates.view],
      ['views', s.viewsBegan()],
      ['done', s.ends().completed],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/** The same revocation with the gate taken off the command: the view runs for a revoked grant. */
export const gateNoGate = () => gateRevoked({ ...REAL_STEPS, viewGate: () => undefined });

// ---- The release check ---------------------------------------------------------------------------

/** The facade's release counters, read once. */
function releaseCounts(s: ReadSession): readonly (readonly [string, number])[] {
  const c = s.access.counters();
  return [
    ['conf', c.releasesConfirmed],
    ['backend', c.backendCloses],
  ];
}

/** The supervisor closed the session past the facade: the close confirms it and calls no close. */
export async function releaseActive(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    await s.pump(s.h.supervisor.closeSession(s.sup.session));
    const held = !s.h.supervisor.isReleased(s.sup.session);
    const closed = await s.pump(s.access.close(handle));
    return code([
      ['close', closed?.ok ? 'ok' : resultOf(closed)],
      ['held', yes(held)],
      ...releaseCounts(s),
      ['closes', s.sup.closes],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/** A session that the supervisor holds: the check answers no, and the backend closes it. */
export async function releaseInactive(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const handle = await s.open();
    const held = !s.h.supervisor.isReleased(s.sup.session);
    const closed = await s.pump(s.access.close(handle));
    return code([
      ['close', closed?.ok ? 'ok' : resultOf(closed)],
      ['held', yes(held)],
      ...releaseCounts(s),
      ['closes', s.sup.closes],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/**
 * The supervisor closed the session past the facade: the next open sweeps it, so the same
 * document opens again in a new session.
 */
export async function releaseReopened(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    const first = await s.open();
    const session = s.sup.session;
    await s.pump(s.h.supervisor.closeSession(session));
    const again = await s.pump(s.access.open(s.input()));
    const read = again?.ok
      ? await s.pump(s.access.read(again.value.handle, s.token, query(13)))
      : undefined;
    const cells = read?.ok && read.value.page.ok ? read.value.page.cells.length : 0;
    const old = await s.pump(s.access.close(first));
    return code([
      ['open', again?.ok ? 'ok' : resultOf(again)],
      ['new', yes(s.sup.session !== session)],
      ['cells', cells],
      ['old', resultOf(old)],
      ...releaseCounts(s),
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/** The supervisor closed the session past the facade: dispose confirms it and calls no close. */
export async function releaseDisposed(steps: ViewSteps = REAL_STEPS) {
  const s = await start(steps);
  let clean = 'no';
  try {
    await s.open();
    await s.pump(s.h.supervisor.closeSession(s.sup.session));
    await s.pump(s.access.dispose());
    return code([
      ...releaseCounts(s),
      ['closes', s.sup.closes],
      ['clean', (clean = await s.end())],
    ]);
  } finally {
    if (clean === 'no') await s.end();
  }
}

/**
 * A release check that throws is "not released": the backend closes the session that the
 * supervisor already released.
 */
const THROWING_CHECK: ViewSteps = {
  ...REAL_STEPS,
  released: () => {
    throw new Error('check');
  },
};

export async function releaseCheckThrows() {
  return releaseActive(THROWING_CHECK);
}
