// Executed checks of the `close` member that `openWorkerLink` returns (server-workbook-calculation
// task 1.3, design section 6). Each check calls the real `openWorkerLink` with a worker port double
// that gives only its gate byte link: one side of an in-memory link pair. The real capsule serves
// the other side, with the same tiny transport limits and a manual clock. The double refuses every
// other member, so the check proves that opening and closing the link starts no operation.
import { InFlightBudget } from '../../../../packages/server/src/transport/budget.ts';
import { createManualClock } from '../../../../packages/server/src/transport/clock.ts';
import type { ByteLink } from '../../../../packages/server/src/transport/link.ts';
import { createMemoryLinkPair } from '../../../../packages/server/src/transport/memory-link.ts';
import { startCapsule } from '../../../../packages/server/src/supervisor/capsule.ts';
import type { ResidentWorkerPort } from '../../../../packages/server/src/supervisor/executor-port.ts';
import {
  resolveSupervisorLimits,
  type SupervisorLimits,
} from '../../../../packages/server/src/supervisor/limits.ts';
import { openWorkerLink } from '../../../../packages/server/src/supervisor/wiring.ts';
import { CAPSULE_LIMITS } from './capsule-checks.ts';
import { code, runCase, settledOf, within, type Observation } from './observe.ts';
import { TINY_RESIDENCY } from './region-checks.ts';
import { WORKER_LINK_CLOSE } from './subjects.ts';
import { loadedIdentity } from './harness.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const LINK_IDENTITY = loadedIdentity('link');

const MIB = 1024 * 1024;

export const LINK_LIMITS = Object.freeze({
  residency: TINY_RESIDENCY,
  transport: CAPSULE_LIMITS,
  supervisor: {
    residentReserveBytes: 4 * MIB,
    echoOverheadBytes: 64 * 1024,
    computeBytes: 2 * MIB,
  },
});

function limits(): SupervisorLimits {
  const r = resolveSupervisorLimits(LINK_LIMITS);
  if (!r.ok) throw new Error('limits');
  return r.value;
}

/** A worker port double: only `transportLink`. Any other call counts as an unexpected call. */
function portDouble(link: ByteLink | null) {
  let unexpected = 0;
  const refuse = () => {
    unexpected++;
    throw new Error('unexpected port call');
  };
  const port = {
    transportLink: () => link,
    begin: refuse,
    close: refuse,
  } as unknown as ResidentWorkerPort;
  return {
    port,
    get unexpected() {
      return unexpected;
    },
  };
}

/** The `close` under test. A fault control substitutes another one. */
export type CloseOf = (opened: { readonly close: () => void }) => () => void;
const realClose: CloseOf = (opened) => opened.close;

async function harness(withLink = true) {
  const resolved = limits();
  const clock = createManualClock();
  const pair = createMemoryLinkPair();
  const capsule = startCapsule({
    link: pair.b,
    limits: resolved.transport,
    clock,
    handlers: {},
  });
  if (!capsule.ok) throw new Error('capsule');
  const budget = new InFlightBudget();
  const double = portDouble(withLink ? pair.a : null);
  let lost = 0;
  let began = 0;
  const opened = openWorkerLink(double.port, {
    limits: resolved,
    budget,
    clock,
    nextOp: () => 1,
    onLost: () => {
      lost++;
    },
    onBegan: () => {
      began++;
    },
  });
  await pair.settle();
  return {
    opened,
    capsule: capsule.value,
    budget,
    pair,
    double,
    get lost() {
      return lost;
    },
    get began() {
      return began;
    },
    async dispose() {
      opened?.close();
      capsule.value.close();
      await pair.settle();
    },
  };
}

type Harness = Awaited<ReturnType<typeof harness>>;

async function peerAfter(h: Harness): Promise<string> {
  const op = settledOf(
    h.capsule.operation({ job: 1, attempt: 1, signal: new AbortController().signal })
  );
  await within(op.done);
  return op.state.kind === 'error' && op.state.text === 'capsule closed' ? 'closed' : 'open';
}

/** The local close: the peer sees a close frame, the budget gets its reservation back. */
export async function linkActive(closeOf: CloseOf = realClose) {
  const h = await harness();
  try {
    if (h.opened === null) return code([['opened', 'no']]);
    const reserved = h.budget.counters().reservedBytes > 0 ? 'yes' : 'no';
    closeOf(h.opened)();
    await h.pair.settle();
    const record = await within(h.capsule.closed);
    return code([
      ['reserved', reserved],
      ['why', record?.reason ?? 'none'],
      ['lost', h.lost],
      ['budget', h.budget.counters().reservedBytes],
      ['peer', await peerAfter(h)],
      ['port', h.double.unexpected + h.began],
    ]);
  } finally {
    await h.dispose();
  }
}

/** The peer closes first: the link reports one loss, and a later close adds none. */
export async function linkPeerFirst(closeOf: CloseOf = realClose) {
  const h = await harness();
  try {
    if (h.opened === null) return code([['opened', 'no']]);
    h.capsule.close();
    await h.pair.settle();
    const lostBefore = h.lost;
    closeOf(h.opened)();
    await h.pair.settle();
    return code([
      ['lost', lostBefore],
      ['after', h.lost],
      ['budget', h.budget.counters().reservedBytes],
    ]);
  } finally {
    await h.dispose();
  }
}

/** The executor gives no link: nothing opens and nothing is reserved. */
export async function linkMissing() {
  const h = await harness(false);
  try {
    return code([
      ['opened', h.opened === null ? 'no' : 'yes'],
      ['budget', h.budget.counters().reservations],
    ]);
  } finally {
    await h.dispose();
  }
}

/** A second close: no error, no loss, no second release. */
export async function linkAgain(closeOf: CloseOf = realClose) {
  const h = await harness();
  try {
    if (h.opened === null) return code([['opened', 'no']]);
    const close = closeOf(h.opened);
    close();
    await h.pair.settle();
    const budget = JSON.stringify(h.budget.counters());
    let again = 'ok';
    try {
      close();
    } catch {
      again = 'threw';
    }
    await h.pair.settle();
    return code([
      ['again', again],
      ['lost', h.lost],
      ['budget', JSON.stringify(h.budget.counters()) === budget ? 'same' : 'changed'],
      ['releases', h.budget.counters().releases],
    ]);
  } finally {
    await h.dispose();
  }
}

interface LinkCase {
  readonly check: string;
  readonly state: Observation['state'];
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (closeOf: CloseOf) => Promise<string>;
}

const CLOSE = 'supervisor.worker-link.close';

export const LINK_CASES: readonly LinkCase[] = [
  {
    check: `${CLOSE}.active.local`,
    state: 'active',
    role: 'positive',
    expected: 'reserved-yes.why-peer-close.lost-0.budget-0.peer-closed.port-0',
    body: linkActive,
  },
  {
    check: `${CLOSE}.active.peer-first`,
    state: 'active',
    role: 'control',
    expected: 'lost-1.after-1.budget-0',
    body: linkPeerFirst,
  },
  {
    check: `${CLOSE}.active.no-link`,
    state: 'active',
    role: 'control',
    expected: 'opened-no.budget-0',
    body: () => linkMissing(),
  },
  {
    check: `${CLOSE}.disposed.again`,
    state: 'disposed',
    role: 'positive',
    expected: 'again-ok.lost-0.budget-same.releases-1',
    body: linkAgain,
  },
];

export async function workerLinkChecks(
  closeOf: CloseOf = realClose,
  cases: readonly LinkCase[] = LINK_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases) {
    out.push(
      await runCase({
        id: WORKER_LINK_CLOSE,
        check: k.check,
        adapter: 'core',
        state: k.state,
        role: k.role,
        input: {
          harness: 'worker-link-memory',
          source: LINK_IDENTITY.digest,
          limits: LINK_LIMITS,
          check: k.check,
        },
        expected: k.expected,
        run: () => k.body(closeOf),
      })
    );
  }
  return out;
}
