// The fixed subjects and checks of the isolation owner checks (server-workbook-calculation,
// task 1.3, and workbook-action-performance, tasks 1.2 and 1.3). The list is written by hand, so
// a new, moved or reordered site in `packages/server/src/isolation` or
// `packages/server/src/transport` fails the run until a check covers it (`index.ts`).
//
// A listener site carries the event name that its ordinal must register. `ordinals.ts` reads the
// event names of the unit from the source and compares them with this table, so a check cannot
// be credited to a reordered listener.
//
// The four listener states, for every consumer site:
// - `active`: the owner is live. One real event on the source reaches the owner once, with the
//   exact effect.
// - `inactive`: the owner stopped consuming (ended, stopped or settled) while the source still
//   exists. A further event on the same source has no effect on the owner.
// - `reopened`: a fresh owner on a fresh source, after an earlier owner ended, gets its own event
//   with the exact effect. The earlier owner sees nothing more.
// - `disposed`: the owner is released. Its listener is gone from the source, or the source is
//   gone (a stream destroyed, a process exited), and the release is final.
//
// A lifecycle route has the states `active` (close or destroy of a live owner) and `disposed`
// (the same call on an owner that is already closed).
//
// Outcome codes are the observation itself: a dot-separated list of small counts and flags, in
// the order that the check writes them. The expected code is written here before the run.

export type Group = 'core' | 'server';
export type State = 'active' | 'inactive' | 'reopened' | 'disposed';

/** One subject of the inventory that these checks cover. */
export interface Site {
  readonly id: string;
  readonly kind: 'route' | 'consumer' | 'dynamic';
  /** The adapter of the inventory: `core` for lifecycle routes, `server` for the others. */
  readonly adapter: Group;
  /** For a listener: the file, the unit, the member and the event names in source order. */
  readonly listener?: {
    readonly file: string;
    readonly unit: string;
    readonly member: 'on' | 'addEventListener';
    readonly ordinal: number;
    readonly event: string;
  };
}

/** One check: a scenario of the harness and its fixed expected outcome. */
export interface CheckSpec {
  readonly check: string;
  readonly subject: string;
  readonly state: State;
  readonly expected: string;
  /** `control`: a refusal or fault path of the real subject, with another expected outcome. */
  readonly role: 'positive' | 'control';
}

const ISO = 'packages/server/src/isolation';
const TRANSPORT = 'packages/server/src/transport';

const consumer = (
  file: string,
  unit: string,
  member: 'on' | 'addEventListener',
  ordinal: number,
  event: string
): Site => ({
  id: `consumer:${file}#${unit}:${member === 'on' ? 'editor.on' : 'adapter.addEventListener'}:${ordinal}`,
  kind: 'consumer',
  adapter: 'server',
  listener: { file, unit, member, ordinal, event },
});

export const LINK = (n: number, event: string) =>
  consumer(`${TRANSPORT}/link.ts`, 'nodeStreamLink', 'on', n, event);
export const GATE_IO = (n: number, event: string) =>
  consumer(`${ISO}/gate.ts`, 'processGateIo', 'on', n, event);
export const HOST = (n: number, event: string) =>
  consumer(`${ISO}/node-host.ts`, 'createNodeHostRunner', 'on', n, event);

/** The listener sites, by the stream and event that each ordinal registers. */
export const LISTENERS = {
  linkData: LINK(1, 'data'),
  linkEnd: LINK(2, 'end'),
  linkReadError: LINK(3, 'error'),
  linkDrain: LINK(4, 'drain'),
  linkWriteError: LINK(5, 'error'),
  linkClose: LINK(6, 'close'),
  gateDrain: GATE_IO(1, 'drain'),
  gateData: GATE_IO(2, 'data'),
  gateEnd: GATE_IO(3, 'end'),
  gateError: GATE_IO(4, 'error'),
  gateAbort: consumer(`${ISO}/gate.ts`, 'runGate', 'addEventListener', 1, 'abort'),
  hostInputError: HOST(1, 'error'),
  hostDrain: HOST(2, 'drain'),
  hostStdout: HOST(3, 'data'),
  hostStderr: HOST(4, 'data'),
  payloadResident: consumer(`${ISO}/test-payload.ts`, 'run', 'addEventListener', 1, 'abort'),
  payloadAwait: consumer(`${ISO}/test-payload.ts`, 'run', 'addEventListener', 2, 'abort'),
  payloadWait: consumer(`${ISO}/test-payload.ts`, 'waitForAbort', 'addEventListener', 1, 'abort'),
} as const satisfies Record<string, Site>;

const route = (id: string): Site => ({ id, kind: 'route', adapter: 'core' });

export const ROUTES = {
  executorClose: route('lifecycle:server/LinuxExecutor:close>LinuxExecutor.close'),
  residentClose: route('lifecycle:server/ResidentWorker:close>ResidentWorker.close'),
  supervisorLinkDestroy: route('lifecycle:server/SupervisorLink:destroy>SupervisorLink.destroy'),
  workerRunClose: route('lifecycle:server/WorkerRun:close>WorkerRun.close'),
  gateLinkDestroy: route('lifecycle:server/runGate:destroy@object>inline'),
  connectionClose: route('lifecycle:server/Connection:close>Connection.close'),
  memoryEndDestroy: route('lifecycle:server/MemoryEnd:destroy>MemoryEnd.destroy'),
  streamLinkDestroy: route('lifecycle:server/nodeStreamLink:destroy@object>inline'),
} as const satisfies Record<string, Site>;

export const DYNAMIC = {
  gateLoad: {
    id: `dynamic:${ISO}/gate.ts#processGateIo:dynamic-import:1`,
    kind: 'dynamic',
    adapter: 'server',
  },
} as const satisfies Record<string, Site>;

export const SITES: readonly Site[] = [
  ...Object.values(ROUTES),
  ...Object.values(LISTENERS),
  ...Object.values(DYNAMIC),
];

/** The path prefixes whose subjects these checks own. */
export const OWNED_PREFIXES: readonly string[] = [`${ISO}/`, `${TRANSPORT}/`];

const STATES: readonly State[] = ['active', 'inactive', 'reopened', 'disposed'];

const checks: CheckSpec[] = [];
const add = (
  name: string,
  site: Site,
  state: State,
  expected: string,
  role: CheckSpec['role'] = 'positive'
): void => {
  checks.push({ check: `isolation.${name}.${state}`, subject: site.id, state, expected, role });
};

// --- nodeStreamLink, real PassThrough streams -------------------------------------------------
// Code: `<handler counts data.drain.end.error>.l<listener delta>.s<sink count>`.
const LINK_ACTIVE: Record<string, string> = {
  linkData: 'h1000.l1.s0.bytes-ok',
  linkEnd: 'h0010.l1.s0.bytes-none',
  linkReadError: 'h0001.l1.s0.bytes-none',
  linkDrain: 'h0100.l1.s0.bytes-none',
  linkWriteError: 'h0001.l1.s0.bytes-none',
  linkClose: 'h0010.l1.s0.bytes-none',
};
for (const [key, active] of Object.entries(LINK_ACTIVE)) {
  const site = LISTENERS[key as keyof typeof LISTENERS];
  const name = `stream-link.${key}`;
  add(name, site, 'active', active);
  // Inactive: the link ended (or its peer ended, for drain); the event reaches a harness sink.
  add(name, site, 'inactive', key === 'linkDrain' ? 'h0010.l1.s1' : 'h0000.l0.s1');
  add(name, site, 'reopened', `${active}.prior0`);
  add(name, site, 'disposed', 'h0000.l0.destroyed-y.again-y');
  // Control: a stream in object mode is refused at start, with one error and no listener.
  add(`stream-link.${key}.object-mode`, site, 'active', 'h0001.l0.refused', 'control');
}

// --- runGate abort listener, in-memory gate io ------------------------------------------------
// Code: `e<operation-end records>.c<cancelled>.a<operation signal aborted>.x<exit code or n>`.
// After the input ends, the resident payload returns and the gate exits with 0.
add('gate-abort', LISTENERS.gateAbort, 'active', 'e1.c1.a1.x0');
add('gate-abort', LISTENERS.gateAbort, 'inactive', 'e1.c0.a0.x0.signal-y');
add('gate-abort', LISTENERS.gateAbort, 'reopened', 'e1.c1.a1.x0.prior-e1');
add('gate-abort', LISTENERS.gateAbort, 'disposed', 'e0.c0.a0.x2.after0');
add('gate-abort.begin-single', LISTENERS.gateAbort, 'active', 'e0.c0.a0.x2', 'control');

// --- processGateIo, a Node.js child that runs the real gate on its own stdio -----------------
// Code: `<records or exit>` with listener deltas `l<drain data end error>` read in the child.
add('gate-io.drain', LISTENERS.gateDrain, 'active', 'done-0-21.x0.l1111');
add('gate-io.drain', LISTENERS.gateDrain, 'inactive', 'x2.sink-y.handler0.writes0.exits1');
add('gate-io.drain', LISTENERS.gateDrain, 'reopened', 'done-0-21.x0.l1111.prior-closed');
add('gate-io.drain', LISTENERS.gateDrain, 'disposed', 'x0.closed-y.open-input');
add('gate-io.drain.small-write', LISTENERS.gateDrain, 'active', 'done-0-801.x0.l1111', 'control');
add('gate-io.data', LISTENERS.gateData, 'active', 'loaded-y.done-0-21.x0.l1111');
add('gate-io.data', LISTENERS.gateData, 'inactive', 'x2.sink-y.writes0.exits1');
add('gate-io.data', LISTENERS.gateData, 'reopened', 'loaded-y.done-0-21.x0.l1111.prior-closed');
add('gate-io.data', LISTENERS.gateData, 'disposed', 'x0.closed-y.open-input');
add('gate-io.data.bad-release', LISTENERS.gateData, 'active', 'loaded-n.x2.l1111', 'control');
add('gate-io.end', LISTENERS.gateEnd, 'active', 'end1.err0.x4.l1111');
add('gate-io.end', LISTENERS.gateEnd, 'inactive', 'x2.sink-y.writes0.exits1');
add('gate-io.end', LISTENERS.gateEnd, 'reopened', 'end1.err0.x4.l1111.prior-closed');
add('gate-io.end', LISTENERS.gateEnd, 'disposed', 'x4.closed-y');
add('gate-io.error', LISTENERS.gateError, 'active', 'end0.err1.x4.l1111');
add('gate-io.error', LISTENERS.gateError, 'inactive', 'x2.sink-y.writes0.exits1');
add('gate-io.error', LISTENERS.gateError, 'reopened', 'end0.err1.x4.l1111.prior-closed');
add('gate-io.error', LISTENERS.gateError, 'disposed', 'x4.closed-y');
add('gate-load', DYNAMIC.gateLoad, 'active', 'run-fn.value-7');
add('gate-load.missing', DYNAMIC.gateLoad, 'active', 'rejected', 'control');

// --- createNodeHostRunner, a fake attach tool in a temporary directory -------------------------
// Code: `<effect>` plus `x<exit seen>`; `closed` is the input state that the owner reports.
add('host.input-error', LISTENERS.hostInputError, 'active', 'closed-before-exit-y');
add('host.input-error', LISTENERS.hostInputError, 'inactive', 'refused-y.closed-y');
add('host.input-error', LISTENERS.hostInputError, 'reopened', 'closed-before-exit-y.prior-x1');
add('host.input-error', LISTENERS.hostInputError, 'disposed', 'x1.closed-y.late-exit-y');
add(
  'host.input-error.open-peer',
  LISTENERS.hostInputError,
  'active',
  'closed-before-exit-n',
  'control'
);
add('host.drain', LISTENERS.hostDrain, 'active', 'write-false.drain1');
add('host.drain', LISTENERS.hostDrain, 'inactive', 'refused-y.drain0');
add('host.drain', LISTENERS.hostDrain, 'reopened', 'write-false.drain1.prior-x1');
add('host.drain', LISTENERS.hostDrain, 'disposed', 'x1.closed-y.late-exit-y.drain0');
add('host.drain.small-write', LISTENERS.hostDrain, 'active', 'write-true.drain0', 'control');
add('host.stdout', LISTENERS.hostStdout, 'active', 'echo-ok');
add('host.stdout', LISTENERS.hostStdout, 'inactive', 'stopped-y.frozen-y');
add('host.stdout', LISTENERS.hostStdout, 'reopened', 'echo-ok.prior-x1');
add('host.stdout', LISTENERS.hostStdout, 'disposed', 'x1.closed-y.late-exit-y.frozen-y');
add('host.stdout.bad-id', LISTENERS.hostStdout, 'active', 'attach-null', 'control');
add('host.stderr', LISTENERS.hostStderr, 'active', 'marker-ok');
add('host.stderr', LISTENERS.hostStderr, 'inactive', 'stopped-y.frozen-y');
add('host.stderr', LISTENERS.hostStderr, 'reopened', 'marker-ok.prior-x1');
add('host.stderr', LISTENERS.hostStderr, 'disposed', 'x1.closed-y.late-exit-y.frozen-y');
add('host.stderr.bad-id', LISTENERS.hostStderr, 'active', 'attach-null', 'control');

// --- test-payload abort listeners, in process -------------------------------------------------
// Code: `v<resolved value>.l<listener delta>` and the state facts.
// The wait-for-abort operation rejects after an abort (`vrej`): the operation was cancelled.
for (const [key, name, value] of [
  ['payloadResident', 'payload.resident', 'v0'],
  ['payloadAwait', 'payload.await-cancel', 'v0'],
  ['payloadWait', 'payload.wait-for-abort', 'vrej'],
] as const) {
  const site = LISTENERS[key];
  add(name, site, 'active', `${value}.l1.prompt-y`);
  add(name, site, 'inactive', 'settled-once.again0');
  add(name, site, 'reopened', `${value}.l1.prompt-y.prior-settled`);
  add(name, site, 'disposed', 'timers0.again0');
  add(`${name}.pre-aborted`, site, 'active', `${value}.l0.prompt-y`, 'control');
}

// --- lifecycle routes ------------------------------------------------------------------------
add('stream-link.destroy', ROUTES.streamLinkDestroy, 'active', 'destroyed-y.l0.h0000.write-false');
add('stream-link.destroy', ROUTES.streamLinkDestroy, 'disposed', 'noop-y.h0000');
add('memory-end.destroy', ROUTES.memoryEndDestroy, 'active', 'peer-end1.peer-data0.write-false');
add('memory-end.destroy', ROUTES.memoryEndDestroy, 'disposed', 'peer-end1.queue0.noop-y');
add('connection.close', ROUTES.connectionClose, 'active', 'closed.local-close.peer-close.budget0');
add('connection.close', ROUTES.connectionClose, 'disposed', 'closed.noop-y.budget0');
add('gate-link.destroy', ROUTES.gateLinkDestroy, 'active', 'end1.write-false');
add('gate-link.destroy', ROUTES.gateLinkDestroy, 'disposed', 'end1.noop-y');
add(
  'gate-link.destroy.before-open',
  ROUTES.gateLinkDestroy,
  'active',
  'end0.deferred-end1',
  'control'
);
add('supervisor-link.destroy', ROUTES.supervisorLinkDestroy, 'active', 'end1.write-false.data0');
add('supervisor-link.destroy', ROUTES.supervisorLinkDestroy, 'disposed', 'end1.noop-y');
add(
  'supervisor-link.destroy.output-closed',
  ROUTES.supervisorLinkDestroy,
  'active',
  'end0.error1',
  'control'
);
add('worker-run.close', ROUTES.workerRunClose, 'active', 'exited.closed.verified.containers0');
add('worker-run.close', ROUTES.workerRunClose, 'disposed', 'same-outcome-y.host-calls0');
add(
  'worker-run.close.before-release',
  ROUTES.workerRunClose,
  'active',
  'refused.executor-closed',
  'control'
);
add('resident.close', ROUTES.residentClose, 'active', 'ended.closed.verified.slots0');
add('resident.close', ROUTES.residentClose, 'disposed', 'same-outcome-y.host-calls0');
add('resident.close.busy', ROUTES.residentClose, 'active', 'ended.closed.interrupted', 'control');
add(
  'executor.close',
  ROUTES.executorClose,
  'active',
  'clean.worker-closed.containers0.staged0.refuse-launch'
);
add('executor.close', ROUTES.executorClose, 'disposed', 'clean.host-calls0');
add('executor.close.remove-fails', ROUTES.executorClose, 'active', 'leftovers', 'control');

export const CHECKS: readonly CheckSpec[] = checks;

/** The states that a site needs, from its kind. */
export function statesOf(site: Site): readonly State[] {
  if (site.kind === 'route') return ['active', 'disposed'];
  if (site.kind === 'dynamic') return ['active'];
  return STATES;
}
