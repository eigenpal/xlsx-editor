// Independent tiny facade. Each cell has one possible destination. A reply is useful only
// to the same view or watch. A superseded or disposed read must never deliver its value.
import { createConnectionBridge } from '../../../../packages/server/src/workbook-connection/bridge.ts';
import type {
  BridgeHostMessage,
  CalculateMessage,
  ViewMessage,
} from '../../../../packages/server/src/workbook-connection/contract.ts';
import type {
  BridgeAccess,
  BridgeCalculate,
  BridgeCalculationResult,
  BridgeViewQuery,
} from '../../../../packages/server/src/workbook-connection/ports.ts';
import { createWatchHub } from '../../../../packages/server/src/workbook-connection/watches/hub.ts';
import type {
  AuditStage,
  WatchHostMessage,
  WatchRequest,
} from '../../../../packages/server/src/workbook-connection/watches/types.ts';
import {
  Clock,
  deferred,
  detect,
  generation,
  observe,
  range,
  trials,
  type Observation,
} from './common.ts';

type Read = Awaited<ReturnType<BridgeAccess['read']>>;
const session = { handle: { generation, session: 'session' }, revision: 1 };
const calculate: CalculateMessage = {
  kind: 'calculate',
  generation,
  revision: 1,
  scope: { kind: 'workbook' },
};
const view = (viewId: number, col: number): ViewMessage => ({
  kind: 'view',
  generation,
  revision: 1,
  viewId,
  sheet: 'S',
  range: range(col),
  credit: 1,
});
const watch = (watchId: number, col: number, replaces?: number): WatchRequest => ({
  kind: 'watch',
  watchId,
  sheet: 'S',
  range: range(col),
  credit: 1,
  ...(replaces && { replaces }),
});
const busy: Read = { ok: false, failure: 'busy' };
const success = (q: BridgeViewQuery, value: number): Read => ({
  ok: true,
  value: {
    revision: q.revision,
    page: {
      ok: true,
      revision: q.revision,
      generation: q.generation,
      writerToken: q.writerToken,
      sheet: q.sheet,
      sequence: 0,
      next: null,
      cells: [
        {
          row: 0,
          col: q.area.c0,
          origin: q.generation ? 'proven' : 'stored',
          stale: false,
          formula: !!q.generation,
          value: { kind: 'number', value },
        },
      ],
    },
  },
});
const neverWrite: BridgeAccess['write'] = async () => {
  throw new Error('unexpected-write');
};
const sheetOrdinal = (name: string) => (name === 'S' ? 0 : null);
type Fault = 'none' | 'skip-dispose' | 'keep-timer' | 'wrong-value';

const bridgeActive = {
  views: 3,
  queries: [
    [0, 0, null],
    [1, 0, null],
    [0, 5, 7],
  ],
  reads: 3,
  grants: 3,
  retries: 2,
  writes: 0,
  pages: [[2, 1, '7', 'stored']],
  bytes: 57,
  acks: 1,
  runs: 2,
  asked: 2,
  started: 1,
  aborted: true,
  waits: [100, 100],
  before: 1,
  after: 0,
  peak: 1,
  clears: 2,
  audit: ['watch-ready', 'watch-closed'],
};
const bridgeDisposed = {
  reads: 3,
  calls: 1,
  starts: 2,
  pending: 0,
  grants: 3,
  sends: 0,
  latePages: 0,
  faults: 0,
};

export async function bridgeRun(fault: Fault = 'none'): Promise<Observation[]> {
  const clock = new Clock(fault === 'keep-timer');
  const sent: BridgeHostMessage[] = [];
  const audit: WatchHostMessage[] = [];
  const queries: BridgeViewQuery[] = [];
  const results = deferred<BridgeCalculationResult>();
  const signals: AbortSignal[] = [];
  const progress: Parameters<BridgeCalculate>[2][] = [];
  let grants = 0;
  const bridge = createConnectionBridge({
    session,
    scheduler: clock,
    sheetOrdinal,
    grant: () => {
      grants++;
      return 'local';
    },
    access: {
      read: async (_h, _t, q) => {
        queries.push(q);
        return queries.length === 2 ? success(q, fault === 'wrong-value' ? 8 : 7) : busy;
      },
      write: neverWrite,
    },
    calculate: async (_request, signal, report) => {
      signals.push(signal);
      progress.push(report);
      return results.promise;
    },
    watches: {
      audit: () => 'allow',
      send: (m) => {
        audit.push(m);
      },
    },
    send: (m) => {
      sent.push(m);
    },
    limits: { readCells: 1, maxViewCells: 1, pageCells: 1, maxViewReads: 1 },
  });
  const out: Observation[] = [];
  try {
    bridge.watches!.channelUp();
    bridge.receive(view(1, 0));
    await bridge.settled();
    const old = clock.callback();
    bridge.receive(view(2, 1));
    await bridge.settled();
    old();
    bridge.receive({ kind: 'page-ack', generation, viewId: 2, runId: 0, sequence: 0 });
    bridge.receive(calculate);
    bridge.receive(calculate);
    await bridge.settled();
    bridge.observe({ revision: 1, generation: 5, writerToken: 7 });
    bridge.receive(view(3, 0));
    await bridge.settled();
    const before = clock.pending.size;
    const retained = clock.callback();
    if (fault !== 'skip-dispose') bridge.dispose();
    const c = bridge.counters();
    out.push(
      observe('bridge', 'core', 'active', bridgeActive, {
        views: c.views,
        queries: queries.map((q) => [q.area.c0, q.generation, q.writerToken ?? null]),
        reads: c.reads,
        grants,
        retries: c.readRetries,
        writes: c.writes,
        pages: sent.flatMap((m) =>
          m.kind === 'page'
            ? m.cells.map((cell) => [m.viewId, cell.col, cell.text, cell.state])
            : []
        ),
        bytes: c.pageBytes,
        acks: c.acks,
        runs: c.runs,
        asked: c.calculations,
        started: signals.length,
        aborted: signals[0]?.aborted,
        waits: clock.delays,
        before,
        after: clock.pending.size,
        peak: clock.peak,
        clears: clock.clears,
        audit: audit.map((m) => m.kind),
      })
    );
    const sends = sent.length;
    if (fault !== 'skip-dispose') bridge.dispose();
    old();
    retained();
    progress[0]?.('calculating');
    results.resolve({ ok: true, revision: 1, generation: 6, writerToken: 8 });
    bridge.channelDown();
    bridge.channelUp();
    bridge.receive(view(4, 1));
    bridge.observe({ revision: 2 });
    await bridge.settled();
    const end = bridge.counters();
    out.push(
      observe('bridge', 'core', 'disposed', bridgeDisposed, {
        reads: queries.length,
        calls: signals.length,
        starts: end.runs,
        pending: clock.pending.size,
        grants,
        sends: sent.length - sends,
        latePages: end.pages - c.pages,
        faults: end.faults + end.sendFaults,
      })
    );
  } finally {
    results.resolve({ ok: false, state: 'cancelled' });
    bridge.dispose();
    await bridge.settled();
    clock.pending.clear();
  }
  return out;
}

// Close during a blocked read. A queued view and host observation must perform no work.
export async function readAfterClose(skip = false) {
  const started = deferred<BridgeViewQuery>();
  const held = deferred<Read>();
  let sends = 0;
  const bridge = createConnectionBridge({
    session,
    sheetOrdinal,
    scheduler: new Clock(),
    grant: () => 'local',
    send: () => {
      sends++;
    },
    access: {
      write: neverWrite,
      read: async (_h, _t, q) => {
        started.resolve(q);
        return held.promise;
      },
    },
  });
  try {
    bridge.receive(view(1, 0));
    const query = await started.promise;
    bridge.receive(view(2, 1));
    bridge.observe({ revision: 2 });
    if (!skip) bridge.dispose();
    held.resolve(success(query, 3));
    await bridge.settled();
    const c = bridge.counters();
    return { views: c.views, reads: c.reads, pages: c.pages, sends };
  } finally {
    bridge.dispose();
  }
}

// A synchronous host closes the session while it receives the queued state.
export async function stopInQueued(early: boolean) {
  const calls: boolean[] = [];
  const sent: string[] = [];
  const bridge = createConnectionBridge({
    session,
    sheetOrdinal,
    scheduler: new Clock(),
    grant: () => 'local',
    send: (m) => {
      if (m.kind === 'calculation') {
        sent.push(m.state);
        if (m.state === 'queued') bridge.dispose();
      }
    },
    calculate: async (_req, signal) => {
      calls.push(signal.aborted);
      return { ok: false, state: 'cancelled' };
    },
    access: { write: neverWrite, read: async () => busy },
  });
  bridge.receive(calculate);
  if (early) bridge.dispose();
  await bridge.settled();
  bridge.dispose();
  return { sent, calls };
}

const hubActive = {
  reads: 5,
  deliveries: 5,
  replacements: 2,
  released: [1, 2],
  dropped: 1,
  pages: [
    [2, 1, 0, 1, '7', 'stored'],
    [2, 2, 1, 1, '9', 'current'],
  ],
  acks: 1,
  late: 2,
  bytes: 114,
  grants: 11,
  requests: 4,
  checks: 5,
  deliveriesChecked: 2,
  waits: [100],
  live: 1,
  timers: 0,
  peak: 1,
  clears: 1,
  starts: 4,
  restored: 1,
};
const hubDisposed = {
  reads: 5,
  grants: 11,
  audits: 11,
  dropped: 2,
  pages: 2,
  emitted: 0,
  late: 3,
  timers: 0,
  faults: 0,
};

export async function hubRun(fault: Fault = 'none'): Promise<Observation[]> {
  const clock = new Clock(fault === 'keep-timer');
  const queries: BridgeViewQuery[] = [];
  const audit: AuditStage[] = [];
  const sent: WatchHostMessage[] = [];
  const old = deferred<Read>();
  const held = deferred<Read>();
  let grants = 0;
  const hub = createWatchHub({
    session,
    scheduler: clock,
    sheetOrdinal,
    grant: () => {
      grants++;
      return 'local';
    },
    audit: ({ stage }) => {
      audit.push(stage);
      return 'allow';
    },
    limits: {
      maxWatches: 2,
      maxWatchCells: 1,
      maxTotalCells: 2,
      readCells: 1,
      pageCells: 1,
      pageBytes: 64,
      inflightBytes: 64,
    },
    access: {
      read: async (_h, _t, q) => {
        queries.push(q);
        switch (queries.length) {
          case 1:
            return old.promise;
          case 2:
            return success(q, fault === 'wrong-value' ? 3 : 7);
          case 3:
            return success(q, 9);
          case 4:
            return busy;
          default:
            return held.promise;
        }
      },
    },
    send: (m) => {
      sent.push(m);
    },
  });
  const out: Observation[] = [];
  try {
    hub.channelUp();
    hub.receive(watch(1, 0));
    hub.receive(watch(2, 1, 1));
    old.resolve(success(queries[0]!, 3));
    await hub.settled();
    // Only one page fits the byte limit. Replacing the result must return old credit.
    hub.result({ revision: 1, generation: 2, writerToken: 5 });
    await hub.settled();
    hub.result({ revision: 1, generation: 1, writerToken: 5 });
    for (const version of [1, 2])
      hub.receive({ kind: 'watch-ack', watchId: 2, version, sequence: 0 });
    await hub.settled();
    hub.receive(watch(3, 0));
    await hub.settled();
    const callback = clock.callback();
    hub.receive(watch(4, 1, 2));
    const live = clock.pending.size;
    if (fault !== 'skip-dispose') hub.dispose();
    const c = hub.counters();
    out.push(
      observe('hub', 'core', 'active', hubActive, {
        reads: c.reads,
        deliveries: c.deliveries,
        replacements: c.replaced,
        released: sent.flatMap((m) => (m.kind === 'watch-removed' ? [m.watchId] : [])),
        dropped: c.dropped,
        pages: sent.flatMap((m) =>
          m.kind === 'watch-page'
            ? m.cells.map((cell) => [
                m.watchId,
                m.version,
                m.runId,
                cell.col,
                cell.text,
                cell.state,
              ])
            : []
        ),
        acks: c.acks,
        late: c.lateMessages,
        bytes: c.pageBytes,
        grants,
        requests: audit.filter((s) => s === 'request').length,
        checks: audit.filter((s) => s === 'read').length,
        deliveriesChecked: audit.filter((s) => s === 'delivery').length,
        waits: clock.delays,
        live,
        timers: clock.pending.size,
        peak: clock.peak,
        clears: clock.clears,
        starts: c.watches,
        restored: c.restarts,
      })
    );
    const emits = sent.length;
    if (fault !== 'skip-dispose') hub.dispose();
    callback();
    held.resolve(success(queries[4]!, 5));
    await hub.settled();
    hub.channelUp();
    hub.receive(watch(1, 0));
    hub.invalidate(2, { scope: 'workbook' });
    hub.result({ revision: 2, generation: 3, writerToken: 6 });
    hub.resume();
    await hub.settled();
    const end = hub.counters();
    out.push(
      observe('hub', 'core', 'disposed', hubDisposed, {
        reads: queries.length,
        grants,
        audits: audit.length,
        dropped: end.dropped,
        pages: end.pages,
        emitted: sent.length - emits,
        late: end.lateMessages,
        timers: clock.pending.size,
        faults: end.faults + end.sendFaults,
      })
    );
  } finally {
    hub.dispose();
    old.resolve(busy);
    held.resolve(busy);
    await hub.settled();
    clock.pending.clear();
  }
  return out;
}

export async function serverTrials() {
  const out = trials();
  for (const site of ['hub', 'bridge'] as const) {
    const run = site === 'hub' ? hubRun : bridgeRun;
    const base = await run();
    out.observations.push(...base);
    out.controls.push(
      detect(
        base,
        await run('skip-dispose'),
        'late-delivery',
        site,
        'disposed',
        site === 'hub' ? 'emitted' : 'sends'
      ),
      detect(
        base,
        await run('keep-timer'),
        'retain-timer',
        site,
        'active',
        site === 'hub' ? 'timers' : 'after'
      ),
      detect(base, await run('wrong-value'), 'wrong-page', site, 'active', 'pages')
    );
  }
  for (const replay of [false, true])
    out.observations.push(
      observe(
        'hub',
        'core',
        'disposed',
        hubRetryExpected,
        await hubRetry(replay),
        replay ? 'retry-late' : 'retry-baseline'
      )
    );
  for (const replay of [false, true])
    out.observations.push(
      observe(
        'bridge',
        'core',
        'disposed',
        viewRetryExpected,
        await viewRetry(replay),
        replay ? 'retry-late' : 'retry-baseline'
      )
    );
  const pending = async (skip: boolean) =>
    observe(
      'bridge',
      'core',
      'disposed',
      { views: 1, reads: 1, pages: 0, sends: 0 },
      await readAfterClose(skip),
      'inflight'
    );
  const closed = await pending(false);
  out.observations.push(
    closed,
    observe(
      'bridge',
      'core',
      'disposed',
      { sent: ['queued'], calls: [] },
      await stopInQueued(false),
      'queued'
    )
  );
  out.controls.push(
    detect(
      [closed],
      [await pending(true)],
      'ignore-close',
      'bridge',
      'disposed',
      'reads',
      'inflight'
    )
  );
  return out;
}

// Two busy reads of the same watch on successive deliveries. A delayed callback from the
// retired delivery cannot shorten the retry wait or orphan the replacement timer.
export async function hubRetry(replay: boolean) {
  const clock = new Clock();
  const queries: BridgeViewQuery[] = [];
  const sent: WatchHostMessage[] = [];
  const hub = createWatchHub({
    session,
    scheduler: clock,
    sheetOrdinal,
    grant: () => 'local',
    audit: () => 'allow',
    access: {
      read: async (_h, _t, q) => {
        queries.push(q);
        return queries.length < 3 ? busy : success(q, 7);
      },
    },
    send: (m) => {
      sent.push(m);
    },
  });
  try {
    hub.channelUp();
    hub.receive(watch(1, 0));
    await hub.settled();
    const old = clock.callback();
    hub.result({ revision: 1, generation: 2, writerToken: 5 });
    await hub.settled();
    if (replay) old();
    await hub.settled();
    const before = clock.pending.size;
    hub.dispose();
    const c = hub.counters();
    return {
      before,
      left: clock.pending.size,
      readGenerations: queries.map((q) => q.generation),
      retired: clock.clears,
      retries: c.readRetries,
      pages: sent.filter((m) => m.kind === 'watch-page').length,
    };
  } finally {
    hub.dispose();
    clock.pending.clear();
  }
}
export const hubRetryExpected = {
  before: 1,
  left: 0,
  readGenerations: [0, 2],
  retired: 2,
  retries: 2,
  pages: 0,
};

// A view can retry more than once. The previous callback belongs to the same view as the
// current timer. Replaying it must not clear, advance or leak that timer.
export async function viewRetry(replay: boolean) {
  const clock = new Clock(false, true);
  let reads = 0;
  let pages = 0;
  const bridge = createConnectionBridge({
    session,
    scheduler: clock,
    sheetOrdinal,
    grant: () => 'local',
    access: { read: async (_h, _t, q) => (++reads < 3 ? busy : success(q, 7)), write: neverWrite },
    send: (m) => {
      if (m.kind === 'page') pages++;
    },
  });
  try {
    bridge.receive(view(1, 0));
    await bridge.settled();
    const old = clock.callback();
    clock.fire();
    await bridge.settled();
    if (replay) old();
    await bridge.settled();
    const live = clock.pending.size;
    bridge.dispose();
    old();
    await bridge.settled();
    return {
      live,
      reads,
      pages,
      left: clock.pending.size,
      delays: clock.delays,
      clears: clock.clears,
      retries: bridge.counters().readRetries,
    };
  } finally {
    bridge.dispose();
    clock.pending.clear();
  }
}
export const viewRetryExpected = {
  live: 1,
  reads: 2,
  pages: 0,
  left: 0,
  delays: [100, 200],
  clears: 1,
  retries: 2,
};
