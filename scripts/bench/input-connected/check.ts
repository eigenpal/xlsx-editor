// Expectations of the fixed input.connected case. The general collector verifies
// a well-formed record. It cannot know which edit, result or page a case needs.
import { createHash } from 'node:crypto';
import { quantity } from './session';
import { strict as assert } from 'node:assert';
import { checkReport } from '../action/reconcile';
import type { ActionReport } from '../action/schema';
import { metrics } from './report';
import { supervisorClean } from '../../server-calculation/evidence';
import type { JoinedTrace } from './trace';

function ordered(...times: (number | null)[]) {
  let prior = 0;
  for (const t of times) {
    assert(t !== null && Number.isFinite(t) && t >= prior, 'missing or reversed time');
    prior = t;
  }
}

function actions(report: ActionReport, trace: JoinedTrace) {
  const cases = [
    ['input.connected', 0, null],
    ['calculate.manual', 1, null],
    ['keyboard.enter', 1, null],
    ['calculate.manual', 2, 2],
    ['keyboard.next', 2, null],
    ['viewport.return', 2, 3],
    ['keyboard.enter', 2, null],
    ['calculate.manual', 3, 6],
  ] as const;
  for (const list of [report.cache, report.caches, report.decisions, report.gaps, report.memory])
    assert.deepEqual(list, []);
  assert.equal(report.actions.length, cases.length);
  assert.equal(
    report.lifecycle.length,
    2 * (report.actions.length + report.work.length),
    'unexpected span'
  );
  for (const [id, [kind, generation, source]] of cases.entries()) {
    const a = report.actions[id]!;
    assert(
      a.id === id &&
        a.kind === kind &&
        a.parent === (id ? 0 : null) &&
        a.state === 'completed' &&
        !a.outstanding,
      'action'
    );
    assert.deepEqual(
      report.lifecycle
        .filter((e) => e.action === id && e.span === null)
        .map((e) => [e.state, e.cause, e.at]),
      [
        ['started', a.parent, a.start],
        ['completed', null, a.end],
      ],
      'action lifetime'
    );
    assert.deepEqual(a.contributors, source === null ? [] : [source]);
    assert.equal(a.firstResponse, null, 'layout alone cannot establish a frame');
    if (id !== 3) assert.equal(a.nextInput, null);
    for (const w of report.work.filter((w) => w.action === id)) {
      assert.equal(w.read, null, 'unexpected read');
      assert(w.generation === generation, 'action generation');
      assert(Object.hasOwn(metrics, w.counter), 'unknown counter');
      assert.deepEqual(
        [w.owner, w.caller, w.phase, w.unit],
        metrics[w.counter as keyof typeof metrics],
        'work identity'
      );
      assert.equal(w.mode, w.phase === 'draft' ? 'draft' : 'committed');
      if (id) ordered(w.durationMs);
      else assert.equal(w.durationMs, null);
    }
  }
  function stage(action: number, name: string) {
    const rows = report.work.filter((w) => w.action === action && w.counter === name);
    assert.equal(rows.length, 1, name);
    const w = rows[0]!;
    const life = report.lifecycle.filter((l) => l.span === w.span);
    assert(
      life.length === 2 && life[0]!.state === 'started' && life[1]!.state === 'completed',
      'span'
    );
    const [start, end] = [life[0]!, life[1]!];
    assert(start.seq < w.seq && w.seq < end.seq, 'span order');
    const a = report.actions[action]!;
    ordered(a.start, start.at, end.at, a.end);
    if (w.durationMs !== null)
      assert(Math.abs(w.durationMs - (end.at - start.at)) < 1e-6, 'duration differs from span');
    return { ...w, start, end };
  }
  function chain(id: number, names: string[]) {
    let previous: ReturnType<typeof stage> | undefined;
    for (const name of names) {
      const row = stage(id, name);
      assert.deepEqual(row.causes, previous ? [previous.span] : []);
      if (previous) assert(row.start.seq > previous.end.seq, 'work recorded before handoff');
      assert.equal(row.count, name === 'evaluations' ? (id === 1 ? 3 : 2) : 1);
      previous = row;
    }
  }
  for (const id of [1, 3, 7])
    chain(id, [
      'requests',
      'attempts',
      ...(id === 3 ? ['holds'] : []),
      'evaluations',
      'publications',
      'replies',
      'views',
      'decoded-pages',
      'result-layouts',
    ]);
  for (const id of [2, 6]) {
    chain(id, ['drafts', 'commands', 'receipts', 'accepted-layouts']);
    const pending = stage(id, 'pending-layouts');
    assert.deepEqual(pending.causes, [stage(id, 'commands').span]);
    assert.equal(pending.count, 1);
    assert(pending.end.seq < stage(id, 'receipts').seq, 'no pending layout');
    const receipt = trace.frames.find((f) => f.kind === 'receipt' && f.id === (id === 2 ? 1 : 2))!;
    ordered(pending.end.at, receipt.at, receipt.decoded);
  }
  chain(4, ['keys']);
  chain(5, ['held-pages', 'rejected-pages']);
  const block = stage(3, 'holds'),
    key = stage(4, 'keys'),
    held = stage(5, 'held-pages');
  assert(block.start.seq < key.start.seq && key.end.seq < block.end.seq, 'key did not overlap');
  ordered(
    block.start.at,
    report.actions[3]!.nextInput,
    report.actions[4]!.start,
    key.start.at,
    key.end.at,
    block.end.at
  );
  assert(
    held.start.seq < stage(6, 'drafts').start.seq &&
      held.end.seq > stage(7, 'result-layouts').end.seq,
    'late delivery'
  );
  assert.equal(report.work.length, 49, 'unexpected work');
  // The opening message includes ,"textConversion":true once (22 bytes).
  const wireBytes = {
    'connected.near': [8423, 4052],
    'connected.sparse': [8426, 4058],
    'connected.edge': [8431, 4067],
  } as const;
  const fixture = report.run.fixture.id;
  assert(Object.hasOwn(wireBytes, fixture), 'wrong fixture');
  const [replies, sends] = wireBytes[fixture as keyof typeof wireBytes];
  const variant =
    fixture === 'connected.near' ? 'near' : fixture === 'connected.sparse' ? 'sparse' : 'edge';
  assert.deepEqual(
    report.run,
    {
      fixture: {
        id: fixture,
        digest: createHash('sha256').update(quantity(variant)).digest('hex'),
      },
      seed: 7,
      samples: 1,
      warmup: 0,
      revision: 'worktree',
      viewport: { width: 1400, height: 800 },
      instrumentation: 'events',
      profile: 'happy-dom',
      capabilities: ['calculation.manual'],
    },
    'different run'
  );
  assert.equal(report.cases.length, 1);
  const c = report.cases[0]!;
  assert(
    c.variant === variant &&
      c.case === 'input.connected' &&
      c.adapter === 'core' &&
      c.route === 'keyboard.enter' &&
      c.state === 'editable' &&
      c.expected === 'newer-total' &&
      c.actual === c.expected &&
      c.complete,
    'wrong case'
  );
  assert.deepEqual(c.checks, [
    'pending.layout',
    'receipt.applied',
    'manual.publication',
    'next.input',
    'late.page',
    'session.release',
  ]);
  assert.deepEqual(
    [...c.callers].sort(),
    [...new Set(Object.values(metrics).map((m) => m[1]))].sort()
  );
  const pages = trace.deliveries.filter((d) => d.kind === 'page');
  const totals = {
    // Worker pages and transport pages use different encodings.
    'page-bytes': trace.operations.reduce((n, p) => n + (p.kind === 'view' ? p.replyBytes : 0), 0),
    cells: pages.reduce((n, p) => n + p.cells, 0),
    pages: pages.length,
    'page-acks': trace.deliveries.filter((d) => d.kind === 'ack').length,
    notifications: 0,
    reused: trace.operations.reduce((n, r) => n + (r.result?.reused ?? 0), 0),
    errors: 0,
    'warm-rebuilds': 0,
    'cells-looked-up': 6,
    'reply-bytes': replies,
    'send-bytes': sends,
  };
  for (const [k, v] of Object.entries(totals)) {
    const row = stage(0, k);
    assert.deepEqual(row.causes, []);
    assert.equal(row.count, v, k);
  }
  return (action: number, name: string, ...times: number[]) => {
    const row = stage(action, name);
    ordered(row.start.at, ...times, row.end.at);
  };
}

function supervisor(trace: JoinedTrace) {
  const expected = [
    ['view', 0, 1, 1],
    ['calculate', 1, 1, 1],
    ['view', 1, 1, 2],
    ['write', 2, 1, 1],
    ['view', 2, 2, 3],
    ['calculate', 3, 2, 2],
    ['view', 3, 2, 4],
    ['view', 0, 2, 5],
    ['view', 5, 2, 6],
    ['write', 6, 2, 2],
    ['view', 6, 3, 7],
    ['calculate', 7, 3, 3],
    ['view', 7, 3, 8],
  ];
  assert.deepEqual(
    trace.operations.map((o) => [o.kind, o.action, o.revision, o.id]),
    expected
  );
  let op = 1;
  let time = trace.operations[0]!.queueIn;
  for (const [i, r] of trace.operations.entries()) {
    assert(r.op === ++op && r.job === i + 1 && r.worker === 1 && r.attempt === 1, 'attempt');
    ordered(r.sent, r.entered, r.left);
    assert.equal(
      r.replyBytes,
      r.kind === 'view' ? (r.id === 5 ? 68 : 308) : r.kind === 'write' ? 767 : 128
    );
    ordered(r.queueIn, r.queueOut, r.began, r.ended, r.done);
    // The test clock advances only during the second calculation. A separate
    // overlapping read case verifies a nonempty admission queue.
    const duration = r.job === 6 ? 17 : 0;
    assert.equal(r.queueIn, time);
    assert.equal(r.queueOut, time);
    assert.equal(r.began, time);
    assert.equal(r.waitMs, 0);
    assert.equal(r.runnerWaitMs, 0);
    time += duration;
    assert.equal(r.runMs, duration);
    assert.equal(r.elapsedMs, duration);
    assert.equal(r.ended, time);
    assert.equal(r.done, time);
    if (r.kind === 'write') {
      assert(
        r.receipt &&
          r.receipt.revision === r.revision + 1 &&
          r.receipt.write === r.id &&
          r.receipt.sequence === r.id + 3,
        'durable write'
      );
      op++; // The journal append has its own confirmation operation.
    } else assert.equal(r.receipt, null);
    if (r.kind === 'calculate') {
      const changed = r.id === 1 ? 3 : 2;
      assert.deepEqual(r.result, {
        sequence: r.id,
        evaluated: changed,
        reused: 3 - changed,
        invalidated: changed,
      });
    } else assert.equal(r.result, null);
  }
  assert(supervisorClean({ ...trace.cleanup }), 'unverified cleanup');
  assert.equal(trace.retired, 1);
  assert.equal(trace.loss, 0);
}

function delivery(
  trace: JoinedTrace,
  calculatingBy: number | null,
  core?: { report: ActionReport; within: ReturnType<typeof actions> }
) {
  const within = core?.within;
  let delivered = 0;
  for (const entry of trace.deliveries) {
    ordered(delivered, entry.at);
    if (core) ordered(entry.at, core.report.actions[0]!.end);
    delivered = entry.at;
  }
  let index = 0,
    frame = 0,
    run = 0,
    previous = 0;
  function take(kind: string, id: number, revision: number) {
    const row = trace.frames[frame++];
    assert(
      row && row.kind === kind && row.id === id && row.sequence === frame,
      'transport identity'
    );
    assert.equal(row.revision, revision, 'frame revision');
    assert.equal(row.generation, 1, 'session identity');
    assert.equal(row.run, kind === 'receipt' || kind === 'opened' ? null : run, 'frame run');
    assert.equal(row.page, kind === 'page' ? 0 : null, 'frame sequence');
    assert.equal(row.last, kind === 'page' ? true : null, 'page end');
    ordered(row.at, row.decoded);
    ordered(previous, row.decoded);
    previous = row.decoded!;
    return row;
  }
  const opening = take('opened', 0, 1);
  let acknowledged = opening.decoded!;
  let encoded = opening.at;
  for (const op of trace.operations) {
    let kind: string;
    const action = core?.report.actions[op.action];
    if (action) ordered(action.start, op.sent, op.entered, op.left, action.end);
    ordered(acknowledged, op.sent);
    if (op.kind === 'calculate') {
      run = op.id;
      const queued = take('queued', run, op.revision),
        running = take('calculating', run, op.revision);
      ordered(encoded, op.sent, queued.at, running.at);
      ordered(queued.decoded, running.decoded, op.left);
      if (run === 2) ordered(running.decoded, calculatingBy, op.left);
      encoded = running.at;
      within?.(op.action, 'requests', op.sent);
      within?.(op.action, 'attempts', op.entered);
      within?.(op.action, 'evaluations', op.left);
      kind = 'current';
    } else kind = op.kind === 'write' ? 'receipt' : 'page';
    const sent = take(kind, op.id, op.receipt?.revision ?? op.revision);
    ordered(encoded, sent.at);
    encoded = sent.at;
    const message = trace.deliveries[index++];
    assert(message && message.kind === kind, 'delivery');
    ordered(op.left, sent.at, sent.decoded, message.at);
    if (action) ordered(message.at, action.end);
    acknowledged = message.at;
    if (message.kind === 'page') {
      assert(
        message.view === op.id &&
          message.revision === op.revision &&
          message.run === run &&
          message.sequence === 0,
        'page identity'
      );
      const distant = message.view === 5;
      assert.equal(message.cells, distant ? 1 : 13);
      assert.equal(message.bytes, distant ? 58 : 282);
      const ack = trace.deliveries[index++];
      assert(
        ack &&
          ack.kind === (message.view === 6 ? 'held' : 'ack') &&
          ack.view === message.view &&
          ack.sequence === 0 &&
          ack.run === run,
        'page credit'
      );
      ordered(message.at, ack.at);
      if (action) ordered(ack.at, action.end);
      acknowledged = ack.at;
      if (action?.kind === 'calculate.manual') {
        within?.(op.action, 'views', op.sent, op.entered, op.left);
        within?.(op.action, 'decoded-pages', sent.at, sent.decoded!, message.at);
        within?.(op.action, 'result-layouts', ack.at);
      } else if (message.view === 6) {
        within?.(op.action, 'held-pages', ack.at);
        if (core) ordered(ack.at, core.report.actions[6]!.start);
      } else if (action?.kind === 'keyboard.enter')
        within?.(op.action, 'accepted-layouts', op.sent);
    } else if (message.kind === 'receipt') {
      within?.(op.action, 'commands', op.sent);
      within?.(op.action, 'receipts', op.entered, op.left, sent.at, sent.decoded!, message.at);
      assert(
        message.request === op.id && message.revision === op.receipt?.revision,
        'receipt identity'
      );
    } else {
      within?.(op.action, 'replies', sent.at, sent.decoded!, message.at);
      assert(
        message.kind === 'current' && message.run === op.id && message.revision === op.revision,
        'result identity'
      );
    }
  }
  const rejected = trace.deliveries[index++];
  assert(
    rejected?.kind === 'rejected' &&
      rejected.view === 6 &&
      rejected.run === 2 &&
      rejected.sequence === 0,
    'wrong late page'
  );
  ordered(trace.deliveries[index - 2]!.at, rejected.at);
  within?.(5, 'rejected-pages', rejected.at);
  assert.equal(trace.deliveries.length, index);
  assert.equal(trace.frames.length, frame);
}

// The report parser owns the action schema. Apply an equally closed schema
// here so a new field cannot export a request identifier or a value.
function fields(value: object, names: string) {
  const keys = names.split(' ');
  assert(
    Object.keys(value).length === keys.length && keys.every((k) => Object.hasOwn(value, k)),
    'unexpected trace shape'
  );
}

function shape(trace: JoinedTrace) {
  fields(trace, 'operations frames deliveries cleanup retired loss');
  fields(
    trace.cleanup,
    'residents jobsCancelled unverifiedCleanups sessionsRetained retainedStorageBytes heldSlots'
  );
  for (const op of trace.operations) {
    fields(
      op,
      'kind action revision id sent op attempt entered left replyBytes result job queueIn queueOut waitMs done runMs worker runnerWaitMs began ended elapsedMs receipt'
    );
    if (op.receipt) fields(op.receipt, 'revision sequence write');
  }
  for (const f of trace.frames)
    fields(f, 'sequence kind id generation revision run page last at decoded');
  for (const d of trace.deliveries) {
    if (d.kind === 'page') fields(d, 'kind view revision run sequence cells bytes at');
    else if (d.kind === 'current') fields(d, 'kind run revision at');
    else if (d.kind === 'receipt') fields(d, 'kind request revision at');
    else fields(d, 'kind view run sequence at');
  }
}

export function checkWorkerTrace(
  trace: JoinedTrace,
  calculatingBy: number | null,
  core?: { report: ActionReport; within: ReturnType<typeof actions> }
) {
  shape(trace);
  supervisor(trace);
  delivery(trace, calculatingBy, core);
}

export function checkJoined(record: { report: ActionReport; trace: JoinedTrace }) {
  assert(checkReport(record.report).ok && record.report.complete, 'incomplete report');
  assert(Buffer.byteLength(JSON.stringify(record)) <= 64 * 1024, 'report page limit');
  const within = actions(record.report, record.trace);
  fields(record, 'report trace');
  checkWorkerTrace(record.trace, record.report.actions[3]!.nextInput, {
    report: record.report,
    within,
  });
}
