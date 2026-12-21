import { beforeAll, expect, test } from 'bun:test';
import { links } from './browser/links';
import { Trace } from './trace';
import { checkJoined } from './check';
import { runJoined } from './run';

let record: Awaited<ReturnType<typeof runJoined>>;
beforeAll(async () => {
  record = await runJoined('edge');
});

test('a detached delivery returns the first error through the awaited check', () => {
  const t = new Trace();
  let called = false;
  t.capture(() => {
    throw Error('wrong receipt');
  });
  t.capture(() => {
    called = true;
  });
  expect(called).toBe(false);
  expect(() => t.check()).toThrow('wrong receipt');
  expect(() => t.finish([], [])).toThrow('wrong receipt');
});

test('export only local action, attempt, generation and delivery ordinals', () => {
  const copy = JSON.parse(JSON.stringify(record));
  checkJoined(copy);
  const text = JSON.stringify(copy.trace);
  expect(text).not.toMatch(/Items|B2|D4|grant|token|principal|digest|https?:|requestId/);
  expect(copy.trace.operations).toHaveLength(13);
  expect(copy.trace.frames).toHaveLength(20);
});

test('the browser and core check the same message identities before accepting samples', () => {
  const { trace, report } = record;
  const span = (action: number, name: string) =>
    report.lifecycle.filter(
      (e) => e.span === report.work.find((w) => w.action === action && w.counter === name)!.span
    );
  const action = (n: number) => ({ start: report.actions[n]!.start, end: report.actions[n]!.end! });
  const pending = span(2, 'pending-layouts')[1]!.at;
  const observed = {
    warm: action(1),
    pending: { start: action(2).start, end: pending },
    stale: { start: pending, end: action(2).end },
    calculating: { start: action(3).start, end: report.actions[3]!.nextInput! },
    key: action(4),
    current: { start: action(4).end, end: action(3).end },
    newer: action(7),
    late: { start: span(5, 'rejected-pages')[0]!.at, end: action(5).end },
  };
  expect(links(trace, observed)).toHaveLength(8);
  const corrupt: ((t: typeof trace) => void)[] = [
    (t) => Object.assign(t.frames[9]!, { decoded: t.operations[5]!.left }),
    (t) => Object.assign(t.frames[10]!, { run: 1 }),
    (t) =>
      Object.assign(
        t.deliveries.find((d) => d.kind === 'page' && d.view === 6)!,
        { run: 3 }
      ),
    (t) =>
      Object.assign(
        t.deliveries.find((d) => d.kind === 'ack' && d.view === 8)!,
        { run: 2 }
      ),
    (t) => Object.assign(t.operations[11]!, { left: observed.late.end + 1 }),
    (t) => Object.assign(t.frames.at(-1)!, { decoded: null }),
    (t) =>
      Object.assign(t, {
        deliveries: t.deliveries.filter((d) => d.kind !== 'current' || d.run !== 2),
      }),
  ];
  for (const change of corrupt) {
    const t = structuredClone(trace);
    change(t);
    expect(() => links(t, observed)).toThrow();
    expect(() => checkJoined({ trace: t, report })).toThrow();
  }
});

test('a count-preserving fault cannot transfer work between actions or generations', () => {
  const { report, trace } = record;
  const fault = (change: object) => expect(() => checkJoined({ ...record, ...change })).toThrow();
  const ops = trace.operations;
  for (const change of [
    { action: 1 },
    { revision: 1 },
    { attempt: 0 },
    { job: ops[2]!.job },
    { result: ops[1]!.result },
    { waitMs: null },
    { waitMs: 4 },
    { queueIn: -1 },
    { entered: ops[5]!.left + 1 },
  ])
    fault({
      trace: { ...trace, operations: ops.map((o, i) => (i === 5 ? { ...o, ...change } : o)) },
    });
  fault({
    trace: {
      ...trace,
      operations: ops.map((o, i) => (i === 9 ? { ...o, receipt: ops[3]!.receipt } : o)),
    },
  });
  fault({ trace: { ...trace, retired: 0 } });
  fault({ trace: { ...trace, loss: 1 } });
  fault({
    trace: { ...trace, frames: trace.frames.map((f, i) => (i === 11 ? { ...f, id: 3 } : f)) },
  });
  fault({
    trace: {
      ...trace,
      frames: trace.frames.map((f, i) => (i === 11 ? { ...f, decoded: null } : f)),
    },
  });
  fault({
    trace: {
      ...trace,
      deliveries: trace.deliveries.map((d) => (d.kind === 'rejected' ? { ...d, run: 3 } : d)),
    },
  });
  fault({
    trace: {
      ...trace,
      deliveries: trace.deliveries.map((d) =>
        d.kind === 'page' && d.view === 6 ? { ...d, revision: 3 } : d
      ),
    },
  });
  for (const id of [3, 5, 7]) {
    fault({
      report: {
        ...report,
        actions: report.actions.map((a) => (a.id === id ? { ...a, contributors: [] } : a)),
      },
    });
  }
  for (const change of [{ causes: [] }, { durationMs: null }, { generation: 1 }, { action: 5 }]) {
    fault({
      report: {
        ...report,
        work: report.work.map((w) =>
          w.action === 3 && w.counter === 'decoded-pages' ? { ...w, ...change } : w
        ),
      },
    });
  }
  const hold = report.work.find((w) => w.counter === 'holds')!;
  const key = report.work.find((w) => w.counter === 'keys')!;
  const replace = (n: number | null) =>
    n === hold.span ? key.span : n === key.span ? hold.span : n;
  fault({
    report: {
      ...report,
      lifecycle: report.lifecycle.map((l) => ({ ...l, span: replace(l.span) })),
    },
  });
});

test('messages must keep their owner and occur within the matching work interval', () => {
  function reject(change: (copy: typeof record) => void) {
    const copy = structuredClone(record);
    change(copy);
    expect(() => checkJoined(copy)).toThrow();
  }
  for (const [name, changes] of [
    ['holds', { phase: 'notify' }],
    ['keys', { durationMs: record.report.actions[0]!.end! + 1 }],
    ['keys', { owner: 'layout' }],
    ['page-acks', { count: 8 }],
    ['reused', { count: 3 }],
    ['send-bytes', { count: 400 }],
    ['page-bytes', { count: 2032 }],
  ] as const) {
    reject(({ report }) =>
      Object.assign(
        report.work.find((w) => w.counter === name)!,
        changes
      )
    );
  }
  for (const changes of [
    { job: 5.5 },
    { op: 8.5 },
    { waitMs: 17, queueIn: record.trace.operations[5]!.queueIn - 17 },
    { runnerWaitMs: 17 },
    { elapsedMs: 0 },
    { left: record.trace.operations[5]!.entered },
  ]) {
    reject(({ trace }) => Object.assign(trace.operations[5]!, changes));
  }
  for (const changes of [
    { generation: 2 },
    { last: false },
    { revision: 3 },
    { page: 1 },
    { run: 3 },
  ]) {
    reject(({ trace }) =>
      Object.assign(
        trace.frames.find((f) => f.kind === 'page' && f.id === 6)!,
        changes
      )
    );
  }
  reject(({ trace }) => Object.assign(trace.operations[3]!.receipt!, { sequence: 999 }));
  for (const kind of ['held', 'current']) {
    reject(({ trace }) =>
      Object.assign(
        trace.deliveries.find((d) => d.kind === kind)!,
        { at: trace.deliveries.at(-1)!.at + 1 }
      )
    );
  }
  reject(({ trace }) => Object.assign(trace, { extra: 1 }));
  reject(({ trace }) => Object.assign(trace.operations[0]!, { extra: 1 }));
  reject(({ trace }) => Object.assign(trace.cleanup, { extra: 0 }));
  reject(({ trace }) => Object.assign(trace.operations[3]!, { replyBytes: 1 }));
  reject(({ trace }) => Object.assign(trace.frames[9]!, { decoded: trace.operations[5]!.left }));
  reject(({ trace, report }) => {
    const f = trace.frames.find((f) => f.kind === 'receipt')!;
    const start = report.actions[2]!.start;
    Object.assign(f, { at: start, decoded: start });
  });
  reject(({ trace, report }) =>
    Object.assign(
      trace.deliveries.find((d) => d.kind === 'held')!,
      { at: report.actions[6]!.start + 1 }
    )
  );
  for (const delta of [{ samples: 0 }, { viewport: null }, { capabilities: [] }, { warmup: 1 }]) {
    reject(({ report }) => Object.assign(report.run, delta));
  }
  reject(({ report }) =>
    Object.assign(
      report.work.find((w) => w.counter === 'keys')!,
      { read: 'more' }
    )
  );
  reject(({ report }) =>
    Object.assign(report, { lifecycle: [...report.lifecycle, ...report.lifecycle.slice(2, 4)] })
  );
  reject(({ report }) => Object.assign(report.actions[3]!, { nextInput: report.actions[4]!.end! }));
  reject(({ report }) => Object.assign(report, { cases: [] }));
  reject(({ report }) => Object.assign(report.cases[0]!, { checks: ['pending.layout'] }));
  reject(({ report }) => Object.assign(report.run.fixture, { digest: '0'.repeat(64) }));
  for (const key of Object.keys(record.trace.cleanup)) {
    reject(({ trace }) => Object.assign(trace.cleanup, { [key]: 1 }));
  }
});
