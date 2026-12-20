// The `workbook-opened` event through the generic supervisor sink, and the open checks of the
// reconciliation (`open-work.ts`). Synthetic inputs, manual clocks and the in-process fake
// executor only. Each refusal has a control that passes.

import { describe, expect, test } from 'bun:test';

import type { SupervisorEvent } from '../../packages/server/src/supervisor/telemetry.ts';
import {
  BYTES,
  KEY,
  input,
  open,
  settle,
  workbookHost,
} from '../../packages/server/src/supervisor/__tests__/workbook-host.ts';
import { FIXTURE_OPEN_WORK } from '../server-calculation/cases.ts';
import { exportRun, exportSpecs } from './declassify.ts';
import { OPEN_FRAME_BYTES, OPEN_WORK_KEYS, type OpenWorkKey } from './codes.ts';
import { openWorkAgrees } from './open-work.ts';
import { collect, createRecorder, type EventInput, type Recorder } from './recorder.ts';
import { reconcile } from './reconcile.ts';
import { supervisorSink } from './sinks.ts';
import { SECRET, testRecorder } from './test-support.ts';

type Work = Record<OpenWorkKey, number>;
const WORK: Readonly<Work> = FIXTURE_OPEN_WORK;
const opened = (work: unknown = { ...WORK }, extra: Record<string, unknown> = {}): unknown => ({
  kind: 'workbook-opened',
  atMs: 2,
  worker: 2,
  mode: 'new',
  work,
  ...extra,
});
const findings = (recorder: Recorder): string[] =>
  reconcile(collect(recorder)).findings.map((f) => f.code);

/** Writes one open block by hand: the open, then the counts of `keys` in that order. */
function block(
  recorder: Recorder,
  worker: number,
  work: Work,
  keys: readonly OpenWorkKey[] = OPEN_WORK_KEYS
): void {
  recorder.record({ author: 'supervisor', kind: 'workbook-open', code: 'restore', worker });
  for (const key of keys)
    recorder.record({
      author: 'supervisor',
      kind: 'open-work',
      code: key,
      worker,
      value: work[key],
    });
}

describe('the generic sink reads a workbook-opened event', () => {
  test('the review case: a worker-ready, then a valid open, are both readable', () => {
    // The recorder of the review case: one supervisor clock only.
    const recorder = createRecorder({ clocks: { supervisor: () => 1 } } as never);
    const sink = supervisorSink(recorder);
    sink.sink({ kind: 'worker-ready', atMs: 1, worker: 1 });
    expect(sink.stats()).toEqual({ events: 1, unreadable: 0, overflow: 0 });
    sink.sink(opened());
    expect(sink.stats()).toEqual({ events: 2, unreadable: 0, overflow: 0 });
    expect(recorder.stats().loss.refused).toBe(0);
  });

  test('one open record, then each count in key order, on the worker of the event', () => {
    const { recorder } = testRecorder();
    const sink = supervisorSink(recorder);
    sink.sink(opened({ ...WORK }, { worker: SECRET.workers[0] }));
    const trace = collect(recorder);
    expect(trace.events.map((e) => [e.kind, e.code, e.worker, e.value])).toEqual([
      ['workbook-open', 'new', 1, null],
      ...OPEN_WORK_KEYS.map((k) => ['open-work', k, 1, WORK[k]]),
    ]);
    const r = reconcile(trace);
    expect(r.findings).toEqual([]);
    expect(r.totals.opens).toBe(1);
    expect(JSON.stringify(trace)).not.toContain(String(SECRET.workers[0]));
  });

  test('each mode is readable, and the same counts give the same records', () => {
    for (const mode of ['new', 'restore', 'recover']) {
      const { recorder } = testRecorder();
      const sink = supervisorSink(recorder);
      sink.sink(opened({ ...WORK }, { mode }));
      expect(sink.stats().unreadable).toBe(0);
      expect(collect(recorder).events[0]!.code).toBe(mode);
    }
  });

  test('a malformed event is one unreadable record and leaks nothing', () => {
    const { [OPEN_WORK_KEYS[0]]: _dropped, ...missing } = WORK;
    const inherited = Object.create({ ...WORK }) as object;
    const hostile = new Proxy(
      { ...WORK },
      {
        ownKeys() {
          throw new Error(SECRET.text);
        },
      }
    );
    const getter = { ...WORK };
    Object.defineProperty(getter, 'cells', {
      enumerable: true,
      get() {
        throw new Error(SECRET.path);
      },
    });
    const bad: unknown[] = [
      opened(missing),
      opened({ ...WORK, [SECRET.text]: 1 }),
      opened({ ...WORK, cells: 1.5 }),
      opened({ ...WORK, cells: -1 }),
      opened({ ...WORK, cells: '13' }),
      opened({ ...WORK, cells: Number.MAX_SAFE_INTEGER + 1 }),
      opened({ ...WORK, cells: null }),
      opened([...OPEN_WORK_KEYS]),
      opened(inherited),
      opened(hostile),
      opened(getter),
      opened(null),
      opened({ ...WORK }, { mode: SECRET.text }),
      opened({ ...WORK }, { mode: 'resident' }),
      opened({ ...WORK }, { worker: 0 }),
      opened({ ...WORK }, { worker: String(SECRET.workers[1]) }),
      opened({ ...WORK }, { worker: undefined }),
    ];
    const { recorder } = testRecorder();
    const sink = supervisorSink<unknown>(recorder);
    for (const e of bad) expect(() => sink.sink(e)).not.toThrow();
    expect(sink.stats()).toEqual({ events: 0, unreadable: bad.length, overflow: 0 });
    // Each event is exactly one refused record: no partial block.
    expect(recorder.stats().loss.refused).toBe(bad.length);
    expect(recorder.stats().kept).toBe(0);
    const out = JSON.stringify([collect(recorder), sink.stats()]);
    for (const secret of [SECRET.text, SECRET.path, String(SECRET.workers[1])])
      expect(out).not.toContain(secret);
    // Control: the same sink still reads a valid event.
    sink.sink(opened());
    expect(sink.stats()).toEqual({ events: 1, unreadable: bad.length, overflow: 0 });
  });

  test('an extra field outside the work never reaches a record', () => {
    const { recorder } = testRecorder();
    const sink = supervisorSink<unknown>(recorder);
    sink.sink(opened({ ...WORK }, { path: SECRET.path, payload: SECRET.text }));
    expect(sink.stats().unreadable).toBe(0);
    const out = JSON.stringify(collect(recorder));
    expect(out).not.toContain(SECRET.path);
    expect(out).not.toContain(SECRET.text);
  });
});

describe('the reconciliation checks the open counts', () => {
  test('the fixture counts agree, and each broken relation is a mismatch', () => {
    expect(WORK.temporaryBytes).toBe(
      OPEN_FRAME_BYTES + WORK.compressedBytes + WORK.expandedBytes + WORK.peakXmlDecodeBytes
    );
    expect(openWorkAgrees(WORK)).toBe(true);
    const broken: Partial<Work>[] = [
      { temporaryBytes: WORK.temporaryBytes + 1 },
      { temporaryBytes: WORK.temporaryBytes - 1 },
      { compressedBytes: 0, temporaryBytes: WORK.temporaryBytes - WORK.compressedBytes },
      { xmlParts: 0 },
      { xmlParts: WORK.entries + 1 },
      { cells: WORK.parsedElements + 1 },
      { parsedElements: WORK.expandedBytes + 1, cells: 0, xmlParts: 1 },
      { peakXmlDecodeBytes: WORK.peakXmlDecodeBytes + 1, temporaryBytes: WORK.temporaryBytes + 1 },
      { peakXmlDecodeBytes: 0, temporaryBytes: WORK.temporaryBytes - WORK.peakXmlDecodeBytes },
      {
        peakXmlDecodeBytes: WORK.expandedBytes * 2 + 2,
        temporaryBytes: WORK.temporaryBytes - WORK.peakXmlDecodeBytes + WORK.expandedBytes * 2 + 2,
      },
    ];
    for (const change of broken) {
      const work = { ...WORK, ...change };
      expect({ change, agrees: openWorkAgrees(work) }).toEqual({ change, agrees: false });
      const { recorder } = testRecorder();
      block(recorder, 3, work);
      expect(findings(recorder)).toEqual(['open-work-mismatch']);
    }
    // Controls at each bound: equal values agree.
    const bounds: Partial<Work>[] = [
      { xmlParts: WORK.entries },
      { cells: WORK.parsedElements },
      { parsedElements: WORK.expandedBytes },
      {
        peakXmlDecodeBytes: WORK.expandedBytes * 2,
        temporaryBytes: WORK.temporaryBytes - WORK.peakXmlDecodeBytes + WORK.expandedBytes * 2,
      },
    ];
    for (const change of bounds) {
      const { recorder } = testRecorder();
      block(recorder, 3, { ...WORK, ...change });
      expect({ change, found: findings(recorder) }).toEqual({ change, found: [] });
    }
  });

  test('a missing, repeated, reordered, foreign or stray count is incomplete', () => {
    const keys = [...OPEN_WORK_KEYS];
    const cases: { name: string; write: (r: Recorder) => void }[] = [
      { name: 'missing last', write: (r) => block(r, 3, WORK, keys.slice(0, -1)) },
      { name: 'missing first', write: (r) => block(r, 3, WORK, keys.slice(1)) },
      { name: 'repeated', write: (r) => block(r, 3, WORK, [keys[0]!, ...keys]) },
      {
        name: 'reordered',
        write: (r) => block(r, 3, WORK, [keys[1]!, keys[0]!, ...keys.slice(2)]),
      },
      {
        name: 'another worker',
        write: (r) => {
          block(r, 3, WORK, keys.slice(0, 4));
          for (const key of keys.slice(4))
            r.record({
              author: 'supervisor',
              kind: 'open-work',
              code: key,
              worker: 4,
              value: WORK[key],
            });
        },
      },
      {
        name: 'interleaved',
        write: (r) => {
          block(r, 3, WORK, keys.slice(0, 4));
          r.record({ author: 'supervisor', kind: 'worker-ready', worker: 3 });
          for (const key of keys.slice(4))
            r.record({
              author: 'supervisor',
              kind: 'open-work',
              code: key,
              worker: 3,
              value: WORK[key],
            });
        },
      },
      {
        name: 'stray',
        write: (r) =>
          r.record({ author: 'supervisor', kind: 'open-work', code: 'cells', worker: 3, value: 1 }),
      },
    ];
    for (const c of cases) {
      const { recorder } = testRecorder();
      c.write(recorder);
      const found = findings(recorder);
      expect({ name: c.name, incomplete: found.includes('open-work-incomplete') }).toEqual({
        name: c.name,
        incomplete: true,
      });
      expect(reconcile(collect(recorder)).totals.opens).toBe(0);
    }
    // Control: two complete opens of two workers, one after the other.
    const { recorder } = testRecorder();
    block(recorder, 3, WORK);
    block(recorder, 4, WORK);
    const r = reconcile(collect(recorder));
    expect(r.findings).toEqual([]);
    expect(r.totals.opens).toBe(2);
  });

  test('a lost record inside a block is a gap, also when the counts stay in order', () => {
    const { recorder } = testRecorder();
    block(recorder, 3, WORK, OPEN_WORK_KEYS.slice(0, 4));
    recorder.record({ author: 'supervisor', kind: 'worker-ready', worker: 3 });
    for (const key of OPEN_WORK_KEYS.slice(4))
      recorder.record({
        author: 'supervisor',
        kind: 'open-work',
        code: key,
        worker: 3,
        value: WORK[key],
      });
    const full = collect(recorder);
    // The reader lost the middle record: the counts are in order, the sequence is not.
    const lost = { ...full, events: full.events.filter((e) => e.kind !== 'worker-ready') };
    const r = reconcile(lost);
    expect(r.findings.map((f) => f.code)).toContain('open-work-incomplete');
    expect(r.totals.opens).toBe(0);
    // A count names its worker, or the recorder refuses it.
    const counted = testRecorder().recorder;
    const refused = counted.record({
      author: 'supervisor',
      kind: 'open-work',
      code: 'cells',
      value: 1,
    });
    expect(refused).toEqual({ ok: false, reason: 'invalid', seq: null });
  });

  test('a dropped count leaves a gap: incomplete, never read as zero', () => {
    // Room for the open and three counts.
    const { recorder } = testRecorder({ maxEvents: 5 });
    const sink = supervisorSink(recorder);
    sink.sink(opened());
    expect(sink.stats().unreadable).toBe(0);
    const r = reconcile(collect(recorder));
    expect(r.findings.map((f) => f.code)).toEqual(['events-lost', 'open-work-incomplete']);
    expect(r.totals.opens).toBe(0);
  });

  test('an open record of another author proves no open', () => {
    for (const author of ['worker', 'residency'] as const) {
      const { recorder } = testRecorder();
      const write = (input: Omit<EventInput, 'author'>) => recorder.record({ ...input, author });
      write({ kind: 'workbook-open', code: 'new', worker: 3 });
      for (const key of OPEN_WORK_KEYS)
        write({ kind: 'open-work', code: key, worker: 3, value: WORK[key] });
      const r = reconcile(collect(recorder));
      expect(new Set(r.findings.map((f) => f.code))).toEqual(new Set(['open-work-mismatch']));
      expect(r.totals.opens).toBe(0);
    }
    // A foreign count inside a supervisor block breaks the block.
    const { recorder } = testRecorder();
    block(recorder, 3, WORK, OPEN_WORK_KEYS.slice(0, 2));
    recorder.record({
      author: 'worker',
      kind: 'open-work',
      code: OPEN_WORK_KEYS[2],
      worker: 3,
      value: 1,
    });
    expect(findings(recorder)).toEqual(['open-work-incomplete', 'open-work-mismatch']);
  });

  test('the export discloses the open count as a bounded number only', () => {
    const { recorder } = testRecorder();
    const sink = supervisorSink(recorder);
    sink.sink(opened());
    const trace = collect(recorder);
    const out = exportRun(exportSpecs(4), {
      reconciliation: reconcile(trace),
      loss: trace.loss,
      isolation: null,
      supervisor: null,
      sinks: sink.stats(),
    });
    expect(out.ok).toBe(true);
    if (!out.ok) return;
    const parsed = JSON.parse(out.json);
    expect(parsed.totals.opens).toBe(1);
    expect(out.json).not.toContain(String(WORK.expandedBytes));
  });
});

describe('the real supervisor open through the sink', () => {
  test('one new open reconciles complete with its counts', async () => {
    const { recorder } = testRecorder();
    const sink = supervisorSink<SupervisorEvent>(recorder);
    const events: SupervisorEvent[] = [];
    const { h } = workbookHost(
      {},
      undefined,
      {},
      {
        onEvent: (e: SupervisorEvent) => {
          events.push(e);
          sink.sink(e);
        },
      }
    );
    const result = await open(h, { ...KEY, input: input(BYTES) });
    expect(result.ok).toBe(true);
    await settle(h, h.supervisor.close());
    const raw = events.filter((e) => e.kind === 'workbook-opened');
    expect(raw).toHaveLength(1);
    expect(sink.stats()).toMatchObject({ unreadable: 0, overflow: 0 });
    const trace = collect(recorder);
    const counts = trace.events.filter((e) => e.kind === 'open-work');
    expect(counts.map((e) => e.code)).toEqual([...OPEN_WORK_KEYS]);
    const work = raw[0]!.kind === 'workbook-opened' ? raw[0]!.work : null;
    expect(counts.map((e) => e.value)).toEqual(OPEN_WORK_KEYS.map((k) => work![k]));
    const r = reconcile(trace);
    expect(r.findings).toEqual([]);
    expect(r.totals.opens).toBe(1);
  });
});
