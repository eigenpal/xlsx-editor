import { describe, expect, test } from 'bun:test';

import {
  DIAGNOSTIC_LIMITS,
  EVENT_KINDS,
  KIND_CODES,
  KIND_REQUIRES,
  KIND_VALUE,
} from './catalog.ts';
import { createRunNamespace } from './namespace.ts';
import { driveScenario, manualClocks } from './oracle.ts';
import {
  collect,
  createRecorder,
  MARKER_RESERVE_BYTES,
  MIN_PAGE_BYTES,
  pageBytes,
  type DiagnosticEvent,
  type EventInput,
} from './recorder.ts';
import { reconcile } from './reconcile.ts';
import { standardScenario, testRecorder } from './test-support.ts';

/** Runs a full garbage collection between short pauses, so weak references can clear. */
async function collectGarbage(): Promise<void> {
  for (let i = 0; i < 4; i += 1) {
    await new Promise((r) => setTimeout(r, 5));
    Bun.gc(true);
  }
}

const send = (handoff: number): EventInput => ({
  author: 'supervisor',
  kind: 'send',
  handoff,
  value: 10,
});

/** The widest record that the contract allows: the largest numbers and every link. */
function widestInput(seqBase: number): EventInput {
  return {
    author: 'transport',
    kind: 'coalesce',
    code: 'exact',
    job: Number.MAX_SAFE_INTEGER,
    attempt: Number.MAX_SAFE_INTEGER - 1,
    worker: Number.MAX_SAFE_INTEGER - 2,
    handoff: Number.MAX_SAFE_INTEGER - 3,
    related: Number.MAX_SAFE_INTEGER - 4,
    value: DIAGNOSTIC_LIMITS.links,
    causes: Array.from({ length: DIAGNOSTIC_LIMITS.links }, (_, i) => seqBase + i),
    members: Array.from(
      { length: DIAGNOSTIC_LIMITS.links },
      (_, i) => Number.MAX_SAFE_INTEGER - 10 - i
    ),
  };
}

describe('recorder bounds', () => {
  test('keeps the design limits by default and reserves one slot for the marker', () => {
    const { recorder } = testRecorder({ maxEvents: 5 });
    const results = Array.from({ length: 6 }, (_, i) => recorder.record(send(i + 1)));
    expect(results.map((r) => r.ok)).toEqual([true, true, true, true, false, false]);
    expect(results[4]).toEqual({ ok: false, reason: 'dropped-events', seq: 4 });
    const stats = recorder.stats();
    expect(stats.retainedEvents).toBe(4);
    expect(stats.loss.events).toBe(2);
    expect(stats.loss.bytes).toBeGreaterThan(0);
    // Dropped records take sequence numbers, so a reader sees the gap.
    expect(stats.next).toBe(6);
  });

  test('drops on bytes before events, and charges exactly the serialized bytes and links', () => {
    const maxBytes = MARKER_RESERVE_BYTES + MIN_PAGE_BYTES;
    const { recorder } = testRecorder({ maxBytes });
    let kept: DiagnosticEvent[] = [];
    for (let i = 0; i < 100; i += 1) {
      const r = recorder.record({ ...send(i + 1), causes: i > 0 ? [i - 1] : [] });
      if (!r.ok) {
        expect(r.reason).toBe('dropped-bytes');
        break;
      }
    }
    const stats = recorder.stats();
    expect(stats.loss.events).toBe(1);
    expect(stats.retainedBytes).toBeLessThanOrEqual(maxBytes - MARKER_RESERVE_BYTES);
    kept = [...recorder.readPage().events];
    expect(kept.length).toBe(stats.kept);
    expect(stats.chargedBytes).toBe(kept.reduce((s, e) => s + JSON.stringify(e).length, 0));
    expect(stats.links).toBe(kept.reduce((s, e) => s + e.causes.length + e.members.length, 0));
  });

  test('a record of the widest shape fits a minimum page, and the event cap binds before 1 MiB', () => {
    const { recorder } = testRecorder();
    for (let i = 0; i < DIAGNOSTIC_LIMITS.links; i += 1) recorder.record(send(i + 1));
    const r = recorder.record(widestInput(0));
    expect(r.ok).toBe(true);
    const page = recorder.readPage(MIN_PAGE_BYTES);
    const widest = page.events.at(-1)!;
    const bytes = JSON.stringify(widest).length;
    expect(bytes).toBeLessThan(MIN_PAGE_BYTES / 4);
    // A full recorder of the widest records stays within the byte limit, so 4,096 records come
    // first; with the page envelope it always fits one page.
    expect(bytes * DIAGNOSTIC_LIMITS.events).toBeLessThanOrEqual(
      DIAGNOSTIC_LIMITS.bytes - MARKER_RESERVE_BYTES
    );
  });

  test('pages stay within 64 KiB, and every record arrives once in order', () => {
    const { recorder } = testRecorder();
    for (let i = 0; i < 2000; i += 1) recorder.record(send(i + 1));
    const seen: number[] = [];
    for (;;) {
      const page = recorder.readPage();
      expect(pageBytes(page)).toBeLessThanOrEqual(DIAGNOSTIC_LIMITS.pageBytes);
      if (page.events.length === 0) break;
      seen.push(...page.events.map((e) => e.seq));
      expect(recorder.ack(page.token)).toEqual({ ok: true });
    }
    expect(seen).toEqual(Array.from({ length: 2000 }, (_, i) => i));
  });

  test('refuses a limit option outside the design limits', () => {
    const clocks = manualClocks().clocks;
    expect(() => createRecorder({ clocks, maxEvents: DIAGNOSTIC_LIMITS.events + 1 })).toThrow();
    expect(() => createRecorder({ clocks, maxBytes: Number.NaN })).toThrow();
    expect(() => createRecorder({ clocks, maxBytes: 100 })).toThrow();
  });
});

describe('a blocked reader', () => {
  test('never delays the recorder or enforcement, and the loss stays visible', () => {
    // An enforcement double: it decides from its own counters, records each decision, and must
    // reach the same decisions whether or not anyone reads the recorder.
    const run = (read: boolean): { decisions: string[]; lost: number; kept: number } => {
      const { recorder, clocks } = testRecorder({ maxEvents: 64 });
      const decisions: string[] = [];
      let cpu = 0;
      for (let tick = 1; tick <= 500; tick += 1) {
        clocks.advance('supervisor', 10);
        cpu += 997;
        recorder.record({ author: 'isolation', kind: 'cpu', job: 1, attempt: 1, value: cpu });
        if (cpu > 300_000 && !decisions.includes('kill')) {
          decisions.push('kill');
          recorder.record({ author: 'isolation', kind: 'kill', code: 'cpu-budget', worker: 1 });
          recorder.record({ author: 'isolation', kind: 'exit', code: 'cpu-budget', worker: 1 });
          decisions.push('cleanup');
          recorder.record({ author: 'isolation', kind: 'cleanup', code: 'verified', worker: 1 });
        }
        if (read && tick % 16 === 0) {
          const page = recorder.readPage();
          recorder.ack(page.token);
        }
      }
      const stats = recorder.stats();
      return { decisions, lost: stats.loss.events, kept: stats.kept };
    };
    const reading = run(true);
    const blocked = run(false);
    expect(blocked.decisions).toEqual(reading.decisions);
    expect(blocked.decisions).toEqual(['kill', 'cleanup']);
    expect(reading.lost).toBe(0);
    expect(blocked.lost).toBe(503 - 63);
    expect(blocked.kept).toBe(63);
  });

  test('an unacknowledged page repeats, a token acknowledges once, and a resumed reader sees the loss', () => {
    const { recorder } = testRecorder({ maxEvents: 4 });
    for (let i = 0; i < 3; i += 1) recorder.record(send(i + 1));
    const first = recorder.readPage();
    expect(recorder.readPage()).toBe(first);
    // The reader stalls: new records drop.
    expect(recorder.record(send(10)).ok).toBe(false);
    expect(recorder.ack(first.token + 1)).toEqual({ ok: false, reason: 'stale-token' });
    expect(recorder.ack(first.token)).toEqual({ ok: true });
    expect(recorder.ack(first.token)).toEqual({ ok: false, reason: 'stale-token' });
    expect(recorder.record(send(11)).ok).toBe(true);
    const next = recorder.readPage();
    expect(next.complete).toBe(false);
    expect(next.loss.events).toBe(1);
    expect(next.events.map((e) => e.seq)).toEqual([4]);
  });

  test('collect after a stalled reader returns every retained record and the current loss', () => {
    const { recorder } = testRecorder({ maxEvents: 4 });
    // A reader takes an empty page before any record and never acknowledges it.
    const stale = recorder.readPage();
    expect(stale.events).toEqual([]);
    for (let i = 0; i < 6; i += 1) recorder.record(send(i + 1));
    const trace = collect(recorder);
    // The stale empty page neither ends the collection nor supplies its zero loss marker.
    expect(trace.events.map((e) => e.seq)).toEqual([0, 1, 2]);
    expect(trace.loss.events).toBe(3);
    expect(trace.next).toBe(6);
    expect(reconcile(trace).findings.map((f) => f.code)).toEqual([
      'events-lost',
      'unpaired-send',
      'unpaired-send',
      'unpaired-send',
    ]);
  });

  test('a lost record shows as a sequence gap and incomplete evidence', () => {
    const { recorder, clocks } = testRecorder({ maxEvents: 40 });
    driveScenario(standardScenario(), recorder, clocks);
    const result = reconcile(collect(recorder));
    expect(result.complete).toBe(false);
    expect(result.findings.map((f) => f.code)).toContain('events-lost');
  });
});

describe('clocks and authors', () => {
  test('reads the clock of the author and keeps a regressed reading unavailable', () => {
    const clocks = manualClocks();
    const recorder = createRecorder({ clocks: clocks.clocks });
    clocks.advance('worker', 50);
    clocks.advance('supervisor', 7);
    recorder.record({ author: 'worker', kind: 'phase', code: 'loaded', job: 1, attempt: 1 });
    recorder.record({ author: 'admission', kind: 'admit', job: 1, attempt: 1 });
    clocks.advance('supervisor', -3);
    recorder.record({ author: 'isolation', kind: 'kill', code: 'closed', worker: 1 });
    const events = recorder.readPage().events;
    expect(events.map((e) => [e.clock, e.at])).toEqual([
      ['worker', 50],
      ['supervisor', 7],
      ['supervisor', null],
    ]);
    expect(recorder.stats().loss.unclocked).toBe(1);
  });

  test('a clock that throws or returns a non-number gives an unavailable time, never a throw', () => {
    const clocks = {
      ...manualClocks().clocks,
      harness: () => {
        throw new Error('zq-secret');
      },
    };
    const recorder = createRecorder({ clocks: { ...clocks, client: () => Number.NaN } });
    expect(recorder.record({ author: 'harness', kind: 'admit', job: 1, attempt: 1 }).ok).toBe(true);
    expect(recorder.record({ author: 'client', kind: 'admit', job: 2, attempt: 1 }).ok).toBe(true);
    expect(recorder.readPage().events.map((e) => e.at)).toEqual([null, null]);
  });
});

describe('strict inputs', () => {
  test('refuses malformed inputs without a sequence number and without a throw', () => {
    const { recorder } = testRecorder();
    const bad: unknown[] = [
      null,
      { author: 'root', kind: 'admit', job: 1, attempt: 1 },
      { author: 'admission', kind: 'eval', job: 1 },
      { author: 'admission', kind: 'admit', job: 0, attempt: 1 },
      { author: 'admission', kind: 'admit', job: 1.5, attempt: 1 },
      { author: 'admission', kind: 'admit', job: '12', attempt: 1 },
      { author: 'admission', kind: 'admit', attempt: 1 },
      { author: 'admission', kind: 'refuse', code: 'zq-secret' },
      { author: 'admission', kind: 'admit', job: 1, attempt: 1, code: 'completed' },
      { author: 'isolation', kind: 'cpu', job: 1, attempt: 1, value: -1 },
      { author: 'isolation', kind: 'cpu', job: 1, attempt: 1 },
      { author: 'admission', kind: 'admit', job: 1, attempt: 1, value: 3 },
      { author: 'admission', kind: 'admit', job: 1, attempt: 1, causes: [0] },
      { author: 'transport', kind: 'coalesce', code: 'exact', job: 1, value: 2, members: [5] },
      { author: 'transport', kind: 'coalesce', code: 'contiguous', job: 1, value: 9, members: [5] },
      { author: 'transport', kind: 'coalesce', code: 'exact', job: 1, value: 2, members: [5, 5] },
      { author: 'admission', kind: 'admit', job: 1, attempt: 1, members: [5] },
    ];
    for (const input of bad) {
      const r = recorder.record(input as EventInput);
      expect(r).toEqual({ ok: false, reason: 'invalid', seq: null });
    }
    expect(recorder.stats().loss.refused).toBe(bad.length);
    expect(recorder.stats().next).toBe(0);
  });

  test('every kind accepts its own codes, value unit and required subjects', () => {
    const { recorder } = testRecorder();
    for (const kind of EVENT_KINDS) {
      const input: Record<string, unknown> = { author: 'supervisor', kind };
      for (const field of KIND_REQUIRES[kind]) input[field] = 3;
      if (KIND_CODES[kind].length > 0) input.code = KIND_CODES[kind][0];
      if (KIND_VALUE[kind] !== 'none') input.value = 1;
      if (kind === 'coalesce') input.members = [9];
      expect(recorder.record(input as unknown as EventInput).ok).toBe(true);
    }
  });

  test('a cause must name an earlier record, at most eight, without repeats', () => {
    const { recorder } = testRecorder();
    for (let i = 0; i < 9; i += 1) recorder.record(send(i + 1));
    const nine = Array.from({ length: 9 }, (_, i) => i);
    expect(recorder.record({ ...send(20), causes: nine }).ok).toBe(false);
    expect(recorder.record({ ...send(21), causes: [9] }).ok).toBe(false);
    expect(recorder.record({ ...send(22), causes: [3, 3] }).ok).toBe(false);
    const r = recorder.record({ ...send(23), causes: [5, 1] });
    expect(r.ok).toBe(true);
  });

  test('two identities of different kinds get unrelated ordinals, and a full namespace refuses', () => {
    const namespace = createRunNamespace({ capacity: 2 });
    const { recorder } = testRecorder({ namespace });
    recorder.record({ author: 'isolation', kind: 'start', job: 500, attempt: 500, worker: 500 });
    recorder.record({ author: 'isolation', kind: 'start', job: 600, attempt: 600, worker: 500 });
    const full = recorder.record({
      author: 'isolation',
      kind: 'start',
      job: 700,
      attempt: 1,
      worker: 2,
    });
    expect(full).toEqual({ ok: false, reason: 'namespace-full', seq: null });
    const events = recorder.readPage().events;
    expect(events.map((e) => [e.job, e.attempt, e.worker])).toEqual([
      [1, 1, 1],
      [2, 2, 1],
    ]);
    expect(recorder.stats().namespace.refusedFull).toBe(1);
    const collected = collect(recorder);
    expect(reconcile({ ...collected, events }).findings.map((f) => f.code)).toContain(
      'namespace-full'
    );
  });
});

describe('release', () => {
  test('close releases every record and later records refuse', () => {
    const { recorder } = testRecorder();
    for (let i = 0; i < 10; i += 1) recorder.record(send(i + 1));
    recorder.close();
    expect(recorder.stats().retainedBytes).toBe(0);
    expect(recorder.stats().retainedEvents).toBe(0);
    expect(recorder.record(send(99))).toEqual({ ok: false, reason: 'closed', seq: null });
    expect(recorder.stats().afterClose).toBe(1);
  });

  test('each acknowledgement releases its records at once, not at a later compaction', async () => {
    const { recorder } = testRecorder({ maxEvents: 2, maxBytes: 5000 });
    const refs: WeakRef<DiagnosticEvent>[] = [];
    for (let i = 0; i < 64; i += 1) {
      expect(recorder.record({ author: 'supervisor', kind: 'reclaim', value: 1 }).ok).toBe(true);
      const page = recorder.readPage();
      refs.push(new WeakRef(page.events[0]!));
      expect(recorder.ack(page.token).ok).toBe(true);
      // The charge leaves with the record.
      expect(recorder.stats()).toMatchObject({ retainedEvents: 0, retainedBytes: 0 });
    }
    await collectGarbage();
    expect(refs.filter((r) => r.deref() !== undefined)).toHaveLength(0);
    recorder.close();
  });

  test('a partial read past the compaction point releases the read records and keeps the rest', async () => {
    const { recorder } = testRecorder();
    for (let i = 0; i < 1500; i += 1) recorder.record(send(i + 1));
    const total = recorder.stats().retainedBytes;
    const refs: WeakRef<DiagnosticEvent>[] = [];
    let read = 0;
    // Read until more than 1,024 records are acknowledged, with records still retained.
    while (read <= 1024) {
      const page = recorder.readPage();
      for (const e of page.events) refs.push(new WeakRef(e));
      read += page.events.length;
      expect(recorder.ack(page.token).ok).toBe(true);
    }
    expect(read).toBeLessThan(1500);
    const kept = recorder.stats();
    expect(kept.retainedEvents).toBe(1500 - read);
    expect(kept.retainedBytes).toBeGreaterThan(0);
    expect(kept.retainedBytes).toBeLessThan(total);
    await collectGarbage();
    expect(refs.filter((r) => r.deref() !== undefined)).toHaveLength(0);
    // The rest arrives once, in order, after the acknowledged records.
    const rest = collect(recorder).events;
    expect(rest.map((e) => e.seq)).toEqual(Array.from({ length: 1500 - read }, (_, i) => read + i));
    expect(recorder.stats()).toMatchObject({ retainedEvents: 0, retainedBytes: 0 });
  });

  test('acknowledged pages release their bytes', () => {
    const { recorder } = testRecorder();
    for (let i = 0; i < 1500; i += 1) recorder.record(send(i + 1));
    const peak = recorder.stats().retainedBytes;
    collect(recorder);
    const stats = recorder.stats();
    expect(stats.retainedBytes).toBe(0);
    expect(stats.peakRetainedBytes).toBe(peak);
    expect(stats.chargedBytes).toBe(peak);
  });
});
