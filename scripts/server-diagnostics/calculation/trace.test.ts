// The calculation trace: bounds, refusals, ordinals, pages and the decoded reply
// (`openspec/changes/server-workbook-calculation/diagnostics.md`, "Correlation without authority"
// and "Explain invalidation and memory"; task 8.3).
import { describe, expect, test } from 'bun:test';
import { encodeCalculationReply } from '../../../packages/server/src/workbook-wire/calculation-reply';
import { SECRET } from '../test-support.ts';
import {
  MIN_TRACE_PAGE_BYTES,
  TRACE_MARKER_BYTES,
  collectTrace,
  createCalculationTrace,
  type TraceInput,
} from './trace.ts';
import { RUN_FIELDS, TRACE_LIMITS } from './vocabulary.ts';

const counts = (fields: Record<string, number> = {}) =>
  Object.fromEntries(RUN_FIELDS.map((name) => [name, fields[name] ?? 0]));
const GENERATION = 'ab'.repeat(16);
const reply = (fields: Record<string, number> = {}) =>
  encodeCalculationReply({
    ok: true,
    revision: SECRET.jobs[0]!,
    resultSequence: 3,
    generation: GENERATION,
    writerToken: SECRET.workers[0]!,
    contentDigest: 'cd'.repeat(32),
    run: 'dirty',
    counts: counts({ current: 3, evaluations: 2, reused: 1, invalidated: 2, ...fields }),
    diagnostic: null,
  });
const request = (n: number): TraceInput => ({
  source: 'host',
  kind: 'request',
  code: 'reader',
  action: SECRET.attempts[n % 7]!,
  request: SECRET.handoffBase + n,
});

describe('calculation trace', () => {
  test('wire replies distinguish publications through writer recovery', () => {
    const trace = createCalculationTrace();
    const identities = [
      { writerToken: 9, revision: 1, resultSequence: 1 },
      { writerToken: 9, revision: 2, resultSequence: 2 },
      { writerToken: 9, revision: 2, resultSequence: 2 },
      { writerToken: 9, revision: 2, resultSequence: 3 },
      { writerToken: 10, revision: 2, resultSequence: 1 },
      { writerToken: 10, revision: 3, resultSequence: 1 },
      { writerToken: 10, revision: 3, resultSequence: 1 },
    ];
    for (const [i, id] of identities.entries()) {
      const identity = { generation: GENERATION, ...id };
      const bytes = encodeCalculationReply({
        ok: true,
        ...identity,
        contentDigest: 'cd'.repeat(32),
        run: 'dirty',
        counts: counts({ current: 1, evaluations: 1, passes: 1 }),
        diagnostic: null,
      });
      const reply = trace.reply(bytes, { request: i + 1 });
      expect(reply.ok).toBe(true);
      expect(
        trace.record({
          source: 'host',
          kind: 'publish',
          code: 'accepted',
          request: i + 1,
          revision: id.revision,
          generation: identity,
          causes: [reply.seq!],
        }).ok
      ).toBe(true);
    }
    const data = collectTrace(trace);
    expect(data.complete).toBe(true);
    expect(data.records.map((r) => r.generation)).toEqual([
      1, 1, 2, 2, 2, 2, 3, 3, 4, 4, 5, 5, 5, 5,
    ]);
    expect(JSON.stringify(data)).not.toContain(GENERATION);
    expect(JSON.stringify(data)).not.toContain('writerToken');
  });

  test('collection refuses the remainder after a page was acknowledged elsewhere', () => {
    const trace = createCalculationTrace();
    const first = trace.record(request(0));
    const page = trace.page();
    expect(trace.ack(page.token)).toBe(true);
    expect(trace.record({ ...request(1), causes: [first.seq!] }).ok).toBe(true);
    const rest = collectTrace(trace);
    expect(rest.records).toHaveLength(1);
    expect(rest.complete).toBe(false);
  });

  test('collection requires each acknowledgement', () => {
    const trace = createCalculationTrace();
    trace.record(request(1));
    expect(
      collectTrace({
        ...trace,
        ack(token) {
          trace.ack(token);
          return false;
        },
      }).complete
    ).toBe(false);
  });

  test('subjects become ordinals, and a page holds no raw identity, key or digest', () => {
    const trace = createCalculationTrace({ clock: () => 5 });
    const asked = trace.record(request(0));
    const prepared = trace.record({
      source: 'harness',
      kind: 'prepared',
      code: 'dirty',
      request: SECRET.handoffBase,
      revision: SECRET.jobs[0],
      counts: counts({ current: 3, evaluations: 2, reused: 1, invalidated: 2 }),
      causes: [asked.seq!],
    });
    const replied = trace.reply(reply(), {
      request: SECRET.handoffBase,
      causes: [prepared.seq!],
    });
    expect(replied).toEqual({ ok: true, seq: 2 });
    const page = collectTrace(trace);
    expect(page.complete).toBe(true);
    expect(
      page.records.map((r) => [r.kind, r.request, r.revision, r.generation, r.causes])
    ).toEqual([
      ['request', 1, null, null, []],
      ['prepared', 1, 1, null, [0]],
      ['reply', 1, 1, 1, [1]],
    ]);
    expect(page.records[2]!.counts).toEqual(page.records[1]!.counts);
    const text = JSON.stringify(page);
    for (const secret of [
      ...SECRET.jobs,
      ...SECRET.attempts,
      SECRET.workers[0]!,
      SECRET.handoffBase,
      GENERATION,
      'cdcd',
    ])
      expect(text).not.toContain(String(secret));
  });

  test('malformed inputs are refused and counted, and the refusal echoes nothing', () => {
    const trace = createCalculationTrace();
    const refused: unknown[] = [
      { ...request(0), kind: 'evaluate' },
      { ...request(0), source: 'reply' },
      { ...request(0), code: SECRET.text },
      { ...request(0), action: SECRET.text },
      { ...request(0), action: undefined },
      { ...request(0), counts: { invalidations: -1 } },
      { ...request(0), counts: { invalidations: 1, [SECRET.text]: 1 } },
      { ...request(0), causes: [0] },
      {
        source: 'harness',
        kind: 'prepared',
        code: 'dirty',
        request: 1,
        revision: 1,
        counts: counts({ evaluations: Number.MAX_SAFE_INTEGER }),
      },
      {
        source: 'harness',
        kind: 'publish',
        code: 'accepted',
        request: 1,
        revision: 1,
        generation: 'XYZ',
      },
      null,
    ];
    for (const input of refused) {
      const result = trace.record(input as TraceInput);
      expect(result).toEqual({ ok: false, reason: 'invalid', seq: null });
      expect(JSON.stringify(result)).not.toContain(SECRET.text);
    }
    expect(trace.reply(new Uint8Array(128), { request: 1 })).toEqual({
      ok: false,
      reason: 'invalid',
      seq: null,
    });
    expect(trace.stats()).toMatchObject({ kept: 0, next: 0 });
    expect(trace.stats().loss.refused).toBe(refused.length + 1);
    expect(collectTrace(trace).complete).toBe(false);
  });

  test('a new revision below a known one is refused, so revision ordinals keep edit order', () => {
    const trace = createCalculationTrace();
    const at = (revision: number) =>
      trace.record({ source: 'harness', kind: 'graph', code: 'patch', revision });
    expect(at(10).ok).toBe(true);
    expect(at(12).ok).toBe(true);
    expect(at(10).ok).toBe(true);
    expect(at(11)).toMatchObject({ ok: false, reason: 'invalid' });
    expect(collectTrace(trace).records.map((r) => r.revision)).toEqual([1, 2, 1]);
  });

  test('records past the capacity drop with a sequence number, and one slot stays reserved', () => {
    const trace = createCalculationTrace({ maxRecords: 4 });
    const results = [0, 1, 2, 3, 4].map((n) => trace.record(request(n)));
    expect(results.map((r) => r.ok)).toEqual([true, true, true, false, false]);
    expect(results[3]).toMatchObject({ reason: 'dropped', seq: 3 });
    const collected = collectTrace(trace);
    expect(collected.records).toHaveLength(3);
    expect(collected.loss.records).toBe(2);
    expect(collected.next).toBe(5);
    expect(collected.complete).toBe(false);
  });

  test('retained bytes stay below the byte bound less the marker reserve', () => {
    const maxBytes = TRACE_MARKER_BYTES + MIN_TRACE_PAGE_BYTES;
    const trace = createCalculationTrace({ maxBytes });
    let n = 0;
    while (trace.record(request(n)).ok) n += 1;
    expect(n).toBeGreaterThan(10);
    expect(trace.stats().peakRetainedBytes).toBeLessThanOrEqual(maxBytes - TRACE_MARKER_BYTES);
    expect(trace.stats().loss.records).toBe(1);
  });

  test('causes past the link limit keep the newest and mark the evidence incomplete', () => {
    const trace = createCalculationTrace();
    const seqs = Array.from(
      { length: TRACE_LIMITS.links + 2 },
      (_, n) => trace.record(request(n)).seq!
    );
    const joined = trace.record({ ...request(99), causes: seqs });
    expect(joined.ok).toBe(true);
    const collected = collectTrace(trace);
    const last = collected.records.at(-1)!;
    expect(last.causes).toEqual(seqs.slice(2));
    expect(last.unlinked).toBe(2);
    expect(collected.loss.unlinked).toBe(1);
    expect(collected.complete).toBe(false);
  });

  test('a page fits its bound, repeats until acknowledged, and a token acknowledges once', () => {
    const trace = createCalculationTrace();
    for (let n = 0; n < 200; n += 1) trace.record(request(n));
    const page = trace.page(MIN_TRACE_PAGE_BYTES);
    expect(JSON.stringify(page).length).toBeLessThanOrEqual(MIN_TRACE_PAGE_BYTES);
    expect(trace.page(MIN_TRACE_PAGE_BYTES)).toBe(page);
    expect(trace.ack(page.token)).toBe(true);
    expect(trace.ack(page.token)).toBe(false);
    expect(trace.page().records[0]!.seq).toBe(page.records.length);
    expect(() => trace.page(MIN_TRACE_PAGE_BYTES - 1)).toThrow();
    expect(() => trace.page(TRACE_LIMITS.pageBytes + 1)).toThrow();
  });

  test('an unavailable clock reading is kept as null and counted', () => {
    const readings = [3, 2, Number.NaN, 4];
    const trace = createCalculationTrace({ clock: () => readings.shift()! });
    for (let n = 0; n < 4; n += 1) trace.record(request(n));
    const collected = collectTrace(trace);
    expect(collected.records.map((r) => r.at)).toEqual([3, null, null, 4]);
    expect(collected.loss.unclocked).toBe(2);
  });

  test('a decoded failure is recorded with its code, and close refuses later records', () => {
    const trace = createCalculationTrace();
    const failure = encodeCalculationReply({
      ok: false,
      code: 'work-limit',
      revision: 4,
      resultSequence: 0,
      writerToken: 2,
      contentDigest: 'ef'.repeat(32),
    });
    expect(trace.reply(failure, { request: 9 }).ok).toBe(true);
    expect(collectTrace(trace).records[0]).toMatchObject({
      kind: 'reply-failure',
      code: 'work-limit',
    });
    trace.close();
    expect(trace.record(request(1))).toEqual({ ok: false, reason: 'closed', seq: null });
    expect(trace.stats()).toMatchObject({ closed: true, retainedRecords: 0, generations: 0 });
  });
});
