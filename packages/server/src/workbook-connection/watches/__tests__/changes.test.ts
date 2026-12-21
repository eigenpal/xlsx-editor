/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Changes and order of the watch hub: invalidations that reach a watch or not, results, delayed
// replies, retries, facade refusals, restarts, and the order of channel, run and revision.
import { describe, expect, test } from 'bun:test';
import type { WatchHostMessage, WatchPageMessage } from '../types';
import { A1_C3, ackAll, delivered, flush, num, pages, setup, watch } from './watch-harness';

const B2 = { sheet: 'Items', range: { top: 1, left: 1, bottom: 1, right: 1 } };
const NOTES = { sheet: 'Notes', range: { top: 0, left: 0, bottom: 9, right: 9 } };

/** The kinds of the messages sent after `from`. */
const kinds = (sent: readonly WatchHostMessage[], from = 0) => sent.slice(from).map((m) => m.kind);

/** Every delivery of every watch: versions rise, revisions and runs never fall, sequences run. */
function checkOrder(sent: readonly WatchHostMessage[]): void {
  const byWatch = new Map<number, WatchPageMessage[]>();
  for (const p of sent)
    if (p.kind === 'watch-page') byWatch.set(p.watchId, [...(byWatch.get(p.watchId) ?? []), p]);
  for (const list of byWatch.values()) {
    for (let i = 1; i < list.length; i += 1) {
      const a = list[i - 1]!;
      const b = list[i]!;
      expect(b.version).toBeGreaterThanOrEqual(a.version);
      expect(b.revision).toBeGreaterThanOrEqual(a.revision);
      expect(b.runId).toBeGreaterThanOrEqual(a.runId);
      if (b.version === a.version) {
        expect(b.sequence).toBe(a.sequence + 1);
        expect(b.revision).toBe(a.revision);
        expect(b.runId).toBe(a.runId);
        expect(a.last).toBe(false);
      } else expect(b.sequence).toBe(0);
    }
  }
}

describe('invalidations', () => {
  test('one that reaches the watch marks it stale at once, then delivers it again', async () => {
    const s = setup();
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    const from = s.sent.length;
    s.facade.revision = 2;
    s.facade.sheets.set(0, [num(0, 0, 1), num(1, 1, 40)]);
    s.hub.invalidate(2, { scope: 'ranges', ranges: [B2] });
    expect(s.sent.slice(from)).toEqual([
      { kind: 'watch-stale', channel: 1, watchId: 1, version: 1, revision: 2 },
    ]);
    await ackAll(s);
    expect(pages(s.sent, 1).at(-1)).toMatchObject({ version: 2, revision: 2, last: true });
    expect(delivered(s.sent, 1)).toEqual(['0,0=1/stored', '1,1=40/stored']);
    checkOrder(s.sent);
  });

  test('one that does not reach the watch sends and reads nothing', async () => {
    const s = setup();
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    const from = s.sent.length;
    const reads = s.facade.queries.length;
    s.facade.revision = 2;
    s.hub.invalidate(2, { scope: 'ranges', ranges: [NOTES] });
    s.facade.revision = 3;
    s.hub.invalidate(3, {
      scope: 'ranges',
      ranges: [{ sheet: 'Items', range: { top: 5, left: 0, bottom: 9, right: 9 } }],
    });
    await ackAll(s);
    expect(s.sent.length).toBe(from);
    expect(s.facade.queries.length).toBe(reads);
    // A later edit that reaches it reads at the latest revision.
    s.facade.revision = 4;
    s.hub.invalidate(4, { scope: 'ranges', ranges: [B2] });
    await ackAll(s);
    expect(s.facade.queries.at(-1)).toMatchObject({ revision: 4 });
    expect(pages(s.sent, 1).at(-1)).toMatchObject({ version: 2, revision: 4 });
  });

  test('a watch whose client holds no page yet gets no stale notice, only its first delivery', async () => {
    const s = setup();
    s.facade.hold = true;
    s.hub.receive(watch(1, A1_C3));
    s.hub.receive(watch(2, A1_C3));
    await flush();
    s.facade.revision = 2;
    s.hub.invalidate(2, { scope: 'workbook' });
    s.facade.hold = false;
    s.facade.release();
    await ackAll(s);
    // Watch 1 was reading and watch 2 waited: neither had sent a page.
    expect(s.sent.some((m) => m.kind === 'watch-stale')).toBe(false);
    expect(pages(s.sent, 1).every((p) => p.version === 2 && p.revision === 2)).toBe(true);
    expect(pages(s.sent, 2).every((p) => p.version === 1 && p.revision === 2)).toBe(true);
    // Once the client holds a page, the notice names the delivery that it holds.
    const held = pages(s.sent, 1).at(-1)!.version;
    s.facade.revision = 3;
    s.hub.invalidate(3, { scope: 'workbook' });
    expect(s.sent.filter((m) => m.kind === 'watch-stale')).toEqual([
      { kind: 'watch-stale', channel: 1, watchId: 1, version: held, revision: 3 },
      { kind: 'watch-stale', channel: 1, watchId: 2, version: 1, revision: 3 },
    ]);
  });

  test('the whole workbook, an unknown sheet, and an unreadable invalidation reach every watch', async () => {
    for (const invalidation of [
      { scope: 'workbook' as const },
      { scope: 'ranges' as const, ranges: [{ sheet: 'Gone', range: B2.range }] },
      { scope: 'other' } as never,
    ]) {
      const s = setup();
      s.hub.receive(watch(1, A1_C3));
      await ackAll(s);
      s.facade.revision = 2;
      s.hub.invalidate(2, invalidation);
      await ackAll(s);
      expect(kinds(s.sent)).toEqual(['watch-page', 'watch-stale', 'watch-page']);
    }
  });

  test('an older revision is late, and a delivery in progress restarts quietly on an unrelated edit', async () => {
    const cells = Array.from({ length: 4 }, (_, i) => num(0, i, i));
    const s = setup({ cells, limits: { pageCells: 1 } });
    s.hub.receive(watch(1, { top: 0, left: 0, bottom: 0, right: 3 }, { credit: 1 }));
    await s.hub.settled();
    expect(pages(s.sent, 1)).toHaveLength(1);
    s.facade.revision = 2;
    s.hub.invalidate(2, { scope: 'ranges', ranges: [NOTES] });
    const late = s.hub.counters().lateMessages;
    s.hub.invalidate(1, { scope: 'workbook' });
    expect(s.hub.counters().lateMessages).toBe(late + 1);
    await ackAll(s);
    // No stale notice: the values did not change; pages of two revisions never mix.
    expect(kinds(s.sent).includes('watch-stale')).toBe(false);
    const second = pages(s.sent, 1).filter((p) => p.version === 2);
    expect(second.map((p) => p.revision)).toEqual([2, 2, 2, 2]);
    expect(second.map((p) => p.sequence)).toEqual([0, 1, 2, 3]);
    checkOrder(s.sent);
  });
});

describe('results', () => {
  test('a published result delivers every watch again with its run', async () => {
    const s = setup({ cells: [num(0, 0, 1), { ...num(1, 1, 5), formula: true }] });
    s.hub.receive(watch(1, A1_C3));
    s.hub.receive(watch(2, { top: 1, left: 1, bottom: 1, right: 1 }));
    await ackAll(s);
    s.facade.generation = 1;
    s.facade.writerToken = 77;
    s.facade.sheets.set(0, [num(0, 0, 1), { ...num(1, 1, 6), formula: true, origin: 'proven' }]);
    s.hub.result({ revision: 1, generation: 1, writerToken: 77 });
    await ackAll(s);
    expect(delivered(s.sent, 2)).toEqual(['1,1=6/current']);
    expect(pages(s.sent, 1).at(-1)).toMatchObject({ version: 2, runId: 1 });
    // The writer token reaches the facade query, never the client.
    expect(s.facade.queries.at(-1)).toMatchObject({ generation: 1, writerToken: 77 });
    expect(JSON.stringify(s.sent)).not.toContain('77');
    checkOrder(s.sent);
  });

  test('an older or repeated result is late; a result of a later revision is an edit too', async () => {
    const s = setup();
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    s.facade.generation = 2;
    s.facade.writerToken = 5;
    s.hub.result({ revision: 1, generation: 2, writerToken: 5 });
    await ackAll(s);
    const from = s.sent.length;
    const { lateMessages: late, duplicates } = s.hub.counters();
    // A repeat does no work; a lower generation, or an older writer token, is older.
    s.hub.result({ revision: 1, generation: 2, writerToken: 5 });
    s.hub.result({ revision: 1, generation: 1, writerToken: 5 });
    s.hub.result({ revision: 1, generation: 9, writerToken: 4 });
    expect(s.hub.counters()).toMatchObject({
      lateMessages: late + 2,
      duplicates: duplicates + 1,
    });
    await ackAll(s);
    expect(s.sent.length).toBe(from);
    s.facade.revision = 3;
    s.facade.generation = 1;
    s.facade.writerToken = 6;
    s.hub.result({ revision: 3, generation: 1, writerToken: 6 });
    await ackAll(s);
    expect(kinds(s.sent, from)).toEqual(['watch-stale', 'watch-page']);
    // Each new result is a new run, also when a later revision restarts the generations.
    expect(pages(s.sent, 1).at(-1)).toMatchObject({ revision: 3, runId: 2 });
    s.hub.result({ revision: 3, generation: 1 });
    expect(s.hub.counters().faults).toBe(1);
  });

  test('a newer writer token wins over a higher generation of an older one', async () => {
    const s = setup();
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    s.facade.generation = 7;
    s.facade.writerToken = 5;
    s.hub.result({ revision: 1, generation: 7, writerToken: 5 });
    await ackAll(s);
    s.facade.generation = 1;
    s.facade.writerToken = 6;
    s.hub.result({ revision: 1, generation: 1, writerToken: 6 });
    await ackAll(s);
    expect(pages(s.sent, 1).map((p) => p.runId)).toEqual([0, 1, 2]);
    expect(s.facade.queries.at(-1)).toMatchObject({ generation: 1, writerToken: 6 });
  });

  test('a result that is gone marks every watch stale; it never returns', async () => {
    const s = setup();
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    s.facade.generation = 2;
    s.facade.writerToken = 5;
    s.hub.result({ revision: 1, generation: 2, writerToken: 5 });
    await ackAll(s);
    const from = s.sent.length;
    s.facade.generation = 0;
    s.facade.writerToken = undefined;
    s.hub.result({ revision: 1, generation: 0 });
    s.hub.result({ revision: 1, generation: 0 });
    await ackAll(s);
    expect(kinds(s.sent, from)).toEqual(['watch-stale', 'watch-page']);
    expect(pages(s.sent, 1).at(-1)).toMatchObject({ runId: 2, version: 3 });
    expect(s.facade.queries.at(-1)).toMatchObject({ generation: 0 });
    expect(s.facade.queries.at(-1)).not.toHaveProperty('writerToken');
    // The gone result, or an older one, does not come back.
    const late = s.hub.counters().lateMessages;
    s.hub.result({ revision: 1, generation: 2, writerToken: 5 });
    s.hub.result({ revision: 1, generation: 1, writerToken: 5 });
    expect(s.hub.counters().lateMessages).toBe(late + 2);
    expect(s.hub.counters().duplicates).toBe(1);
  });

  test('a read that meets a newer result generation delivers it', async () => {
    const s = setup();
    s.facade.generation = 4;
    s.facade.writerToken = 9;
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    expect(pages(s.sent, 1)).toMatchObject([{ version: 2, runId: 1, last: true }]);
    expect(s.facade.queries.map((q) => q.generation)).toEqual([0, 4]);
  });

  test('a read that meets a newer revision treats it as an edit of the whole workbook', async () => {
    const s = setup();
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    s.facade.revision = 5;
    // A report of the current revision is late; a resync reads, and meets revision 5.
    s.hub.invalidate(1, { scope: 'workbook' });
    expect(s.hub.counters().lateMessages).toBe(1);
    s.hub.receive({ kind: 'watch-resync', watchId: 1, version: 1 });
    await ackAll(s);
    expect(kinds(s.sent)).toEqual(['watch-page', 'watch-stale', 'watch-page']);
    expect(pages(s.sent, 1).at(-1)).toMatchObject({ revision: 5, version: 3 });
  });
});

describe('delayed replies, retries and refusals', () => {
  test('a reply that arrives after an edit is dropped: no stale publication', async () => {
    const s = setup();
    s.facade.hold = true;
    s.hub.receive(watch(1, A1_C3));
    await flush();
    expect(s.facade.held).toBe(1);
    // The edit lands while the read of revision 1 is on its way.
    s.facade.revision = 2;
    s.facade.sheets.set(0, [num(0, 0, 100)]);
    s.hub.invalidate(2, { scope: 'ranges', ranges: [B2] });
    s.facade.hold = false;
    s.facade.release();
    await ackAll(s);
    expect(s.hub.counters().dropped).toBe(1);
    expect(pages(s.sent, 1).every((p) => p.revision === 2)).toBe(true);
    expect(delivered(s.sent, 1)).toEqual(['0,0=100/stored']);
  });

  test('a reply that arrives after a result, a removal or a lost channel is dropped', async () => {
    for (const change of ['result', 'unwatch', 'down'] as const) {
      const s = setup();
      s.facade.hold = true;
      s.hub.receive(watch(1, A1_C3));
      await flush();
      if (change === 'result') {
        s.facade.generation = 1;
        s.facade.writerToken = 3;
        s.hub.result({ revision: 1, generation: 1, writerToken: 3 });
      } else if (change === 'unwatch') s.hub.receive({ kind: 'unwatch', watchId: 1 });
      else s.hub.channelDown();
      s.facade.hold = false;
      s.facade.release();
      await ackAll(s);
      expect(s.hub.counters().dropped).toBe(1);
      expect(pages(s.sent).every((p) => p.runId === (change === 'result' ? 1 : -1))).toBe(true);
    }
  });

  test('a transient failure is retried on the host timer from the same cursor', async () => {
    const s = setup();
    s.facade.failures.push('busy', 'capacity');
    s.hub.receive(watch(1, A1_C3));
    await s.hub.settled();
    expect(pages(s.sent, 1)).toHaveLength(0);
    s.scheduler.advance(100);
    await s.hub.settled();
    expect(pages(s.sent, 1)).toHaveLength(0);
    s.scheduler.advance(200);
    await s.hub.settled();
    expect(pages(s.sent, 1)).toMatchObject([{ version: 1, last: true }]);
    expect(s.hub.counters().readRetries).toBe(2);
    expect(s.facade.queries.map((q) => q.after)).toEqual([null, null, null]);
  });

  test('retries are bounded, then the watch is refused', async () => {
    const s = setup({ limits: { readRetries: 1, retryMs: 10 } });
    s.facade.failures.push('busy', 'busy');
    s.hub.receive(watch(1, A1_C3));
    await s.hub.settled();
    s.scheduler.advance(10);
    await s.hub.settled();
    expect(s.sent).toEqual([
      { kind: 'watch-refused', channel: 1, watchId: 1, code: 'unavailable' },
    ]);
    expect(s.scheduler.pending).toBe(0);
  });

  test('an uncertain session parks the watch until the next change', async () => {
    const s = setup();
    s.facade.failures.push('uncertain');
    s.hub.receive(watch(1, A1_C3));
    await s.hub.settled();
    expect(s.sent).toHaveLength(0);
    expect(s.hub.counters().parked).toBe(1);
    s.facade.revision = 2;
    s.hub.invalidate(2, { scope: 'ranges', ranges: [NOTES] });
    await ackAll(s);
    expect(pages(s.sent, 1)).toMatchObject([{ revision: 2, last: true }]);
  });

  test('facade refusals end the watch, the channel or the hub by their code', async () => {
    const cases: [string | object, string][] = [
      [{ ok: false, refusal: 'unknown-sheet', revision: 1 }, 'watch-refused:unknown-sheet'],
      [{ ok: false, refusal: 'page-too-small', revision: 1 }, 'watch-refused:too-large'],
      [{ ok: false, refusal: 'stale-cursor', revision: 1 }, 'watch-refused:unavailable'],
      // A generation that is not newer, or a revision that is not newer, is a fault.
      [
        { ok: false, refusal: 'stale-generation', revision: 1, generation: 0, writerToken: 5 },
        'watch-refused:unavailable',
      ],
      [{ ok: false, refusal: 'stale-revision', revision: 1 }, 'watch-refused:unavailable'],
      [{ ok: false, refusal: 'no-workbook', revision: 1 }, 'watch-closed:closed'],
      ['session-closed', 'watch-closed:closed'],
      ['operation-not-granted', 'watch-denied:unauthorized'],
      ['revoked', 'watch-denied:revoked'],
      ['expired', 'watch-denied:expired'],
      ['invalid-request', 'watch-refused:unavailable'],
    ];
    for (const [failure, want] of cases) {
      const s = setup();
      s.facade.failures.push(failure as never);
      s.hub.receive(watch(1, A1_C3));
      await s.hub.settled();
      const m = s.sent.at(-1)!;
      expect([failure, `${m.kind}:${'code' in m ? m.code : ''}`]).toEqual([failure, want]);
    }
  });

  test('a page that breaks its query is a fault: no cell of it is sent', async () => {
    const page = (extra: object) => ({
      ok: true,
      revision: 1,
      generation: 0,
      sheet: 0,
      sequence: 0,
      cells: [num(0, 0, 1)],
      next: null,
      ...extra,
    });
    for (const forged of [
      page({ revision: 2 }),
      page({ sheet: 1 }),
      page({ cells: [num(5, 5, 1)] }),
      page({ cells: [num(3, 0, 1)] }),
      page({ cells: [num(0, 3, 1)] }),
      page({ cells: [num(0, 1, 1), num(0, 0, 1)] }),
      page({ cells: [num(0, 0, 1), num(0, 0, 2)] }),
      page({ next: { revision: 9, generation: 0, sheet: 0 } }),
      { ok: true },
    ]) {
      const s = setup();
      s.facade.forged.push(forged as never);
      s.hub.receive(watch(1, A1_C3));
      await s.hub.settled();
      expect(s.sent).toEqual([
        { kind: 'watch-refused', channel: 1, watchId: 1, code: 'unavailable' },
      ]);
      expect(s.hub.counters().faults).toBe(1);
    }
  });

  test('a page of a result generation must carry its writer token', async () => {
    for (const writerToken of [77, 78]) {
      const s = setup();
      s.facade.generation = 1;
      s.facade.writerToken = 77;
      s.hub.result({ revision: 1, generation: 1, writerToken: 77 });
      s.facade.forged.push({
        ok: true,
        revision: 1,
        generation: 1,
        writerToken,
        sheet: 0,
        sequence: 0,
        cells: [num(0, 0, 1)],
        next: null,
      } as never);
      s.hub.receive(watch(1, A1_C3));
      await s.hub.settled();
      expect(s.hub.counters().faults).toBe(writerToken === 77 ? 0 : 1);
      expect(s.sent.at(-1)!.kind).toBe(writerToken === 77 ? 'watch-page' : 'watch-refused');
    }
  });

  test('a watch that restarts past the bound before a delivery completes is refused', async () => {
    const s = setup({ limits: { restarts: 2 } });
    s.facade.hold = true;
    s.hub.receive(watch(1, A1_C3));
    for (let revision = 2; revision <= 5; revision += 1) {
      await flush();
      s.facade.release();
      s.facade.revision = revision;
      s.hub.invalidate(revision, { scope: 'workbook' });
    }
    s.facade.hold = false;
    s.facade.release();
    await ackAll(s);
    expect(s.sent.at(-1)).toEqual({ kind: 'watch-refused', channel: 1, watchId: 1, code: 'busy' });
    expect(pages(s.sent, 1)).toHaveLength(0);
    expect(s.hub.counters().restarts).toBe(2);
  });
});

describe('order across many changes', () => {
  test('versions rise and revisions and runs never fall for every watch', async () => {
    const cells = Array.from({ length: 6 }, (_, i) => num(Math.floor(i / 3), i % 3, i));
    const s = setup({ cells, limits: { pageCells: 2 } });
    s.hub.receive(watch(1, A1_C3, { credit: 1 }));
    s.hub.receive(watch(2, { top: 0, left: 0, bottom: 0, right: 0 }, { credit: 1 }));
    for (let step = 0; step < 12; step += 1) {
      await s.hub.settled();
      if (step % 3 === 0) {
        s.facade.revision += 1;
        s.hub.invalidate(s.facade.revision, { scope: 'ranges', ranges: [B2] });
      } else if (step % 3 === 1) {
        s.facade.generation += 1;
        s.facade.writerToken = 100 + step;
        s.hub.result({
          revision: s.facade.revision,
          generation: s.facade.generation,
          writerToken: s.facade.writerToken,
        });
      } else await ackAll(s);
    }
    await ackAll(s);
    checkOrder(s.sent);
    const final = pages(s.sent, 1).at(-1)!;
    expect(final).toMatchObject({ last: true, revision: s.facade.revision });
    // Four reported results, and one more run each time a read met the result of a new revision.
    expect(final.runId).toBeGreaterThanOrEqual(4);
    expect(s.facade.queries.at(-1)).toMatchObject({
      generation: s.facade.generation,
      writerToken: s.facade.writerToken,
    });
  });
});
