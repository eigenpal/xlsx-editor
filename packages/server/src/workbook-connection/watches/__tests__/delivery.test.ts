/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Deliveries of the watch hub: bounded ranges, pages of existing cells, opaque and missing
// values, credit, in-flight bytes, and the fixed caps.
import { describe, expect, test } from 'bun:test';
import type { ViewCell } from '../../../workbook/protocol';
import { watchLimits } from '../types';
import {
  A1_C3,
  ackAll,
  delivered,
  HANDLE,
  num,
  pages,
  setup,
  text,
  TOKEN,
  watch,
} from './watch-harness';

describe('a delivery', () => {
  test('holds the existing cells of the range, row-major, at the revision, in one page', async () => {
    const s = setup();
    s.hub.receive(watch(1, A1_C3));
    await s.hub.settled();
    const [page, ...more] = pages(s.sent, 1);
    expect(more).toHaveLength(0);
    expect(page).toMatchObject({
      kind: 'watch-page',
      channel: 1,
      watchId: 1,
      version: 1,
      revision: 1,
      runId: 0,
      sequence: 0,
      last: true,
    });
    expect(delivered(s.sent, 1)).toEqual([
      '0,0=1/stored',
      '0,1=2/stored',
      '1,0=3/stored',
      '2,2=9/stored',
    ]);
    // One read at the session revision, with the live grant and the handle unchanged.
    expect(s.facade.queries).toHaveLength(1);
    expect(s.facade.queries[0]).toMatchObject({
      revision: 1,
      generation: 0,
      sheet: 0,
      after: null,
    });
    expect(s.facade.tokens).toEqual([TOKEN]);
    expect(JSON.stringify(s.sent)).not.toContain(TOKEN);
    expect(JSON.stringify(s.sent)).not.toContain(HANDLE.session);
  });

  test('lists missing positions as nothing, and opaque values as errors with no text', async () => {
    const cells: ViewCell[] = [
      { ...num(0, 0, 1), formula: true, value: { kind: 'none' } },
      { ...num(0, 1, 1), value: { kind: 'unknown' } },
      { ...num(0, 2, 1), value: { kind: 'too-large', codeUnits: 70_000 } },
      { ...num(1, 1, 5), formula: true, stale: true },
      { ...num(2, 0, 7), formula: true, origin: 'proven' },
      text(2, 1, 'x'),
    ];
    const s = setup({ cells });
    s.hub.receive(watch(1, A1_C3));
    await s.hub.settled();
    expect(delivered(s.sent, 1)).toEqual([
      '0,0=/stored',
      '0,1=/error',
      '0,2=/error',
      '1,1=5/stale',
      '2,0=7/current',
      '2,1=x/stored',
    ]);
    // A range with no cell at all is one empty last page: the delivery is complete.
    s.hub.receive(watch(2, { top: 0, left: 0, bottom: 3, right: 3 }, { sheet: 'Notes' }));
    await s.hub.settled();
    expect(pages(s.sent, 2)).toMatchObject([{ sequence: 0, last: true, cells: [] }]);
  });

  test('splits a range into pages of pageCells, sent only within the credit', async () => {
    const cells = Array.from({ length: 9 }, (_, i) => num(Math.floor(i / 3), i % 3, i));
    const s = setup({ cells, limits: { pageCells: 2 } });
    s.hub.receive(watch(1, A1_C3, { credit: 2 }));
    await s.hub.settled();
    expect(pages(s.sent, 1).map((p) => p.sequence)).toEqual([0, 1]);
    // Each read asks for one page of cells at most.
    expect(s.facade.queries.every((q) => q.maxCells === 2)).toBe(true);
    s.hub.receive({ kind: 'watch-ack', watchId: 1, version: 1, sequence: 0 });
    await s.hub.settled();
    expect(pages(s.sent, 1).map((p) => p.sequence)).toEqual([0, 1, 2]);
    await ackAll(s);
    const all = pages(s.sent, 1);
    expect(all.map((p) => p.sequence)).toEqual([0, 1, 2, 3, 4]);
    expect(all.map((p) => p.last)).toEqual([false, false, false, false, true]);
    expect(all.flatMap((p) => p.cells).map((c) => c.text)).toEqual([
      '0',
      '1',
      '2',
      '3',
      '4',
      '5',
      '6',
      '7',
      '8',
    ]);
    expect(s.hub.counters().acks).toBe(5);
  });

  test('an acknowledgement out of order or of another version is not counted', async () => {
    const cells = Array.from({ length: 4 }, (_, i) => num(0, i, i));
    const s = setup({ cells, limits: { pageCells: 1 } });
    s.hub.receive(watch(1, { top: 0, left: 0, bottom: 0, right: 3 }, { credit: 2 }));
    await s.hub.settled();
    s.hub.receive({ kind: 'watch-ack', watchId: 1, version: 1, sequence: 1 });
    s.hub.receive({ kind: 'watch-ack', watchId: 1, version: 2, sequence: 0 });
    s.hub.receive({ kind: 'watch-ack', watchId: 9, version: 1, sequence: 0 });
    await s.hub.settled();
    expect(pages(s.sent, 1)).toHaveLength(2);
    expect(s.hub.counters().badAcks).toBe(3);
  });

  test('the channel holds at most inflightBytes of pages before acknowledgements', async () => {
    // 3 watches of one page each; a page is 40 + 16 + 1 bytes per cell of one digit.
    const s = setup({ limits: { pageBytes: 100, inflightBytes: 150 } });
    s.hub.receive(watch(1, { top: 0, left: 0, bottom: 0, right: 0 }));
    s.hub.receive(watch(2, { top: 0, left: 1, bottom: 0, right: 1 }));
    s.hub.receive(watch(3, { top: 1, left: 0, bottom: 1, right: 0 }));
    await s.hub.settled();
    expect(pages(s.sent).map((p) => p.bytes)).toEqual([57, 57]);
    s.hub.receive({ kind: 'watch-ack', watchId: 1, version: 1, sequence: 0 });
    await s.hub.settled();
    expect(pages(s.sent).map((p) => p.watchId)).toEqual([1, 2, 3]);
  });

  test('a page fits one cell of the longest text, and a lower page bound refuses it', async () => {
    const long = '\u20ac'.repeat(32_767);
    const s = setup({ cells: [text(0, 0, long)] });
    s.hub.receive(watch(1, A1_C3));
    await s.hub.settled();
    expect(pages(s.sent, 1)[0]).toMatchObject({ last: true, bytes: 40 + 16 + 3 * 32_767 });
    const t = setup({ cells: [text(0, 0, long)], limits: { pageBytes: 64 * 1024 } });
    t.hub.receive(watch(1, A1_C3));
    await t.hub.settled();
    expect(t.sent).toEqual([{ kind: 'watch-refused', channel: 1, watchId: 1, code: 'too-large' }]);
  });
});

describe('fixed caps', () => {
  test('a range past maxWatchCells is refused before any read', async () => {
    const s = setup();
    s.hub.receive(watch(1, { top: 0, left: 0, bottom: 63, right: 64 }));
    await s.hub.settled();
    expect(s.sent).toEqual([{ kind: 'watch-refused', channel: 1, watchId: 1, code: 'too-large' }]);
    expect(s.facade.queries).toHaveLength(0);
    s.hub.receive(watch(2, { top: 0, left: 0, bottom: 0, right: 4096 }));
    await s.hub.settled();
    expect(s.sent.at(-1)).toEqual({
      kind: 'watch-refused',
      channel: 1,
      watchId: 2,
      code: 'too-large',
    });
    // 64 × 64 = 4,096 positions is the bound itself.
    s.hub.receive(watch(3, { top: 0, left: 0, bottom: 63, right: 63 }));
    await s.hub.settled();
    expect(pages(s.sent, 3)).toHaveLength(1);
  });

  test('watches and positions of the channel are bounded', async () => {
    const s = setup({ limits: { maxWatches: 2 } });
    s.hub.receive(watch(1, { top: 0, left: 0, bottom: 0, right: 0 }));
    s.hub.receive(watch(2, { top: 1, left: 0, bottom: 1, right: 0 }));
    s.hub.receive(watch(3, { top: 2, left: 0, bottom: 2, right: 0 }));
    await s.hub.settled();
    const refused = (sent: typeof s.sent) => sent.filter((m) => m.kind === 'watch-refused');
    expect(refused(s.sent)).toEqual([
      { kind: 'watch-refused', channel: 1, watchId: 3, code: 'too-many' },
    ]);
    // 20 positions is the bound itself: the 21st is refused.
    const t = setup({ limits: { maxTotalCells: 20 } });
    t.hub.receive(watch(1, { top: 0, left: 0, bottom: 0, right: 9 }));
    t.hub.receive(watch(2, { top: 1, left: 0, bottom: 1, right: 9 }));
    t.hub.receive(watch(3, { top: 2, left: 0, bottom: 2, right: 0 }));
    await t.hub.settled();
    expect(refused(t.sent)).toEqual([
      { kind: 'watch-refused', channel: 1, watchId: 3, code: 'too-many' },
    ]);
  });

  test('a delivery takes at most maxReads facade reads', async () => {
    const cells = Array.from({ length: 3 }, (_, i) => num(0, i, i));
    const s = setup({ cells, limits: { pageCells: 1, maxReads: 2 } });
    s.hub.receive(watch(1, { top: 0, left: 0, bottom: 0, right: 2 }, { credit: 4 }));
    await s.hub.settled();
    expect(s.facade.queries).toHaveLength(2);
    expect(s.sent.at(-1)).toEqual({
      kind: 'watch-refused',
      channel: 1,
      watchId: 1,
      code: 'too-large',
    });
  });

  test('an unknown sheet is refused', async () => {
    const s = setup();
    s.hub.receive(watch(1, A1_C3, { sheet: 'Missing' }));
    s.hub.receive(watch(2, A1_C3, { sheet: 'items' }));
    await s.hub.settled();
    expect(s.sent.map((m) => (m.kind === 'watch-refused' ? m.code : m.kind))).toEqual([
      'unknown-sheet',
      'unknown-sheet',
    ]);
  });

  test('limits may only be lowered, and a page never passes the in-flight bytes', () => {
    expect(() => watchLimits({ maxWatches: 17 })).toThrow(RangeError);
    expect(() => watchLimits({ maxWatches: 0 })).toThrow(RangeError);
    expect(() => watchLimits({ pageBytes: 1.5 })).toThrow(RangeError);
    expect(() => watchLimits({ inflightBytes: 1000, pageBytes: 2000 })).toThrow(RangeError);
    expect(() => watchLimits({ other: 1 } as never)).toThrow(RangeError);
    expect(watchLimits({ maxWatches: 3 }).maxWatches).toBe(3);
  });
});
