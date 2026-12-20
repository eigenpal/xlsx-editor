/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The members of the watch hub that a host bridge uses: `watch-ready`, resync, resume after a
// delivered write, what a read reveals, and the host's disconnect after a send fault.
import { describe, expect, test } from 'bun:test';
import { createWatchHub } from '../hub';
import type { WatchResult } from '../types';
import {
  A1_C3,
  ackAll,
  HANDLE,
  ManualScheduler,
  pages,
  setup,
  TOKEN,
  watch,
} from './watch-harness';

describe('the session members of the hub', () => {
  test('watch-ready names the channel and the host bounds, before any watch', () => {
    const sent: unknown[] = [];
    const hub = createWatchHub({
      session: { handle: HANDLE, revision: 1 },
      access: { read: async () => ({ ok: false, failure: 'busy' }) },
      grant: () => TOKEN,
      audit: () => 'allow',
      sheetOrdinal: () => 0,
      send: (m) => sent.push(m),
      scheduler: new ManualScheduler(),
      limits: { maxWatches: 3, maxWatchCells: 100, maxTotalCells: 200 },
    });
    hub.channelUp();
    hub.channelUp();
    expect(sent).toEqual(
      [1, 2].map((channel) => ({
        kind: 'watch-ready',
        channel,
        maxWatches: 3,
        maxWatchCells: 100,
        maxTotalCells: 200,
        maxCredit: 4,
      }))
    );
  });

  test('a resync restarts a delivery that the client holds; a new one or an old version does no work', async () => {
    const s = setup();
    s.facade.hold = true;
    s.hub.receive(watch(1, A1_C3));
    // Due, or reading with nothing sent: already new.
    s.hub.receive({ kind: 'watch-resync', watchId: 1, version: 1 });
    expect(s.hub.counters()).toMatchObject({ duplicates: 1, resyncs: 0 });
    s.facade.hold = false;
    s.facade.release();
    await ackAll(s);
    s.hub.receive({ kind: 'watch-resync', watchId: 1, version: 0 });
    s.hub.receive({ kind: 'watch-resync', watchId: 2, version: 1 });
    expect(s.hub.counters().lateMessages).toBe(2);
    s.hub.receive({ kind: 'watch-resync', watchId: 1, version: 1 });
    await ackAll(s);
    expect(pages(s.sent, 1).map((p) => p.version)).toEqual([1, 2]);
    // No stale notice: the values did not change.
    expect(s.sent.some((m) => m.kind === 'watch-stale')).toBe(false);
    expect(s.hub.counters()).toMatchObject({ resyncs: 1, deliveries: 2 });
  });

  test('resume reads parked watches again, and nothing else', async () => {
    const s = setup();
    s.facade.failures.push('uncertain');
    s.hub.receive(watch(1, A1_C3));
    s.hub.receive(watch(2, { top: 0, left: 0, bottom: 0, right: 0 }));
    await ackAll(s);
    expect(pages(s.sent, 1)).toHaveLength(0);
    expect(pages(s.sent, 2)).toHaveLength(1);
    const reads = s.facade.queries.length;
    s.hub.resume();
    await ackAll(s);
    expect(pages(s.sent, 1)).toHaveLength(1);
    expect(pages(s.sent, 2)).toHaveLength(1);
    expect(s.facade.queries.length - reads).toBe(1);
  });

  test('a read that reveals a newer revision or result tells the host what it learned', async () => {
    const revealed: WatchResult[] = [];
    const s = setup({ reveal: (c) => revealed.push(c) });
    s.facade.generation = 2;
    s.facade.writerToken = 8;
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    s.facade.revision = 4;
    s.facade.generation = 0;
    s.facade.writerToken = undefined;
    s.hub.receive({ kind: 'watch-resync', watchId: 1, version: 2 });
    await ackAll(s);
    expect(revealed).toEqual([
      { revision: 1, generation: 2, writerToken: 8 },
      { revision: 4, generation: 0 },
    ]);
    // The host's report back is a duplicate or late: no more work.
    const deliveries = s.hub.counters().deliveries;
    s.hub.result({ revision: 1, generation: 2, writerToken: 8 });
    s.hub.invalidate(4, { scope: 'workbook' });
    await ackAll(s);
    expect(s.hub.counters().deliveries).toBe(deliveries);
  });

  test('a send fault drops the channel and asks the host to disconnect; a throwing host is counted', async () => {
    let disconnects = 0;
    const s = setup({
      disconnect: () => {
        disconnects += 1;
        throw new Error('host fault');
      },
    });
    s.failSend = true;
    s.hub.receive(watch(1, A1_C3));
    await s.hub.settled();
    expect(disconnects).toBe(1);
    expect(s.hub.counters()).toMatchObject({ sendFaults: 1, faults: 1 });
  });

  test('a close for a session that no longer answers is told, then nothing more', async () => {
    const s = setup();
    s.hub.receive(watch(1, A1_C3));
    await ackAll(s);
    s.hub.close('closed');
    s.hub.close('shutdown');
    s.hub.resume();
    s.hub.result({ revision: 2, generation: 1, writerToken: 3 });
    await s.hub.settled();
    expect(s.sent.at(-1)).toEqual({ kind: 'watch-closed', channel: 1, code: 'closed' });
    expect(s.sent.filter((m) => m.kind === 'watch-closed')).toHaveLength(1);
  });
});
