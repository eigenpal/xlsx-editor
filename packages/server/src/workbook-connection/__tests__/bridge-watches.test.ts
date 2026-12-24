/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The opt-in watch endpoint of the host bridge (server task 5.1; design sections 2 and 4), with
// the trusted facade model and an in-memory audit client (`watch-world.ts`): the editor protocol
// without the option, the delivery of watches at the bridge's revision and result, the changes
// that the bridge feeds the hub, what a watch read reveals to the bridge, authority at each step,
// credit, reconnects, resync, parked reads, closure, and bounded work over many changes.
import { describe, expect, test } from 'bun:test';
import { bindWorkbookConnection, type BindingFacade } from '../binding/binding';
import { createConnectionBridge } from '../bridge';
import type { BridgeCalculate } from '../ports';
import type { WatchHostMessage } from '../watches/types';
import {
  calculate,
  edit,
  FakeAccess,
  GEN,
  HANDLE,
  hello,
  ManualScheduler,
  TOKEN,
  setup,
  view,
} from './harness';
import { HEADER, TOTALS, world, type World } from './watch-world';

/** A calculation that the facade model publishes as generation 1 with writer token 77. */
const publish: BridgeCalculate = async (request) => ({
  ok: true,
  revision: request.revision,
  generation: 1,
  writerToken: 77,
});

async function watched(w: World, ...names: [string, typeof TOTALS][]): Promise<void> {
  w.bridge.watches!.channelUp();
  await w.flush();
  for (const [name, spec] of names) w.client.watch(name, spec);
  await w.flush();
}

const pagesOf = (w: World) =>
  w.client.log.filter(
    (m): m is Extract<WatchHostMessage, { kind: 'watch-page' }> => m.kind === 'watch-page'
  );

describe('without the option', () => {
  test('the bridge has no watch endpoint, and the editor protocol is the same with watches on', async () => {
    const script = async (w: World) => {
      await w.editor(hello());
      await w.editor(view(1, 1));
      await w.editor({ kind: 'page-ack', generation: GEN, viewId: 1, runId: 0, sequence: 0 });
      await w.editor(edit(1, 1));
      await w.editor(view(2, 2));
      w.access.served.set(2, { generation: 1, writerToken: 77 });
      await w.editor(calculate(2));
      await w.editor(view(3, 2));
    };
    const off = world({ watches: false, calculate: publish });
    expect(off.bridge.watches).toBeUndefined();
    await script(off);
    const on = world({ calculate: publish });
    await watched(on, ['totals', TOTALS]);
    await script(on);
    // The editor client sees exactly the same messages; the audit wire is its own.
    expect(on.sent).toEqual(off.sent);
    expect(on.sent.some((m) => (m.kind as string).startsWith('watch'))).toBe(false);
    expect(on.bridge.counters()).toMatchObject({
      views: off.bridge.counters().views,
      pages: off.bridge.counters().pages,
      badMessages: 0,
    });
    // A watch message on the editor channel is not a watch: it is malformed there, as before.
    const before = on.client.log.length;
    await on.editor({ kind: 'watch', watchId: 9, sheet: 'Items', range: TOTALS.range, credit: 1 });
    expect(on.bridge.counters().badMessages).toBe(1);
    expect(on.client.log.length).toBe(before);
  });

  test('a malformed watch option is refused when the bridge is made', () => {
    expect(() => world({ watches: true, watchLimits: { maxWatches: 99 } as never })).toThrow(
      RangeError
    );
    const base = {
      session: { handle: HANDLE, revision: 1 },
      access: new FakeAccess(),
      grant: () => TOKEN,
      sheetOrdinal: () => 0,
      send: () => {},
      scheduler: new ManualScheduler(),
    };
    // An explicit option needs the host's audit decision and its audit channel.
    for (const watches of [null, 7])
      expect(() => createConnectionBridge({ ...base, watches: watches as never })).toThrow(
        'bridge watches'
      );
    for (const watches of [{ send: () => {} }, { audit: () => 'allow' }])
      expect(() => createConnectionBridge({ ...base, watches: watches as never })).toThrow(
        'watch ports'
      );
  });
});

describe('deliveries', () => {
  test('watch-ready first, then the stored values at the bridge revision; no grant or writer token', async () => {
    const w = world({ calculate: publish });
    await watched(w, ['totals', TOTALS]);
    expect(w.client.log[0]).toEqual({
      kind: 'watch-ready',
      channel: 1,
      maxWatches: 16,
      maxWatchCells: 4096,
      maxTotalCells: 16384,
      maxCredit: 4,
    });
    expect(w.client.values('totals')).toEqual({
      '1,1': '2/stored',
      '1,2': '5/stored',
      '1,3': '10/stored',
      '2,1': '3/stored',
      '2,2': '7/stored',
      '2,3': '21/stored',
      '3,3': '31/stored',
    });
    expect(pagesOf(w).at(-1)).toMatchObject({ revision: 1, runId: 0, last: true });
    // A result: every watch again, with a new run; the token stays in the facade query.
    w.access.served.set(1, { generation: 1, writerToken: 77 });
    await w.editor(calculate(1));
    expect(pagesOf(w).at(-1)).toMatchObject({ revision: 1, runId: 1, version: 2, last: true });
    expect(w.access.reads.at(-1)).toMatchObject({ generation: 1, writerToken: 77 });
    const text = w.delivered.join('\n');
    expect(text.includes(TOKEN)).toBe(false);
    expect(text.includes('writerToken')).toBe(false);
    expect(text.includes('77')).toBe(false);
  });

  test('an editor write marks the watch stale at once, then delivers the new revision once', async () => {
    const w = world();
    await watched(w, ['totals', TOTALS], ['header', HEADER]);
    const from = w.client.log.length;
    const reads = w.access.reads.length;
    await w.editor(edit(1, 1));
    // A write names the whole workbook: both watches, each once.
    expect(w.kinds(from).sort()).toEqual([
      'watch-page',
      'watch-page',
      'watch-stale',
      'watch-stale',
    ]);
    expect(w.client.values('totals')['1,1']).toBe('4/stored');
    expect(w.client.values('totals')['1,3']).toBe('10/stale');
    expect(w.access.reads.length - reads).toBe(2);
    expect(w.bridge.watches!.counters()).toMatchObject({ deliveries: 4, restarts: 2, faults: 0 });
  });

  test('a host invalidation of ranges leaves other watches alone; the editor still hears the workbook', async () => {
    const w = world();
    await watched(w, ['totals', TOTALS], ['header', HEADER]);
    await w.editor(hello());
    const from = w.client.log.length;
    const reads = w.access.reads.length;
    w.access.revision = 2;
    w.bridge.observe({
      revision: 2,
      invalidation: {
        scope: 'ranges',
        ranges: [{ sheet: 'Items', range: { top: 1, left: 1, bottom: 1, right: 1 } }],
      },
    });
    await w.flush();
    expect(w.kinds(from)).toEqual(['watch-stale', 'watch-page']);
    expect(pagesOf(w).at(-1)).toMatchObject({ watchId: 1, revision: 2 });
    expect(w.access.reads.length - reads).toBe(1);
    expect(w.sent.at(-1)).toEqual({
      kind: 'invalidated',
      generation: GEN,
      revision: 2,
      invalidation: { scope: 'workbook' },
    });
  });

  test('a result that is gone marks every watch stale, then delivers stored values again', async () => {
    const w = world({ calculate: publish });
    await watched(w, ['totals', TOTALS]);
    w.access.served.set(1, { generation: 1, writerToken: 77 });
    await w.editor(calculate(1));
    const from = w.client.log.length;
    w.access.served.delete(1);
    w.bridge.observe({ revision: 1, generation: 0 });
    await w.flush();
    expect(w.kinds(from)).toEqual(['watch-stale', 'watch-page']);
    expect(pagesOf(w).at(-1)).toMatchObject({ runId: 2, version: 3 });
    expect(w.access.reads.at(-1)).toMatchObject({ generation: 0 });
    expect(w.access.reads.at(-1)).not.toHaveProperty('writerToken');
  });

  test('a late loss report keeps the watch: a new run delivers the same result again', async () => {
    const w = world({ calculate: publish });
    await watched(w, ['totals', TOTALS]);
    w.access.served.set(1, { generation: 1, writerToken: 77 });
    await w.editor(calculate(1));
    const from = w.client.log.length;
    // The writer still holds the result: the report belongs to an earlier one.
    w.bridge.observe({ revision: 1, generation: 0 });
    await w.flush();
    expect(w.kinds(from)).toEqual(['watch-stale']);
    await w.editor(calculate(1));
    expect(w.kinds(from)).toEqual(['watch-stale', 'watch-page']);
    expect(w.access.reads.at(-1)).toMatchObject({ generation: 1, writerToken: 77 });
    expect(w.sent.at(-1)).toMatchObject({ kind: 'calculation', state: 'current' });
  });
});

describe('what a watch read reveals', () => {
  test('a queued loss cannot retire a replacement found by an earlier editor read', async () => {
    const h = setup();
    h.access.served.set(1, { generation: 1, writerToken: 10 });
    h.bridge.observe({ revision: 1, generation: 1, writerToken: 10 });
    await h.bridge.settled();
    const gate = Promise.withResolvers<void>();
    h.access.gate = gate.promise;
    const reading = h.send(view(1, 1));
    try {
      for (let tick = 0; tick < 16 && h.access.inflight === 0; tick++) await Promise.resolve();
      expect(h.access.inflight).toBe(1);
      h.access.served.delete(1);
      h.bridge.observe({ revision: 1, generation: 0 });
      h.access.served.set(1, { generation: 2, writerToken: 11 });
      gate.resolve();
      await reading;
      await h.send(view(2, 1));
      await h.send(view(3, 1));
      expect(h.of('view-refused')).toEqual([]);
      expect(h.of('page').at(-1)).toMatchObject({ viewId: 3, revision: 1 });
    } finally {
      gate.resolve();
      h.bridge.dispose();
    }
  });

  for (const maxQueue of [1, 32])
    test('a delayed watch and a newer view cannot share a run, queue ' + maxQueue, async () => {
      const w = world({ limits: { maxQueue } });
      await w.editor(hello());
      const serve = (generation: number) => w.access.served.set(1, { generation, writerToken: 10 });
      serve(1);
      await watched(w, ['totals', TOTALS]);
      expect(pagesOf(w).at(-1)?.runId).toBe(1);
      const gate = Promise.withResolvers<void>();
      const started = Promise.withResolvers<void>();
      const read = w.access.read.bind(w.access);
      w.access.read = async (...args) => {
        if (args[2].area.r0 === 0) {
          started.resolve();
          await gate.promise;
        }
        return read(...args);
      };
      try {
        // The editor is still waiting for its first page. The independent
        // watch discovers the second result and publishes it to a slow client.
        w.bridge.receive(view(1, 1, 1, 'Items', HEADER.range));
        await started.promise;
        serve(2);
        w.client.resync('totals');
        for (
          let step = 0;
          step < 64 && !w.wire.some((t) => JSON.parse(t).kind === 'watch-page');
          step++
        )
          await Promise.resolve();
        const delayed = w.wire
          .map((t) => JSON.parse(t) as WatchHostMessage)
          .find((m) => m.kind === 'watch-page');
        expect(delayed).toMatchObject({ kind: 'watch-page', runId: 2 });
        // The editor reads yet another result before the second delivery.
        serve(3);
        gate.resolve();
        await w.flush();
        await w.editor(view(2, 1, 1, 'Items', HEADER.range));
        const last = w.sent.filter((m) => m.kind === 'page').at(-1);
        expect(last?.runId).toBeGreaterThan(2);
        expect(pagesOf(w).at(-1)?.runId).toBe(last?.runId);
      } finally {
        gate.resolve();
        w.bridge.dispose();
        expect(w.scheduler.pending).toBe(0);
      }
    });
  test('a newer result reaches the editor client once; the report back does no work', async () => {
    const w = world();
    await w.editor(hello());
    w.access.served.set(1, { generation: 3, writerToken: 9 });
    await watched(w, ['totals', TOTALS]);
    const runs = w.sent.filter((m) => m.kind === 'calculation');
    expect(runs).toEqual([
      { kind: 'calculation', generation: GEN, revision: 1, runId: 1, state: 'current' },
    ]);
    expect(pagesOf(w)).toHaveLength(1);
    expect(pagesOf(w)[0]).toMatchObject({ version: 2, runId: 1, last: true });
    expect(w.bridge.watches!.counters()).toMatchObject({ duplicates: 1, deliveries: 2 });
    expect(w.access.reads.map((q) => q.generation)).toEqual([0, 3]);
  });

  test('a result that a read finds gone reaches the editor client as an invalidation', async () => {
    const w = world({ calculate: publish });
    await w.editor(hello());
    await watched(w, ['totals', TOTALS]);
    w.access.served.set(1, { generation: 1, writerToken: 77 });
    await w.editor(calculate(1));
    const from = w.sent.length;
    // The facade lost the result, such as after a replacement worker; nobody told the bridge.
    w.access.served.delete(1);
    w.client.resync('totals');
    await w.flush();
    expect(w.sent.slice(from)).toEqual([
      { kind: 'invalidated', generation: GEN, revision: 1, invalidation: { scope: 'workbook' } },
    ]);
    expect(pagesOf(w).at(-1)).toMatchObject({ runId: 2, last: true });
    expect(w.client.values('totals')['1,3']).toBe('10/stored');
    // A watch can be the first reader to discover the new publication.
    w.access.served.set(1, { generation: 2, writerToken: 77 });
    w.client.resync('totals');
    await w.flush();
    expect(pagesOf(w).at(-1)).toMatchObject({ runId: 3, last: true });
    expect(w.sent.at(-1)).toMatchObject({ kind: 'calculation', runId: 3, state: 'current' });
  });

  test('a newer revision moves the bridge: the editor client hears it, the watch reads once more', async () => {
    const w = world();
    await w.editor(hello());
    w.access.revision = 3;
    await watched(w, ['totals', TOTALS]);
    expect(w.sent.at(-1)).toMatchObject({ kind: 'invalidated', revision: 3 });
    expect(pagesOf(w)).toHaveLength(1);
    expect(pagesOf(w)[0]).toMatchObject({ revision: 3, last: true });
    // The bridge's report of revision 3 reached the hub after the hub knew it: late, no work.
    expect(w.bridge.watches!.counters()).toMatchObject({ lateMessages: 1, deliveries: 2 });
  });
});

describe('authority', () => {
  test('the audit decision is asked at each request, read and delivery; a refusal ends the watch only', async () => {
    const w = world();
    await watched(w, ['totals', TOTALS]);
    expect(w.audits.map((a) => a.stage)).toEqual(['request', 'read', 'delivery']);
    w.box.audit = (check) => (check.stage === 'request' ? 'deny' : 'allow');
    w.client.watch('header', HEADER);
    await w.flush();
    expect(w.client.endings).toEqual(['watch-refused:forbidden']);
    // The editor client goes on.
    await w.editor(view(1, 1));
    expect(w.sent.filter((m) => m.kind === 'page')).toHaveLength(1);
  });

  test('a lost audit decision at delivery denies the audit channel, not the editor client', async () => {
    const w = world();
    await watched(w, ['totals', TOTALS]);
    w.box.audit = (check) => (check.stage === 'delivery' ? 'revoked' : 'allow');
    await w.editor(edit(1, 1));
    expect(w.client.endings).toEqual(['watch-denied:revoked']);
    expect(w.kinds().includes('watch-stale')).toBe(false);
    expect(w.sent.at(-1)).toMatchObject({ kind: 'receipt' });
    await w.editor(view(1, 2));
    expect(w.sent.at(-1)).toMatchObject({ kind: 'page', revision: 2 });
  });

  test('a lost grant denies both channels once; a revoke does the same', async () => {
    const w = world();
    await watched(w, ['totals', TOTALS]);
    w.box.grant = null;
    await w.editor(view(1, 1));
    expect(w.sent.at(-1)).toEqual({ kind: 'denied', code: 'unauthorized' });
    expect(w.client.endings).toEqual(['watch-denied:unauthorized']);
    const v = world();
    await watched(v, ['totals', TOTALS]);
    v.bridge.revoke('expired');
    v.bridge.revoke('revoked');
    v.bridge.observe({ revision: 2 });
    await v.flush();
    expect(v.client.endings).toEqual(['watch-denied:expired']);
    expect(v.bridge.watches!.counters().denied).toBe(1);
  });
});

describe('flow, reconnects and recovery', () => {
  test('pages wait for credit; each acknowledgement releases one', async () => {
    const w = world({ watchLimits: { pageCells: 2 } });
    w.client.autoAck = false;
    await watched(w, ['totals', { ...TOTALS, credit: 1 }]);
    expect(pagesOf(w)).toHaveLength(1);
    for (let round = 0; round < 3; round += 1) {
      w.client.ackAll();
      await w.flush();
    }
    expect(pagesOf(w).map((p) => p.sequence)).toEqual([0, 1, 2, 3]);
    expect(pagesOf(w).at(-1)!.last).toBe(true);
    expect(w.bridge.watches!.counters().acks).toBe(3);
  });

  test('a reconnect drops the old channel; the client subscribes again and nothing old arrives', async () => {
    const w = world();
    await watched(w, ['totals', TOTALS]);
    let open!: () => void;
    w.access.gate = new Promise<void>((resolve) => (open = resolve));
    w.access.revision = 2;
    w.bridge.observe({ revision: 2 });
    for (let tick = 0; tick < 20; tick += 1) await null;
    expect(w.access.inflight).toBe(1);
    w.bridge.watches!.channelDown();
    w.access.gate = null;
    open();
    await w.flush();
    expect(w.bridge.watches!.counters().dropped).toBe(1);
    w.bridge.watches!.channelUp();
    await w.flush();
    expect(w.client.channel).toBe(2);
    const fresh = pagesOf(w).filter((p) => p.channel === 2);
    expect(fresh).toHaveLength(1);
    expect(fresh[0]).toMatchObject({ watchId: 1, version: 1, revision: 2, last: true });
    expect(w.client.values('totals')['1,1']).toBe('4/stored');
  });

  test('after a lost page the client asks for a resync; a fresh delivery asks nothing again', async () => {
    const w = world({ watchLimits: { pageCells: 4 } });
    await watched(w, ['totals', TOTALS]);
    const reads = w.access.reads.length;
    w.client.loseNext = true;
    w.access.revision = 2;
    w.bridge.observe({ revision: 2 });
    await w.flush();
    expect(w.client.held('totals')!.gap).toBe(true);
    w.client.resync('totals');
    await w.flush();
    expect(w.client.values('totals')['1,1']).toBe('4/stored');
    expect(w.bridge.watches!.counters()).toMatchObject({ resyncs: 1 });
    // A resync of an older version is late.
    w.bridge.watches!.receive({ kind: 'watch-resync', watchId: 1, version: 1 });
    expect(w.bridge.watches!.counters().lateMessages).toBe(1);
    expect(w.access.reads.length - reads).toBe(4);
  });

  test('an uncertain session parks the watch; a delivered write answer resumes it', async () => {
    const w = world();
    w.access.readScript = [{ ok: false, failure: 'uncertain' }];
    await watched(w, ['totals', TOTALS]);
    expect(pagesOf(w)).toHaveLength(0);
    expect(w.bridge.watches!.counters().parked).toBe(1);
    // A definite refusal of the writer is a delivered answer: parked reads go again.
    await w.editor(edit(5, 1));
    expect(w.sent.at(-1)).toMatchObject({ kind: 'refused', code: 'request-gap' });
    expect(pagesOf(w)).toHaveLength(1);
    expect(pagesOf(w)[0]).toMatchObject({ revision: 1, last: true });
  });

  test('a send fault on the audit wire drops only the audit channel', async () => {
    const w = world();
    await watched(w, ['totals', TOTALS]);
    w.box.failSend = true;
    await w.editor(edit(1, 1));
    expect(w.box.disconnects).toBe(1);
    expect(w.bridge.watches!.counters().sendFaults).toBe(1);
    expect(w.sent.at(-1)).toMatchObject({ kind: 'receipt' });
    w.box.failSend = false;
    w.bridge.watches!.channelUp();
    await w.flush();
    expect(pagesOf(w).at(-1)).toMatchObject({ channel: 2, revision: 2 });
  });
});

describe('closure', () => {
  test('a disposal tells audit clients of the shutdown and stops every timer', async () => {
    const w = world();
    w.access.readScript = [{ ok: false, failure: 'busy' }];
    await watched(w, ['totals', TOTALS]);
    expect(w.scheduler.pending).toBe(1);
    w.bridge.dispose();
    await w.flush();
    expect(w.scheduler.pending).toBe(0);
    expect(w.client.endings).toEqual(['watch-closed:shutdown']);
    w.bridge.watches!.receive({
      kind: 'watch',
      watchId: 5,
      sheet: 'Items',
      range: TOTALS.range,
      credit: 1,
    });
    w.scheduler.advance(10_000);
    await w.flush();
    expect(w.client.log.at(-1)).toEqual({ kind: 'watch-closed', channel: 1, code: 'shutdown' });
  });

  test('a writer that answers another request ends the session for watches too', async () => {
    const w = world();
    await watched(w, ['totals', TOTALS]);
    w.access.write = async () => ({
      ok: true,
      value: {
        revision: 2,
        answer: {
          kind: 'committed',
          receipt: {
            requestId: 9,
            baseRevision: 1,
            revision: 2,
            outcome: 'accepted',
            contentDigest: 'd'.repeat(64),
          },
        },
      },
    });
    await w.editor(edit(1, 1));
    expect(w.bridge.counters().answerFaults).toBe(1);
    expect(w.client.endings).toEqual(['watch-closed:closed']);
  });
});

describe('bounded work', () => {
  test('many edits and results: each change gives one delivery a watch, one read at a time', async () => {
    let generation = 0;
    const w = world({
      calculate: async (request) => {
        generation += 1;
        w.access.served.set(request.revision, { generation, writerToken: 50 });
        return { ok: true, revision: request.revision, generation, writerToken: 50 };
      },
    });
    await w.editor(hello());
    await watched(w, ['totals', TOTALS], ['header', HEADER]);
    const changes = 24;
    for (let i = 1; i <= changes; i += 1) {
      if (i % 2 === 1) await w.editor(edit((i + 1) / 2, w.access.revision));
      else await w.editor(calculate(w.access.revision));
    }
    const c = w.bridge.watches!.counters();
    // One delivery for each watch at the start and after each change; never a second one.
    expect(c.deliveries).toBe(2 * (changes + 1));
    expect(c.reads).toBe(2 * (changes + 1));
    expect(c.faults + c.dropped + c.badAcks + c.readRetries).toBe(0);
    expect(w.access.maxInflight).toBeLessThanOrEqual(2);
    expect(pagesOf(w).at(-1)).toMatchObject({ revision: w.access.revision, last: true });
    // The client holds only the current delivery of each watch.
    expect(w.client.held('totals')!.pages).toHaveLength(1);
  });
});

describe('the production binding', () => {
  test('passes the watch option to its bridge, and has no endpoint without it', async () => {
    const access = new FakeAccess();
    const facade: BindingFacade = {
      // A slow facade: `settled` must wait for the watch read as well.
      read: async (h, t, q) => {
        for (let tick = 0; tick < 32; tick += 1) await null;
        return access.read(h as typeof HANDLE, t, q as never) as never;
      },
      write: (h, t, b) => access.write(h as typeof HANDLE, t, b as Uint8Array) as never,
      calculate: async () => ({ ok: false, failure: 'busy', stage: 'execution' }) as never,
    };
    const base = {
      edits: facade,
      handle: HANDLE,
      generation: GEN,
      revision: 1,
      sheets: ['Items', 'Other'],
      mode: 'manual' as const,
      grant: () => TOKEN,
      send: () => {},
      scheduler: new ManualScheduler(),
    };
    expect(bindWorkbookConnection(base).bridge.watches).toBeUndefined();
    const audit: WatchHostMessage[] = [];
    const c = bindWorkbookConnection({
      ...base,
      // The host's display text reaches watch pages as it reaches views.
      text: (cell) => `#${cell.row}`,
      watches: { audit: () => 'allow', send: (m) => audit.push(m) },
    });
    c.bridge.watches!.channelUp();
    c.bridge.watches!.receive({
      kind: 'watch',
      watchId: 1,
      sheet: 'Items',
      range: TOTALS.range,
      credit: 4,
    });
    await c.bridge.settled();
    expect(audit.map((m) => m.kind)).toEqual(['watch-ready', 'watch-page']);
    const page = audit[1] as Extract<WatchHostMessage, { kind: 'watch-page' }>;
    expect(page.cells[0]).toMatchObject({ row: 1, col: 1, text: '#1' });
    c.dispose();
    expect(audit.at(-1)).toEqual({ kind: 'watch-closed', channel: 1, code: 'shutdown' });
  });
});
