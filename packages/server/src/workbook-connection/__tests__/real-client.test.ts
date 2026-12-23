/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The core connection controller against the host bridge, end to end, in process: each message
// crosses as JSON text in both directions, as a host transport would carry it. The facade is the
// trusted model of the bridge tests (`harness.ts`): no worker, no file, no evaluation. The cases
// are the manual quantity case, the handshake, retries and reconnects around an uncertain write,
// a closed session, refusals of views and runs, stored error values and a lost grant. No change
// is lost or applied twice, and no message to the client holds the grant or a writer token.
import { describe, expect, test } from 'bun:test';
import {
  ConnectionController,
  RECEIPT_WAIT_MS,
} from '../../../../core/src/editor/connection/controller.ts';
import type {
  ConnectionCommand,
  InputSettlement,
} from '../../../../core/src/editor/connection/types.ts';
import type { ViewCell } from '../../workbook/protocol';
import type { BridgeCalculate } from '../ports';
import { AREA, GEN, ManualScheduler, setup, TOKEN, type Setup } from './harness';

const edit = (value: number, ref = 'B2'): ConnectionCommand => ({
  kind: 'edit',
  ops: [{ op: 'setCellValue', sheet: 'Items', ref, value: { type: 'number', value } }],
  selectionBefore: null,
  selectionAfter: null,
});

/** A client, the bridge and the facade, with the JSON wire between them. */
function world(options: { calculate?: BridgeCalculate } = {}) {
  const h: Setup = setup(options);
  const scheduler = new ManualScheduler();
  const settled: InputSettlement[] = [];
  /** Every message that reached the client, as text. */
  const delivered: string[] = [];
  const sentByClient: string[] = [];
  const client = new ConnectionController({
    transport: {
      send: (m) => {
        const text = JSON.stringify(m);
        sentByClient.push(text);
        h.bridge.receive(JSON.parse(text));
      },
    },
    scheduler,
    ports: { settled: (s) => settled.push(s) },
  });
  /** Deliver until both sides are quiet. */
  async function flush(): Promise<void> {
    for (let round = 0; round < 64; round += 1) {
      await h.bridge.settled();
      if (h.sent.length === 0) return;
      for (const m of h.sent.splice(0)) {
        const text = JSON.stringify(m);
        delivered.push(text);
        client.receive(JSON.parse(text));
      }
    }
    throw new Error('the wire never went quiet');
  }
  /** The channel drops: replies in transit are lost on both sides. */
  function down(): void {
    client.channelDown();
    h.bridge.channelDown();
    h.sent.length = 0;
  }
  function up(): void {
    h.bridge.channelUp();
    client.channelUp();
  }
  const commands = () =>
    sentByClient.map((t) => JSON.parse(t)).filter((m: { kind: string }) => m.kind === 'command');
  return { h, client, scheduler, settled, delivered, flush, down, up, commands };
}

type World = ReturnType<typeof world>;

/** The client is online at the open revision, with a view of the Items table. */
async function online(options: { calculate?: BridgeCalculate } = {}): Promise<World> {
  const w = world(options);
  w.client.setView('Items', AREA);
  w.client.connect();
  await w.flush();
  return w;
}

const textAt = (w: World, row: number, col: number) =>
  w.client.view()?.cells.find((c) => c.row === row && c.col === col);

/** No message to the client holds the grant or a writer token. */
const clean = (w: World) => {
  for (const text of w.delivered) {
    expect(text).not.toContain(TOKEN);
    expect(text).not.toMatch(/writerToken/);
  }
};

describe('the real client and the bridge', () => {
  test('the manual quantity case: handshake, edit, stale totals, explicit calculation', async () => {
    let served: Setup['access'] | null = null;
    const w = await online({
      calculate: async (request) => {
        served!.served.set(request.revision, { generation: 1, writerToken: 7 });
        return { ok: true, revision: request.revision, generation: 1, writerToken: 7 };
      },
    });
    served = w.h.access;
    expect(w.client.status()).toMatchObject({
      phase: 'online',
      generation: GEN,
      revision: 1,
      calculation: 'stored',
      view: 'current',
    });
    expect(textAt(w, 1, 3)).toEqual({ row: 1, col: 3, text: '10', state: 'stored' });
    expect(w.client.submit(edit(4)).ok).toBe(true);
    await w.flush();
    expect(w.settled.map((s) => [s.outcome, s.baseRevision, s.revision])).toEqual([
      ['confirmed', 1, 2],
    ]);
    // The totals of the new revision are the stored ones, marked stale: never current.
    expect(w.client.status()).toMatchObject({ revision: 2, calculation: 'stale', view: 'current' });
    expect(textAt(w, 1, 1)?.text).toBe('4');
    expect(textAt(w, 1, 3)).toMatchObject({ text: '10', state: 'stale' });
    expect(w.client.calculate()).toEqual({ ok: true });
    await w.flush();
    expect(w.client.status()).toMatchObject({ calculation: 'current', view: 'current' });
    expect(textAt(w, 1, 3)).toMatchObject({ text: '20', state: 'current' });
    expect(textAt(w, 3, 3)).toMatchObject({ text: '41', state: 'current' });
    expect([w.h.access.revision, w.h.access.lastRequestId]).toEqual([2, 1]);
    expect(w.h.calls.calculate).toBe(1);
    clean(w);
  });

  test('an uncertain write gets no reply; the identical retry settles it once', async () => {
    const w = await online();
    w.h.access.writeScript = ['uncertain-commit'];
    w.client.submit(edit(4));
    await w.flush();
    expect(w.settled).toEqual([]);
    expect(w.client.status().pending).toBe(1);
    w.scheduler.advance(RECEIPT_WAIT_MS);
    await w.flush();
    expect(w.commands().length).toBe(2);
    expect(w.commands()[1]).toEqual(w.commands()[0]);
    expect(w.settled.map((s) => s.outcome)).toEqual(['confirmed']);
    expect([w.h.access.revision, w.h.access.records.size]).toEqual([2, 1]);
    expect(w.client.trace().records.some((r) => r.event === 'duplicate')).toBe(true);
  });

  test('an uncertain write, then a new channel: the hello recovers its receipt', async () => {
    const w = await online();
    w.h.access.writeScript = ['uncertain-commit'];
    w.client.submit(edit(4));
    await w.flush();
    w.down();
    w.up();
    await w.flush();
    expect(w.settled.map((s) => s.outcome)).toEqual(['confirmed']);
    expect(w.commands().length).toBe(1);
    expect([w.h.access.revision, w.h.access.records.size]).toEqual([2, 1]);
    expect(w.client.trace().records.some((r) => r.event === 'recovered')).toBe(true);
  });

  test('a write that did not apply, then a new channel: the bridge retries it and the client recovers', async () => {
    const w = await online();
    w.h.access.writeScript = ['uncertain'];
    w.client.submit(edit(4));
    await w.flush();
    w.down();
    w.up();
    await w.flush();
    expect(w.settled.map((s) => s.outcome)).toEqual(['confirmed']);
    expect([w.h.access.revision, w.h.access.lastRequestId]).toEqual([2, 1]);
  });

  test('a reply lost with the channel: the next open settles the input, none is lost', async () => {
    const w = await online();
    w.client.submit(edit(4));
    w.client.submit(edit(6, 'C2'));
    // The channel drops before any reply: the bridge still runs the first command.
    w.down();
    await w.flush();
    expect(w.settled).toEqual([]);
    w.up();
    await w.flush();
    expect(w.settled.map((s) => [s.inputId, s.outcome])).toEqual([
      [1, 'confirmed'],
      [2, 'confirmed'],
    ]);
    expect([w.h.access.revision, w.h.access.lastRequestId]).toEqual([3, 2]);
  });

  test('a busy writer: the client sends the same request again and it applies once', async () => {
    const w = await online();
    w.h.access.writeScript = [{ ok: false, failure: 'busy' }];
    w.client.submit(edit(4));
    await w.flush();
    expect(w.client.status().pending).toBe(1);
    expect(w.client.trace().records.some((r) => r.event === 'refused')).toBe(true);
    expect(w.h.bridge.counters().refusals).toBe(1);
    w.scheduler.advance(RECEIPT_WAIT_MS);
    await w.flush();
    expect(w.settled.map((s) => s.outcome)).toEqual(['confirmed']);
    expect(w.h.access.records.size).toBe(1);
  });

  test('a write without room is refused once, and a smaller edit then applies', async () => {
    const w = await online();
    w.h.access.writeScript = [{ ok: false, failure: 'write-capacity' }];
    w.client.submit(edit(4));
    await w.flush();
    w.scheduler.advance(RECEIPT_WAIT_MS * 64);
    await w.flush();
    expect(w.h.access.writes.length).toBe(1);
    expect(w.client.status()).toMatchObject({ phase: 'online', revision: 1, view: 'current' });
    expect(w.client.unconfirmed()).toMatchObject([{ reason: 'write-capacity' }]);
    expect(textAt(w, 1, 1)?.text).toBe('2');
    w.client.submit(edit(6, 'C2'));
    await w.flush();
    expect(w.settled.map((s) => s.outcome)).toEqual(['kept', 'confirmed']);
    expect([w.h.access.revision, w.h.access.records.size]).toEqual([2, 1]);
  });

  test('a hello never applies an uncertain write that the writer then refused for its size', async () => {
    const w = await online();
    w.h.access.writeScript = ['uncertain', { ok: false, failure: 'write-capacity' }];
    w.client.submit(edit(4));
    await w.flush();
    expect(w.client.unconfirmed()).toEqual([]);
    expect(w.client.status().pending).toBe(1);
    w.scheduler.advance(RECEIPT_WAIT_MS);
    await w.flush();
    // The refusal follows two sends, so the client says hello before it is online again.
    expect(w.client.status()).toMatchObject({ phase: 'online', pending: 0, revision: 1 });
    expect(w.client.unconfirmed()).toMatchObject([{ reason: 'write-capacity' }]);
    w.down();
    w.up();
    await w.flush();
    expect(w.h.access.writes.length).toBe(2);
    expect(w.h.access.records.size).toBe(0);
  });

  /** A calculated result at the open revision, from the first writer. */
  async function calculated(): Promise<World> {
    const w: World = await online({
      calculate: async ({ revision }) => {
        const at = w.h.access.served.get(revision) ?? { generation: 1, writerToken: 7 };
        w.h.access.served.set(revision, at);
        return { ok: true, revision, ...at };
      },
    });
    w.client.calculate();
    await w.flush();
    expect(w.client.status()).toMatchObject({ calculation: 'current', view: 'current' });
    return w;
  }
  const capacity = { ok: false, failure: 'write-capacity' } as const;

  test('a write without room retires the results of its writer, and only those', async () => {
    const w = await calculated();
    // The refusal ended the writer that held the result.
    w.h.access.served.delete(1);
    w.h.access.writeScript = [capacity, capacity];
    w.client.submit(edit(4));
    await w.flush();
    expect(w.client.status()).toMatchObject({ calculation: 'stale', view: 'current', revision: 1 });
    expect(w.client.unconfirmed()).toMatchObject([{ reason: 'write-capacity' }]);
    // A second refusal has nothing to retire: no new run and no new view.
    const { runs, views } = w.h.bridge.counters();
    w.client.submit(edit(6));
    await w.flush();
    expect(w.h.bridge.counters()).toMatchObject({ runs, views, faults: 0, viewRefusals: 0 });
    expect(w.client.status().calculation).toBe('stale');
    // A late report of the ended writer does not return. A result of the next writer does.
    w.h.bridge.observe({ revision: 1, generation: 1, writerToken: 7 });
    await w.flush();
    expect(w.client.status().calculation).toBe('stale');
    w.h.access.served.set(1, { generation: 1, writerToken: 8 });
    w.h.bridge.observe({ revision: 1, generation: 1, writerToken: 8 });
    await w.flush();
    expect(w.client.status()).toMatchObject({ calculation: 'current', view: 'current' });
    w.h.bridge.observe({ revision: 1, generation: 1, writerToken: 7 });
    await w.flush();
    expect(w.client.status()).toMatchObject({ calculation: 'current', view: 'current' });
    clean(w);
  });

  test('a result that the next writer published during the refused write stays current', async () => {
    const w = await calculated();
    w.h.access.writeScript = [capacity];
    w.client.submit(edit(4));
    // The report arrives while the write is on its way, so it waits behind the refusal.
    for (let i = 0; i < 64 && w.h.access.writes.length === 0; i++) await null;
    expect(w.h.access.writes).toHaveLength(1);
    w.h.access.served.set(1, { generation: 1, writerToken: 8 });
    w.h.bridge.observe({ revision: 1, generation: 1, writerToken: 8 });
    await w.flush();
    expect(w.client.unconfirmed()).toMatchObject([{ reason: 'write-capacity' }]);
    expect(w.client.status()).toMatchObject({ calculation: 'current', view: 'current' });
    expect(w.h.bridge.counters()).toMatchObject({ faults: 0, viewRefusals: 0 });
  });

  test('a refusal that a hello finds after a lost reply also retires the results', async () => {
    const w = await calculated();
    w.h.access.writeScript = ['uncertain', capacity, capacity];
    w.h.access.served.delete(1);
    w.client.submit(edit(4));
    await w.flush();
    expect(w.client.status().pending).toBe(1);
    w.down();
    w.up();
    const from = w.delivered.length;
    await w.flush();
    const opened = w.delivered.slice(from).map((t) => JSON.parse(t));
    expect(opened.find((m) => m.kind === 'opened')).toMatchObject({ calculation: 'stale' });
    // The hello settles the write with its exact bytes, then the client asks once more.
    expect(w.client.status()).toMatchObject({
      phase: 'online',
      revision: 1,
      pending: 0,
      calculation: 'stale',
      view: 'current',
    });
    expect(w.client.unconfirmed()).toMatchObject([{ reason: 'write-capacity' }]);
    expect(w.h.access.records.size).toBe(0);
  });

  test('a duplicate receipt and a refusal that keeps the writer leave the results current', async () => {
    const w = await online({
      calculate: async ({ revision }) => {
        w.h.access.served.set(revision, { generation: 1, writerToken: 7 });
        return { ok: true, revision, generation: 1, writerToken: 7 };
      },
    });
    w.client.submit(edit(4));
    await w.flush();
    w.client.calculate();
    await w.flush();
    const { runs } = w.h.bridge.counters();
    // Another copy of the settled request reaches the writer after the calculation.
    w.h.bridge.receive(w.commands()[0]);
    await w.flush();
    expect(w.h.bridge.counters()).toMatchObject({ duplicates: 1, runs });
    // A busy facade ran nothing.
    w.h.access.writeScript = [{ ok: false, failure: 'busy' }];
    w.client.submit(edit(6));
    await w.flush();
    expect(w.h.bridge.counters()).toMatchObject({ refusals: 1, runs });
    expect(w.client.status()).toMatchObject({ revision: 2, calculation: 'current' });
  });

  test('a closed session keeps the input unsettled; a resync sends it again and it applies once', async () => {
    const w = await online();
    w.h.access.writeScript = [{ ok: false, failure: 'session-closed' }];
    w.client.submit(edit(4));
    await w.flush();
    expect(w.client.status()).toMatchObject({
      phase: 'resync-required',
      error: 'closed',
      pending: 1,
    });
    expect(w.settled).toEqual([]);
    w.client.resync();
    await w.flush();
    expect(w.settled.map((s) => s.outcome)).toEqual(['confirmed']);
    expect(w.commands().length).toBe(2);
    expect(w.commands()[1]).toEqual(w.commands()[0]);
    expect(w.h.access.records.size).toBe(1);
  });

  test('a view of no sheet is refused with a typed code, and the client shows it failed', async () => {
    const w = await online();
    w.client.setView('Nope', AREA);
    await w.flush();
    expect(w.client.status()).toMatchObject({
      view: 'failed',
      viewRefusal: 'unknown-sheet',
      error: 'view-refused',
    });
    expect(w.h.bridge.counters().viewRefusals).toBe(1);
  });

  test('a run that gives no result carries its reason to the client', async () => {
    const w = await online({
      calculate: async () => ({ ok: false, state: 'failed', code: 'capacity' }),
    });
    w.client.calculate();
    await w.flush();
    expect(w.client.status()).toMatchObject({ calculation: 'failed', calculationReason: 'busy' });
  });

  test('a stored error value keeps its state, and stored pages carry the latest run', async () => {
    const w = world({ calculate: async () => ({ ok: false, state: 'cancelled' }) });
    const error = (row: number, origin: 'stored' | 'proven', stale = false): ViewCell => ({
      row,
      col: 3,
      value: { kind: 'error', value: '#N/A' },
      formula: true,
      stale,
      origin,
    });
    w.h.access.cells = () => [error(1, 'stored'), error(2, 'stored', true)];
    w.client.connect();
    await w.flush();
    w.client.calculate();
    await w.flush();
    w.client.setView('Items', AREA);
    await w.flush();
    expect(w.client.view()).toMatchObject({ runId: 1 });
    expect(w.client.view()?.cells).toEqual([
      { row: 1, col: 3, text: '#N/A', state: 'stored' },
      { row: 2, col: 3, text: '#N/A', state: 'stale' },
    ]);
  });

  test('a lost grant denies the session; the waiting input stays with the client', async () => {
    const w = await online();
    w.h.grant = null;
    w.client.submit(edit(4));
    await w.flush();
    expect(w.client.status()).toMatchObject({
      phase: 'unauthorized',
      error: 'unauthorized',
      pending: 1,
    });
    expect(w.settled).toEqual([]);
    expect(w.h.access.records.size).toBe(0);
    clean(w);
  });
});
