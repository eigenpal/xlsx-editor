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
import type { BridgeCalculate, BridgeCalculationResult } from '../ports';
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

  for (const [code, reason] of [
    ['work-limit', 'limits'],
    ['text-conversion', 'text-conversion'],
  ] as const)
    test('a partial result keeps ' + reason + ' after a new channel', async () => {
      let served: Setup['access'] | null = null;
      const w = await online({
        calculate: async (request) => {
          served!.served.set(request.revision, { generation: 1, writerToken: 7 });
          const { revision } = request;
          return { ok: true, revision, generation: 1, writerToken: 7, code };
        },
      });
      served = w.h.access;
      w.client.calculate();
      await w.flush();
      const partial = { calculation: 'current', calculationReason: reason, view: 'current' };
      expect(w.client.status()).toMatchObject(partial);
      w.down();
      w.up();
      await w.flush();
      expect(w.client.status()).toMatchObject(partial);
      clean(w);
    });

  test('a partial result that is lost, also during a run, returns only with a new run', async () => {
    const ends: ((result: BridgeCalculationResult) => void)[] = [];
    const w = await online({ calculate: () => new Promise((resolve) => ends.push(resolve)) });
    const result = { generation: 1, writerToken: 7 };
    const partial = { ok: true, revision: 1, ...result, code: 'work-limit' } as const;
    const calculate = async () => {
      expect(w.client.calculate()).toEqual({ ok: true });
      await w.flush();
    };
    const end = async () => {
      w.h.access.served.set(1, result);
      ends.shift()!(partial);
      await w.flush();
    };
    const lose = async () => {
      w.h.access.served.delete(1);
      w.h.bridge.observe({ revision: 1, generation: 0 });
      await w.flush();
    };
    const current = { calculation: 'current', calculationReason: 'limits', view: 'current' };
    const stale = { calculation: 'stale', calculationReason: null };
    await calculate();
    await end();
    expect(w.client.status()).toMatchObject(current);
    await lose();
    expect(w.client.status()).toMatchObject(stale);
    // A new run restores the result with its reason.
    await calculate();
    await end();
    expect(w.client.status()).toMatchObject(current);
    // A run that the loss overtakes restores nothing.
    await calculate();
    await lose();
    await end();
    expect(w.client.status()).toMatchObject(stale);
    await calculate();
    await end();
    expect(w.client.status()).toMatchObject(current);
    clean(w);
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
