import { expect, test } from 'bun:test';
import { ConnectionController } from '../../../../packages/core/src/editor/connection/controller.ts';
import type {
  ClientMessage,
  InputSettlement,
  OpenedMessage,
} from '../../../../packages/core/src/editor/connection/types.ts';
import { createWatchClient } from '../../../../packages/core/src/editor/connection/watches/client.ts';
import { bindWorkbookConnection } from '../../../../packages/server/src/workbook-connection/binding/binding.ts';
import { createConnectionBridge } from '../../../../packages/server/src/workbook-connection/bridge.ts';
import { Clock, generation, range } from './common.ts';

const opened: OpenedMessage = {
  kind: 'opened',
  generation,
  revision: 1,
  lastRequestId: 0,
  oldestRequestId: 0,
  receipts: [],
  calculation: 'stored',
};
const handle = { generation, session: 'local' };
const retryDelays = [2000, 4000, 8000, 16000];

function sender() {
  const clock = new Clock(false, true);
  const messages: ClientMessage[] = [];
  const settled: InputSettlement[] = [];
  const controller = new ConnectionController({
    transport: {
      send(m) {
        messages.push(m);
      },
    },
    scheduler: clock,
    ports: {
      settled(s) {
        settled.push(s);
      },
    },
  });
  controller.connect();
  controller.receive(opened);
  const admission = controller.submit({
    kind: 'edit',
    selectionBefore: null,
    selectionAfter: null,
    ops: [{ op: 'setCellValue', sheet: 'S', ref: 'A1', value: { type: 'number', value: 9 } }],
  });
  expect(admission).toEqual({ ok: true, inputId: 1 });
  return {
    clock,
    controller,
    messages,
    settled,
    commands: () => messages.filter((m) => m.kind === 'command'),
  };
}

test('replacing the channel cannot reset the four sends of a pending input', () => {
  const { clock, controller, commands, settled } = sender();
  try {
    for (let i = 0; i < 6; i++) {
      controller.channelDown();
      controller.channelUp();
      controller.receive(opened);
    }
    expect(commands()).toHaveLength(4);
    expect(clock.delays).toEqual(retryDelays);
    expect(clock.pending.size).toBe(0);
    expect(controller.status()).toMatchObject({
      pending: 1,
      phase: 'failed',
      error: 'retry-exhausted',
    });
    expect(settled).toEqual([]);
  } finally {
    controller.dispose();
  }
  expect(settled.map((s) => s.outcome)).toEqual(['disposed']);
});

test('explicit resync after exhaustion allows exactly four more sends of the same request', () => {
  const { clock, controller, commands, messages, settled } = sender();
  try {
    const first = commands()[0]!;
    const stale = clock.callback();
    for (let i = 0; i < 4; i++) clock.fire();
    expect(commands()).toHaveLength(4);
    expect(clock.pending.size).toBe(0);
    expect(controller.status()).toMatchObject({
      pending: 1,
      phase: 'failed',
      error: 'retry-exhausted',
    });
    controller.resync();
    expect(messages.at(-1)).toEqual({
      kind: 'hello',
      generation,
      lastRequestId: 0,
      textConversion: true,
    });
    expect(clock.pending.size).toBe(0);
    controller.receive(opened);
    expect(commands()).toHaveLength(5);
    const fresh = clock.callback();
    stale();
    expect(clock.callback()).toBe(fresh);
    for (let i = 0; i < 4; i++) clock.fire();
    expect(commands()).toEqual(Array(8).fill(first));
    expect(clock.delays).toEqual([...retryDelays, ...retryDelays]);
    expect(clock.peak).toBe(1);
    expect(clock.pending.size).toBe(0);
    expect(controller.status()).toMatchObject({
      pending: 1,
      phase: 'failed',
      error: 'retry-exhausted',
    });
    expect(settled).toEqual([]);
  } finally {
    controller.dispose();
  }
  expect(settled.map((s) => s.outcome)).toEqual(['disposed']);
});

test('resync retains earlier copies when a cancelled retry gets a busy reply', () => {
  const { clock, controller, commands, settled } = sender();
  try {
    for (let i = 0; i < 4; i++) clock.fire();
    controller.resync();
    controller.receive(opened);
    expect(controller.cancel(1)).toBe(false);
    controller.receive({ kind: 'refused', generation, requestId: 1, revision: 1, code: 'busy' });
    expect(settled).toEqual([]);
    expect(controller.status().pending).toBe(1);
    const stale = clock.callback();
    const receipt = {
      requestId: 1,
      baseRevision: 1,
      revision: 2,
      outcome: 'accepted',
      contentDigest: 'local',
    } as const;
    const recorded = {
      ...opened,
      revision: 2,
      lastRequestId: 1,
      oldestRequestId: 1,
      receipts: [receipt],
    };
    controller.channelDown();
    controller.channelUp();
    controller.receive(recorded);
    stale();
    controller.receive({
      kind: 'receipt',
      generation,
      receipt,
      duplicate: true,
      invalidation: { scope: 'workbook' },
    });
    expect(commands()).toHaveLength(5);
    expect(clock.pending.size).toBe(0);
    expect(controller.status()).toMatchObject({ phase: 'online', pending: 0, revision: 2 });
  } finally {
    controller.dispose();
  }
  expect(settled).toHaveLength(1);
  expect(settled[0]).toMatchObject({
    inputId: 1,
    revision: 2,
    cancelRequested: true,
    outcome: 'confirmed',
  });
});

test('disposing in a watch listener gives the next observer one final snapshot', () => {
  const client = createWatchClient({
    transport: { watch: () => true },
    session: { generation },
    authorization: 'audit',
  });
  const first: string[] = [];
  const second: string[] = [];
  client.subscribe(() => {
    const { phase } = client.status();
    first.push(phase);
    if (phase === 'ready') client.dispose();
  });
  client.subscribe(() => {
    second.push(client.status().phase);
  });
  client.receive({
    kind: 'watch-ready',
    channel: 1,
    maxWatches: 2,
    maxWatchCells: 1,
    maxTotalCells: 2,
    maxCredit: 1,
  });
  expect(first).toEqual(['ready', 'disposed']);
  expect(second).toEqual(['disposed']);
});

for (const port of ['grant', 'sheet'] as const)
  test('a bridge disposed inside ' + port + ' starts no further read', async () => {
    const calls: string[] = [];
    const bridge = createConnectionBridge({
      session: { handle, revision: 1 },
      scheduler: new Clock(),
      send() {},
      grant() {
        calls.push('grant');
        if (port === 'grant') bridge.dispose();
        return 'local';
      },
      sheetOrdinal() {
        calls.push('sheet');
        if (port === 'sheet') bridge.dispose();
        return 0;
      },
      access: {
        read: async () => {
          calls.push('read');
          return { ok: false, failure: 'busy' };
        },
        write: async () => {
          throw new Error('unexpected');
        },
      },
    });
    bridge.receive({
      kind: 'view',
      generation,
      revision: 1,
      viewId: 1,
      sheet: 'S',
      range: range(0),
      credit: 1,
    });
    await bridge.settled();
    expect(calls).toEqual(port === 'grant' ? ['sheet', 'grant'] : ['sheet']);
  });

test('a binding disposed in the grant callback starts no further calculation', async () => {
  const calls: string[] = [];
  const conn = bindWorkbookConnection({
    handle,
    generation,
    revision: 1,
    scheduler: new Clock(),
    send() {},
    sheets: ['S'],
    mode: 'manual',
    grant() {
      calls.push('grant');
      conn.dispose();
      return 'local';
    },
    edits: {
      read: async () => {
        throw new Error('unexpected');
      },
      write: async () => {
        throw new Error('unexpected');
      },
      calculate: async () => {
        calls.push('calculate');
        return { ok: false, failure: 'busy', stage: 'execution' };
      },
    },
  });
  conn.bridge.receive({ kind: 'calculate', generation, revision: 1, scope: { kind: 'workbook' } });
  await conn.bridge.settled();
  expect(calls).toEqual(['grant']);
});

test('a bridge disposed during the write grant callback starts no further write', async () => {
  const calls: string[] = [];
  const bridge = createConnectionBridge({
    session: { handle, revision: 1 },
    scheduler: new Clock(),
    send() {},
    grant() {
      calls.push('grant');
      bridge.dispose();
      return 'local';
    },
    sheetOrdinal: () => 0,
    access: {
      read: async () => {
        throw new Error('unexpected');
      },
      write: async () => {
        calls.push('write');
        return { ok: false, failure: 'busy' };
      },
    },
  });
  bridge.receive({
    kind: 'command',
    generation,
    requestId: 1,
    baseRevision: 1,
    command: { kind: 'undo' },
  });
  await bridge.settled();
  expect(calls).toEqual(['grant']);
});

test('a command size callback that ends the session leaves no pending input', () => {
  const controller: ConnectionController = new ConnectionController({
    transport: { send() {} },
    scheduler: new Clock(),
    sizeOf: () => {
      controller.dispose();
      return 32;
    },
  });
  expect(controller.submit({ kind: 'undo' })).toEqual({ ok: false, code: 'disposed' });
  expect(controller.status()).toMatchObject({ pending: 0, pendingBytes: 0, phase: 'disposed' });
});
