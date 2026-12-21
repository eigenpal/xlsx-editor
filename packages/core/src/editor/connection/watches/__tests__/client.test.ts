// The watch client (`client.ts`) against a scripted host: the startup handshake, a watch on D4
// while the grid shows other rows, ordered pages with acknowledgements, loss and resync, stale and
// current values, a new channel, replacement, removal, refusal, denial, another session, bounds
// and send failures. No timer, no network and no server code.

import { describe, expect, test } from 'bun:test';
import type { ConnectionCell } from '../../types.ts';
import { MAX_PAGE_BYTES } from '../../validate.ts';
import { MAX_VIEW_BYTES } from '../../views.ts';
import { createWatchClient, MAX_WATCHES } from '../client.ts';
import type { WatchClientMessage, WatchClientOptions, WatchTarget } from '../types.ts';

const GEN = 'a1b2c3d4e5f60718293a4b5c6d7e8f90';
/** D4: row 3, column 3 (0-based). */
const D4: WatchTarget = { sheet: 'Items', range: { top: 3, left: 3, bottom: 3, right: 3 } };
const BLOCK: WatchTarget = { sheet: 'Items', range: { top: 0, left: 0, bottom: 1, right: 1 } };

function host(options: Partial<WatchClientOptions> = {}) {
  const sent: WatchClientMessage[] = [];
  let accept = true;
  let changes = 0;
  const client = createWatchClient({
    transport: {
      watch: (m) => {
        if (!accept) return false;
        sent.push(m);
        return true;
      },
    },
    session: { generation: GEN },
    authorization: 'audit',
    ...options,
  });
  client.subscribe(() => (changes += 1));
  let channel = 0;
  const h = {
    client,
    sent,
    changes: () => changes,
    refuseSends: (v: boolean) => (accept = !v),
    /** The messages sent since the last call. */
    take() {
      return sent.splice(0);
    },
    ready(bounds: Partial<Record<string, number>> = {}) {
      channel += 1;
      client.receive({
        kind: 'watch-ready',
        channel,
        maxWatches: 16,
        maxWatchCells: 4096,
        maxTotalCells: 16384,
        maxCredit: 4,
        ...bounds,
      });
      return channel;
    },
    page(
      watchId: number,
      version: number,
      sequence: number,
      cells: ConnectionCell[],
      o: {
        last?: boolean;
        revision?: number;
        runId?: number;
        bytes?: number;
        channel?: number;
      } = {}
    ) {
      client.receive({
        kind: 'watch-page',
        channel: o.channel ?? channel,
        watchId,
        version,
        revision: o.revision ?? 1,
        runId: o.runId ?? 0,
        sequence,
        last: o.last ?? true,
        bytes: o.bytes ?? 64,
        cells,
      });
    },
    send(m: Record<string, unknown>) {
      client.receive({ channel, ...m });
    },
  };
  return h;
}

const cell = (row: number, col: number, text: string, state: ConnectionCell['state'] = 'stored') =>
  ({ row, col, text, state }) as ConnectionCell;
const result = (row: number, col: number, text: string): ConnectionCell => ({
  row,
  col,
  text,
  valueKind: 'number',
  state: 'current',
});

describe('construction asks for the session and the authorization', () => {
  const transport = { watch: () => true };
  const session = { generation: GEN };
  test('each is required', () => {
    const cases: [unknown, string][] = [
      [{ session, authorization: 'audit' }, 'watch transport'],
      [{ transport, authorization: 'audit' }, 'watch session'],
      [{ transport, session: { generation: '' }, authorization: 'audit' }, 'watch session'],
      [
        { transport, session: { generation: 'g'.repeat(65) }, authorization: 'audit' },
        'watch session',
      ],
      [{ transport, session }, 'watch authorization'],
      [{ transport, session, authorization: 'editor' }, 'watch authorization'],
      [{ transport, session, authorization: 'audit', credit: 5 }, 'watch credit'],
      [{ transport, session, authorization: 'audit', credit: 0 }, 'watch credit'],
    ];
    for (const [options, message] of cases)
      expect(() => createWatchClient(options as WatchClientOptions)).toThrow(message);
  });
});

describe('startup', () => {
  test('nothing is sent before the host is ready; then each watch subscribes once', () => {
    const h = host({ credit: 2 });
    const d4 = h.client.watch(D4);
    expect(d4).toEqual({ ok: true, key: 1 });
    expect(h.sent).toEqual([]);
    expect(h.client.status()).toEqual({ phase: 'waiting', channel: 0, code: null });
    expect(h.client.read(1)).toMatchObject({ state: 'waiting', cells: 0 });
    h.ready({ maxCredit: 1 });
    expect(h.take()).toEqual([
      { kind: 'watch', watchId: 1, sheet: 'Items', range: D4.range, credit: 1 },
    ]);
    expect(h.client.status()).toEqual({ phase: 'ready', channel: 1, code: null });
    expect(h.client.read(1)).toMatchObject({ state: 'loading' });
    expect(h.client.cell(1, 3, 3)).toEqual({ kind: 'missing' });
  });

  test('a watch on D4 shows its current result; other positions are missing', () => {
    const h = host();
    h.ready();
    const { key } = h.client.watch(D4) as { key: number };
    h.take();
    h.page(1, 1, 0, [result(3, 3, '41')], { revision: 2, runId: 1 });
    expect(h.take()).toEqual([{ kind: 'watch-ack', watchId: 1, version: 1, sequence: 0 }]);
    expect(h.client.read(key)).toMatchObject({ state: 'current', revision: 2, runId: 1, cells: 1 });
    expect(h.client.cell(key, 3, 3)).toEqual({
      kind: 'cell',
      fresh: 'current',
      cell: result(3, 3, '41'),
    });
    // The grid shows rows 20 to 40: the watch does not hold them.
    expect(h.client.cell(key, 20, 3)).toEqual({ kind: 'missing' });
    expect(h.changes()).toBeGreaterThan(0);
  });
});

describe('ordered pages', () => {
  test('a delivery shows only when its last page arrives; each page is acknowledged in order', () => {
    const h = host();
    h.ready();
    h.client.watch(BLOCK);
    h.take();
    h.page(1, 1, 0, [cell(0, 0, 'a')], { last: false });
    expect(h.client.read(1)).toMatchObject({ state: 'loading', cells: 0 });
    expect(h.client.cell(1, 0, 0)).toEqual({ kind: 'missing' });
    h.page(1, 1, 1, [cell(1, 1, 'd')], { last: true });
    expect(h.take()).toEqual([
      { kind: 'watch-ack', watchId: 1, version: 1, sequence: 0 },
      { kind: 'watch-ack', watchId: 1, version: 1, sequence: 1 },
    ]);
    expect(h.client.read(1)).toMatchObject({ state: 'current', cells: 2 });
    expect(h.client.cell(1, 0, 1)).toEqual({ kind: 'empty', fresh: 'current' });
    expect(h.client.cell(1, 1, 1)).toMatchObject({ kind: 'cell', cell: { text: 'd' } });
    expect(h.client.counters()).toMatchObject({ pages: 2, acks: 2, bad: 0 });
  });

  test('a repeated page, an older version and a page of a complete delivery are late', () => {
    const h = host();
    h.ready();
    h.client.watch(BLOCK);
    h.take();
    h.page(1, 2, 0, [cell(0, 0, 'a')], { last: false });
    h.page(1, 2, 0, [cell(0, 0, 'a')], { last: false });
    h.page(1, 1, 0, [cell(0, 0, 'old')]);
    h.page(1, 2, 1, [cell(1, 0, 'c')]);
    h.page(1, 2, 1, [cell(1, 0, 'c')]);
    expect(h.client.counters()).toMatchObject({ late: 3, pages: 2, acks: 2, resyncs: 0 });
    expect(h.client.cell(1, 0, 0)).toMatchObject({ kind: 'cell', cell: { text: 'a' } });
  });
});

describe('loss and resync', () => {
  test('a gap asks for a new delivery; the rest of that version is dropped', () => {
    const h = host();
    h.ready();
    h.client.watch(BLOCK);
    h.take();
    h.page(1, 1, 0, [cell(0, 0, 'a')], { last: false });
    h.page(1, 1, 2, [cell(1, 1, 'd')]);
    expect(h.take()).toEqual([
      { kind: 'watch-ack', watchId: 1, version: 1, sequence: 0 },
      { kind: 'watch-resync', watchId: 1, version: 1 },
    ]);
    h.page(1, 1, 1, [cell(0, 1, 'b')], { last: false });
    expect(h.take()).toEqual([]);
    expect(h.client.read(1)).toMatchObject({ state: 'loading' });
    h.page(1, 2, 0, [cell(0, 0, 'A'), cell(1, 1, 'D')]);
    expect(h.client.read(1)).toMatchObject({ state: 'current', cells: 2 });
    expect(h.client.counters()).toMatchObject({ resyncs: 1, bad: 0 });
  });

  test('the first page of a delivery that is not sequence 0 asks for that version again', () => {
    const h = host();
    h.ready();
    h.client.watch(BLOCK);
    h.take();
    h.page(1, 3, 1, [cell(1, 1, 'd')]);
    expect(h.take()).toEqual([{ kind: 'watch-resync', watchId: 1, version: 3 }]);
  });

  test('a page that breaks the order asks for a new delivery and counts as bad', () => {
    const breaks: [string, (h: ReturnType<typeof host>) => void][] = [
      ['another revision', (h) => h.page(1, 1, 1, [cell(1, 1, 'd')], { revision: 2 })],
      ['another run', (h) => h.page(1, 1, 1, [cell(1, 1, 'd')], { runId: 4 })],
      ['a cell outside the range', (h) => h.page(1, 1, 1, [cell(2, 0, 'x')])],
      ['a step back', (h) => h.page(1, 1, 1, [cell(0, 0, 'again')])],
      ['an empty page before the last', (h) => h.page(1, 1, 1, [], { last: false })],
    ];
    for (const [name, step] of breaks) {
      const h = host();
      h.ready();
      h.client.watch(BLOCK);
      h.take();
      h.page(1, 1, 0, [cell(0, 1, 'b')], { last: false });
      h.take();
      step(h);
      expect([name, h.take()]).toEqual([name, [{ kind: 'watch-resync', watchId: 1, version: 1 }]]);
      expect(h.client.counters().bad).toBe(1);
    }
  });

  test('a new delivery of an older revision or run is refused', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.page(1, 1, 0, [cell(3, 3, '1')], { revision: 5, runId: 2 });
    h.take();
    h.page(1, 2, 0, [cell(3, 3, '0')], { revision: 4, runId: 9 });
    h.page(1, 3, 0, [cell(3, 3, '0')], { revision: 5, runId: 1 });
    expect(h.take()).toEqual([
      { kind: 'watch-resync', watchId: 1, version: 2 },
      { kind: 'watch-resync', watchId: 1, version: 3 },
    ]);
    expect(h.client.read(1)).toMatchObject({ state: 'stale', revision: 5, runId: 2 });
  });

  test('a delivery over the byte bound of a view is refused', () => {
    const h = host();
    h.ready();
    const wide: WatchTarget = { sheet: 'Items', range: { top: 0, left: 0, bottom: 0, right: 99 } };
    h.client.watch(wide);
    const pages = Math.ceil(MAX_VIEW_BYTES / MAX_PAGE_BYTES);
    for (let i = 0; i < pages; i += 1)
      h.page(1, 1, i, [cell(0, i, 'x')], { last: false, bytes: MAX_PAGE_BYTES });
    expect(h.client.counters()).toMatchObject({ pages, resyncs: 0 });
    h.page(1, 1, pages, [cell(0, pages, 'x')], { last: true, bytes: 1 });
    expect(h.sent.at(-1)).toEqual({ kind: 'watch-resync', watchId: 1, version: 1 });
  });
});

describe('stale and current values', () => {
  test('a stale notice keeps the old value as stale until the next complete delivery', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.page(1, 1, 0, [result(3, 3, '41')], { revision: 2, runId: 1 });
    h.send({ kind: 'watch-stale', watchId: 1, version: 1, revision: 3 });
    expect(h.client.read(1)).toMatchObject({ state: 'stale', revision: 2 });
    expect(h.client.cell(1, 3, 3)).toMatchObject({ kind: 'cell', fresh: 'stale' });
    // The cell still says it was a result; the delivery says it may be old.
    expect(h.client.cell(1, 3, 3)).toMatchObject({ cell: { state: 'current' } });
    h.page(1, 2, 0, [cell(3, 3, '41', 'stale')], { revision: 3, runId: 1 });
    expect(h.client.read(1)).toMatchObject({ state: 'current', revision: 3 });
    expect(h.client.cell(1, 3, 3)).toMatchObject({ fresh: 'current', cell: { state: 'stale' } });
  });

  test('a new delivery without a notice also makes the held values stale while it runs', () => {
    const h = host();
    h.ready();
    h.client.watch(BLOCK);
    h.page(1, 1, 0, [cell(0, 0, 'a')]);
    h.page(1, 2, 0, [cell(0, 0, 'A')], { last: false, runId: 1 });
    expect(h.client.read(1)).toMatchObject({ state: 'stale', runId: 0 });
    expect(h.client.cell(1, 0, 0)).toMatchObject({ fresh: 'stale', cell: { text: 'a' } });
  });

  test('a stale notice ends a delivery in progress; older and unknown versions do not count', () => {
    const h = host();
    h.ready();
    h.client.watch(BLOCK);
    h.page(1, 1, 0, [cell(0, 0, 'a')]);
    h.page(1, 2, 0, [cell(0, 0, 'b')], { last: false });
    h.send({ kind: 'watch-stale', watchId: 1, version: 2, revision: 2 });
    h.page(1, 2, 1, [cell(1, 1, 'late')]);
    expect(h.client.read(1)).toMatchObject({ state: 'stale', cells: 1 });
    h.send({ kind: 'watch-stale', watchId: 1, version: 9, revision: 2 });
    expect(h.client.counters()).toMatchObject({ late: 1, bad: 1 });
  });
});

describe('channels', () => {
  test('an offline replacement takes precedence over a request without a reply', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.client.replace(1, BLOCK);
    h.client.channelDown();
    h.take();
    const target = { sheet: 'Items', range: { top: 2, left: 2, bottom: 2, right: 2 } };
    expect(h.client.replace(1, target).ok).toBe(true);
    h.ready();
    expect(h.take()).toEqual([{ kind: 'watch', watchId: 1, ...target, credit: 4 }]);
    expect(h.client.read(1)).toMatchObject({ state: 'loading', target });
  });

  test('a watch that a reply adds during reconnect subscribes only once', () => {
    const ids: number[] = [];
    const h = host({
      transport: {
        watch(m) {
          if (m.kind === 'watch') {
            ids.push(m.watchId);
            if (m.watchId === 1)
              h.send({ kind: 'watch-refused', watchId: 1, code: 'unknown-sheet' });
          }
          return true;
        },
      },
    });
    h.client.watch(D4);
    let replaced = false;
    h.client.subscribe(() => {
      if (replaced || !ids.length) return;
      replaced = true;
      h.client.remove(1);
      expect(h.client.watch(BLOCK).ok).toBe(true);
    });
    h.ready({ maxWatches: 1 });
    expect(ids).toEqual([1, 2]);
  });

  test('a new channel subscribes again from id 1; held values stay stale until delivered', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.page(1, 1, 0, [result(3, 3, '41')]);
    h.take();
    h.ready();
    expect(h.take()).toEqual([
      { kind: 'watch', watchId: 1, sheet: 'Items', range: D4.range, credit: 4 },
    ]);
    expect(h.client.read(1)).toMatchObject({ state: 'stale' });
    // A message of the old channel is late.
    h.page(1, 2, 0, [result(3, 3, '99')], { channel: 1 });
    expect(h.client.cell(1, 3, 3)).toMatchObject({ fresh: 'stale', cell: { text: '41' } });
    h.page(1, 1, 0, [result(3, 3, '42')]);
    expect(h.client.cell(1, 3, 3)).toMatchObject({ fresh: 'current', cell: { text: '42' } });
  });

  test('a lost channel stops everything until the next ready; an old ready is late', () => {
    const h = host();
    h.ready();
    h.ready();
    h.client.watch(D4);
    h.page(1, 1, 0, [result(3, 3, '41')]);
    h.take();
    h.client.channelDown();
    expect(h.client.status().phase).toBe('offline');
    expect(h.client.read(1)).toMatchObject({ state: 'stale' });
    h.page(1, 2, 0, [result(3, 3, '50')]);
    h.client.receive({
      kind: 'watch-ready',
      channel: 1,
      maxWatches: 1,
      maxWatchCells: 1,
      maxTotalCells: 1,
      maxCredit: 1,
    });
    expect(h.take()).toEqual([]);
    expect(h.client.counters().late).toBe(2);
    h.ready();
    expect(h.take()).toHaveLength(1);
  });

  test('a message of a channel that sent no ready, or of an unknown watch, is bad', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.page(1, 1, 0, [], { channel: 2 });
    h.page(2, 1, 0, []);
    h.client.receive({ kind: 'watch-page' });
    expect(h.client.counters()).toMatchObject({ bad: 3, pages: 0 });
  });

  test('a send that fails waits for the next ready, then subscribes again', () => {
    const h = host();
    h.ready();
    h.refuseSends(true);
    expect(h.client.watch(D4).ok).toBe(true);
    expect(h.client.status().phase).toBe('offline');
    expect(h.client.read(1)).toMatchObject({ state: 'waiting' });
    h.refuseSends(false);
    h.ready();
    expect(h.take()).toEqual([
      { kind: 'watch', watchId: 1, sheet: 'Items', range: D4.range, credit: 4 },
    ]);
    expect(h.client.counters().sendFailures).toBe(1);
  });

  test('a transport that throws counts as a failed send', () => {
    const client = createWatchClient({
      transport: {
        watch: () => {
          throw new Error('down');
        },
      },
      session: { generation: GEN },
      authorization: 'audit',
    });
    client.watch(D4);
    client.receive({
      kind: 'watch-ready',
      channel: 1,
      maxWatches: 4,
      maxWatchCells: 4,
      maxTotalCells: 4,
      maxCredit: 4,
    });
    expect(client.status().phase).toBe('offline');
  });
});

describe('replacement and removal', () => {
  test('a replacement keeps the old values until the host removes the old watch', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.page(1, 1, 0, [result(3, 3, '41')]);
    h.take();
    const E4: WatchTarget = { sheet: 'Items', range: { top: 3, left: 4, bottom: 3, right: 4 } };
    expect(h.client.replace(1, E4)).toEqual({ ok: true, key: 1 });
    expect(h.take()).toEqual([
      { kind: 'watch', watchId: 2, sheet: 'Items', range: E4.range, credit: 4, replaces: 1 },
    ]);
    expect(h.client.replace(1, D4)).toEqual({ ok: false, code: 'busy' });
    expect(h.client.read(1)).toMatchObject({ state: 'current', target: D4 });
    h.send({ kind: 'watch-removed', watchId: 1 });
    expect(h.client.read(1)).toMatchObject({ state: 'loading', target: E4, cells: 0 });
    expect(h.client.cell(1, 3, 3)).toEqual({ kind: 'missing' });
    h.page(2, 1, 0, [result(3, 4, '7')]);
    expect(h.client.cell(1, 3, 4)).toMatchObject({ fresh: 'current', cell: { text: '7' } });
  });

  test('a refused replacement keeps the old watch and names the refusal', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.page(1, 1, 0, [result(3, 3, '41')]);
    h.client.replace(1, BLOCK);
    h.send({ kind: 'watch-refused', watchId: 2, code: 'too-many' });
    expect(h.client.read(1)).toMatchObject({ state: 'current', target: D4, refusal: 'too-many' });
    h.page(1, 2, 0, [result(3, 3, '42')]);
    expect(h.client.cell(1, 3, 3)).toMatchObject({ cell: { text: '42' } });
  });

  test('an old watch that ends while its replacement waits hands over to it', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.client.replace(1, BLOCK);
    h.send({ kind: 'watch-refused', watchId: 1, code: 'busy' });
    expect(h.client.read(1)).toMatchObject({ state: 'loading', target: BLOCK, refusal: 'busy' });
    h.page(2, 1, 0, [cell(0, 0, 'a')]);
    expect(h.client.read(1)).toMatchObject({ state: 'current' });
  });

  test('a replacement without a channel applies at once and at the next ready', () => {
    const h = host();
    h.client.watch(D4);
    expect(h.client.replace(1, BLOCK).ok).toBe(true);
    h.ready();
    expect(h.take()).toEqual([
      { kind: 'watch', watchId: 1, sheet: 'Items', range: BLOCK.range, credit: 4 },
    ]);
  });

  test('a replacement that had no answer when the channel was lost applies at the next ready', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.page(1, 1, 0, [result(3, 3, '41')]);
    h.client.replace(1, BLOCK);
    h.client.channelDown();
    h.take();
    h.ready();
    expect(h.take()).toEqual([
      { kind: 'watch', watchId: 1, sheet: 'Items', range: BLOCK.range, credit: 4 },
    ]);
    expect(h.client.read(1)).toMatchObject({ state: 'loading', target: BLOCK, cells: 0 });
  });

  test('a removal unsubscribes, drops the values at once, and later pages are late', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.page(1, 1, 0, [result(3, 3, '41')]);
    h.take();
    expect(h.client.remove(1)).toBe(true);
    expect(h.client.remove(1)).toBe(false);
    expect(h.take()).toEqual([{ kind: 'unwatch', watchId: 1 }]);
    expect(h.client.read(1)).toBeNull();
    expect(h.client.cell(1, 3, 3)).toEqual({ kind: 'missing' });
    h.page(1, 2, 0, [result(3, 3, '42')]);
    h.send({ kind: 'watch-removed', watchId: 1 });
    expect(h.take()).toEqual([]);
    expect(h.client.counters()).toMatchObject({ late: 1, bad: 0 });
  });

  test('a removal with a waiting replacement unsubscribes both', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.client.replace(1, BLOCK);
    h.take();
    h.client.remove(1);
    expect(h.take()).toEqual([
      { kind: 'unwatch', watchId: 1 },
      { kind: 'unwatch', watchId: 2 },
    ]);
  });

  test('a removal that the host did not ask for ends the watch', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.page(1, 1, 0, [result(3, 3, '41')]);
    h.send({ kind: 'watch-removed', watchId: 1 });
    expect(h.client.read(1)).toMatchObject({ state: 'refused', refusal: 'unavailable' });
    expect(h.client.counters().bad).toBe(1);
  });
});

describe('refusal and denial', () => {
  test('a refusal ends the watch with stale values; a new channel does not subscribe it', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.page(1, 1, 0, [result(3, 3, '41')]);
    h.send({ kind: 'watch-refused', watchId: 1, code: 'busy' });
    expect(h.client.read(1)).toMatchObject({ state: 'refused', refusal: 'busy' });
    expect(h.client.cell(1, 3, 3)).toMatchObject({ fresh: 'stale' });
    h.take();
    h.ready();
    expect(h.take()).toEqual([]);
    // The caller can ask again, as a new subscription.
    expect(h.client.replace(1, D4).ok).toBe(true);
    expect(h.take()).toEqual([
      { kind: 'watch', watchId: 1, sheet: 'Items', range: D4.range, credit: 4 },
    ]);
  });

  test('a denial ends every watch, drops every value and sends nothing again', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.page(1, 1, 0, [result(3, 3, '41')]);
    h.take();
    h.send({ kind: 'watch-denied', code: 'revoked' });
    expect(h.client.status()).toEqual({ phase: 'denied', channel: 1, code: 'revoked' });
    expect(h.client.read(1)).toMatchObject({ state: 'ended', cells: 0 });
    expect(h.client.cell(1, 3, 3)).toEqual({ kind: 'missing' });
    expect(h.client.watch(BLOCK)).toEqual({ ok: false, code: 'denied' });
    expect(h.client.replace(1, BLOCK)).toEqual({ ok: false, code: 'denied' });
    h.ready();
    h.client.remove(1);
    expect(h.take()).toEqual([]);
  });

  test('a close and another session end the client; the same session changes nothing', () => {
    const closed = host();
    closed.ready();
    closed.client.watch(D4);
    closed.send({ kind: 'watch-closed', code: 'epoch' });
    expect(closed.client.status()).toMatchObject({ phase: 'closed', code: 'epoch' });

    const other = host();
    other.ready();
    other.client.watch(D4);
    other.page(1, 1, 0, [result(3, 3, '41')]);
    expect(other.client.observeSession(GEN)).toBe(true);
    expect(other.client.read(1)).toMatchObject({ state: 'current' });
    expect(other.client.observeSession('ffffffffffffffffffffffffffffffff')).toBe(false);
    expect(other.client.status()).toMatchObject({ phase: 'closed', code: 'session' });
    expect(other.client.cell(1, 3, 3)).toEqual({ kind: 'missing' });
  });

  test('a disposal ends every watch silently', () => {
    const h = host();
    h.ready();
    h.client.watch(D4);
    h.take();
    h.client.dispose();
    expect(h.take()).toEqual([]);
    expect(h.client.status().phase).toBe('disposed');
    expect(h.client.watch(D4)).toEqual({ ok: false, code: 'disposed' });
  });
});

describe('bounds', () => {
  test('the host bounds refuse a call before anything is sent', () => {
    const h = host();
    h.ready({ maxWatches: 2, maxWatchCells: 4, maxTotalCells: 5 });
    h.take();
    const big: WatchTarget = { sheet: 'Items', range: { top: 0, left: 0, bottom: 0, right: 4 } };
    expect(h.client.watch(big)).toEqual({ ok: false, code: 'too-large' });
    expect(h.client.watch(BLOCK).ok).toBe(true);
    expect(h.client.watch(BLOCK)).toEqual({ ok: false, code: 'too-many' });
    expect(h.client.watch(D4).ok).toBe(true);
    expect(h.client.watch(D4)).toEqual({ ok: false, code: 'too-many' });
    expect(h.client.watch({ sheet: '', range: D4.range })).toEqual({ ok: false, code: 'target' });
    expect(h.client.replace(9, D4)).toEqual({ ok: false, code: 'unknown' });
    expect(h.take()).toHaveLength(2);
  });

  test('the client holds at most its own number of watches, whatever the host allows', () => {
    const h = host();
    h.ready({ maxWatches: 1000 });
    for (let i = 0; i < MAX_WATCHES; i += 1) expect(h.client.watch(D4).ok).toBe(true);
    expect(h.client.watch(D4)).toEqual({ ok: false, code: 'too-many' });
  });
});
