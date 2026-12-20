// Flow control of view pages and the bounds of every loop: credit and acknowledgements, a slow
// reader within the credit, repeated and backward page cursors, fresh views after a gap, hellos
// after a request gap, and the sends that one host message can cause.

import { describe, expect, test } from 'bun:test';
import { ConnectionController, MAX_RESYNCS, MAX_VIEW_RESTARTS } from '../controller.ts';
import { MAX_PAGE_BYTES } from '../validate.ts';
import { MAX_OUTSTANDING_PAGES, PageHold } from '../views.ts';
import type { ClientMessage, InputSettlement, PageMessage } from '../types.ts';
import { cell, edit, GEN, ManualScheduler, opened, page, receipt, setup } from './harness.ts';

const VIEW = { top: 0, left: 0, bottom: 9, right: 4 };

function online() {
  const h = setup();
  h.c.setView('Items', VIEW);
  h.c.connect();
  h.c.receive(opened(5));
  return h;
}

const acks = (h: ReturnType<typeof setup>) => h.of('page-ack').map((m) => [m.viewId, m.sequence]);

describe('credit and acknowledgements', () => {
  test('a view gives a credit of four pages; each consumed page is acknowledged once', () => {
    const h = online();
    expect(h.lastView().credit).toBe(MAX_OUTSTANDING_PAGES);
    h.c.receive(page(1, 5, 0, 0, false, [cell(0, 0, 'a')]));
    h.c.receive(page(1, 5, 0, 1, false, [cell(1, 0, 'b')]));
    h.c.receive(page(1, 5, 0, 2, true, [cell(2, 0, 'c')]));
    expect(acks(h)).toEqual([
      [1, 0],
      [1, 1],
      [1, 2],
    ]);
    expect(h.views.map((v) => v.cells.length)).toEqual([3]);
    expect(h.c.status().view).toBe('current');
  });

  test('late, repeated and backward pages are not acknowledged and start nothing', () => {
    const h = online();
    h.c.receive(page(1, 5, 0, 0, false));
    h.c.receive(page(1, 5, 0, 1, false));
    const sent = h.sent.length;
    for (let i = 0; i < 1_000; i += 1) {
      h.c.receive(page(1, 5, 0, i % 2, false));
      h.c.receive(page(9, 5, 0, 0, true));
      h.c.receive(page(1, 4, 0, 0, true));
    }
    expect(h.sent.length).toBe(sent);
    expect(h.c.status()).toMatchObject({ view: 'loading', error: null });
    // The cursor goes on where it was.
    h.c.receive(page(1, 5, 0, 2, true));
    expect(h.c.view()?.viewId).toBe(1);
  });

  test('a repeated last page after publish is late: the view publishes once', () => {
    const h = online();
    h.c.receive(page(1, 5, 0, 0, true, [cell(0, 0, 'a')]));
    for (let i = 0; i < 50; i += 1) h.c.receive(page(1, 5, 0, 0, true, [cell(0, 0, 'a')]));
    expect(h.views.length).toBe(1);
    expect(acks(h).length).toBe(1);
  });
});

describe('a slow reader', () => {
  test('a paused reader holds four pages without acknowledgements, then takes them in order', () => {
    const h = online();
    h.c.pauseViews();
    for (let s = 0; s < MAX_OUTSTANDING_PAGES; s += 1)
      h.c.receive(page(1, 5, 0, s, s === 3, [cell(s, 0, String(s))], MAX_PAGE_BYTES));
    expect(h.c.status()).toMatchObject({ heldPages: 4, view: 'loading' });
    expect(acks(h)).toEqual([]);
    h.c.resumeViews();
    expect(acks(h)).toEqual([
      [1, 0],
      [1, 1],
      [1, 2],
      [1, 3],
    ]);
    expect(h.c.status()).toMatchObject({ heldPages: 0, view: 'current' });
    expect(h.c.view()?.cells.map((c) => c.text)).toEqual(['0', '1', '2', '3']);
  });

  test('a page past the credit is a flow violation: the hold empties and one fresh view goes', () => {
    const h = online();
    h.c.pauseViews();
    for (let s = 0; s < MAX_OUTSTANDING_PAGES; s += 1) h.c.receive(page(1, 5, 0, s, false));
    const views = h.of('view').length;
    h.c.receive(page(1, 5, 0, 4, false));
    expect(h.c.status()).toMatchObject({ heldPages: 0, error: 'flow-violation' });
    expect(h.of('view').length).toBe(views + 1);
    expect(h.of('release-view').at(-1)).toMatchObject({ viewId: 1 });
    expect(acks(h)).toEqual([]);
  });

  test('pages of another view never enter the hold', () => {
    const h = online();
    h.c.pauseViews();
    for (let i = 0; i < 20; i += 1) h.c.receive(page(7, 5, 0, i, false));
    expect(h.c.status().heldPages).toBe(0);
  });

  test('the hold refuses past four pages or past four pages of bytes', () => {
    const hold = new PageHold();
    const p = (bytes: number) => ({ ...(page(1, 1, 0, 0, false) as PageMessage), bytes });
    expect(hold.hold(p(MAX_PAGE_BYTES * 3))).toBe(true);
    expect(hold.hold(p(MAX_PAGE_BYTES + 1))).toBe(false);
    expect(hold.hold(p(MAX_PAGE_BYTES))).toBe(true);
    expect(hold.hold(p(1))).toBe(false);
    expect(hold.take().length).toBe(2);
    for (let i = 0; i < 4; i += 1) expect(hold.hold(p(1))).toBe(true);
    expect(hold.hold(p(1))).toBe(false);
  });

  test('a lost channel drops the held pages: the next session asks for a fresh view', () => {
    const h = online();
    h.c.pauseViews();
    h.c.receive(page(1, 5, 0, 0, false));
    h.c.channelDown();
    expect(h.c.status().heldPages).toBe(0);
    h.c.channelUp();
    h.c.receive(opened(5));
    h.c.resumeViews();
    expect(acks(h)).toEqual([]);
    expect(h.lastView().viewId).toBe(2);
  });
});

describe('a host that answers inside send', () => {
  test('its replies wait until the step ends, in order, and each input settles once', () => {
    const sent: ClientMessage[] = [];
    const settled: InputSettlement[] = [];
    let c: ConnectionController | null = null;
    let revision = 5;
    let last = 0;
    const answer = (m: ClientMessage): unknown[] => {
      if (m.kind === 'hello') return [opened(revision, last)];
      if (m.kind === 'command') {
        last = m.requestId;
        return [receipt(m.requestId, revision++), receipt(m.requestId, revision - 1, true)];
      }
      return [];
    };
    c = new ConnectionController({
      transport: {
        send: (m) => {
          sent.push(m);
          // The reply comes before `send` returns, as a loopback host can do.
          for (const reply of answer(m)) c!.receive(reply);
        },
      },
      scheduler: new ManualScheduler(),
      ports: { settled: (s) => settled.push(s) },
    });
    c.connect();
    for (let i = 0; i < 5; i += 1) c.submit(edit('B2', i));
    expect(settled.map((s) => [s.outcome, s.baseRevision, s.revision])).toEqual([
      ['confirmed', 5, 6],
      ['confirmed', 6, 7],
      ['confirmed', 7, 8],
      ['confirmed', 8, 9],
      ['confirmed', 9, 10],
    ]);
    expect(c.status()).toMatchObject({ phase: 'online', revision: 10, pending: 0, error: null });
    expect(
      sent.filter((m) => m.kind === 'command').map((m) => (m as { requestId: number }).requestId)
    ).toEqual([1, 2, 3, 4, 5]);
  });

  test('more than the bounded inbox inside one send is a flow violation, not growth', () => {
    let c: ConnectionController | null = null;
    c = new ConnectionController({
      transport: {
        send: (m) => {
          if (m.kind === 'hello') for (let i = 0; i < 1_000; i += 1) c!.receive(opened(5));
        },
      },
      scheduler: new ManualScheduler(),
    });
    c.connect();
    expect(c.status()).toMatchObject({ phase: 'online', error: 'flow-violation' });
  });
});

describe('loop bounds', () => {
  test('gaps restart the view a bounded number of times, then the view fails and is released', () => {
    const h = online();
    for (let i = 0; i < 100; i += 1) {
      const id = h.lastView().viewId;
      h.c.receive(page(id, 5, 0, 3, false));
    }
    expect(h.of('view').length).toBe(1 + MAX_VIEW_RESTARTS);
    expect(h.c.status().view).toBe('failed');
    expect(h.of('release-view').at(-1)).toMatchObject({ viewId: 1 + MAX_VIEW_RESTARTS });
    // A new range starts again with a fresh count.
    h.c.setView('Items', { top: 10, left: 0, bottom: 19, right: 4 });
    expect(h.c.status().view).toBe('loading');
    expect(h.lastView().viewId).toBe(2 + MAX_VIEW_RESTARTS);
  });

  test('a published view resets the restart count', () => {
    const h = online();
    for (let round = 0; round < 5; round += 1) {
      for (let i = 0; i < MAX_VIEW_RESTARTS; i += 1)
        h.c.receive(page(h.lastView().viewId, 5, 0, 2, false));
      h.c.receive(page(h.lastView().viewId, 5, 0, 0, true));
      expect(h.c.status().view).toBe('current');
    }
  });

  test('request gaps resync a bounded number of times, then the session fails', () => {
    const h = online();
    h.c.submit(edit('B2', 1));
    for (let i = 0; i < 20; i += 1) {
      h.c.receive({
        kind: 'refused',
        generation: GEN,
        requestId: 1,
        code: 'request-gap',
        revision: 5,
      });
      h.c.receive(opened(5, 0));
    }
    expect(h.of('hello').length).toBe(1 + MAX_RESYNCS);
    expect(h.c.status()).toMatchObject({ phase: 'failed', error: 'resync-exhausted', pending: 1 });
    // The user may try again: one hello, and the input goes first.
    h.c.resync();
    h.c.receive(opened(5, 0));
    h.c.receive(receipt(1, 5));
    expect(h.settled).toMatchObject([{ inputId: 1, outcome: 'confirmed' }]);
  });

  test('an older open of the same generation is late: the client never goes back', () => {
    const h = online();
    h.c.submit(edit('B2', 1));
    h.c.receive(receipt(1, 5));
    h.c.channelDown();
    h.c.channelUp();
    h.c.receive(opened(5, 0));
    expect(h.c.status()).toMatchObject({ phase: 'connecting', revision: 6 });
    h.c.receive(opened(6, 1));
    expect(h.c.status().phase).toBe('online');
  });

  test('each host message causes at most three sends, whatever it says', () => {
    const h = online();
    let seed = 99;
    const rand = (n: number) => {
      seed = (seed * 1_103_515_245 + 12_345) % 2 ** 31;
      return seed % n;
    };
    const codes = ['busy', 'store-refused', 'stale-revision', 'request-gap', 'stale-generation'];
    for (let i = 0; i < 3_000; i += 1) {
      if (rand(4) === 0) h.c.submit(edit('B2', i));
      if (h.c.status().phase === 'failed' || h.c.status().phase === 'resync-required') h.c.resync();
      const kind = rand(6);
      const id = 1 + rand(6);
      const rev = 5 + rand(4);
      const m =
        kind === 0
          ? opened(rev, rand(3))
          : kind === 1
            ? receipt(id, rev, rand(2) === 0)
            : kind === 2
              ? {
                  kind: 'refused',
                  generation: GEN,
                  requestId: id,
                  code: codes[rand(5)],
                  revision: rev,
                }
              : kind === 3
                ? page(rand(8), rev, rand(2), rand(3), rand(2) === 0, [cell(rand(12), 0, 'x')])
                : kind === 4
                  ? {
                      kind: 'invalidated',
                      generation: GEN,
                      revision: rev,
                      invalidation: { scope: 'workbook' },
                    }
                  : {
                      kind: 'calculation',
                      generation: GEN,
                      revision: rev,
                      runId: rand(3),
                      state: 'current',
                    };
      const before = h.sent.length;
      h.c.receive(m);
      expect(h.sent.length - before).toBeLessThanOrEqual(3);
      expect(h.c.status().pending).toBeLessThanOrEqual(8);
    }
  });
});
