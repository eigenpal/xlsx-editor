// The connection controller against a deterministic host: opt-in, revisions and generations,
// views, the handoff after a write, exact retries, reconnect, disposal of offline input, refusals
// and late replies. Each case checks what was sent, what the editor reads, and the trace.

import { describe, expect, test } from 'bun:test';
import { MAX_PENDING_INPUTS, MAX_SENDS, RECEIPT_WAIT_MS } from '../controller.ts';
import { cell, edit, GEN, GEN2, opened, page, receipt, setup } from './harness.ts';

const VIEW = { top: 0, left: 0, bottom: 9, right: 4 };

/** A controller that is online at revision 5, with a view of `Items`. */
function online() {
  const h = setup();
  h.c.setView('Items', VIEW);
  h.c.connect();
  h.c.receive(opened(5));
  return h;
}

describe('opt-in', () => {
  test('nothing is sent before connect, also for queued input and a view', () => {
    const h = setup();
    expect(h.c.submit(edit('B2', 4)).ok).toBe(true);
    h.c.setView('Items', VIEW);
    expect(h.sent).toEqual([]);
    expect(h.c.status().phase).toBe('idle');
    h.c.connect();
    expect(h.sent).toEqual([
      { kind: 'hello', textConversion: true, generation: null, lastRequestId: 0 },
    ]);
  });

  test('the first open binds the generation and revision, then the view and queued input go', () => {
    const h = setup();
    h.c.submit(edit('B2', 4));
    h.c.setView('Items', VIEW);
    h.c.connect();
    h.c.receive(opened(5));
    expect(h.c.status()).toMatchObject({
      phase: 'online',
      generation: GEN,
      revision: 5,
      pending: 1,
    });
    expect(h.lastView()).toMatchObject({ revision: 5, viewId: 1, sheet: 'Items' });
    expect(h.lastCommand()).toMatchObject({ generation: GEN, requestId: 1, baseRevision: 5 });
  });
});

describe('the handoff after a write', () => {
  test('one command in flight; a receipt confirms it, stales results and asks for a new view', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    h.c.submit(edit('B3', 5));
    expect(h.of('command').length).toBe(1);
    expect(h.c.pending().map((p) => p.state)).toEqual(['in-flight', 'queued']);
    h.c.receive(receipt(1, 5));
    expect(h.c.status()).toMatchObject({ revision: 6, calculation: 'stale', pending: 1 });
    // The old view goes, and a new one is bound to the new revision.
    expect(h.of('release-view').at(-1)).toMatchObject({ viewId: 1 });
    expect(h.lastView()).toMatchObject({ viewId: 2, revision: 6 });
    // The next command takes the next request id and the confirmed revision as its base.
    expect(h.lastCommand()).toMatchObject({ requestId: 2, baseRevision: 6 });
    h.c.receive(receipt(2, 6));
    expect(h.c.status()).toMatchObject({ revision: 7, pending: 0 });
  });

  test('a no-op keeps the revision and the results', () => {
    const h = online();
    h.c.submit(edit('B2', 2));
    h.c.receive(receipt(1, 5, false, 'no-op'));
    expect(h.c.status()).toMatchObject({ revision: 5, calculation: 'stored', pending: 0 });
    expect(h.of('view').length).toBe(1);
  });

  test('an invalidation of a newer revision stales results; an older one is late', () => {
    const h = online();
    h.c.receive({
      kind: 'invalidated',
      generation: GEN,
      revision: 7,
      invalidation: { scope: 'workbook' },
    });
    expect(h.c.status()).toMatchObject({ revision: 7, calculation: 'stale' });
    expect(h.lastView().revision).toBe(7);
    h.c.receive({
      kind: 'invalidated',
      generation: GEN,
      revision: 6,
      invalidation: { scope: 'workbook' },
    });
    expect(h.c.status().revision).toBe(7);
  });
});

describe('exact retries', () => {
  test('a missing receipt resends the identical message, a bounded number of times', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    const first = h.lastCommand();
    let wait = RECEIPT_WAIT_MS;
    for (let i = 1; i < MAX_SENDS; i += 1) {
      h.scheduler.advance(wait);
      wait *= 2;
    }
    const commands = h.of('command');
    expect(commands.length).toBe(MAX_SENDS);
    for (const m of commands) expect(m).toBe(first);
    h.scheduler.advance(wait);
    expect(h.of('command').length).toBe(MAX_SENDS);
    expect(h.c.status()).toMatchObject({ phase: 'failed', error: 'retry-exhausted', pending: 1 });
  });

  test('a duplicate receipt of a retry confirms the input once; a second one is late', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    h.scheduler.advance(RECEIPT_WAIT_MS);
    h.c.receive(receipt(1, 5, true));
    h.c.receive(receipt(1, 5, true));
    expect(h.c.status()).toMatchObject({ revision: 6, pending: 0 });
    const events = h.c.trace().records.map((r) => r.event);
    expect(events.filter((e) => e === 'duplicate').length).toBe(1);
    expect(events.filter((e) => e === 'late').length).toBe(1);
    expect(events.filter((e) => e === 'retry').length).toBe(1);
  });

  test('busy: the same request goes again after a wait', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    const first = h.lastCommand();
    h.c.receive({ kind: 'refused', generation: GEN, requestId: 1, code: 'busy', revision: 5 });
    expect(h.of('command').length).toBe(1);
    h.scheduler.advance(RECEIPT_WAIT_MS);
    expect(h.of('command')).toEqual([first, first]);
    expect(h.lastCommand()).toBe(first);
  });
});

describe('reconnect', () => {
  test('a receipt that the writer recorded before the loss confirms the input once, unsent', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    h.c.channelDown();
    expect(h.c.status().phase).toBe('offline');
    h.scheduler.advance(RECEIPT_WAIT_MS * 10);
    expect(h.of('command').length).toBe(1);
    h.c.channelUp();
    expect(h.sent.at(-1)).toEqual({
      kind: 'hello',
      textConversion: true,
      generation: GEN,
      lastRequestId: 0,
    });
    h.c.receive(opened(6, 1, [{ requestId: 1, baseRevision: 5 }]));
    expect(h.c.status()).toMatchObject({ phase: 'online', revision: 6, pending: 0 });
    expect(h.of('command').length).toBe(1);
    expect(h.c.trace().records.some((r) => r.event === 'recovered')).toBe(true);
  });

  test('a request that the writer did not record goes again, identical', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    const first = h.lastCommand();
    h.c.channelDown();
    h.c.channelUp();
    h.c.receive(opened(5, 0));
    expect(h.of('command')).toEqual([first, first]);
    expect(h.lastCommand()).toBe(first);
  });

  test('a receipt that left the window: the outcome is unknown, the input is kept, nothing replays', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    h.c.channelDown();
    h.c.channelUp();
    h.c.receive(
      opened(9, 4, [
        { requestId: 3, baseRevision: 7 },
        { requestId: 4, baseRevision: 8 },
      ])
    );
    expect(h.c.status()).toMatchObject({
      phase: 'resync-required',
      error: 'request-expired',
      pending: 0,
    });
    expect(h.c.unconfirmed().map((i) => i.reason)).toEqual(['request-expired']);
    expect(h.of('command').length).toBe(1);
    h.c.resync();
    expect(h.sent.at(-1)).toEqual({
      kind: 'hello',
      textConversion: true,
      generation: GEN,
      lastRequestId: 4,
    });
  });

  test('another generation keeps every old input for correction and replays none', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    h.c.submit(edit('B3', 6));
    h.c.channelDown();
    h.c.channelUp();
    h.c.receive(opened(0, 0, [], GEN2));
    expect(h.c.status()).toMatchObject({
      phase: 'online',
      generation: GEN2,
      revision: 0,
      pending: 0,
    });
    expect(h.c.status().error).toBe('generation-changed');
    expect(h.c.unconfirmed().map((i) => i.inputId)).toEqual([1, 2]);
    expect(h.of('command').length).toBe(1);
    expect(h.lastView()).toMatchObject({ generation: GEN2, revision: 0 });
  });
});

describe('offline input and cancellation', () => {
  test('offline input waits, and the user can drop it before it is sent', () => {
    const h = online();
    h.c.channelDown();
    const a = h.c.submit(edit('B2', 4));
    const b = h.c.submit(edit('B3', 6));
    expect(h.of('command').length).toBe(0);
    expect(h.c.status().pending).toBe(2);
    expect(a.ok && h.c.cancel(a.inputId)).toBe(true);
    expect(h.c.discardQueued()).toBe(1);
    expect(b.ok).toBe(true);
    expect(h.c.status().pending).toBe(0);
    h.c.channelUp();
    h.c.receive(opened(5));
    expect(h.of('command').length).toBe(0);
  });

  test('an input in flight cannot be cancelled: it can have been applied', () => {
    const h = online();
    const a = h.c.submit(edit('B2', 4));
    expect(a.ok && h.c.cancel(a.inputId)).toBe(false);
    expect(h.c.pending()[0]?.state).toBe('in-flight');
  });

  test('the queue is bounded, and a full queue refuses new input instead of dropping any', () => {
    const h = online();
    h.c.channelDown();
    for (let i = 0; i < MAX_PENDING_INPUTS; i += 1) expect(h.c.submit(edit('B2', i)).ok).toBe(true);
    expect(h.c.submit(edit('B2', 99))).toEqual({ ok: false, code: 'queue-full' });
    expect(h.c.status().pending).toBe(MAX_PENDING_INPUTS);
  });

  test('dispose releases the view and the timers, and ignores later replies', () => {
    const h = online();
    let calls = 0;
    h.c.subscribe(() => (calls += 1));
    h.c.submit(edit('B2', 4));
    expect(h.scheduler.timers.size).toBe(1);
    const before = calls;
    h.c.dispose();
    expect(h.of('release-view').at(-1)).toMatchObject({ viewId: 1 });
    expect(h.scheduler.timers.size).toBe(0);
    const sent = h.sent.length;
    h.c.receive(receipt(1, 5));
    h.scheduler.advance(RECEIPT_WAIT_MS * 10);
    expect(h.sent.length).toBe(sent);
    expect(calls).toBe(before + 1);
    expect(h.c.status()).toMatchObject({ phase: 'disposed', pending: 0 });
    expect(h.c.submit(edit('B2', 1))).toEqual({ ok: false, code: 'disposed' });
  });
});

describe('refusals', () => {
  test('a store refusal keeps the input and leaves the request id free', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    h.c.submit(edit('B3', 6));
    h.c.receive({
      kind: 'refused',
      generation: GEN,
      requestId: 1,
      code: 'store-refused',
      revision: 5,
    });
    expect(h.c.unconfirmed()).toMatchObject([{ inputId: 1, reason: 'store-refused' }]);
    expect(h.lastCommand()).toMatchObject({ requestId: 1, baseRevision: 5 });
    expect(h.c.status()).toMatchObject({ revision: 5, error: 'store-refused' });
  });

  test('a stale revision takes the new revision, keeps the input and asks for a new view', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    h.c.receive({
      kind: 'refused',
      generation: GEN,
      requestId: 1,
      code: 'stale-revision',
      revision: 8,
    });
    expect(h.c.status()).toMatchObject({ revision: 8, calculation: 'stale' });
    expect(h.c.unconfirmed()[0]?.reason).toBe('stale-revision');
    expect(h.lastView().revision).toBe(8);
  });

  test('a request gap settles with a hello and sends the input again, first', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    h.c.receive({
      kind: 'refused',
      generation: GEN,
      requestId: 1,
      code: 'request-gap',
      revision: 5,
    });
    expect(h.sent.at(-1)).toMatchObject({ kind: 'hello', lastRequestId: 0 });
    h.c.receive(opened(5, 3, [{ requestId: 3, baseRevision: 4 }]));
    expect(h.lastCommand()).toMatchObject({ requestId: 4, baseRevision: 5 });
  });

  test('forbidden and a denied session stop sending and keep every input', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    h.c.receive({ kind: 'refused', generation: GEN, requestId: 1, code: 'forbidden', revision: 5 });
    expect(h.c.status().phase).toBe('unauthorized');
    expect(h.c.submit(edit('B3', 1))).toEqual({ ok: false, code: 'unauthorized' });
    const g = online();
    g.c.submit(edit('B2', 4));
    g.c.submit(edit('B3', 5));
    g.c.receive({ kind: 'denied', code: 'revoked' });
    expect(g.c.status()).toMatchObject({ phase: 'unauthorized', error: 'revoked', pending: 2 });
    g.scheduler.advance(RECEIPT_WAIT_MS * 10);
    expect(g.of('command').length).toBe(1);
  });

  test('a reused request id is a protocol failure: the input is kept, nothing goes again', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    h.c.receive({
      kind: 'refused',
      generation: GEN,
      requestId: 1,
      code: 'request-reused',
      revision: 5,
    });
    expect(h.c.status().phase).toBe('failed');
    expect(h.c.unconfirmed()[0]?.reason).toBe('request-reused');
  });
});

describe('late and foreign replies', () => {
  test('a reply of another generation or of no request in flight changes nothing', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    h.c.receive({ ...receipt(1, 5), generation: GEN2 } as never);
    h.c.receive(receipt(7, 5));
    h.c.receive({ kind: 'refused', generation: GEN, requestId: 9, code: 'busy', revision: 5 });
    expect(h.c.status()).toMatchObject({ revision: 5, pending: 1 });
    expect(h.c.trace().records.filter((r) => r.event === 'late').length).toBe(3);
  });

  test('a message out of type or bound is dropped whole, with a fault', () => {
    const h = online();
    h.c.receive(JSON.parse('{"__proto__":{"kind":"opened"}}'));
    h.c.receive({ kind: 'receipt', generation: GEN });
    h.c.receive({
      ...receipt(1, 5),
      receipt: {
        requestId: 1,
        baseRevision: 5,
        revision: 9,
        outcome: 'accepted',
        contentDigest: 'x',
      },
    });
    expect(h.c.status()).toMatchObject({ revision: 5, error: 'bad-message' });
  });
});

describe('views', () => {
  test('ordered pages publish one view; a page of an older view is late', () => {
    const h = online();
    h.c.receive(page(1, 5, 0, 0, false, [cell(0, 0, 'Item', 'stored')]));
    expect(h.c.view()).toBeNull();
    expect(h.c.status().view).toBe('loading');
    h.c.receive(page(1, 5, 0, 1, true, [cell(1, 3, '10', 'stored')]));
    expect(h.c.view()?.cells.map((c) => c.text)).toEqual(['Item', '10']);
    expect(h.c.status().view).toBe('current');
    h.c.setView('Items', { top: 10, left: 0, bottom: 19, right: 4 });
    expect(h.c.status().view).toBe('stale');
    h.c.receive(page(1, 5, 0, 0, true, []));
    expect(h.c.view()?.viewId).toBe(1);
    expect(h.c.status().view).toBe('stale');
  });

  test('pages of two results never combine: a new result in the middle is a gap and a new view', () => {
    const h = online();
    h.c.receive(page(1, 5, 1, 0, false, [cell(1, 3, '10')]));
    h.c.receive(page(1, 5, 2, 1, true, [cell(3, 3, '41')]));
    expect(h.c.view()).toBeNull();
    expect(h.c.status().error).toBe('view-gap');
    expect(h.lastView().viewId).toBe(2);
  });

  test('a cell outside the view is refused, and the partial pages go', () => {
    const h = online();
    h.c.receive(page(1, 5, 0, 0, true, [cell(50, 0, 'x')]));
    expect(h.c.view()).toBeNull();
    expect(h.c.status().error).toBe('bad-message');
  });
});

describe('calculation', () => {
  test('manual calculation of the confirmed revision; an older run and an older revision are late', () => {
    const h = online();
    expect(h.c.calculate().ok).toBe(true);
    expect(h.sent.at(-1)).toEqual({
      kind: 'calculate',
      generation: GEN,
      revision: 5,
      scope: { kind: 'workbook' },
    });
    h.c.receive({
      kind: 'calculation',
      generation: GEN,
      revision: 5,
      runId: 2,
      state: 'calculating',
    });
    h.c.receive({ kind: 'calculation', generation: GEN, revision: 5, runId: 1, state: 'current' });
    expect(h.c.status().calculation).toBe('calculating');
    h.c.receive({ kind: 'calculation', generation: GEN, revision: 4, runId: 3, state: 'current' });
    expect(h.c.status().calculation).toBe('calculating');
    h.c.receive({ kind: 'calculation', generation: GEN, revision: 5, runId: 2, state: 'current' });
    expect(h.c.status()).toMatchObject({ calculation: 'current', view: 'loading' });
    expect(h.lastView().viewId).toBe(2);
  });

  test('calculation needs an online session', () => {
    const h = online();
    h.c.channelDown();
    expect(h.c.calculate()).toEqual({ ok: false, code: 'offline' });
  });
});
