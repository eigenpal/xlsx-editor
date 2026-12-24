// Parity with the host bridge contract (server `workbook-connection/contract.ts`): a typed view
// refusal, an optional calculation reason, the run id of stored pages, stored error values, no
// writer token in any client state, and a `closed` refusal that keeps its input unsettled.

import { describe, expect, test } from 'bun:test';
import { hostMessage } from '../validate.ts';
import { cell, edit, GEN, opened, page, receipt, setup } from './harness.ts';

const VIEW = { top: 0, left: 0, bottom: 9, right: 4 };

function online() {
  const h = setup();
  h.c.setView('Items', VIEW);
  h.c.connect();
  h.c.receive(opened(5));
  return h;
}

const refusedView = <C extends string>(viewId: number, code: C, revision = 5) => ({
  kind: 'view-refused' as const,
  generation: GEN,
  viewId,
  revision,
  code,
});
const calculation = <S extends string, R extends string = never>(
  runId: number,
  state: S,
  reason?: R,
  revision = 5
) => ({
  kind: 'calculation' as const,
  generation: GEN,
  revision,
  runId,
  state,
  ...(reason === undefined ? {} : { reason }),
});

describe('the checks of the new fields', () => {
  test('a view refusal reads with each code, and anything else is refused whole', () => {
    for (const code of [
      'unknown-sheet',
      'too-large',
      'forbidden',
      'unavailable',
      'closed',
    ] as const)
      expect(hostMessage(refusedView(1, code))).toEqual(refusedView(1, code));
    for (const bad of [
      refusedView(1, 'other'),
      refusedView(0, 'closed'),
      { ...refusedView(1, 'closed'), revision: -1 },
      { kind: 'view-refused', generation: GEN, viewId: 1, code: 'closed' },
    ])
      expect(hostMessage(bad)).toBeNull();
  });

  test('a calculation reason is optional, and only a known one reads', () => {
    expect(hostMessage(calculation(1, 'failed'))).toEqual(calculation(1, 'failed'));
    for (const reason of ['forbidden', 'busy', 'limits', 'unavailable'] as const)
      expect(hostMessage(calculation(1, 'failed', reason))).toEqual(
        calculation(1, 'failed', reason)
      );
    expect(hostMessage(calculation(1, 'failed', 'disk'))).toBeNull();
    expect(hostMessage({ ...calculation(1, 'failed'), reason: null })).toBeNull();
  });

  test('a writer token or any other extra field never reaches the client', () => {
    const extra = { writerToken: 77, token: 'grant' };
    for (const m of [
      { ...page(1, 5, 2, 0, true, [cell(0, 0, '1')]), ...extra },
      { ...calculation(2, 'current'), ...extra },
      { ...opened(5), ...extra },
      { ...refusedView(1, 'closed'), ...extra },
    ]) {
      const read = hostMessage(m);
      expect(read).not.toBeNull();
      expect(JSON.stringify(read)).not.toMatch(/writerToken|grant/);
    }
  });

  test('a stored error value keeps its state; only a value the host cannot show is `error`', () => {
    const cells = [
      cell(0, 0, '#N/A', 'stored'),
      cell(0, 1, '#DIV/0!', 'stale'),
      cell(0, 2, '#VALUE!', 'current'),
      cell(0, 3, '', 'error'),
    ];
    const read = hostMessage(page(1, 5, 0, 0, true, cells));
    expect(read && read.kind === 'page' && read.cells).toEqual(cells);
  });
});

describe('the controller', () => {
  test('a refusal of the active view fails it, sends nothing and forgets the range', () => {
    const h = online();
    const sent = h.sent.length;
    h.c.receive(refusedView(1, 'unknown-sheet'));
    expect(h.c.status()).toMatchObject({
      view: 'failed',
      viewRefusal: 'unknown-sheet',
      error: 'view-refused',
    });
    expect(h.sent.length).toBe(sent);
    // A page of the refused view is late, and a new revision does not ask for the range again.
    h.c.receive(page(1, 5, 0, 0, true));
    h.c.receive({
      kind: 'invalidated',
      generation: GEN,
      revision: 6,
      invalidation: { scope: 'workbook' },
    });
    expect(h.of('view').length).toBe(1);
    expect(h.c.view()).toBeNull();
    // A new range asks again, and the refusal clears.
    h.c.setView('Items', { top: 0, left: 0, bottom: 3, right: 3 });
    expect(h.c.status()).toMatchObject({ view: 'loading', viewRefusal: null });
  });

  test('an unavailable view is asked for again at the next revision; a published one goes stale', () => {
    const h = online();
    h.c.receive(page(1, 5, 0, 0, true, [cell(0, 0, 'a', 'stored')]));
    h.c.setView('Items', VIEW);
    h.c.receive(refusedView(2, 'unavailable'));
    expect(h.c.status()).toMatchObject({ view: 'failed', viewRefusal: 'unavailable' });
    expect(h.c.view()?.viewId).toBe(1);
    h.c.receive({
      kind: 'invalidated',
      generation: GEN,
      revision: 6,
      invalidation: { scope: 'workbook' },
    });
    expect(h.lastView()).toMatchObject({ viewId: 3, revision: 6 });
    expect(h.c.status()).toMatchObject({ view: 'stale', viewRefusal: null });
  });

  test('a refusal of another view is late and changes nothing', () => {
    const h = online();
    h.c.receive(refusedView(9, 'closed'));
    expect(h.c.status()).toMatchObject({ view: 'loading', viewRefusal: null, error: null });
  });

  test('the reason of a run shows in the status until the calculation state changes', () => {
    const h = online();
    h.c.receive(calculation(1, 'failed', 'busy'));
    expect(h.c.status()).toMatchObject({ calculation: 'failed', calculationReason: 'busy' });
    h.c.submit(edit('B2', 4));
    h.c.receive(receipt(1, 5));
    expect(h.c.status()).toMatchObject({ calculation: 'stale', calculationReason: null });
  });

  test('only a published run can report a missing conversion from text', () => {
    const reason = 'text-conversion';
    const current = calculation(1, 'current', reason);
    const connected = {
      ...opened(5, 0),
      calculation: 'current',
      calculationReason: reason,
    } as const;
    expect(hostMessage(current)).toEqual(current);
    expect(hostMessage(connected)).toEqual(connected);
    expect(hostMessage({ ...connected, calculation: 'stored' })).toBeNull();
    expect(hostMessage({ ...current, state: 'failed' })).toBeNull();
    expect(hostMessage({ ...current, reason: reason + ' A2' })).toBeNull();
  });

  test('an open keeps a known reason and refuses an unknown one', () => {
    const h = online();
    const limited = { ...opened(5, 0), calculation: 'current', calculationReason: 'limits' };
    h.c.channelDown();
    h.c.channelUp();
    h.c.receive({ ...limited, calculationReason: '<b>limits</b>' });
    expect(h.c.status()).toMatchObject({ phase: 'connecting', calculationReason: null });
    h.c.receive(limited);
    expect(h.c.status()).toMatchObject({ phase: 'online', calculationReason: 'limits' });
    h.c.receive({ ...calculation(1, 'failed'), reason: 'work-limit' });
    expect(h.c.status()).toMatchObject({ calculation: 'current', calculationReason: 'limits' });
  });

  test('stored pages carry the latest announced run: they publish, and an older run is late', () => {
    const h = online();
    h.c.receive(calculation(3, 'calculating'));
    h.c.receive(page(1, 5, 2, 0, true, [cell(1, 3, '10', 'stored')]));
    expect(h.c.view()).toBeNull();
    h.c.receive(page(1, 5, 3, 0, true, [cell(1, 3, '10', 'stored')]));
    expect(h.c.view()).toMatchObject({ runId: 3, cells: [{ text: '10', state: 'stored' }] });
    expect(h.c.status().calculation).toBe('calculating');
  });

  test('`closed` keeps the input in flight; a resync settles it once, with the same message', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    const first = h.lastCommand();
    h.c.receive({ kind: 'refused', generation: GEN, requestId: 1, code: 'closed', revision: 5 });
    expect(h.c.status()).toMatchObject({ phase: 'resync-required', error: 'closed', pending: 1 });
    expect(h.settled).toEqual([]);
    // The request id stays with the input: a new input waits behind it.
    h.c.submit(edit('B3', 5));
    expect(h.of('command')).toEqual([first]);
    h.c.resync();
    h.c.receive(opened(5, 0));
    expect(h.of('command')).toEqual([first, first]);
    h.c.receive(receipt(1, 5));
    expect(h.settled.map((s) => [s.inputId, s.outcome])).toEqual([[1, 'confirmed']]);
    expect(h.lastCommand()).toMatchObject({ requestId: 2, baseRevision: 6 });
  });

  test('`closed` after the writer applied the first copy: the hello recovers its receipt', () => {
    const h = online();
    h.c.submit(edit('B2', 4));
    h.c.receive({ kind: 'refused', generation: GEN, requestId: 1, code: 'closed', revision: 5 });
    h.c.resync();
    h.c.receive(opened(6, 1, [{ requestId: 1, baseRevision: 5 }]));
    expect(h.settled.map((s) => s.outcome)).toEqual(['confirmed']);
    expect(h.of('command').length).toBe(1);
    expect(h.c.trace().records.some((r) => r.event === 'recovered')).toBe(true);
  });
});
