import { expect, test } from 'bun:test';
import type { ConnectedCellResults } from '../../packages/core/src/editor/connected-editor';
import type { ConnectionCell } from '../../packages/core/src/editor/connection/types';
import { limitText, quantityGuide, savedCopy, showTotal } from './page/result';
import { followTotal } from './page/follow-total';

function view(
  at: Pick<ConnectionCell, 'state' | 'text' | 'valueKind'> | undefined,
  override: Partial<ConnectedCellResults> = {}
): ConnectedCellResults {
  return {
    state: 'current',
    current: true,
    complete: true,
    unresolved: false,
    sheet: 'Items',
    revision: 2,
    runId: 1,
    range: { top: 0, left: 0, bottom: 3, right: 3 },
    cell: (sheet, row, col) =>
      sheet === 'Items' && row === 3 && col === 3 && at ? { row, col, ...at } : undefined,
    ...override,
  };
}

test('an off-screen total requires its own revision, run and cell proof', () => {
  const gen = 'a1b2c3d4e5f60718293a4b5c6d7e8f90';
  let receive: (m: unknown) => void = () => {};
  let state: 'open' | 'down' = 'open';
  const followed = followTotal(
    {
      subscribeWatches(listener) {
        receive = listener;
        return () => {};
      },
      watch: () => true,
      watchState: () => state,
    },
    () => {}
  );
  receive({
    kind: 'watch-ready',
    channel: 1,
    maxWatches: 2,
    maxWatchCells: 3,
    maxTotalCells: 8,
    maxCredit: 4,
  });
  let text: ConnectedCellResults['text'];
  const shown = (input = false, runId = 1) => {
    const results = view(undefined, {
      ...(text ? { text } : {}),
      range: { top: 499999, left: 0, bottom: 500000, right: 4 },
      runId,
      input: (sheet, row, col, source) =>
        input && source === 'watch' && sheet === 'Items' && row === 3 && col === 3,
    });
    return followed.answer(gen, results, showTotal(true, 0, 'current', results));
  };
  let version = 0;
  function page(cell?: Pick<ConnectionCell, 'state' | 'text'>, runId = 1, revision = 2) {
    receive({
      kind: 'watch-page',
      channel: 1,
      watchId: 1,
      version: ++version,
      revision,
      runId,
      sequence: 0,
      last: true,
      bytes: 64,
      cells: cell ? [{ row: 3, col: 3, ...cell }] : [],
    });
  }
  expect(shown().tag).toBe('Outside view');
  page({ state: 'current', text: '31' }, 1, 1);
  expect(shown().text).toBe('—');
  page({ state: 'current', text: '41' });
  expect(shown()).toEqual({ tag: 'Current', text: '41', incomplete: false });
  expect(shown(false, 2).text).toBe('—');
  page({ state: 'current', text: '41' }, 2);
  expect(shown(false, 2).text).toBe('41');
  text = (sheet, cell) => sheet + ' ' + Number(cell.text).toFixed(2);
  expect(shown(false, 2).text).toBe('Items 41.00');
  text = undefined;
  for (const old of ['stored', 'stale', 'error'] as const) {
    page({ state: old, text: '31' }, 2);
    expect(shown(false, 2)).toEqual({ tag: 'Incomplete', text: '—', incomplete: true });
  }
  page({ state: 'stored', text: '97' }, 2);
  expect(shown(true, 2)).toMatchObject({ tag: 'Entered', text: '97' });
  page(undefined, 2);
  expect(shown(true, 2)).toMatchObject({ tag: 'Empty', text: '—' });
  expect(shown(false, 2).tag).toBe('Incomplete');
  state = 'down';
  expect(shown(false, 2).tag).toBe('Outside view');
  followed.dispose();
});

test('the total requires a proof of D4 even after publication of the run', () => {
  for (const state of ['stored', 'stale', 'error', undefined] as const) {
    const results = view(state ? { state, text: '31' } : undefined, { complete: false });
    expect(showTotal(true, 0, 'current', results)).toEqual({
      tag: 'Incomplete',
      text: '—',
      incomplete: true,
    });
  }
  expect(
    showTotal(true, 0, 'current', view({ state: 'current', text: '41' }, { complete: false }))
  ).toEqual({ tag: 'Current', text: '41', incomplete: false });
  expect(
    showTotal(
      true,
      0,
      'current',
      view({ state: 'current', text: '41' }, { complete: false, unresolved: true })
    ).incomplete
  ).toBe(true);
  expect(
    showTotal(
      true,
      0,
      'current',
      view(undefined, { range: { top: 100, left: 0, bottom: 120, right: 5 }, complete: false })
    )
  ).toEqual({ tag: 'Outside view', text: '—', incomplete: false });
});

test('stored values, typed errors, literal text and unfinished work stay distinct', () => {
  const results = view(
    { state: 'stored', text: '31' },
    { state: 'stored', current: false, complete: false }
  );
  expect(showTotal(true, 0, 'stored', results)).toEqual({
    tag: 'Stored',
    text: '31',
    incomplete: false,
  });
  const proof = view({ state: 'current', valueKind: 'error', text: '#DIV/0!' });
  expect(showTotal(true, 0, 'current', proof)).toEqual({
    tag: 'Error',
    text: '#DIV/0!',
    incomplete: false,
  });
  expect(
    showTotal(true, 0, 'current', view({ state: 'current', valueKind: 'string', text: '#DIV/0!' }))
      .tag
  ).toBe('Current');
  expect(showTotal(true, 0, 'current', results).text).toBe('—');
  expect(showTotal(false, 0, 'current', proof).text).toBe('—');
  expect(showTotal(true, 1, 'current', proof).text).toBe('—');
  for (const state of [
    'stale',
    'queued',
    'calculating',
    'failed',
    'cancelled',
    'unsupported',
    'stored',
  ] as const)
    expect(showTotal(true, 0, state, proof).text).toBe('—');
});

test('a literal or empty D4 after a complete run has no formula error', () => {
  expect(showTotal(true, 0, 'current', view({ state: 'stored', text: '97' }))).toEqual({
    tag: 'Entered',
    text: '97',
    incomplete: false,
  });
  expect(showTotal(true, 0, 'current', view(undefined))).toEqual({
    tag: 'Empty',
    text: '—',
    incomplete: false,
  });
});

test('a partial view distinguishes a literal, a cleared cell and an unresolved result', () => {
  const partial = { complete: false, input: () => true };
  expect(showTotal(true, 0, 'current', view({ state: 'stored', text: '97' }, partial))).toEqual({
    tag: 'Entered',
    text: '97',
    incomplete: false,
  });
  expect(showTotal(true, 0, 'current', view(undefined, partial)).tag).toBe('Empty');
  expect(showTotal(true, 0, 'current', view({ state: 'stale', text: '31' }, partial)).tag).toBe(
    'Incomplete'
  );
  expect(
    showTotal(
      true,
      0,
      'current',
      view({ state: 'stored', text: '97' }, { ...partial, unresolved: true })
    )
  ).toEqual({ tag: 'Entered', text: '97', incomplete: true });
  const offscreen = view(undefined, {
    state: 'stored',
    current: false,
    complete: false,
    range: { top: 50, bottom: 100, left: 0, right: 10 },
  });
  expect(showTotal(true, 0, 'stored', offscreen).tag).toBe('Outside view');
});

test('a saved copy keeps the calculation status that came with its own bytes', () => {
  expect(savedCopy('incomplete').message).toContain('out of date');
  expect(savedCopy('incomplete').name).toBe('Items-incomplete.xlsx');
  expect(savedCopy('complete').name).toBe('Items.xlsx');
  expect(savedCopy('unchanged').message).toContain('original values');
});

test('each shown total uses the number format, and a hidden total never reads it', () => {
  const read: string[] = [];
  const text: ConnectedCellResults['text'] = (sheet, cell) => {
    read.push(cell.state);
    return sheet === 'Items' ? '€' + Number(cell.text).toFixed(2) : cell.text;
  };
  const raw = '119.77199999999999';
  const current = view({ state: 'current', valueKind: 'number', text: raw }, { text });
  const stored = view({ state: 'stored', text: '55.129999999999995' }, { text });
  const opened = { ...stored, state: 'stored', current: false, complete: false } as const;
  expect(showTotal(true, 0, 'current', current)).toMatchObject({ tag: 'Current', text: '€119.77' });
  expect(showTotal(true, 0, 'stored', opened)).toMatchObject({ tag: 'Stored', text: '€55.13' });
  expect(showTotal(true, 0, 'current', stored)).toMatchObject({ tag: 'Entered', text: '€55.13' });
  expect(read).toEqual(['current', 'stored', 'stored']);
  const stale = view({ state: 'stale', text: raw }, { text, complete: false });
  expect(showTotal(true, 0, 'current', stale).text).toBe('—');
  expect(showTotal(true, 0, 'stale', current).text).toBe('—');
  expect(showTotal(true, 1, 'current', current).text).toBe('—');
  expect(showTotal(false, 0, 'current', current).text).toBe('—');
  expect(showTotal(true, 0, 'current', { ...current, current: false }).text).toBe('—');
  expect(read).toHaveLength(3);
});

test('the guide requires a usable total and a working connection', () => {
  const total = { tag: 'Stored', text: '31', incomplete: false };
  expect(quantityGuide(true, 0, total)).toContain('from 2 to 4');
  expect(quantityGuide(false, 0, total)).toBe('');
  expect(quantityGuide(true, 1, total)).toBe('');
  expect(quantityGuide(true, 0, { ...total, incomplete: true })).toBe('');
  expect(quantityGuide(true, 0, { ...total, tag: 'Current' })).toContain('Select Calculate');
  for (const tag of ['Entered', 'Empty', 'Error', 'Updating', 'Pending', 'Calculating'])
    expect(quantityGuide(true, 0, { ...total, tag })).toBe('');
});

test('the guide waits for a total formula after replacement, clearing and undo', () => {
  const amount = view({ state: 'stored', text: '42' });
  const blank = view(undefined);
  const restored = view({ state: 'current', text: '31' });
  for (const results of [amount, blank, amount, restored]) {
    const waiting = showTotal(true, 0, 'stale', results);
    expect(waiting.tag).toBe('Stale');
    expect(quantityGuide(true, 0, waiting)).toBe('');
  }
  for (const results of [amount, blank]) {
    expect(quantityGuide(true, 0, showTotal(true, 0, 'current', results))).toBe('');
  }
  expect(quantityGuide(true, 0, showTotal(true, 0, 'current', restored))).toContain('B2');
});

test('a work limit names a next step, and other reasons keep their own message', () => {
  expect(limitText('current', 'limits')).toMatch(/Calculate again\. .* use smaller ranges/);
  expect(limitText('failed', 'limits')).toContain('server limit');
  for (const reason of ['busy', 'forbidden', 'unavailable', null] as const)
    expect(limitText('failed', reason)).toBeNull();
});
