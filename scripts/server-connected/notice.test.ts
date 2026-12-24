import { afterEach, expect, test } from 'bun:test';
import { mountConnected } from '../../packages/core/src/editor/__tests__/connected-mount';
import { connectEditor, connectedResultsOf } from '../../packages/core/src/editor/connected-editor';
import {
  GEN,
  GEN2,
  ManualScheduler,
  opened,
  page,
} from '../../packages/core/src/editor/connection/__tests__/harness';
import type {
  CalculationReason,
  CalculationState,
  ClientMessage,
  ViewRefusalCode,
} from '../../packages/core/src/editor/connection/types';
import { buildXlsx, c, row } from '../fixtures/builder';
import { recovery } from './page/recovery';
import { limitText, priorityNotice, showTotal } from './page/result';

const TOO_LARGE = 'The requested range is too large to show results.';
const RETRY = 'Results for the requested range are unavailable. Calculate again to request them.';
const LIMITED = ' Some formulas need too much work. A saved copy can contain old results.';
const PARTIAL = limitText('current', 'limits')!;
const NO_RESULTS = limitText('failed', 'limits')!;
const INCOMPLETE = 'Calculation is incomplete. A saved copy can contain old results.';

const status = (
  calculation: CalculationState,
  calculationReason: CalculationReason | null = null,
  viewRefusal: ViewRefusalCode | null = null
) => ({ calculation, calculationReason, viewRefusal });

test('the message names a text input and retains the warning for a saved copy', () => {
  const text = 'Check the inputs. A saved copy can contain old results.';
  const partial = status('current', 'text-conversion');
  expect(priorityNotice(0, partial, true)).toBe(text);
  expect(priorityNotice(0, { ...partial, viewRefusal: 'too-large' }, false)).toBe(
    TOO_LARGE + ' A text conversion failed. ' + text
  );
  expect(priorityNotice(1, partial, true)).toBe('Waiting for confirmation…');
  expect(priorityNotice(0, status('current'), false)).toBeNull();
});

test('a pending edit comes before a refused view and a work limit', () => {
  for (const s of [
    status('current', 'limits'),
    status('failed', 'limits', 'too-large'),
    status('stale', null, 'forbidden'),
  ])
    expect(priorityNotice(1, s, true)).toBe('Waiting for confirmation…');
});

test('a refused view comes before a work limit and an incomplete result', () => {
  expect(priorityNotice(0, status('failed', 'limits', 'too-large'), true)).toBe(TOO_LARGE);
  expect(priorityNotice(0, status('current', null, 'unavailable'), true)).toBe(RETRY);
});

test('a refused view of a partial run keeps its reason and adds the limit and the copy warning', () => {
  for (const code of [
    'too-large',
    'forbidden',
    'unknown-sheet',
    'closed',
    'unavailable',
  ] as const) {
    const reason = priorityNotice(0, status('current', null, code), false)!;
    const text = priorityNotice(0, status('current', 'limits', code), false)!;
    expect(text).toBe(reason + LIMITED);
    // Only an unavailable range is requested again by another run.
    expect(/again|retry/i.test(text)).toBe(code === 'unavailable');
    // The added text is about a partial run only.
    for (const calculation of ['stale', 'queued', 'calculating', 'failed', 'cancelled'] as const)
      expect(priorityNotice(0, status(calculation, 'limits', code), false)).not.toContain('copy');
  }
});

test('each refusal names the requested range, and only a possible retry is offered', () => {
  for (const code of ['too-large', 'forbidden', 'unknown-sheet', 'closed'] as const) {
    const text = priorityNotice(0, status('current', null, code), false);
    expect(text).toContain('requested range');
    expect(text).not.toMatch(/again|retry/i);
  }
  // Calculate is off while a run waits or works.
  for (const calculation of ['queued', 'calculating'] as const)
    expect(priorityNotice(0, status(calculation, null, 'unavailable'), false)).not.toMatch(/again/);
});

test('without a refused view, a work limit and an incomplete result keep their advice', () => {
  expect(priorityNotice(0, status('current', 'limits'), true)).toBe(PARTIAL);
  expect(priorityNotice(0, status('failed', 'limits'), false)).toBe(NO_RESULTS);
  expect(priorityNotice(0, status('current'), true)).toBe(INCOMPLETE);
  // The page has its own message for each of these states.
  expect(priorityNotice(0, status('current'), false)).toBeNull();
  expect(priorityNotice(0, status('failed', 'busy'), false)).toBeNull();
});

const editors: Awaited<ReturnType<typeof mountConnected>>['viewer'][] = [];
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy();
});

const RANGE = { top: 0, left: 0, bottom: 9, right: 4 };
const TOTAL = { row: 3, col: 3, text: '41' };

/** A real editor and session, and the total and the message that the page shows for them. */
async function session() {
  const { viewer } = await mountConnected(
    editors,
    buildXlsx({ sheets: [{ name: 'Items', rows: row(4, [c('D4', 31, { f: 'B2*2' })]) }] })
  );
  const sent: ClientMessage[] = [];
  const binding = connectEditor(viewer, {
    transport: { send: (m) => sent.push(m) },
    scheduler: new ManualScheduler(),
  });
  if (!binding.ok) throw Error(binding.code);
  const conn = binding.connection;
  conn.receive(opened(1));
  conn.setView('Items', RANGE);
  let generation = GEN;
  const viewId = () => sent.filter((m) => m.kind === 'view').at(-1)!.viewId;
  return {
    conn,
    viewId,
    edit: () => viewer.enterValue('4', { row: 1, col: 1 }),
    reopen(next: string) {
      generation = next;
      conn.receive({ ...opened(1, 0, [], next), calculation: 'current' });
    },
    run: (runId: number, state: CalculationState = 'current', reason?: CalculationReason) =>
      conn.receive({
        kind: 'calculation',
        generation,
        revision: 1,
        runId,
        state,
        ...(reason && { reason }),
      }),
    refuse: (code: ViewRefusalCode, id = viewId()) =>
      conn.receive({ kind: 'view-refused', generation, viewId: id, revision: 1, code }),
    answer: (runId: number, state: 'stored' | 'current' = 'current') =>
      conn.receive({
        ...page(viewId(), 1, runId, 0, true, [{ ...TOTAL, state }]),
        generation,
      }),
    shown() {
      const { connection: s, pending, mirror } = conn.state();
      const online = s.phase === 'online' && mirror === 'in-step';
      const total = showTotal(
        online,
        pending.length,
        s.calculation,
        connectedResultsOf(viewer),
        s.viewRefusal
      );
      return [total.tag, total.text, priorityNotice(pending.length, s, total.incomplete)];
    },
  };
}

test('a refused view ends the update, until a new range gives the total', async () => {
  const s = await session();
  s.answer(0, 'stored');
  expect(s.shown()).toEqual(['Stored', '41', null]);
  s.run(1);
  expect(s.shown()).toEqual(['Updating', '—', null]);
  const old = s.viewId();
  s.refuse('too-large');
  expect(s.shown()).toEqual(['Unavailable', '—', TOO_LARGE]);
  // Another run has its own state, and it does not request the same range again.
  s.run(2, 'calculating');
  expect(s.shown()).toEqual(['Calculating', '—', TOO_LARGE]);
  s.run(2);
  expect(s.viewId()).toBe(old);
  expect(s.shown()).toEqual(['Unavailable', '—', TOO_LARGE]);
  s.conn.setView('Items', { ...RANGE, bottom: 5 });
  expect(s.shown()).toEqual(['Updating', '—', null]);
  // A late refusal of the old view changes nothing.
  s.refuse('too-large', old);
  expect(s.shown()).toEqual(['Updating', '—', null]);
  s.answer(2);
  expect(s.shown()).toEqual(['Current', '41', null]);
});

test('another calculation requests an unavailable range again', async () => {
  const s = await session();
  s.run(1);
  s.refuse('unavailable');
  expect(s.shown()).toEqual(['Unavailable', '—', RETRY]);
  expect(s.conn.calculate().ok).toBe(true);
  s.run(2);
  expect(s.shown()).toEqual(['Updating', '—', null]);
  s.answer(2);
  expect(s.shown()).toEqual(['Current', '41', null]);
});

test('a partial run with a refused view gives the limit, until a view gives the total', async () => {
  const s = await session();
  s.run(1, 'current', 'limits');
  s.refuse('too-large');
  expect(s.shown()).toEqual(['Unavailable', '—', TOO_LARGE + LIMITED]);
  s.conn.setView('Items', { ...RANGE, bottom: 5 });
  expect(s.shown()).toEqual(['Updating', '—', PARTIAL]);
  s.answer(1);
  expect(s.shown()).toEqual(['Current', '41', PARTIAL]);
  s.conn.setView('Items', { ...RANGE, bottom: 7 });
  s.refuse('unavailable');
  expect(s.shown()).toEqual(['Unavailable', '—', RETRY + LIMITED]);
  // The offered calculation is possible. A complete run removes the warning.
  expect(s.conn.calculate().ok).toBe(true);
  s.run(2);
  s.answer(2);
  expect(s.shown()).toEqual(['Current', '41', null]);
});

test('a refused view stays behind a pending edit and a lost channel', async () => {
  const s = await session();
  s.run(1);
  s.refuse('too-large');
  s.edit();
  expect(s.shown()).toEqual(['Pending', '—', 'Waiting for confirmation…']);
  const other = await session();
  other.run(1);
  other.refuse('unavailable');
  other.conn.channelDown();
  expect(other.shown().slice(0, 2)).toEqual(['Unavailable', '—']);
  other.conn.channelUp();
  other.reopen(GEN);
  expect(other.shown()).toEqual(['Updating', '—', null]);
  other.answer(1);
  expect(other.shown()).toEqual(['Current', '41', null]);
});

test('another generation gives way to the recovery message of the session', async () => {
  for (const code of ['too-large', 'unavailable'] as const) {
    const s = await session();
    s.run(1);
    s.refuse(code);
    s.conn.channelDown();
    s.conn.channelUp();
    s.reopen(GEN2);
    expect(s.shown().slice(0, 2)).toEqual(['Unavailable', '—']);
    expect(recovery(s.conn.state(), { state: 'open' })?.reason).toContain('cannot continue');
  }
});

test('a stored total stays when a later view is refused', async () => {
  const s = await session();
  s.refuse('too-large');
  expect(s.shown()).toEqual(['Unavailable', '—', TOO_LARGE]);
  s.conn.setView('Items', { ...RANGE, bottom: 5 });
  s.answer(0, 'stored');
  s.conn.setView('Items', { ...RANGE, bottom: 7 });
  s.refuse('too-large');
  expect(s.shown()).toEqual(['Stored', '41', TOO_LARGE]);
  // A stored view without D4 leaves the total to the watch, also after a refusal.
  s.conn.setView('Items', { top: 50, left: 0, bottom: 60, right: 4 });
  s.conn.receive(page(s.viewId(), 1, 0, 0, true));
  s.conn.setView('Items', { top: 50, left: 0, bottom: 70, right: 4 });
  s.refuse('too-large');
  expect(s.shown()).toEqual(['Outside view', '—', TOO_LARGE]);
});
