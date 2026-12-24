import { afterEach, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { flushEditor } from './flush-editor';
import { staleMarksOf } from './stale-marks';
import { englishText } from '../english';
import { mountConnected } from './connected-mount';
import {
  connectEditor,
  type ClientMessage,
  type EditorConnectionOptions,
  type XlsxEditorInstance,
} from '../index';
import type { CalculationReason, CalculationState, ConnectionNotice } from '../connection/types';
import { statusSlice, statusView } from '../chrome-status';
import { GEN, ManualScheduler, opened, page, receipt } from '../connection/__tests__/harness';

const book = buildXlsx({
  sheets: [{ name: 'Items', rows: row(1, [c('A1', 2), c('B1', 10, { f: 'A1*5' })]) }],
});
const editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy();
});

async function session(bytes = book, save?: EditorConnectionOptions['save']) {
  const { viewer, scroller, win } = await mountConnected(editors, bytes);
  const sent: ClientMessage[] = [];
  const result = connectEditor(viewer, {
    transport: { send: (message) => sent.push(message) },
    scheduler: new ManualScheduler(),
    ...(save ? { save } : {}),
  });
  if (!result.ok) throw Error(result.code);
  const { connection: conn } = result;
  conn.receive(opened(1));
  conn.setView('Items', { top: 0, left: 0, bottom: 3, right: 3 });
  const run = (state: CalculationState, runId = 1, revision = 1, reason?: CalculationReason) =>
    conn.receive({
      kind: 'calculation',
      generation: GEN,
      revision,
      runId,
      state,
      ...(reason ? { reason } : {}),
    });
  const viewId = () => sent.filter((m) => m.kind === 'view').at(-1)!.viewId;
  const notice = (code: ConnectionNotice | undefined, tone?: 'error' | 'info' | 'success') => {
    const snap = viewer.snapshot();
    expect(snap.connectionNotice).toBe(code);
    const strip = statusView(statusSlice(snap), false, (key) => 'local:' + key);
    if (strip.kind !== 'strip') throw Error('missing status');
    // The first notice that shows.
    const first = strip.notices.find((n) => n.on)!;
    if (!code) {
      expect(strip.notices.filter((n) => n.on).map((n) => n.id)).toEqual(
        snap.stale ? ['stale'] : []
      );
      expect(first?.tone).toBeUndefined();
      return;
    }
    expect(first.id).toBe('connection');
    expect(first.short).toBe(false);
    expect(first.tone).toBe(tone);
    expect(first.text).toBe('local:status.connection.' + code + '.text');
    expect(first.brief).toBe('local:status.connection.' + code + '.short');
  };
  return { viewer, conn, sent, run, notice, viewId, scroller, win };
}

test('the translated notice follows the edit, receipt, calculation and matching result page', async () => {
  const { viewer, conn, run, notice, viewId } = await session();
  notice(undefined);
  viewer.enterValue('4', { row: 0, col: 0 });
  notice('waiting', 'info');
  conn.receive(receipt(1, 1));
  notice('stale');
  run('queued', 1, 2);
  notice('calculating', 'info');
  run('calculating', 1, 2);
  notice('calculating', 'info');
  const old = viewId();
  run('current', 1, 2);
  notice('receiving', 'info');
  const values = [
    { row: 0, col: 1, state: 'current' as const, valueKind: 'number' as const, text: '20' },
  ];
  conn.receive(page(old, 2, 1, 0, true, values));
  notice('receiving', 'info');
  conn.receive(page(viewId(), 2, 1, 0, true, values));
  notice('current', 'success');
  expect(viewer.snapshot().stale).toBe(false);
  conn.setView('Items', { top: 499999, bottom: 500001, left: 0, right: 3 });
  notice('receiving', 'info');
  conn.receive(page(viewId(), 2, 1, 0, true));
  notice('visible', 'info');
  expect(viewer.snapshot().stale).toBe(true);
  conn.channelDown();
  notice('offline');
  conn.disconnect();
  notice(undefined);
  expect(viewer.snapshot().resultsWithheld).toBeUndefined();
  expect(viewer.snapshot().stale).toBe(true);
});

test('a later run can be cancelled or fail and a partial page cannot prove the whole sheet', async () => {
  const { conn, run, notice, viewId } = await session();
  run('current');
  conn.receive(page(viewId(), 1, 1, 0, true, [{ row: 0, col: 1, state: 'stale', text: '' }]));
  notice('incomplete');
  run('current', 2);
  conn.receive(
    page(viewId(), 1, 2, 0, true, [
      { row: 0, col: 1, state: 'current', valueKind: 'error', text: '#DIV/0!' },
    ])
  );
  notice('error', 'error');
  run('queued', 3);
  run('cancelled', 3);
  notice('cancelled');
  run('failed', 4);
  notice('failed', 'error');
  run('unsupported', 5);
  notice('incomplete');
  conn.receive({ kind: 'denied', code: 'revoked' });
  notice('unauthorized', 'error');
});

test('a save that needs a calculation stops showing the results as current', async () => {
  const h = await session(book, async () => 'calculation-required');
  const { conn, run, notice, viewId } = h;
  const count = (kind: ClientMessage['kind']) => h.sent.filter((m) => m.kind === kind).length;
  run('current');
  conn.receive(page(viewId(), 1, 1, 0, true, [{ row: 0, col: 1, state: 'current', text: '10' }]));
  notice('current', 'success');
  const views = count('view');
  const required = { ok: true, outcome: 'calculation-required', revision: 1 } as const;
  expect(await conn.save()).toEqual(required);
  notice('stale');
  // One new view reads what the writer holds now. Nothing calculates on its own.
  expect(count('view')).toBe(views + 1);
  expect(count('calculate')).toBe(0);
  expect(await conn.save()).toEqual(required);
  expect(count('view')).toBe(views + 1);
});

test('a slow save refusal does not withdraw a result that arrived after the request', async () => {
  let answer!: (outcome: 'calculation-required') => void;
  const h = await session(book, () => new Promise((resolve) => (answer = resolve)));
  const { conn, run, notice, viewId } = h;
  const values = [{ row: 0, col: 1, state: 'current' as const, text: '10' }];
  run('current', 1);
  conn.receive(page(viewId(), 1, 1, 0, true, values));
  const saving = conn.save();
  run('current', 2);
  conn.receive(page(viewId(), 1, 2, 0, true, values));
  notice('current', 'success');
  const before = viewId();
  answer('calculation-required');
  expect(await saving).toMatchObject({ ok: true, outcome: 'calculation-required' });
  expect(conn.state().connection.calculation).toBe('current');
  // A new view asks the writer what it holds now, before the sheet shows as current again.
  expect(viewId()).toBe(before + 1);
  notice('receiving', 'info');
  conn.receive(page(viewId(), 1, 2, 0, true, values));
  notice('current', 'success');
});

for (const order of ['before', 'after'] as const)
  test(`a limit reason ${order} the save refusal does not show lost results as current`, async () => {
    let answer!: (outcome: 'calculation-required') => void;
    const h = await session(book, () => new Promise((resolve) => (answer = resolve)));
    const { conn, run, notice, viewId } = h;
    const values = [{ row: 0, col: 1, state: 'current' as const, text: '10' }];
    run('current');
    conn.receive(page(viewId(), 1, 1, 0, true, values));
    notice('current', 'success');
    const saving = conn.save();
    // The same run can report its work limit after its result.
    if (order === 'before') {
      run('current', 1, 1, 'limits');
      conn.receive(page(viewId(), 1, 1, 0, true, values));
      notice('current', 'success');
    }
    const old = viewId();
    answer('calculation-required');
    expect(await saving).toMatchObject({ ok: true, outcome: 'calculation-required' });
    if (order === 'after') run('current', 1, 1, 'limits');
    // A page that was read before the refusal proves nothing about the results now.
    expect(viewId()).toBeGreaterThan(old);
    notice('receiving', 'info');
    conn.receive(page(old, 1, 1, 0, true, values));
    notice('receiving', 'info');
    conn.receive({
      kind: 'invalidated',
      generation: GEN,
      revision: 1,
      invalidation: { scope: 'workbook' },
    });
    notice('stale');
  });

for (const input of ['a draft', 'a refused input'])
  test(`a save that needs a calculation withdraws the results behind ${input}`, async () => {
    let answer!: (outcome: 'calculation-required') => void;
    const h = await session(book, () => new Promise((resolve) => (answer = resolve)));
    const { viewer, conn, run, notice, viewId } = h;
    run('current');
    conn.receive(page(viewId(), 1, 1, 0, true, [{ row: 0, col: 1, state: 'current', text: '10' }]));
    notice('current', 'success');
    const saving = conn.save();
    viewer.select({ row: 5, col: 2 });
    if (input === 'a draft') viewer.beginEdit('7');
    else viewer.enterValue('7', { row: 5, col: 2 });
    answer('calculation-required');
    expect(await saving).toEqual({ ok: false, code: 'not-current', revision: 1 });
    // The input stays, and its end does not bring the lost results back at the same revision.
    if (input === 'a draft') {
      expect(viewer.snapshot().editText).toBe('7');
      viewer.cancelEdit();
    } else {
      expect(conn.state().pending).toHaveLength(1);
      conn.receive({
        kind: 'refused',
        generation: GEN,
        requestId: 1,
        code: 'too-large',
        revision: 1,
      });
    }
    expect(conn.state().connection).toMatchObject({ revision: 1, calculation: 'stale' });
    notice('stale');
    expect(h.sent.filter((m) => m.kind === 'calculate')).toHaveLength(0);
  });

test('a conversion notice applies only to a view with missing results for the current revision', async () => {
  const { viewer, conn, run, notice, viewId } = await session();
  const known = [
    { row: 0, col: 1, state: 'current' as const, valueKind: 'number' as const, text: '10' },
  ];
  run('current', 1, 1, 'text-conversion');
  notice('receiving', 'info');
  conn.receive(page(viewId(), 1, 1, 0, true, known));
  notice('current', 'success');
  run('current', 2, 1, 'text-conversion');
  conn.receive(page(viewId(), 1, 2, 0, true, [{ row: 0, col: 1, state: 'stale', text: '' }]));
  notice('textConversion');
  viewer.enterValue('4', { row: 0, col: 0 });
  notice('waiting', 'info');
  conn.receive(receipt(1, 1));
  notice('stale');
  run('current', 3, 2);
  conn.receive(page(viewId(), 2, 3, 0, true, known));
  notice('current', 'success');
});

test('a work limit has its own notice only while a result is missing for that reason', async () => {
  const { viewer, conn, run, notice, viewId } = await session();
  const missing = [{ row: 0, col: 1, state: 'stale' as const, text: '' }];
  const known = [
    { row: 0, col: 1, state: 'current' as const, valueKind: 'number' as const, text: '10' },
  ];
  run('current', 1, 1, 'limits');
  notice('receiving', 'info');
  conn.receive(page(viewId(), 1, 1, 0, true, missing));
  notice('limited');
  // The formula over the limit is outside this sheet: the visible results are current.
  run('current', 2, 1, 'limits');
  conn.receive(page(viewId(), 1, 2, 0, true, known));
  notice('current', 'success');
  run('current', 3);
  conn.receive(page(viewId(), 1, 3, 0, true, missing));
  notice('incomplete');
  run('failed', 4, 1, 'limits');
  notice('limitReached', 'error');
  run('failed', 5, 1, 'busy');
  notice('failed', 'error');
  viewer.enterValue('4', { row: 0, col: 0 });
  notice('waiting', 'info');
  conn.receive(receipt(1, 1));
  notice('stale');
});

test('an edit awaiting a reply cannot mask authorization loss or a request to resync', async () => {
  const { conn, viewer, notice } = await session();
  viewer.enterValue('4', { row: 0, col: 0 });
  conn.receive({ kind: 'refused', generation: GEN, requestId: 1, code: 'closed', revision: 1 });
  notice('retry');
  conn.receive({ kind: 'denied', code: 'expired' });
  notice('unauthorized', 'error');
});

for (const scope of ['book', 'sheet'])
  for (const reason of ['idle', 'offline', 'denied']) {
    test('stored values keep the ' + scope + ' warning and its mark when ' + reason, async () => {
      // x:calcPr (CT_CalcPr, 18.2.2) and x:sheetCalcPr (CT_SheetCalcPr, 18.3.1.79)
      // can mark the stored x:v of a formula cell for recalculation on load.
      const flag = 'fullCalcOnLoad="1"';
      const { viewer, conn, scroller, notice } = await session(
        buildXlsx({
          calcPr: scope === 'book' ? 'calcMode="manual" ' + flag : 'calcMode="manual"',
          sheets: [
            {
              name: 'Items',
              rows: row(1, [c('A1', 4), c('B1', 10, { f: 'A1*5' })]),
              ...(scope === 'sheet' ? { calcPr: flag } : {}),
            },
          ],
        })
      );
      if (reason === 'offline') conn.channelDown();
      if (reason === 'denied') conn.receive({ kind: 'denied', code: 'revoked' });
      flushEditor(viewer);
      if (reason === 'idle') expect(viewer.snapshot().connectionNotice).toBeUndefined();
      else if (reason === 'offline') notice('offline');
      else notice('unauthorized', 'error');
      expect(scroller.querySelector('[data-cell="B1"]')?.textContent).toContain('10');
      // The full message explains the mark. The short warning fits beside a connection notice.
      expect(staleMarksOf(scroller)).toHaveLength(1);
      const strip = statusView(statusSlice(viewer.snapshot()), false, englishText);
      if (strip.kind !== 'strip') throw Error('missing status');
      const stale = strip.notices.find((n) => n.id === 'stale')!;
      expect([stale.on, stale.short]).toEqual([true, reason !== 'idle']);
      expect(stale.text).toBe(englishText('status.staleStored'));
      expect(stale.text).toContain('corner mark');
      expect(stale.brief).toBe('Formula results can be out of date.');
    });
  }

test('a session that withholds the stored results draws no mark and names none', async () => {
  const { viewer, conn, scroller } = await session();
  viewer.enterValue('4', { row: 0, col: 0 });
  conn.receive(receipt(1, 1));
  flushEditor(viewer);
  expect(viewer.snapshot().resultsWithheld).toBe(true);
  expect(staleMarksOf(scroller)).toHaveLength(0);
  const strip = statusView(statusSlice(viewer.snapshot()), false, englishText);
  if (strip.kind !== 'strip') throw Error('missing status');
  const stale = strip.notices.find((n) => n.id === 'stale')!;
  expect(stale.text + stale.brief).not.toContain('corner mark');
});
for (const replaceFormula of [true, false])
  test(
    'no calculation notice on a sheet without formulas, after replacement = ' + replaceFormula,
    async () => {
      const { viewer, conn, notice, viewId, run } = await session(
        replaceFormula
          ? book
          : buildXlsx({ sheets: [{ name: 'Items', rows: row(1, [c('A1', 2)]) }] })
      );
      expect(viewer.enterValue('6', { row: 0, col: 1 }).ok).toBe(true);
      notice('waiting', 'info');
      conn.receive(receipt(1, 1));
      expect(viewer.snapshot().stale).toBe(false);
      notice(undefined);
      run('current', 1, 2);
      conn.receive(page(viewId(), 2, 1, 0, true));
      notice(undefined);
    }
  );
for (const sameFrame of [true, false])
  test(
    'a taller status strip keeps the draft visible when the receipt and resize share a frame = ' +
      sameFrame,
    async () => {
      const { viewer, scroller, win, conn } = await session();
      let height = 522;
      Object.defineProperty(scroller, 'clientHeight', { get: () => height });
      flushEditor(viewer);
      expect(viewer.enterValue('4', { row: 0, col: 0 }).ok).toBe(true);
      viewer.select({ row: 25, col: 2 });
      flushEditor(viewer);
      viewer.beginEdit('7');
      flushEditor(viewer);
      const active = () =>
        parseFloat(scroller.querySelector<HTMLElement>('.xlsx-active-cell')?.style.height ?? '0');
      expect(active()).toBeCloseTo(20);
      conn.receive(receipt(1, 1));
      if (!sameFrame) flushEditor(viewer);
      height = 504;
      win.dispatchEvent(new win.Event('resize'));
      flushEditor(viewer);
      expect(active()).toBeCloseTo(20);
      expect(viewer.snapshot().editText).toBe('7');
    }
  );
