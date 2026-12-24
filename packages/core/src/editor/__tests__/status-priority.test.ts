// The order and the length of the messages of the status strip when more than one shows: which one
// gives its full text, for each set of messages, and in an editor whose table has an active filter
// (`x:filterColumn`, `CT_FilterColumn`, ECMA-376 Part 1, 18.3.2.7), stored results that a load must
// calculate again (`x:calcPr/@fullCalcOnLoad`, `CT_CalcPr`, 18.2.2), a replaced column formula
// (`x:calculatedColumnFormula`, `CT_TableFormula`, 18.5.1.1), and text in a field of numbers.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx } from '../../../../../scripts/fixtures/builder.ts';
import {
  itemsTableXml,
  tablePreviewWorkbook,
} from '../../../../../scripts/fixtures/table-cases.ts';
import { statusSlice, statusView, type StatusNotice } from '../chrome-status.ts';
import { ManualScheduler, opened, receipt } from '../connection/__tests__/harness.ts';
import type { ConnectionNotice } from '../connection/types.ts';
import { EMPTY_SNAPSHOT } from '../editor-model.ts';
import { englishText } from '../english.ts';
import { connectEditor, type XlsxEditorInstance } from '../index.ts';
import { mountConnected } from './connected-mount.ts';
import { flushEditor } from './flush-editor.ts';
import { staleMarksOf } from './stale-marks.ts';

type Slice = ReturnType<typeof statusSlice>;
type Id = StatusNotice['id'];

function drawn(slice: Slice, modeWaits = false): [Id, boolean][] {
  const view = statusView(slice, modeWaits, englishText);
  if (view.kind !== 'strip') throw new Error(view.kind);
  return view.notices.filter((n) => n.on).map((n) => [n.id, n.short]);
}

describe('every set of messages', () => {
  /** Each notice that has a field in the slice, in the order of the strip. */
  const NOTICES: readonly (readonly [Id, Partial<Slice>])[] = [
    ['pasteBelowTable', { pasteBelowTable: { table: 'Items', range: 'A1:D5', count: 1 } }],
    ['formulaReplaced', { replacedCount: 1, replacedRef: 'D3', replacedColumn: 'Total' }],
    ['formulaCaution', { formulaCaution: { ref: 'D8', name: 'Kitchen', kind: 'text', others: 0 } }],
    [
      'textEntry',
      { textEntry: { ref: 'C3', kind: 'number', others: 0, atLeast: false, again: false } },
    ],
    ['stale', { stale: true }],
    ['pivot', { pivotKind: 'stored', pivotName: 'Sales', pivotSheet: 'Report', pivotCount: 1 }],
    ['filter', { filterTable: 'Items', filterTables: 1 }],
    ['protected', { protected: true }],
    ['conditionalHidden', { conditionalHidden: true }],
    [
      'pastLimit',
      { partsPastLimit: [{ part: '/xl/styles.xml', kind: 'styles', limit: 'xml.maxBytes' }] },
    ],
  ];
  const base: Slice = { ...statusSlice(EMPTY_SNAPSHOT), status: 'ready' };
  /** The place of the connection notice in the order that decides which message is full. */
  const FIRST: readonly Id[] = [
    'pasteBelowTable',
    'formulaReplaced',
    'formulaCaution',
    'textEntry',
    'connection',
  ];
  const RECOVERY: readonly ConnectionNotice[] = ['failed', 'offline', 'retry', 'unauthorized'];

  test('one message is full: the refusal, or else the first one of the order', () => {
    const wrong: unknown[] = [];
    for (let set = 0; set < 2 ** NOTICES.length; set += 1)
      for (const refused of [false, true])
        for (const connection of [undefined, 'waiting', 'stale', 'current', 'offline'] as const) {
          const on = NOTICES.filter((_, i) => set & (1 << i));
          const slice: Slice = Object.assign(
            { ...base, refusal: refused ? { code: 'bad-value' } : null },
            ...on.map(([, fields]) => fields),
            connection ? { connectionNotice: connection, resultsWithheld: false } : {}
          );
          const ids: Id[] = on.map(([id]) => id);
          if (connection) ids.unshift('connection');
          const order = [
            ...FIRST.filter((id) => ids.includes(id)),
            ...ids.filter((id) => !FIRST.includes(id)),
          ];
          const recovers = connection === 'offline';
          const full = recovers ? 'connection' : refused ? undefined : order[0];
          const expected = ids.map((id) => [id, id !== full]);
          if (!Bun.deepEquals(drawn(slice), expected)) wrong.push([expected, drawn(slice)]);
        }
    expect(wrong.slice(0, 3)).toEqual([]);
  });

  test('the instructions to recover stay full, and the change to view mode comes last', () => {
    const all: Slice = Object.assign({ ...base }, ...NOTICES.map(([, fields]) => fields));
    const ids = NOTICES.map(([id]) => id);
    for (const connectionNotice of RECOVERY)
      expect(drawn({ ...all, connectionNotice, resultsWithheld: false }, true)).toEqual([
        ['connection', false],
        ...ids.map((id): [Id, boolean] => [id, true]),
        ['viewWaits', true],
      ]);
  });

  test('the connection notice takes the place of the stale notice only without stored results', () => {
    const slice: Slice = { ...base, stale: true, filterWorksheet: true };
    const at = (connectionNotice: ConnectionNotice | undefined, resultsWithheld: boolean) =>
      drawn({ ...slice, connectionNotice, resultsWithheld });
    expect(at('stale', true)).toEqual([
      ['connection', false],
      ['filter', true],
    ]);
    expect(at('stale', false)).toEqual([
      ['connection', false],
      ['stale', true],
      ['filter', true],
    ]);
    expect(at(undefined, true)).toEqual([
      ['stale', false],
      ['filter', true],
    ]);
  });
});

describe('an editor with a filtered table and stored results to calculate', () => {
  const viewers: XlsxEditorInstance[] = [];
  afterEach(() => {
    for (const v of viewers.splice(0)) v.destroy();
  });
  /** `Items` at `A1:D5` with no totals row: its filter hides row 4, and `Total` has a formula. */
  async function open() {
    const items = itemsTableXml().replace('ref="A1:D6" totalsRowCount="1"', 'ref="A1:D5"');
    const bytes = buildXlsx({
      ...tablePreviewWorkbook({ items }),
      calcPr: 'calcMode="manual" fullCalcOnLoad="1"',
    });
    const { viewer, scroller } = await mountConnected(viewers, bytes);
    const notices = () => drawn(statusSlice(viewer.snapshot()));
    const marks = () => {
      flushEditor(viewer);
      return staleMarksOf(scroller).length;
    };
    const paste = () => {
      viewer.select({ row: 2, col: 2 });
      expect(viewer.paste({ text: '1,2\t7\n3\t8\n2,5\t9' })).toEqual({ ok: true });
    };
    return { viewer, notices, marks, paste };
  }

  test('a local paste, the next change, and the undo of both keep the filter notice', async () => {
    const { viewer, notices, marks, paste } = await open();
    const { filterNotice } = viewer.snapshot();
    expect(filterNotice).toMatchObject({ table: 'Items', tables: 1 });
    const start: [Id, boolean][] = [
      ['stale', false],
      ['filter', true],
    ];
    expect(notices()).toEqual(start);
    const marked = marks();
    expect(marked).toBeGreaterThan(0);
    paste();
    expect(notices()).toEqual([
      ['pasteBelowTable', false],
      ['formulaReplaced', true],
      ['textEntry', true],
      ['stale', true],
      ['filter', true],
    ]);
    // The formula cells D3, D5, and D6, below the table, now hold a value and have no mark.
    expect(marks()).toBe(marked - 3);
    expect(viewer.enterValue('note', { row: 8, col: 5 }).ok).toBe(true);
    expect(notices()).toEqual([
      ['textEntry', false],
      ['stale', true],
      ['filter', true],
    ]);
    viewer.undo();
    viewer.undo();
    expect(notices()).toEqual(start);
    expect(marks()).toBe(marked);
    expect(viewer.snapshot().filterNotice).toEqual(filterNotice);
  });

  test('a session keeps every notice through a receipt and a lost connection', async () => {
    const { viewer, notices, marks, paste } = await open();
    const marked = marks();
    const result = connectEditor(viewer, {
      transport: { send: () => undefined },
      scheduler: new ManualScheduler(),
    });
    if (!result.ok) throw new Error(result.code);
    const { connection } = result;
    connection.receive(opened(1));
    // The session shows the stored results of the file, so the marks and their notice stay.
    expect(notices()).toEqual([
      ['stale', false],
      ['filter', true],
    ]);
    expect(marks()).toBe(marked);
    paste();
    expect(notices()).toEqual([
      ['connection', false],
      ['filter', true],
    ]);
    connection.receive(receipt(1, 1));
    const after: [Id, boolean][] = [
      ['formulaReplaced', true],
      ['textEntry', true],
      ['filter', true],
    ];
    expect(notices()).toEqual([['connection', true], ['pasteBelowTable', false], ...after]);
    // The session withholds the results, so the grid draws no mark.
    expect(marks()).toBe(0);
    connection.channelDown();
    expect(notices()).toEqual([['connection', false], ['pasteBelowTable', true], ...after]);
    expect(viewer.snapshot().filterNotice).toMatchObject({ table: 'Items', tables: 1 });
  });
});
