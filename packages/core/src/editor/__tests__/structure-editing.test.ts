// Row and column insertion and deletion from the viewer (task 7.5) in a happy-dom window of its
// own: the commands act on whole-row or whole-column selections or on the active cell's row or
// column, the heading press selects whole rows, Mod+Shift+= and Mod+- act on whole rows and
// columns and zoom otherwise, an open cell edit commits first, a refusal shows through the
// refusal channel with what it names, and one undo step restores the sheet.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  createXlsxEditor,
  MAX_COLS,
  MAX_ROWS,
  refusalText,
  toolbarCommandState,
  type XlsxEditorInstance,
} from '../index.ts';
import en from '../../../../i18n/en.json';
import { englishText } from '../english.ts';
import { flushEditor } from './flush-editor.ts';
import type { FontSource } from '../../layout/index.ts';

const fontsDir = join(
  dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', import.meta.dir)),
  'assets'
);
const FONTS: FontSource[] = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute',
  },
];

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

const sheet = (afterMerges = '') =>
  buildXlsx({
    sheets: [
      {
        name: 'S',
        headings: true,
        rows:
          row(1, [c('A1', 1), c('B1', 2), c('C1', 0, { f: 'SUM(A1:A3)' })]) +
          row(2, [c('A2', 3)]) +
          row(3, [c('A3', 5)]),
        afterMerges,
      },
    ],
    styles: { dxfs: ['<dxf/>'] },
  });

const translate = (key: string, params?: Readonly<Record<string, string | number>>) =>
  params?.subject !== undefined
    ? `${key} [${params.subject}]`
    : params?.name !== undefined
      ? `${key} (${params.name})`
      : key;

async function mount(bytes: Uint8Array) {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const viewer = createXlsxEditor({ fonts: FONTS, translate });
  viewers.push(viewer);
  viewer.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
  await viewer.load(bytes);
  flushEditor(viewer);
  const live = host.querySelector('.xlsx-live') as HTMLElement;
  const input = host.querySelector('textarea') as HTMLTextAreaElement;
  return { viewer, scroller, live, host, input };
}

const key = (el: Element, k: string, init: Record<string, unknown> = {}) =>
  el.dispatchEvent(
    new (el.ownerDocument!.defaultView as unknown as typeof globalThis).KeyboardEvent('keydown', {
      key: k,
      bubbles: true,
      cancelable: true,
      ...init,
    })
  );

const content = (v: XlsxEditorInstance, r: number, col: number) => {
  v.select({ row: r, col });
  return v.snapshot().activeCell?.content;
};

const wholeRows = (v: XlsxEditorInstance, from: number, to: number) =>
  v.select({ row: from, col: 0 }, { row: to, col: MAX_COLS - 1 });

describe('structural commands of the viewer', () => {
  test('insertRows on the active cell inserts one row above it; undo restores it', async () => {
    const { viewer } = await mount(sheet());
    viewer.select({ row: 1, col: 1 });
    expect(viewer.insertRows().ok).toBe(true);
    expect(content(viewer, 2, 0)).toBe('3');
    expect(content(viewer, 0, 2)).toBe('=SUM(A1:A4)');
    expect(viewer.snapshot().stale).toBe(true);
    expect(viewer.undo().ok).toBe(true);
    expect(content(viewer, 1, 0)).toBe('3');
    expect(content(viewer, 0, 2)).toBe('=SUM(A1:A3)');
  });

  test('deleteRows on a whole-row selection deletes those rows', async () => {
    const { viewer } = await mount(sheet());
    wholeRows(viewer, 0, 1);
    expect(viewer.deleteRows().ok).toBe(true);
    expect(content(viewer, 0, 0)).toBe('5');
    expect(content(viewer, 1, 0)).toBe('');
  });

  test('column commands act on the active cell column, also in a whole-row selection', async () => {
    const { viewer } = await mount(sheet());
    viewer.select({ row: 0, col: 1 });
    expect(viewer.insertColumns().ok).toBe(true);
    expect(content(viewer, 0, 2)).toBe('2');
    wholeRows(viewer, 0, 0);
    expect(viewer.deleteColumns().ok).toBe(true);
    expect(content(viewer, 0, 0)).toBe('');
    expect(content(viewer, 0, 1)).toBe('2');
    expect(content(viewer, 0, 2)).toBe('=SUM(#REF!)');
  });

  test('an open cell edit commits before the command', async () => {
    const { viewer, scroller } = await mount(sheet());
    viewer.select({ row: 1, col: 0 });
    key(scroller, '9');
    expect(viewer.snapshot().editing).toBe(true);
    expect(viewer.insertRows().ok).toBe(true);
    expect(viewer.snapshot().editing).toBe(false);
    expect(content(viewer, 2, 0)).toBe('9');
  });

  test('a refusal shows through the refusal channel, names the element, and keeps editing', async () => {
    const cf =
      '<conditionalFormatting sqref="A1"><cfRule type="expression" dxfId="0" priority="1"><formula>1</formula></cfRule></conditionalFormatting>';
    const { viewer, live } = await mount(sheet(cf));
    const r = viewer.deleteRows();
    expect(r.ok ? null : r.refusal.code).toBe('structure-blocked');
    const subject = 'x:conditionalFormatting (/xl/worksheets/sheet1.xml)';
    expect(viewer.snapshot().refusal).toMatchObject({ code: 'structure-blocked', subject });
    // The announcement names the content in words, never the part path.
    expect(live.textContent).toBe(
      'editing.refused.structure-blocked [structureSubject.conditional-formatting (S)]'
    );
    expect(viewer.snapshot().canUndo).toBe(false);
    expect(viewer.enterValue('4').ok).toBe(true);
    expect(viewer.snapshot().refusal).toBeNull();
  });
});

describe('keys and headings', () => {
  test('a press on a row heading selects the row; Mod+Shift+= inserts, Mod+- deletes', async () => {
    const { viewer, scroller, host } = await mount(sheet());
    const stage = host.querySelector('.xlsx-stage') as HTMLElement;
    const W = host.ownerDocument.defaultView as unknown as typeof globalThis;
    stage.dispatchEvent(
      new W.PointerEvent('pointerdown', { bubbles: true, button: 0, clientX: 4, clientY: 30 })
    );
    const range = viewer.snapshot().selection!.range;
    expect([range.start.col, range.end.col]).toEqual([0, MAX_COLS - 1]);
    const first = range.start.row;
    key(scroller, '+', { ctrlKey: true, shiftKey: true });
    expect(viewer.snapshot().zoom).toBe(1);
    expect(viewer.snapshot().canUndo).toBe(true);
    expect(content(viewer, first, 0)).toBe('');
    viewer.select({ row: first, col: 0 }, { row: first, col: MAX_COLS - 1 });
    key(scroller, '-', { metaKey: true });
    expect(viewer.snapshot().zoom).toBe(1);
    expect(content(viewer, 1, 0)).toBe('3');
  });

  test('on whole columns the keys insert and delete columns; elsewhere they zoom', async () => {
    const { viewer, scroller } = await mount(sheet());
    viewer.select({ row: 0, col: 0 }, { row: MAX_ROWS - 1, col: 0 });
    key(scroller, '=', { ctrlKey: true, shiftKey: true });
    expect(content(viewer, 0, 1)).toBe('1');
    viewer.select({ row: 0, col: 0 }, { row: MAX_ROWS - 1, col: 0 });
    key(scroller, '-', { ctrlKey: true });
    expect(content(viewer, 0, 0)).toBe('1');
    viewer.select({ row: 0, col: 0 });
    key(scroller, '-', { ctrlKey: true });
    expect(viewer.snapshot().zoom).toBeLessThan(1);
  });

  test('Mod++ without Shift inserts on whole rows, and zooms in elsewhere', async () => {
    const { viewer, scroller } = await mount(sheet());
    wholeRows(viewer, 0, 0);
    key(scroller, '+', { ctrlKey: true });
    expect(viewer.snapshot().zoom).toBe(1);
    expect(content(viewer, 1, 0)).toBe('1');
    viewer.select({ row: 0, col: 0 });
    key(scroller, '+', { ctrlKey: true });
    expect(viewer.snapshot().zoom).toBeGreaterThan(1);
  });

  test('a whole-sheet selection refuses the commands with whole-sheet', async () => {
    const { viewer, scroller, live } = await mount(sheet());
    key(scroller, 'a', { ctrlKey: true });
    for (const r of [
      viewer.insertRows(),
      viewer.deleteRows(),
      viewer.insertColumns(),
      viewer.deleteColumns(),
    ])
      expect(r.ok ? null : r.refusal.code).toBe('whole-sheet');
    expect(live.textContent?.trim()).toBe('editing.refused.whole-sheet');
    expect(viewer.snapshot().canUndo).toBe(false);
    expect(content(viewer, 0, 0)).toBe('1');
  });
});

describe('row commands on a sheet with a filter', () => {
  // `x:autoFilter` (`CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2) over a header and three payments.
  const payments = () =>
    buildXlsx({
      sheets: [
        {
          name: 'Bank',
          rows:
            row(1, [c('A1', 'Payment'), c('B1', 'Amount')]) +
            row(2, [c('A2', 'P-1'), c('B2', 150)]) +
            row(3, [c('A3', 'P-2'), c('B3', 40)]) +
            row(4, [c('A4', 'P-3'), c('B4', 81)]),
          beforeMerges: '<autoFilter ref="A1:B4"/>',
        },
      ],
    });
  const english = (code: string) => (en.editing.refused as Record<string, string>)[code]!;

  test('the row controls stay enabled, and the column controls name the filter', async () => {
    const { viewer } = await mount(payments());
    viewer.select({ row: 2, col: 0 });
    const state = (id: Parameters<typeof toolbarCommandState>[1]) =>
      toolbarCommandState(viewer.snapshot(), id);
    for (const id of ['cells.insertRows', 'cells.deleteRows'] as const)
      expect(state(id).enabled).toBe(true);
    for (const id of ['cells.insertColumns', 'cells.deleteColumns'] as const)
      expect(state(id)).toMatchObject({
        enabled: false,
        disabledReason: { key: 'disabledReason.columnsFiltered' },
      });
    const { structureRefusal, columnStructureRefusal } = viewer.snapshot();
    expect(structureRefusal).toBeNull();
    expect(columnStructureRefusal?.about).toEqual({ kind: 'filter', name: 'Bank' });
    const column = viewer.insertColumns();
    expect(column.ok ? null : column.refusal).toEqual(columnStructureRefusal!);
  });

  test('a clerk adds a payment inside the list, and one undo step removes the row', async () => {
    const { viewer } = await mount(payments());
    viewer.select({ row: 2, col: 1 });
    expect(viewer.insertRows().ok).toBe(true);
    expect([content(viewer, 2, 0), content(viewer, 3, 0)]).toEqual(['', 'P-2']);
    viewer.select({ row: 4, col: 0 });
    expect(viewer.deleteRows().ok).toBe(true);
    expect(content(viewer, 4, 0)).toBe('');
    expect(viewer.undo().ok).toBe(true);
    expect(viewer.undo().ok).toBe(true);
    expect([content(viewer, 2, 0), viewer.snapshot().canUndo]).toEqual(['P-2', false]);
  });

  test('a refused command says what to select, and changes nothing', async () => {
    const { viewer, live } = await mount(payments());
    const cases = [
      [0, 0, 'deleteRows', 'filter-header'],
      [1, 3, 'deleteRows', 'filter-last-record'],
      [1, 2, 'deleteRows', 'filter-row-count'],
      [1, 2, 'insertRows', 'filter-row-count'],
    ] as const;
    for (const [from, to, command, code] of cases) {
      wholeRows(viewer, from, to);
      const r = viewer[command]();
      expect(r.ok ? null : r.refusal.code).toBe(code);
      expect(live.textContent).toContain(`editing.refused.${code}`);
      if (!r.ok) expect(refusalText(r.refusal, (k) => k)).toBe(`editing.refused.${code}`);
      expect(english(code)).not.toContain('{');
      expect(viewer.snapshot().canUndo).toBe(false);
    }
  });

  test('a refusal for a formula names it, gives the reason, and says what to do next', async () => {
    const bank = (total: string, balance: (r: number) => string, protection = '') =>
      buildXlsx({
        sheets: [
          {
            name: 'Bank',
            rows:
              row(1, [c('A1', 'Amount'), c('B1', 'Balance')]) +
              [2, 3, 4]
                .map((r) => row(r, [c(`A${r}`, r), c(`B${r}`, r, { f: balance(r) })]))
                .join(''),
            beforeMerges: `${protection}<autoFilter ref="A1:B4"/>`,
          },
          { name: 'Report', rows: row(1, [c('A1', 9, { f: total })]) },
        ],
      });
    const said = async (bytes: Uint8Array, at: number, command: 'insertRows' | 'deleteRows') => {
      const { viewer } = await mount(bytes);
      viewer.select({ row: at - 1, col: 0 });
      const r = viewer[command]();
      expect(viewer.snapshot().canUndo).toBe(r.ok);
      return r.ok ? 'ok' : refusalText(r.refusal, englishText);
    };
    const own = (r: number) => `A${r}*2`;
    const chain = (r: number) => (r === 2 ? 'A2' : `B${r - 1}+A${r}`);
    const skip =
      'reads single rows and would skip it. In the list, sum from the header row. Or note that formula, clear its cell, and insert again.';
    expect(await said(bank('SUM(Bank!A2:A4)', own), 2, 'insertRows')).toBe(
      'No row was inserted: the formula in Report!A1 would leave it out. Note that formula, clear its cell, and insert again. The editor then shows what to enter.'
    );
    expect(await said(bank('SUM(Bank!A2:A3)', own), 4, 'insertRows')).toBe(
      'No row was inserted: the formula in Report!A1 would leave it out. Note that formula, clear its cell, and insert again. The editor then shows what to enter.'
    );
    expect(await said(bank('SUM(Bank!A1:A4)', chain), 3, 'insertRows')).toBe(
      `No row was inserted: the formula in Bank!B3 ${skip}`
    );
    // A total of one record, and the usage of a meter, get the same reason.
    expect(await said(bank('SUM(Bank!A3:A3)', own), 3, 'insertRows')).toBe(
      `No row was inserted: the formula in Report!A1 ${skip}`
    );
    const usage = (r: number) => (r === 2 ? '0' : `A${r}-A${r - 1}`);
    expect(await said(bank('SUM(Bank!A1:A4)', usage), 3, 'insertRows')).toBe(
      `No row was inserted: the formula in Bank!B3 ${skip}`
    );
    expect(await said(bank('SUM(Bank!A1:A4)', chain), 3, 'deleteRows')).toBe(
      'Nothing was deleted: the formula in Bank!B4 refers directly to this record. Change that reference first, then try again.'
    );
    const locks = '<sheetProtection sheet="1" insertRows="0" deleteRows="0"/>';
    expect(await said(bank('SUM(Bank!A1:A4)', own, locks), 3, 'insertRows')).toBe(
      'The rows were not changed: a protected sheet keeps the records of its filter. Remove the sheet protection in another application, then try again.'
    );
    // The next step of each message works. The store tests check the sums that it gives.
    expect(await said(bank('SUM(Bank!A2:A4)', own), 3, 'insertRows')).toBe('ok');
    expect(await said(bank('SUM(Bank!A2:A3)', own), 3, 'insertRows')).toBe('ok');
    const range = (r: number) => `SUM(A$1:A${r})`;
    for (const at of [2, 3, 4])
      expect(await said(bank('SUM(Bank!A1:A4)', range), at, 'insertRows')).toBe('ok');
    // No message tells the user to move the start of a total up, into another group.
    for (const text of [english('filter-range-start'), english('filter-record-chain')])
      expect(text).not.toContain('higher');
  });

  test('the steps of a refusal work from the grid: note the text, clear, insert, enter', async () => {
    const balance = (r: number, last: number) => `SUM(A$1:A$${last})-SUM(A$1:A${r - 1})`;
    const { viewer } = await mount(
      buildXlsx({
        sheets: [
          {
            name: 'Bank',
            rows:
              row(1, [c('A1', 'Amount'), c('B1', 'Balance')]) +
              [2, 3, 4]
                .map((r) => row(r, [c(`A${r}`, r), c(`B${r}`, 9, { f: balance(r, 4) })]))
                .join(''),
            beforeMerges: '<autoFilter ref="A1:B4"/>',
          },
        ],
      })
    );
    viewer.select({ row: 2, col: 0 });
    const r = viewer.insertRows();
    expect(r.ok ? 'ok' : refusalText(r.refusal, englishText)).toBe(
      'No row was inserted: the formula in Bank!B3 would leave it out. Note that formula, clear its cell, and insert again. The editor then shows what to enter.'
    );
    // The refusal keeps the formula, so its text is still in the cell to note.
    expect(content(viewer, 2, 1)).toBe(`=${balance(3, 4)}`);
    expect(viewer.clearValues().ok).toBe(true);
    viewer.select({ row: 2, col: 0 });
    expect(viewer.insertRows().ok).toBe(true);
    viewer.select({ row: 3, col: 1 });
    expect(viewer.enterValue(`=${balance(4, 5)}`).ok).toBe(true);
    expect([1, 3, 4].map((at) => content(viewer, at, 1))).toEqual([
      `=${balance(2, 5)}`,
      `=${balance(4, 5)}`,
      `=${balance(5, 5)}`,
    ]);
    // Each step can be undone, so the noted text is never the only copy.
    for (let k = 0; k < 3; k += 1) expect(viewer.undo().ok).toBe(true);
    expect([1, 2, 3].map((at) => content(viewer, at, 1))).toEqual(
      [2, 3, 4].map((at) => `=${balance(at, 4)}`)
    );
  });

  test('a row between the list and its total is refused, and one undo step removes a good one', async () => {
    const { viewer } = await mount(
      buildXlsx({
        sheets: [
          {
            name: 'Bank',
            rows:
              row(1, [c('A1', 'Amount')]) +
              [2, 3, 4].map((r) => row(r, [c(`A${r}`, r)])).join('') +
              row(5, [c('A5', 9, { f: 'SUM(A2:A4)' })]),
            beforeMerges: '<autoFilter ref="A1:A4"/>',
          },
        ],
      })
    );
    viewer.select({ row: 4, col: 0 });
    const r = viewer.insertRows();
    expect(r.ok ? 'ok' : refusalText(r.refusal, englishText)).toBe(
      'No row was inserted: the filter ends above it, and the formula in Bank!A5 would leave it out. To add a record, insert a row above the last record that the grid shows.'
    );
    expect(viewer.snapshot().canUndo).toBe(false);
    viewer.select({ row: 3, col: 0 });
    expect(viewer.insertRows().ok).toBe(true);
    expect(viewer.undo().ok).toBe(true);
    expect([content(viewer, 3, 0), viewer.snapshot().canUndo]).toEqual(['4', false]);
  });
});
