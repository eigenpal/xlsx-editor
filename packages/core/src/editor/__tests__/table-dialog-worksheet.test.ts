// The table dialog on a list that is not a table (change `workbook-table-editing`): the filter of
// the worksheet `Bank` over `A1:D5` (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2).
// Sort, filter, clear and show go through one typed op each, and the header of the list, which no
// rule of the store protects, never takes the next key. All data is made up.

import { afterEach, describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  AMOUNT,
  BANK,
  INVOICE,
  PAYMENTS,
  bank,
  type BankOptions,
} from '../../store/__tests__/worksheet-filter-helpers.ts';
import { saveXlsx } from '../../store/package-write/save.ts';
import { xmlPartOf } from '../../store/package/package.ts';
import { attr } from '../../store/package/query.ts';
import { sheetIndex } from '../../store/workbook/sheet-index.ts';
import { connectEditor, type XlsxEditorInstance } from '../index.ts';
import { ManualScheduler } from '../connection/__tests__/harness.ts';
import { editingOf } from '../cell-editing.ts';
import { statusSlice, statusView } from '../chrome-status.ts';
import { englishText } from '../english.ts';
import { editorHostElement } from '../host-realm.ts';
import { openTableDialog, type TableDialog } from '../table-dialog.ts';
import { toolbarCommandState } from '../toolbar-commands.ts';
import { mountConnected } from './connected-mount.ts';

const NUMBERS = { decimal: '.', group: ',' } as const;
const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers.splice(0)) v.destroy();
});

/** Open the bank list with the cell of `col` in row 3 active. */
async function open(o: BankOptions = {}, col = INVOICE): Promise<XlsxEditorInstance> {
  const { viewer } = await mountConnected(viewers, saveXlsx(bank(o)));
  viewer.select({ row: 2, col });
  return viewer;
}
async function reopen(viewer: XlsxEditorInstance, col = INVOICE): Promise<XlsxEditorInstance> {
  const next = await mountConnected(viewers, viewer.save()!);
  next.viewer.select({ row: 2, col });
  return next.viewer;
}
const store = (viewer: XlsxEditorInstance) => editingOf(viewer)!.target!.store;
const state = (viewer: XlsxEditorInstance) =>
  toolbarCommandState(viewer.snapshot(), 'table.filter');
const active = (viewer: XlsxEditorInstance) => viewer.snapshot().selection!.active;
const notice = (viewer: XlsxEditorInstance) => {
  const view = statusView(statusSlice(viewer.snapshot()), false, englishText);
  if (view.kind !== 'strip') throw new Error(view.kind);
  return view.notices.find((n) => n.id === 'filter')!;
};
function dialogOf(viewer: XlsxEditorInstance): TableDialog {
  const dialog = openTableDialog(viewer);
  if (!dialog) throw new Error('the dialog did not open');
  dialog.subscribe(() => undefined);
  return dialog;
}
const view = (dialog: TableDialog) => dialog.view(englishText, NUMBERS);
const rows = (viewer: XlsxEditorInstance) =>
  sheetIndex(xmlPartOf(store(viewer).package, BANK)!).rows;
const hidden = (viewer: XlsxEditorInstance) =>
  [...rows(viewer)].filter(([, el]) => attr(el, 'hidden') === '1').map(([r]) => r + 1);
/** What the cells of rows 1 to 5 hold: each whole record, from the top. */
function records(viewer: XlsxEditorInstance): string[][] {
  const at = active(viewer);
  const out = [0, 1, 2, 3, 4].map((r) =>
    [1, 2, 3].map((col) => {
      viewer.select({ row: r, col });
      return viewer.snapshot().activeCell!.content;
    })
  );
  viewer.select(at);
  return out;
}
const SOURCE = PAYMENTS.map(([, payment, invoice, amount]) => [payment, invoice, `${amount}`]);
const HEADER = ['Payment', 'Invoice', 'Amount'];
const inOrder = (...at: number[]) => [HEADER, ...at.map((i) => SOURCE[i]!)];
/** Filter the invoice column to `values`. */
function filterBy(viewer: XlsxEditorInstance, ...values: string[]) {
  const dialog = dialogOf(viewer);
  dialog.setColumn(INVOICE);
  dialog.checkAll(false);
  for (const v of values) dialog.check(v, true);
  dialog.apply();
  expect(dialog.state().closed).toBe('applied');
}

describe('the list', () => {
  test('the control opens the dialog, which gives the range, its records and its columns', async () => {
    const viewer = await open();
    expect(viewer.snapshot().activeWorksheetFilter).toEqual({
      range: 'A1:D5',
      filtered: false,
      verified: true,
    });
    expect(state(viewer)).toMatchObject({ enabled: true, active: false });
    const shown = view(dialogOf(viewer));
    expect(shown.title).toBe('Sort and filter Bank!A1:D5');
    expect(shown.rangeNote).toBe('The records are in rows 2 to 5. Row 1 holds the column names.');
    expect(shown.columns.map((x) => x.label)).toEqual(['Paid on', 'Payment', 'Invoice', 'Amount']);
    expect(shown.column).toBe(INVOICE);
    expect(shown.choices.map((x) => x.label)).toEqual([
      'INV-1001',
      'INV-1003',
      'INV-1004',
      'INV-1005',
    ]);
    expect(shown).toMatchObject({ sortReason: null, sortNote: null, hiddenNote: null });
    expect(notice(viewer).on).toBe(false);
  });

  test('a payment under the range is named, because no action includes it', async () => {
    const viewer = await open({ after: row(6, [c('B6', 'PAY-314'), c('D6', 25)]) });
    const dialog = dialogOf(viewer);
    expect(view(dialog).rangeNote).toBe(
      'The records are in rows 2 to 5. Row 1 holds the column names. Row 6 holds a value too, but ' +
        'it is outside this list. A sort and a filter leave it as it is.'
    );
    dialog.setColumn(AMOUNT);
    dialog.sort(false);
    viewer.select({ row: 5, col: 1 });
    expect(viewer.snapshot().activeCell?.content).toBe('PAY-314');
    // The cell under the range has no list.
    expect(state(viewer).disabledReason?.key).toBe('disabledReason.tableNone');
    // A value beside the columns of the range is no record.
    const beside = await open({ after: row(6, [c('F6', 1)]) });
    expect(view(dialogOf(beside)).rangeNote).not.toContain('Row 6');
  });

  test('a header with no text, a formula or a repeated name shows the column letters', async () => {
    const viewer = await open({
      cells: {},
      sheetXml: (xml) =>
        xml
          .replace(/<c r="A1".*?<\/c>/, '')
          .replace(/<c r="B1".*?<\/c>/, '<c r="B1" t="str"><f>"Pay"</f><v>Pay</v></c>')
          .replace(/<c r="C1".*?<\/c>/, c('C1', 'Amount')),
    });
    expect(view(dialogOf(viewer)).columns.map((x) => x.label)).toEqual([
      'Column A',
      'Column B',
      'Amount (column C)',
      'Amount (column D)',
    ]);
  });

  test('a range of the whole grid lists only the columns in use', async () => {
    const viewer = await open({ ref: 'A1:XFD1048576', filterName: '$A$1:$XFD$1048576' });
    const shown = view(dialogOf(viewer));
    expect(shown.title).toBe('Sort and filter Bank!A1:XFD1048576');
    expect(shown.columns).toHaveLength(4);
  });
});

describe('sort', () => {
  test('sorts complete records by amount, and keeps the header and the total', async () => {
    const viewer = await open({}, AMOUNT);
    dialogOf(viewer).sort(false);
    expect(records(viewer)).toEqual(inOrder(1, 3, 2, 0));
    // The active cell stays: the next key does not replace a column name.
    expect(active(viewer)).toEqual({ row: 2, col: AMOUNT });
    dialogOf(viewer).sort(true);
    expect(records(viewer)).toEqual(inOrder(0, 2, 3, 1));
    expect(viewer.undo().ok && viewer.undo().ok).toBe(true);
    expect(records(viewer)).toEqual(inOrder(0, 1, 2, 3));
    expect(viewer.redo().ok).toBe(true);
    expect(records(viewer)).toEqual(inOrder(1, 3, 2, 0));
    expect(active(viewer)).toEqual({ row: 2, col: AMOUNT });
  });

  test('an active filter and a stored order turn the sort off with the reason', async () => {
    const viewer = await open();
    filterBy(viewer, 'INV-1005');
    const dialog = dialogOf(viewer);
    expect(view(dialog).sortReason).toStartWith('Clear all filters, sort, then filter again.');
    dialog.sort(false);
    expect(records(viewer)).toEqual(inOrder(0, 1, 2, 3));
    const stored = await open({ filter: '<sortState ref="A2:D5"/>' });
    const other = dialogOf(stored);
    expect(view(other).sortReason).toStartWith('The file stores an earlier sort of this list.');
    other.sort(true);
    expect(stored.snapshot().canUndo).toBe(false);
  });

  test('an amount stored as text is named, because a sort keeps it apart from the numbers', async () => {
    const viewer = await open({ cells: { D4: c('D4', '1000') } }, AMOUNT);
    const dialog = dialogOf(viewer);
    expect(view(dialog).sortNote).toStartWith('Cell Bank!D4 holds text.');
    expect(view(dialog).sortReason).toBeNull();
    dialog.setColumn(INVOICE);
    expect(view(dialog).sortNote).toBeNull();
    dialog.setColumn(AMOUNT);
    dialog.sort(false);
    // PAY-312 is last in an ascending sort, and first in a descending one.
    expect(records(viewer).map((r) => r[0])).toEqual([
      'Payment',
      'PAY-311',
      'PAY-313',
      'PAY-310',
      'PAY-312',
    ]);
    dialogOf(viewer).sort(true);
    expect(records(viewer)[1]![0]).toBe('PAY-312');
  });

  test('a formula that reads one payment refuses, with what to check', async () => {
    const viewer = await open({ other: 'Bank!D5' }, AMOUNT);
    const dialog = dialogOf(viewer);
    dialog.sort(false);
    expect(view(dialog).error).toStartWith('The records were not sorted:');
    expect(view(dialog).error).toContain('Invoices!E1');
    expect(viewer.snapshot().canUndo).toBe(false);
    expect(records(viewer)).toEqual(inOrder(0, 1, 2, 3));
  });
});

describe('records that do not show', () => {
  test('after a reopen, a sort names the hidden payments and asks before they move', async () => {
    const first = await open();
    filterBy(first, 'INV-1001', 'INV-1005');
    const viewer = await reopen(first);
    const clearing = dialogOf(viewer);
    clearing.clear(true);
    expect(view(clearing).confirm?.title).toBe('Clear the filter?');
    clearing.answer('clear');
    expect(hidden(viewer)).toEqual([3, 4]);
    // No criterion is left, and the sheet still says that rows are hidden.
    expect(notice(viewer)).toMatchObject({
      on: true,
      text: 'The list with the worksheet filter has hidden rows and no active filter.',
      brief: 'A list has hidden rows.',
    });
    const { revision } = store(viewer);
    clearing.setColumn(AMOUNT);
    clearing.sort(false);
    expect(store(viewer).revision).toBe(revision);
    expect(viewer.snapshot().refusal).toBeNull();
    expect(clearing.state()).toMatchObject({ closed: null, focus: 'confirm' });
    expect(view(clearing).confirm).toEqual({
      title: 'Move hidden records?',
      lines: [
        '2 records do not show. Rows: 3–4.',
        'The sort moves these records too. They stay hidden in their new rows. Each record ' +
          'keeps its own values.',
        'To see the records first, go back. You can undo the sort.',
      ],
      show: null,
      clear: null,
      sort: 'Sort all records ascending',
      back: 'Go back',
    });
    // The other answers do nothing here.
    clearing.answer('show');
    clearing.answer('clear');
    expect(store(viewer).revision).toBe(revision);
    clearing.answer('back');
    expect(view(clearing).confirm).toBeNull();
    clearing.sort(false);
    clearing.answer('sort');
    expect(clearing.state().closed).toBe('applied');
    expect(records(viewer)).toEqual(inOrder(1, 3, 2, 0));
    // PAY-311 and PAY-312 are still the hidden payments.
    expect(hidden(viewer)).toEqual([2, 4]);
    expect(viewer.undo().ok).toBe(true);
    expect(hidden(viewer)).toEqual([3, 4]);
    expect(records(viewer)).toEqual(inOrder(0, 1, 2, 3));
  });

  test('a payment with a row height of 0 is named, and a sort asks for it too', async () => {
    const viewer = await open({ rows: { 3: 'ht="0" customHeight="1"' } }, AMOUNT);
    const dialog = dialogOf(viewer);
    expect(view(dialog).hiddenNote).toBe(
      '1 record has a row height of 0, so it does not show. Row: 3. A sort moves this record too, ' +
        'and a filter does not change a row height. To show it, close this dialog and drag the ' +
        'bottom edge of its row heading down.'
    );
    // The show action cannot help with a height.
    expect(view(dialog).showHidden).toBeNull();
    dialog.sort(true);
    // The dialog has no action for a height, so the question does not say to see the record first.
    expect(view(dialog).confirm?.lines).toEqual([
      '1 record does not show. Row: 3.',
      'The sort moves this record too. It stays hidden in its new row. Each record keeps its ' +
        'own values.',
      '1 record has a row height of 0. This dialog cannot show it.',
      'You can undo the sort.',
    ]);
    expect(view(dialog).confirm?.sort).toBe('Sort all records descending');
    dialog.answer('sort');
    expect(records(viewer)).toEqual(inOrder(0, 2, 3, 1));
  });

  test('a filter that only a payment with no height matches is refused, and changes nothing', async () => {
    const viewer = await open({ rows: { 3: 'ht="0" customHeight="1"' } });
    const dialog = dialogOf(viewer);
    const flat = view(dialog).choices.find((x) => x.label === 'INV-1003');
    expect(flat).toMatchObject({ count: '0 of 1 record can show', locked: true });
    for (const text of ['INV-1001', 'INV-1004', 'INV-1005']) dialog.check(text, false);
    dialog.apply();
    expect(view(dialog).error).toStartWith('The filter was not changed: it would show no record.');
    expect(viewer.snapshot().canUndo).toBe(false);
    // The active cell stays, so the next key does not replace a column name.
    expect(active(viewer)).toEqual({ row: 2, col: INVOICE });
    dialog.check('INV-1005', true);
    dialog.apply();
    // Row 3 passes the filter, so it has no hidden flag, and it still does not show.
    expect(hidden(viewer)).toEqual([2, 4]);
    expect(active(viewer)).toEqual({ row: 4, col: INVOICE });
    const live = editorHostElement(viewer)!.querySelector('.xlsx-live')!;
    expect(live.textContent).toBe('Applied the worksheet filter. 3 of 4 records do not show.');
  });

  test('with a hidden payment and one with no height, only the first is a reason to go back', async () => {
    const zero = 'ht="0" customHeight="1"';
    const viewer = await open({ rows: { 3: zero, 4: 'hidden="1"' } }, AMOUNT);
    const dialog = dialogOf(viewer);
    dialog.sort(false);
    expect(view(dialog).confirm?.lines.slice(2)).toEqual([
      '1 record has a row height of 0. This dialog cannot show it.',
      'To see the other record first, go back. You can undo the sort.',
    ]);
    dialog.answer('back');
    dialog.askToShow();
    expect(view(dialog).confirm?.lines.at(-1)).toBe(
      '1 record has a row height of 0. This dialog cannot show it.'
    );
    dialog.answer('show');
    expect(hidden(viewer)).toEqual([]);
    expect(view(dialog).status).toBe('Every hidden row shows, except a row with a height of 0.');
    expect(view(dialog).hiddenNote).toStartWith('1 record has a row height of 0');
  });

  test('a hidden payment that also has no height is counted once, and no answer promises it', async () => {
    const viewer = await open(
      { rows: { 3: 'hidden="1" ht="0" customHeight="1"', 5: 'ht="0" customHeight="1"' } },
      AMOUNT
    );
    const dialog = dialogOf(viewer);
    dialog.sort(false);
    expect(view(dialog).confirm?.lines).toEqual([
      '2 records do not show. Rows: 3, 5.',
      expect.any(String),
      '2 records have a row height of 0. This dialog cannot show them.',
      'You can undo the sort.',
    ]);
    // A default height of 0 hides the rows with no height of their own.
    const usual = await open(
      {
        sheetXml: (xml) =>
          xml.replace(/<sheetFormatPr[^>]*\/>|(?=<sheetData>)/, (at) =>
            at === '' ? '' : '<sheetFormatPr defaultRowHeight="0" customHeight="1"/>'
          ),
      },
      AMOUNT
    );
    const other = dialogOf(usual);
    other.sort(false);
    expect(view(other).confirm?.lines).toContain(
      '4 records have a row height of 0. This dialog cannot show them.'
    );
  });

  test('a sort that moves nothing says so and asks nothing, also with a hidden payment', async () => {
    const same = await open({ rows: { 3: 'hidden="1"' } }, 1);
    const dialog = dialogOf(same);
    const { revision } = store(same);
    dialog.sort(false);
    expect(dialog.state()).toMatchObject({ closed: null, noticeCount: 1 });
    expect(view(dialog).confirm).toBeNull();
    expect(view(dialog).status).toBe(
      'The records are already in ascending order by Payment. The sort did not change the workbook.'
    );
    expect(store(same).revision).toBe(revision);
    expect(same.snapshot().canUndo).toBe(false);
    // The same press says it again, and another column drops the text.
    dialog.sort(false);
    expect(dialog.state().noticeCount).toBe(2);
    dialog.setColumn(AMOUNT);
    expect(view(dialog).status).toBeNull();
    dialog.sort(false);
    expect(view(dialog).confirm?.title).toBe('Move hidden records?');
  });

  test('a sort that moves nothing keeps the values that the user selected', async () => {
    const viewer = await open();
    const dialog = dialogOf(viewer);
    dialog.check('INV-1003', false);
    dialog.sort(false);
    expect(view(dialog).choices.map((x) => x.checked)).toEqual([true, false, true, true]);
    expect(view(dialog).all).toBe('mixed');
    dialog.apply();
    expect(hidden(viewer)).toEqual([3]);
  });

  test('a sort that something else prevents asks nothing', async () => {
    const refused = await open({ rows: { 3: 'hidden="1"' }, other: 'Bank!D5' }, AMOUNT);
    const other = dialogOf(refused);
    other.sort(false);
    expect(view(other).confirm).toBeNull();
    expect(view(other).error).toContain('Invoices!E1');
  });

  test('show gives every hidden payment back, in one undo step', async () => {
    const viewer = await open({ rows: { 3: 'hidden="1"', 5: 'hidden="1"' } });
    const dialog = dialogOf(viewer);
    dialog.askToShow();
    expect(view(dialog).confirm?.lines).toEqual([
      '2 records were hidden when the workbook opened. Hidden rows: 3, 5.',
      'The file does not say if a filter or a person hid them.',
      'If you show hidden records, every hidden row of this list shows. The editor cannot select ' +
        'only some of the rows. You can undo this change.',
    ]);
    dialog.answer('show');
    expect(hidden(viewer)).toEqual([]);
    // The list had no active filter, so the result names no clear.
    expect(view(dialog).status).toBe('Every hidden row of this list shows.');
    expect(notice(viewer).on).toBe(false);
    viewer.undo();
    expect(hidden(viewer)).toEqual([3, 5]);
  });
});

describe('the box for every value', () => {
  /** The bank list as a file with a filter that shows one invoice of four. */
  const ONE = {
    filter: '<filterColumn colId="2"><filters><filter val="INV-1003"/></filters></filterColumn>',
    rows: { 2: 'hidden="1"', 4: 'hidden="1"', 5: 'hidden="1"' },
  };

  test('one selected value of four is partly selected, and a press changes every value', async () => {
    const viewer = await open(ONE);
    const dialog = dialogOf(viewer);
    const checks = () => view(dialog).choices.map((x) => x.checked);
    expect(checks()).toEqual([false, true, false, false]);
    expect(view(dialog)).toMatchObject({ all: 'mixed', allNext: true, allLocked: false });
    // The three other values can show no record, and the box still selects them.
    dialog.checkAll(view(dialog).allNext);
    expect(checks()).toEqual([true, true, true, true]);
    expect(view(dialog)).toMatchObject({ all: 'checked', allNext: false });
    dialog.checkAll(view(dialog).allNext);
    expect(checks()).toEqual([false, false, false, false]);
    expect(view(dialog)).toMatchObject({ all: 'unchecked', allNext: true });
    // The stored selection again: an apply writes nothing.
    dialog.check('INV-1003', true);
    expect(view(dialog).all).toBe('mixed');
    dialog.apply();
    expect(dialog.state().closed).toBe('applied');
    expect(viewer.snapshot().canUndo).toBe(false);
  });

  test('it follows the filter of another column', async () => {
    const viewer = await open();
    filterBy(viewer, 'INV-1003');
    const dialog = dialogOf(viewer);
    dialog.setColumn(1);
    // Payment has no filter: three values are locked and selected.
    expect(view(dialog).choices.map((x) => [x.checked, x.locked])).toEqual([
      [true, true],
      [true, false],
      [true, true],
      [true, true],
    ]);
    expect(view(dialog)).toMatchObject({ all: 'checked', allNext: false });
    dialog.check('PAY-311', false);
    expect(view(dialog)).toMatchObject({ all: 'mixed', allNext: true });
    dialog.setColumn(INVOICE);
    expect(view(dialog)).toMatchObject({ all: 'mixed', allNext: true });
    dialog.checkAll(true);
    expect(view(dialog)).toMatchObject({ all: 'checked', allNext: false });
  });
});

describe('filter', () => {
  test('applies, says so, clears, and undoes; the active cell is never hidden or a header', async () => {
    const viewer = await open();
    filterBy(viewer, 'INV-1001', 'INV-1005');
    expect(hidden(viewer)).toEqual([3, 4]);
    // Row 3 was active and is hidden now: the first payment that shows takes its place.
    expect(active(viewer)).toEqual({ row: 1, col: INVOICE });
    expect(state(viewer)).toMatchObject({ active: true, hint: { key: 'hint.worksheetFiltered' } });
    expect(notice(viewer).text).toBe(
      'This sheet has an active worksheet filter, so some rows can be hidden.'
    );
    viewer.undo();
    expect(hidden(viewer)).toEqual([]);
    expect(active(viewer)).toEqual({ row: 2, col: INVOICE });
    viewer.redo();
    expect(hidden(viewer)).toEqual([3, 4]);
    expect(active(viewer)).toEqual({ row: 1, col: INVOICE });
    const dialog = dialogOf(viewer);
    expect(view(dialog).columns[INVOICE]!.label).toBe('Invoice (filtered)');
    dialog.clear(true);
    expect(dialog.state().closed).toBe('applied');
    expect(hidden(viewer)).toEqual([]);
    expect(records(viewer)).toEqual(inOrder(0, 1, 2, 3));
  });

  test('a key after an apply changes a payment that shows, not a column name', async () => {
    const viewer = await open();
    filterBy(viewer, 'INV-1005');
    expect(viewer.enterValue('INV-1006').ok).toBe(true);
    const after = records(viewer);
    expect(after[0]).toEqual(HEADER);
    expect(after[4]![1]).toBe('INV-1006');
    expect(after.slice(1, 4)).toEqual(inOrder(0, 1, 2).slice(1));
  });

  test('a change after the filter waits for reapply', async () => {
    const viewer = await open();
    filterBy(viewer, 'INV-1005');
    viewer.enterValue('INV-1001');
    expect(hidden(viewer)).toEqual([2, 3, 4]);
    const dialog = dialogOf(viewer);
    dialog.reapply();
    // The header is the only row of the range that shows, so it is active.
    expect(hidden(viewer)).toEqual([2, 3, 4, 5]);
    expect(active(viewer)).toEqual({ row: 0, col: INVOICE });
  });

  test('amounts and dates can be sorted, but have no list of values', async () => {
    const viewer = await open({}, AMOUNT);
    const dialog = dialogOf(viewer);
    expect(view(dialog).filterReason).toStartWith(
      'This column cannot be filtered. Cell Bank!D2 holds a number'
    );
    expect(view(dialog)).toMatchObject({ canApply: false, sortReason: null });
  });
});

describe('refusals', () => {
  test('a list that the store cannot prove has no dialog, and the control gives the reason', async () => {
    const keyOf = async (o: BankOptions) => {
      const viewer = await open(o);
      expect(openTableDialog(viewer)).toBeNull();
      return state(viewer).disabledReason?.key;
    };
    const beside = 'disabledReason.tableWorksheetFilter';
    expect(await keyOf({ filter: '<extLst><ext uri="{0}"/></extLst>' })).toBe(beside);
    expect(await keyOf({ protection: '<sheetProtection sheet="1"/>' })).toBe(
      'disabledReason.tableLocked'
    );
    expect(await keyOf({ element: '' })).toBe('disabledReason.tableNone');
  });

  test('two worksheet filters give a dialog that says why it can do nothing', async () => {
    const viewer = await open({
      element: '<autoFilter ref="A1:D5"/><autoFilter ref="A1:D5"/>',
    });
    const dialog = dialogOf(viewer);
    expect(view(dialog)).toMatchObject({
      canApply: false,
      sortReason: 'The editor cannot verify the filter of this list.',
      filterReason: 'The editor cannot verify the filter of this list.',
    });
    dialog.sort(false);
    expect(viewer.snapshot().canUndo).toBe(false);
  });

  test('a merged range in the column refuses the filter with a reason, and changes nothing', async () => {
    const viewer = await open({ merges: ['C3:C4'] });
    const dialog = dialogOf(viewer);
    dialog.check('INV-1001', false);
    dialog.apply();
    expect(view(dialog).error).toStartWith(
      'The filter was not changed: a table uses the same rows'
    );
    expect(hidden(viewer)).toEqual([]);
    expect(viewer.snapshot().canUndo).toBe(false);
  });

  test('a connected workbook and view mode turn the control off', async () => {
    const viewer = await open();
    viewer.setMode('view');
    expect(state(viewer).enabled).toBe(false);
    viewer.setMode('edit');
    const connected = connectEditor(viewer, {
      transport: { send: () => undefined },
      scheduler: new ManualScheduler(),
    });
    if (!connected.ok) throw new Error(connected.code);
    expect(state(viewer).disabledReason?.key).toBe('disabledReason.tableConnected');
    expect(openTableDialog(viewer)).toBeNull();
    connected.connection.disconnect();
  });

  test('the dialog closes when the active cell leaves the list, and a table keeps its own', async () => {
    const viewer = await open({ tables: [['F1:F5', '']] });
    const dialog = dialogOf(viewer);
    viewer.select({ row: 2, col: 5 });
    expect(dialog.state().closed).toBe('lost');
    expect(viewer.snapshot()).toMatchObject({
      activeTable: { name: 'Side0' },
      activeWorksheetFilter: null,
    });
    expect(view(dialogOf(viewer))).toMatchObject({ rangeNote: null });
    // A table on the same rows stops a sort of the list.
    viewer.select({ row: 2, col: AMOUNT });
    const list = dialogOf(viewer);
    list.sort(false);
    expect(view(list).error).toStartWith('The records were not sorted: another table');
    expect(viewer.snapshot().canUndo).toBe(false);
  });
});
