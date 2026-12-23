// The table dialog model and the filter notice of the editor (change `workbook-table-editing`):
// a filter from the file shows, the dialog lists the values of a column in pages, and sort,
// filter, clear, and reapply go through one typed op each. The workbook is the `Items` table of
// `store/__tests__/table-edit-filter-helpers.ts`, where the file hides the record in row 4.

import { afterEach, describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  PEAR,
  RECORDS,
  filterXml,
  hidden,
  items,
  type Options,
} from '../../store/__tests__/table-edit-filter-helpers.ts';
import { saveXlsx } from '../../store/package-write/save.ts';
import { tableEditWorkTestRecorder } from '../../store/table-edit/table-edit-work.ts';
import { connectEditor, type XlsxEditorInstance } from '../index.ts';
import { ManualScheduler } from '../connection/__tests__/harness.ts';
import { editingOf } from '../cell-editing.ts';
import { statusSlice, statusView } from '../chrome-status.ts';
import { englishText } from '../english.ts';
import { editorHostElement } from '../host-realm.ts';
import { openTableDialog, type TableDialog } from '../table-dialog.ts';
import { filterNoticeText } from '../table-feedback.ts';
import { runToolbarCommand, toolbarCommandState } from '../toolbar-commands.ts';
import { mountConnected } from './connected-mount.ts';

/** The fixture with no hidden record. */
const SHOWN = (xml: string) => xml.replace(' hidden="1"', '');
/** Row 3 (`Apple`) with a row height of 0. */
const FLAT = (xml: string) => xml.replace('<row r="3"', '<row r="3" ht="0" customHeight="1"');
const FLAT_NOTE =
  '1 record has a row height of 0, so it does not show. Row: 3. A sort moves this record too, and ' +
  'a filter does not change a row height. To show it, close this dialog and drag the bottom edge ' +
  'of its row heading down.';
/** A name that no other record has, in row 3. */
const UNIQUE = (r: number) => (r === 3 ? c('B3', 'Flour') : undefined);
const NUMBERS = { decimal: '.', group: ',' } as const;
/** `x:sheetProtection` (`CT_SheetProtection`, ECMA-376 Part 1, 18.3.1.85). */
const PROTECTED = '<sheetProtection sheet="1"/>';
/** A criterion that the store cannot evaluate (`CT_CustomFilters`, 18.3.2.2). */
const CUSTOM =
  '<filterColumn colId="1"><customFilters><customFilter operator="equal" val="p*"/>' +
  '</customFilters></filterColumn>';

const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers.splice(0)) v.destroy();
});

async function open(o: Options = {}, at = { row: 1, col: 1 }) {
  const { viewer, input } = await mountConnected(viewers, saveXlsx(items(o)));
  viewer.select(at);
  return { viewer, input };
}
/** Filter by `pear`, save, and open the saved file in a new editor. */
async function reopened(): Promise<XlsxEditorInstance> {
  const { viewer } = await open();
  const dialog = dialogOf(viewer);
  dialog.checkAll(false);
  dialog.check('pear', true);
  dialog.apply();
  const next = await mountConnected(viewers, viewer.save()!);
  next.viewer.select({ row: 1, col: 1 });
  return next.viewer;
}
const store = (viewer: XlsxEditorInstance) => editingOf(viewer)!.target!.store;
const pkg = (viewer: XlsxEditorInstance) => store(viewer).package;
const state = (viewer: XlsxEditorInstance) =>
  toolbarCommandState(viewer.snapshot(), 'table.filter');
const strip = (viewer: XlsxEditorInstance) => {
  const view = statusView(statusSlice(viewer.snapshot()), false, englishText);
  if (view.kind !== 'strip') throw new Error(view.kind);
  return view.notices.find((n) => n.id === 'filter')!;
};

/** Open the dialog with a listener, as an adapter does. */
function dialogOf(viewer: XlsxEditorInstance): TableDialog {
  const dialog = openTableDialog(viewer);
  if (!dialog) throw new Error('the dialog did not open');
  dialog.subscribe(() => undefined);
  return dialog;
}
/** What the live region of the grid says now. */
const said = (viewer: XlsxEditorInstance) =>
  editorHostElement(viewer)!.querySelector('.xlsx-live')!.textContent;
const view = (dialog: TableDialog) => dialog.view(englishText, NUMBERS);
const choices = (dialog: TableDialog) =>
  view(dialog).choices.map((x) => `${x.checked ? '+' : '-'}${x.label}`);

describe('the filter notice', () => {
  test('a filter from the file shows in the status strip and on the button', async () => {
    const { viewer } = await open({ filter: PEAR });
    expect(viewer.snapshot().filterNotice).toMatchObject({
      table: 'Items',
      tables: 1,
      worksheet: false,
      hiddenTables: 0,
    });
    expect(strip(viewer)).toMatchObject({
      on: true,
      text: 'The table Items has an active filter, so some records can be hidden.',
    });
    expect(state(viewer)).toMatchObject({ enabled: true, active: true });
    // The notice is for the sheet, also when the active cell is outside the table.
    viewer.select({ row: 20, col: 8 });
    expect(strip(viewer).on).toBe(true);
    expect(state(viewer)).toMatchObject({ enabled: false, active: false });
    expect(state(viewer).disabledReason?.key).toBe('disabledReason.tableNone');
  });

  test('a criterion that the editor cannot evaluate, and a worksheet filter, show too', async () => {
    const { viewer } = await open({ filter: CUSTOM, side: PEAR.replace('colId="1"', 'colId="0"') });
    expect(viewer.snapshot().filterNotice).toMatchObject({
      table: 'Items',
      tables: 2,
      worksheet: false,
    });
    const notice = {
      table: '',
      tables: 0,
      worksheet: true,
      hiddenTable: '',
      hiddenTables: 0,
      hiddenWorksheet: false,
    };
    expect(filterNoticeText(notice, englishText).text).toBe(
      'This sheet has an active worksheet filter, so some rows can be hidden.'
    );
  });

  test('a filter with no criterion and no hidden record shows no notice', async () => {
    const { viewer } = await open({
      filter: '<filterColumn colId="1" hiddenButton="1"/>',
      sheetXml: SHOWN,
    });
    expect(viewer.snapshot().filterNotice).toBeNull();
    expect(strip(viewer)).toMatchObject({ on: false, text: '' });
    expect(state(viewer)).toMatchObject({ enabled: true, active: false });
  });

  test('hidden records show a notice of their own without a criterion', async () => {
    const { viewer } = await open({ side: '' });
    expect(viewer.snapshot().filterNotice).toMatchObject({ tables: 0, hiddenTables: 2 });
    expect(strip(viewer)).toMatchObject({
      on: true,
      text:
        'The table Items has hidden records and no active filter. 1 other table also has hidden ' +
        'records and no active filter.',
      brief: 'A table has hidden records.',
    });
    expect(state(viewer)).toMatchObject({ enabled: true, active: false });
  });

  test('a snapshot reads no record of a table', async () => {
    const work = tableEditWorkTestRecorder();
    const { viewer } = await open({ filter: PEAR, extraRows: 500 });
    work.reset();
    for (let r = 1; r < 20; r++) {
      viewer.select({ row: r, col: 1 });
      expect(viewer.snapshot().activeTable?.filtered).toBe(true);
    }
    expect(Object.values(work.snapshot()).filter((n) => n !== 0)).toEqual([]);
  });
});

describe('the value list', () => {
  test('lists the distinct texts and the blank choice, with counts and the stored checks', async () => {
    const { viewer } = await open({ filter: PEAR });
    const shown = view(dialogOf(viewer));
    expect(shown.title).toBe('Sort and filter Items');
    expect(shown.columns.map((x) => x.label)).toEqual(['Id', 'Name (filtered)', 'Qty']);
    expect(shown.all).toBe('mixed');
    const list = shown.choices.map((x) => [x.label, x.count, x.checked]);
    expect(list).toHaveLength(5);
    expect(list).toContainEqual(['(Blank)', '1 record', false]);
    expect(list).toContainEqual(['pear', '1 record', true]);
    // The file hides one of the two records, and a filter does not show it.
    expect(list).toContainEqual(['Apple', '1 of 2 records can show', false]);
    expect(shown.choices.every((x) => !x.locked)).toBe(true);
    expect(shown.filterNote).toStartWith('Some records cannot show with a filter of this column.');
    expect(shown.paging).toBeNull();
  });

  test('shows the list in pages, and a check stays when the page changes', async () => {
    const rows = Array.from({ length: 119 }, (_, i) =>
      row(i + 8, [c(`B${i + 8}`, `item ${String(i).padStart(3, '0')}`)])
    ).join('');
    const { viewer } = await open({ extraRows: 119, afterRows: rows });
    const dialog = dialogOf(viewer);
    // The blank choice shows on each page: it is not one of the texts.
    expect(view(dialog).choices).toHaveLength(51);
    expect(view(dialog).paging).toEqual({
      text: 'Values 1 to 50 of 123',
      previous: false,
      next: true,
    });
    dialog.movePage(-1);
    expect(view(dialog).paging?.text).toBe('Values 1 to 50 of 123');
    dialog.checkAll(false);
    dialog.movePage(1);
    const picked = view(dialog).choices[1]!.text!;
    dialog.check(picked, true);
    // A check on one page counts on every page, and a sort that moves nothing keeps the page.
    dialog.movePage(-1);
    expect(view(dialog)).toMatchObject({ all: 'mixed', allNext: true });
    dialog.movePage(1);
    dialog.movePage(1);
    dialog.movePage(1);
    expect(view(dialog).paging).toEqual({
      text: 'Values 101 to 123 of 123',
      previous: true,
      next: false,
    });
    dialog.apply();
    expect(dialog.state().closed).toBe('applied');
    expect(filterXml(pkg(viewer))).toContain(`<filters><filter val="${picked}"/></filters>`);
  });

  test('file text shows on one line, and a text of spaces has quotation marks', async () => {
    const { viewer } = await open({
      name: (r) => (r === 2 ? c('B2', '  ') : r === 3 ? c('B3', 'a\nb<img src=x>') : undefined),
    });
    const labels = view(dialogOf(viewer)).choices.map((x) => x.label);
    expect(labels.some((l) => l.startsWith('“') && l.endsWith('”'))).toBe(true);
    expect(labels.every((l) => !l.includes('\n'))).toBe(true);
    expect(labels.some((l) => l.includes('<img src=x>'))).toBe(true);
  });
});

describe('filter actions', () => {
  test('apply writes the checked values in one undo step, and leaves the hidden records', async () => {
    const { viewer } = await open({}, { row: 5, col: 1 });
    const dialog = dialogOf(viewer);
    expect(view(dialog).all).toBe('checked');
    dialog.checkAll(false);
    dialog.apply();
    expect(view(dialog).error).toBe('Select at least one value.');
    expect(viewer.snapshot().canUndo).toBe(false);
    dialog.check('pear', true);
    expect(view(dialog).error).toBeNull();
    dialog.apply();
    expect(dialog.state().closed).toBe('applied');
    expect(hidden(pkg(viewer))).toEqual([3, 4, 5, 6, 7]);
    // The active cell was in row 6, which the filter hid: it moves to the header cell.
    expect(viewer.snapshot().selection?.active).toEqual({ row: 0, col: 1 });
    expect(strip(viewer).on).toBe(true);
    expect(viewer.undo().ok).toBe(true);
    expect(hidden(pkg(viewer))).toEqual([4]);
    expect(viewer.snapshot().filterNotice).toMatchObject({ tables: 0, hiddenTable: 'Items' });
    expect(viewer.redo().ok).toBe(true);
    expect(hidden(pkg(viewer))).toEqual([3, 4, 5, 6, 7]);
  });

  test('the blank choice is a choice of its own', async () => {
    const { viewer } = await open();
    const dialog = dialogOf(viewer);
    dialog.checkAll(false);
    dialog.check(null, true);
    dialog.apply();
    expect(filterXml(pkg(viewer))).toContain('<filters blank="1"/>');
    expect(hidden(pkg(viewer))).toEqual([2, 3, 4, 5, 7]);
  });

  test('apply with no change writes nothing', async () => {
    const { viewer } = await open({ filter: PEAR });
    const dialog = dialogOf(viewer);
    dialog.apply();
    expect(dialog.state().closed).toBe('applied');
    expect(viewer.snapshot().canUndo).toBe(false);
  });

  test('clear shows the filtered records, and says that a row hidden at open stays', async () => {
    const { viewer } = await open();
    const first = dialogOf(viewer);
    // The record in row 4 is `apple`: it matches the filter, so the filter does not explain it.
    first.checkAll(false);
    first.check('apple', true);
    first.apply();
    const dialog = dialogOf(viewer);
    expect(view(dialog).hiddenNote).toStartWith('1 record was hidden when the workbook opened.');
    expect(view(dialog)).toMatchObject({ canClearColumn: true, canClearAll: true });
    dialog.clear(true);
    expect(hidden(pkg(viewer))).toEqual([4]);
    expect(filterXml(pkg(viewer))).toBe('<autoFilter ref="A1:C7"/>');
    // The dialog stays open, because the clear did not show every record.
    expect(dialog.state().closed).toBeNull();
    expect(view(dialog).status).toBe('The filter is cleared. Some records stay hidden.');
    expect(view(dialog)).toMatchObject({ canClearAll: false, all: 'checked', confirm: null });
    // The clear action is gone from the dialog, so the column list takes the focus.
    expect(dialog.state().focus).toBe('column');
    // The sheet still says that records are hidden.
    expect(strip(viewer).text).toBe('The table Items has hidden records and no active filter.');
  });

  test('after a save and a reopen, the filtered records are hidden records of the file', async () => {
    const viewer = await reopened();
    const dialog = dialogOf(viewer);
    expect(view(dialog).hiddenNote).toStartWith('5 records were hidden when the workbook opened.');
    dialog.clear(false);
    // The rows fail the filter, so the user reads first that the clear does not show them.
    expect(viewer.snapshot().canUndo).toBe(false);
    expect(dialog.state().focus).toBe('confirm');
    expect(view(dialog)).toMatchObject({ canApply: false });
    expect(view(dialog).confirm).toEqual({
      title: 'Clear the filter?',
      lines: [
        '5 records were hidden when the workbook opened. Hidden rows: 3–7.',
        'The file does not say if a filter or a person hid them.',
        'If you show hidden records, every hidden row of this table shows, and all filters of the ' +
          'table are cleared. The editor cannot select only some of the rows. You can undo this ' +
          'change.',
        'If you clear only the filter, these records stay hidden.',
      ],
      show: 'Show all hidden records',
      clear: 'Clear only the filter',
      sort: null,
      back: 'Go back',
    });
    dialog.answer('clear');
    // The file does not say why a row is hidden, so the editor does not show one by itself.
    expect(hidden(pkg(viewer))).toEqual([3, 4, 5, 6, 7]);
    expect(view(dialog).status).toBe('The filter is cleared. Some records stay hidden.');
    expect(strip(viewer).on).toBe(true);
    dialog.askToShow();
    expect(view(dialog).confirm).toMatchObject({ title: 'Show hidden records?', clear: null });
    dialog.answer('show');
    expect(hidden(pkg(viewer))).toEqual([]);
    expect(view(dialog)).toMatchObject({ confirm: null, showHidden: null, hiddenNote: null });
    // The filter was gone before this answer, so the result names no clear.
    expect(view(dialog).status).toBe('Every record shows.');
    expect(strip(viewer).on).toBe(false);
    // The dialog stays open, so the user can filter again, now by every value.
    dialog.checkAll(false);
    dialog.check('plum', true);
    dialog.apply();
    expect(hidden(pkg(viewer))).toEqual([2, 3, 4, 5, 6]);
    expect(viewer.undo().ok && viewer.undo().ok && viewer.undo().ok).toBe(true);
    expect(hidden(pkg(viewer))).toEqual([3, 4, 5, 6, 7]);
    expect(filterXml(pkg(viewer))).toContain('<filter val="pear"/>');
  });

  test('on a saved filter, a value that can show no record is locked', async () => {
    const viewer = await reopened();
    const dialog = dialogOf(viewer);
    const plum = () => view(dialog).choices.find((x) => x.label === 'plum');
    expect(plum()).toEqual({
      text: 'plum',
      label: 'plum',
      count: '0 of 1 record can show',
      checked: false,
      locked: true,
    });
    dialog.check('plum', true);
    expect(plum()?.checked).toBe(false);
    // `pear` is the only choice that can show a record, and it is the stored filter. The box for
    // every value also counts and changes the locked choices.
    expect(view(dialog)).toMatchObject({ all: 'mixed', allNext: true, allLocked: false });
    dialog.checkAll(true);
    expect(plum()).toMatchObject({ checked: true, locked: true });
    expect(view(dialog)).toMatchObject({ all: 'checked', allNext: false });
    // Every value is selected, so the filter goes. The file hides the records, so a question comes.
    dialog.apply();
    expect(view(dialog).confirm?.title).toBe('Clear the filter?');
    dialog.answer('back');
    expect(view(dialog).all).toBe('checked');
    dialog.checkAll(false);
    dialog.apply();
    expect(view(dialog).error).toBe('Select at least one value.');
    dialog.check('pear', true);
    dialog.apply();
    expect(dialog.state().closed).toBe('applied');
    expect(viewer.snapshot().canUndo).toBe(false);
  });

  test('an apply that would show no record changes nothing and stays open', async () => {
    const viewer = await reopened();
    const dialog = dialogOf(viewer);
    dialog.clear(true);
    dialog.answer('clear');
    // Every choice is checked now, also those whose records stay hidden.
    dialog.check('pear', false);
    const { revision } = store(viewer);
    dialog.apply();
    expect(store(viewer).revision).toBe(revision);
    expect(dialog.state().closed).toBeNull();
    expect(view(dialog).error).toStartWith('The filter was not changed: it would show no record.');
  });

  test('the question says when the filter does not explain a hidden record, and goes back', async () => {
    const { viewer } = await open();
    const first = dialogOf(viewer);
    first.checkAll(false);
    first.check('apple', true);
    first.apply();
    const dialog = dialogOf(viewer);
    dialog.askToShow();
    expect(view(dialog).confirm?.lines).toContain(
      '1 hidden record matches the active filter. The filter does not explain why it is hidden.'
    );
    expect(view(dialog).confirm?.lines).toContain(
      'The file does not say if a filter or a person hid it.'
    );
    dialog.answer('back');
    expect(view(dialog).confirm).toBeNull();
    expect(dialog.state().focus).toBe('column');
    expect(hidden(pkg(viewer))).toEqual([2, 4, 5, 6, 7]);
  });

  // `x:row/@ht` (`CT_Row`, ECMA-376 Part 1, 18.3.1.73): no action of the dialog changes a height.
  test('a record with a row height of 0 is named, and no answer says that it shows', async () => {
    const { viewer } = await open({ sheetXml: FLAT });
    const dialog = dialogOf(viewer);
    expect(view(dialog).hiddenNote).toContain(FLAT_NOTE);
    dialog.askToShow();
    expect(view(dialog).confirm?.lines).toEqual([
      '1 record was hidden when the workbook opened. Hidden row: 4.',
      expect.any(String),
      expect.any(String),
      '1 record has a row height of 0. This dialog cannot show it.',
    ]);
    dialog.answer('show');
    expect(hidden(pkg(viewer))).toEqual([]);
    expect(said(viewer)).toBe(
      'Showed the hidden rows of the table. 1 record has a row height of 0 and still does not show.'
    );
    expect(view(dialog)).toMatchObject({
      status: 'Every hidden row shows, except a row with a height of 0.',
      hiddenNote: FLAT_NOTE,
      showHidden: null,
    });
    // With a height, the record shows, and the open dialog follows the change.
    expect(viewer.setRowHeight(2, 2, 15).ok).toBe(true);
    expect(view(dialog).hiddenNote).toBeNull();
    expect(viewer.undo().ok).toBe(true);
    expect(view(dialog).hiddenNote).toBe(FLAT_NOTE);
  });

  test('a filter that only a record with no height matches is refused', async () => {
    const { viewer } = await open({ sheetXml: (xml) => FLAT(SHOWN(xml)), name: UNIQUE });
    const dialog = dialogOf(viewer);
    const flour = view(dialog).choices.find((x) => x.label === 'Flour');
    expect(flour).toMatchObject({ count: '0 of 1 record can show', checked: true, locked: true });
    expect(view(dialog).filterNote).toContain('they have a row height of 0');
    // Clear every value, then try the value of the record with no height.
    dialog.checkAll(false);
    dialog.check('Flour', true);
    dialog.apply();
    expect(view(dialog).error).toBe('Select at least one value.');
    // With the other values cleared one by one, the value stays selected but can show nothing.
    dialog.checkAll(true);
    for (const text of ['pear', 'apple', 'Fig', 'plum', null]) dialog.check(text, false);
    dialog.apply();
    expect(view(dialog).error).toStartWith('The filter was not changed: it would show no record.');
    expect(dialog.state().closed).toBeNull();
    expect(viewer.snapshot().canUndo).toBe(false);
  });

  test('a filter from the file and one of the session count a record with no height', async () => {
    const { viewer } = await open({ sheetXml: FLAT });
    const first = dialogOf(viewer);
    first.checkAll(false);
    first.check('pear', true);
    first.check('plum', true);
    first.apply();
    // Rows 3 to 6 do not show. Row 3 fails the filter and has no height: it counts once.
    expect(said(viewer)).toBe('Applied the table filter. 4 of 6 records do not show.');
    const next = await mountConnected(viewers, viewer.save()!);
    next.viewer.select({ row: 1, col: 1 });
    const dialog = dialogOf(next.viewer);
    dialog.clear(true);
    expect(view(dialog).confirm?.lines).toContain(
      '1 record has a row height of 0. This dialog cannot show it.'
    );
    dialog.answer('show');
    expect(hidden(pkg(next.viewer))).toEqual([]);
    expect(view(dialog).status).toContain('except a row with a height of 0');
    dialog.checkAll(false);
    dialog.check('pear', true);
    dialog.apply();
    const again = dialogOf(next.viewer);
    again.clear(true);
    // The clear shows every row that the filter hid. The record with no height still counts.
    expect(hidden(pkg(next.viewer))).toEqual([]);
    expect(said(next.viewer)).toBe('Cleared the table filter. 1 of 6 records does not show.');
  });

  test('blank records with no stored row are counted when the default height is 0', async () => {
    const { viewer } = await open({
      extraRows: 3,
      sheetXml: (xml) =>
        SHOWN(xml)
          .replace(/<sheetFormatPr[^>]*\/>/, '')
          .replace(
            '<sheetData>',
            '<sheetFormatPr defaultRowHeight="0" customHeight="1"/><sheetData>'
          )
          .replace(/<row r=/g, '<row ht="15" customHeight="1" r='),
    });
    const dialog = dialogOf(viewer);
    expect(view(dialog).hiddenNote).toBe(
      '3 blank records use the default row height of this sheet, which is 0. They do not show.'
    );
    // One of the four blank names has a stored row with a height.
    expect(view(dialog).choices[0]?.count).toBe('1 of 4 records can show');
  });

  test('a hidden row in an outline group stays, with the reason', async () => {
    const { viewer } = await open({
      sheetXml: (xml) => xml.replace(' hidden="1"', ' hidden="1" outlineLevel="1"'),
    });
    const dialog = dialogOf(viewer);
    dialog.askToShow();
    dialog.answer('show');
    expect(hidden(pkg(viewer))).toEqual([4]);
    expect(view(dialog).confirm).not.toBeNull();
    expect(view(dialog).error).toBe(
      'The hidden records were not shown: the outline group at Data!4:4 holds a hidden row, and ' +
        'the editor cannot open or close an outline group.'
    );
  });

  test('a long list of hidden rows is cut, with the count of the other rows', async () => {
    const rows = Array.from({ length: 40 }, (_, i) =>
      row(i + 8, [c(`B${i + 8}`, 'fig')], i % 2 ? 'hidden="1"' : '')
    ).join('');
    const { viewer } = await open({ extraRows: 40, afterRows: rows });
    const dialog = dialogOf(viewer);
    dialog.askToShow();
    expect(view(dialog).confirm?.lines[0]).toBe(
      '21 records were hidden when the workbook opened. Hidden rows: 4, 9, 11, 13, 15, 17, 19, 21, ' +
        'and 13 more rows.'
    );
  });

  test('the counts leave out the records that another column filter hides', async () => {
    const { viewer } = await open({ textQty: true, sheetXml: SHOWN }, { row: 1, col: 2 });
    const first = dialogOf(viewer);
    first.checkAll(false);
    first.check('even', true);
    first.apply();
    viewer.select({ row: 1, col: 1 });
    const dialog = dialogOf(viewer);
    const list = view(dialog).choices.map((x) => [x.label, x.count, x.locked]);
    expect(list).toContainEqual(['plum', '1 record', false]);
    expect(list).toContainEqual(['pear', '0 of 1 record can show', true]);
    expect(view(dialog).columns.map((x) => x.label)).toEqual(['Id', 'Name', 'Qty (filtered)']);
  });

  test('reapply checks changed records again', async () => {
    const { viewer } = await open({ filter: PEAR });
    // Row 2 is `pear`. A new value does not hide it until the filter runs again.
    viewer.select({ row: 1, col: 1 });
    expect(viewer.enterValue('fig').ok).toBe(true);
    expect(hidden(pkg(viewer))).not.toContain(2);
    const dialog = dialogOf(viewer);
    expect(view(dialog).canReapply).toBe(true);
    dialog.reapply();
    expect(hidden(pkg(viewer))).toContain(2);
  });

  test('a stored filter that does not evaluate: a note, no reapply, and a clear', async () => {
    const { viewer } = await open({ filter: CUSTOM });
    const dialog = dialogOf(viewer);
    expect(view(dialog)).toMatchObject({ canReapply: false, canClearAll: true, canApply: true });
    expect(view(dialog).filterNote).toStartWith('The editor cannot evaluate the stored filter');
    // Which values that filter shows is not known, so none looks selected, and an apply keeps it.
    expect(view(dialog)).toMatchObject({ all: 'unchecked', allNext: true });
    dialog.apply();
    expect(view(dialog).error).toBe('Select at least one value.');
    expect(viewer.snapshot().canUndo).toBe(false);
    dialog.setColumn(1);
    expect(view(dialog).canApply).toBe(false);
  });
});

describe('sort', () => {
  test('sorts all records by the column, both ways, in one undo step each', async () => {
    const { viewer } = await open({ sheetXml: (xml) => xml.replace(' hidden="1"', '') });
    const ids = () => {
      const { active } = viewer.snapshot().selection!;
      const out = RECORDS.map((_, i) => {
        viewer.select({ row: i + 1, col: 0 });
        return viewer.snapshot().activeCell?.content;
      });
      viewer.select(active);
      return out.join('');
    };
    expect(ids()).toBe('123456');
    dialogOf(viewer).sort(false);
    // Text in ascending order without case, equal texts in their order, and a blank last.
    expect(ids()).toBe('234165');
    dialogOf(viewer).sort(true);
    expect(ids()).toBe('614235');
    expect(viewer.undo().ok).toBe(true);
    expect(ids()).toBe('234165');
    expect(viewer.undo().ok).toBe(true);
    expect(ids()).toBe('123456');
    expect(viewer.redo().ok).toBe(true);
    expect(viewer.snapshot().selection?.active).toEqual({ row: 0, col: 1 });
  });

  test('a sort that moves no record says so, and the table keeps the sort order', async () => {
    const { viewer } = await open({ sheetXml: SHOWN }, { row: 1, col: 0 });
    const dialog = dialogOf(viewer);
    dialog.sort(false);
    expect(dialog.state()).toMatchObject({ closed: null, noticeCount: 1 });
    expect(view(dialog).status).toBe(
      'The records are already in ascending order by Id. The table now stores this sort order. ' +
        'No record moved.'
    );
    expect(viewer.snapshot().canUndo).toBe(true);
    const { revision } = store(viewer);
    dialog.sort(false);
    expect(store(viewer).revision).toBe(revision);
    expect(view(dialog).status).toEndWith('The sort did not change the workbook.');
    // The dialog read the new revision, so its next action is not stale.
    dialog.sort(true);
    expect(dialog.state().closed).toBe('applied');
  });

  test('a record with a row height of 0 is named before the sort, and moves with its height', async () => {
    const { viewer } = await open({ sheetXml: (xml) => FLAT(SHOWN(xml)) });
    const dialog = dialogOf(viewer);
    expect(view(dialog).hiddenNote).toBe(FLAT_NOTE);
    dialog.sort(true);
    expect(dialog.state().closed).toBe('applied');
    // plum, pear, Fig, Apple: the record is in row 5 now.
    expect(view(dialogOf(viewer)).hiddenNote).toContain('Row: 5.');
    expect(viewer.undo().ok).toBe(true);
    expect(view(dialogOf(viewer)).hiddenNote).toBe(FLAT_NOTE);
  });

  test('a record that the file hides moves with its hidden row', async () => {
    const { viewer } = await open();
    expect(hidden(pkg(viewer))).toEqual([4]);
    const dialog = dialogOf(viewer);
    dialog.sort(false);
    expect(dialog.state().closed).toBe('applied');
    expect(hidden(pkg(viewer))).toEqual([3]);
  });

  test('an active filter of any column turns the sort off with the reason', async () => {
    const { viewer } = await open({ filter: PEAR });
    const dialog = dialogOf(viewer);
    for (const { id } of view(dialog).columns) {
      dialog.setColumn(id);
      expect(view(dialog).sortReason).toBe(
        'Clear all filters, sort, then filter again. The editor does not sort records while a ' +
          'filter is active.'
      );
      dialog.sort(false);
      dialog.sort(true);
    }
    expect(view(dialog).error).toBeNull();
    expect(viewer.snapshot()).toMatchObject({ canUndo: false, refusal: null });
    dialog.clear(true);
    dialog.answer('clear');
    expect(view(dialog).sortReason).toBeNull();
    dialog.sort(false);
    expect(dialog.state().closed).toBe('applied');
  });
});

describe('refusals', () => {
  test('a run of the slot with no dialog is refused and changes nothing', async () => {
    const { viewer } = await open();
    expect(runToolbarCommand(viewer, 'table.filter').ok).toBe(false);
    expect(viewer.snapshot().canUndo).toBe(false);
  });

  test('a column of numbers can be sorted, but not filtered', async () => {
    const { viewer } = await open({}, { row: 1, col: 2 });
    const shown = view(dialogOf(viewer));
    expect(shown.filterReason).toStartWith(
      'This column cannot be filtered. Cell Data!C2 holds a number'
    );
    expect(shown).toMatchObject({ sortReason: null, canApply: false });
  });

  test('a column with a formula is not sorted and not filtered', async () => {
    const { viewer } = await open({
      name: (r) =>
        r === 3 ? '<c r="B3" t="str"><f>"Ap"&amp;"ple"</f><v>Apple</v></c>' : undefined,
    });
    const shown = view(dialogOf(viewer));
    expect(shown.sortReason).toContain('Cell Data!B3');
    expect(shown.filterReason).toContain('Cell Data!B3');
    expect(shown.canApply).toBe(false);
  });

  test('a protected sheet and view mode disable the slot, and the dialog does not open', async () => {
    const locked = await open({ protection: PROTECTED });
    expect(state(locked.viewer).disabledReason?.key).toBe('disabledReason.tableLocked');
    expect(openTableDialog(locked.viewer)).toBeNull();
    const { viewer } = await open();
    viewer.setMode('view');
    expect(state(viewer).enabled).toBe(false);
    expect(openTableDialog(viewer)).toBeNull();
  });

  test('a connected workbook disables the slot', async () => {
    const { viewer } = await open({ filter: PEAR });
    const connected = connectEditor(viewer, {
      transport: { send: () => undefined },
      scheduler: new ManualScheduler(),
    });
    if (!connected.ok) throw new Error(connected.code);
    expect(state(viewer).disabledReason?.key).toBe('disabledReason.tableConnected');
    expect(openTableDialog(viewer)).toBeNull();
    // The notice still says that a filter is active.
    expect(strip(viewer).on).toBe(true);
    connected.connection.disconnect();
  });

  test('a change by others drops the checks, reads the list again, and says so', async () => {
    const { viewer } = await open();
    const dialog = dialogOf(viewer);
    dialog.checkAll(false);
    dialog.check('pear', true);
    viewer.select({ row: 1, col: 1 });
    expect(viewer.clearValues().ok).toBe(true);
    expect(view(dialog).status).toStartWith('The workbook changed.');
    expect(choices(dialog)).not.toContain('+pear');
    expect(view(dialog).all).toBe('checked');
    expect(viewer.snapshot().filterNotice?.tables).toBe(0);
  });

  test('an action on an old revision is refused and changes nothing', async () => {
    const { viewer } = await open();
    // With no listener, the dialog does not see the change: only the revision check can stop it.
    const dialog = openTableDialog(viewer)!;
    dialog.checkAll(false);
    dialog.check('pear', true);
    expect(viewer.clearValues().ok).toBe(true);
    const before = store(viewer).revision;
    dialog.apply();
    expect(store(viewer).revision).toBe(before);
    expect(dialog.state().closed).toBeNull();
    expect(view(dialog).error).toBeTruthy();
  });

  test('the dialog closes when the active cell leaves the table', async () => {
    const { viewer } = await open();
    const dialog = dialogOf(viewer);
    viewer.select({ row: 20, col: 8 });
    expect(dialog.state().closed).toBe('lost');
  });
});
