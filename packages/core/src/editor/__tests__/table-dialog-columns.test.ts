// Filters of two columns in the table dialog (change `workbook-table-editing`): the values that the
// user selects stay the filter of their column when another column filter goes. The list is the
// payments of `store/__tests__/worksheet-filter-helpers.ts`, as a worksheet filter
// (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2) and as a table. The invoice
// `INV-1004` has two payments. "If a column in the AutoFilter range has no criteria specified,
// then there is no corresponding filterColumn" (`CT_FilterColumn`, 18.3.2.7): so a selection that
// writes no criterion is lost. All data is made up.

import { afterEach, describe, expect, test } from 'bun:test';
import { c } from '../../../../../scripts/fixtures/builder.ts';
import {
  BANK,
  INVOICE,
  PAYMENT,
  bank,
  type BankOptions,
} from '../../store/__tests__/worksheet-filter-helpers.ts';
import { saveXlsx } from '../../store/package-write/save.ts';
import { xmlPartOf } from '../../store/package/package.ts';
import { attr, child } from '../../store/package/query.ts';
import { tableTree } from '../../store/table-edit/table-package.ts';
import { sheetIndex } from '../../store/workbook/sheet-index.ts';
import { sheetTables } from '../../store/workbook/table-index.ts';
import type { XlsxEditorInstance } from '../index.ts';
import { editingOf } from '../cell-editing.ts';
import { englishText } from '../english.ts';
import { editorHostElement } from '../host-realm.ts';
import { openTableDialog, type TableDialog } from '../table-dialog.ts';
import { mountConnected } from './connected-mount.ts';

const viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers.splice(0)) v.destroy();
});

const TWO = { C5: c('C5', 'INV-1004') };
/** A criterion of the file that shows `values` (`CT_Filters`, 18.3.2.8). */
const named = (colId: number, ...values: string[]) =>
  `<filterColumn colId="${colId}"><filters>` +
  values.map((v) => `<filter val="${v}"/>`).join('') +
  '</filters></filterColumn>';
const view = (dialog: TableDialog) => dialog.view(englishText, { decimal: '.', group: ',' });
const store = (viewer: XlsxEditorInstance) => editingOf(viewer)!.target!.store;
const said = (viewer: XlsxEditorInstance) =>
  editorHostElement(viewer)!.querySelector('.xlsx-live')!.textContent;
const hidden = (viewer: XlsxEditorInstance) =>
  [...sheetIndex(xmlPartOf(store(viewer).package, BANK)!).rows]
    .filter(([, el]) => attr(el, 'hidden') === '1')
    .map(([r]) => r + 1);

async function mount(bytes: Uint8Array): Promise<XlsxEditorInstance> {
  const { viewer } = await mountConnected(viewers, bytes);
  viewer.select({ row: 2, col: INVOICE });
  return viewer;
}

describe.each([
  { kind: 'worksheet', asTable: false },
  { kind: 'table', asTable: true },
] as const)('two column filters of a $kind list', ({ kind, asTable }) => {
  const open = (o: BankOptions = {}) => mount(saveXlsx(bank({ asTable, cells: TWO, ...o })));
  /** The dialog on the column at the zero-based `at`. A table names its columns from 1. */
  function dialogAt(viewer: XlsxEditorInstance, at: number): TableDialog {
    const dialog = openTableDialog(viewer)!;
    dialog.subscribe(() => undefined);
    dialog.setColumn(view(dialog).columns[at]!.id);
    return dialog;
  }
  /** Clear every value of the column, select `values` (`null` for the blank choice), and apply. */
  function only(viewer: XlsxEditorInstance, at: number, ...values: (string | null)[]) {
    const dialog = dialogAt(viewer, at);
    dialog.checkAll(false);
    for (const value of values) dialog.check(value, true);
    dialog.apply();
    expect(dialog.state().closed).toBe('applied');
  }
  /** The texts of each criterion by its column, with `null` for the blank flag. */
  function criteria(viewer: XlsxEditorInstance): Record<number, (string | null)[]> {
    const { package: pkg } = store(viewer);
    const read = asTable
      ? tableTree(pkg, sheetTables(pkg, BANK).tables[0]!.partName)
      : xmlPartOf(pkg, BANK)!;
    if (!('root' in read)) throw new Error(read.detail);
    const el = child(read.root, 'x:autoFilter')!;
    const out: Record<number, (string | null)[]> = {};
    for (const column of el.children) {
      if (column.type !== 'element' || column.local !== 'filterColumn') continue;
      const [filters] = column.children;
      if (filters?.type !== 'element') continue;
      out[Number(attr(column, 'colId'))] = [
        ...(attr(filters, 'blank') === '1' ? [null] : []),
        ...filters.children.map((f) => (f.type === 'element' ? attr(f, 'val')! : '')),
      ];
    }
    return out;
  }
  const clear = (viewer: XlsxEditorInstance, at: number) => dialogAt(viewer, at).clear(false);

  test('a selection stays when it holds the only value that can show', async () => {
    const viewer = await open();
    only(viewer, INVOICE, 'INV-1003');
    only(viewer, PAYMENT, 'PAY-311');
    // The rows are the same, and the live region still gives the result.
    expect(hidden(viewer)).toEqual([2, 4, 5]);
    expect(said(viewer)).toBe(`Applied the ${kind} filter. 3 of 4 records do not show.`);
    clear(viewer, INVOICE);
    expect(criteria(viewer)).toEqual({ [PAYMENT]: ['PAY-311'] });
    expect(hidden(viewer)).toEqual([2, 4, 5]);
    const saved = await mount(viewer.save()!);
    expect(criteria(saved)).toEqual({ [PAYMENT]: ['PAY-311'] });
    expect(hidden(saved)).toEqual([2, 4, 5]);
    // Each action is one undo step.
    viewer.undo();
    expect(criteria(viewer)).toEqual({ [PAYMENT]: ['PAY-311'], [INVOICE]: ['INV-1003'] });
    viewer.undo();
    expect(criteria(viewer)).toEqual({ [INVOICE]: ['INV-1003'] });
  });

  test('a selection stays when it holds both values that can show', async () => {
    const viewer = await open();
    only(viewer, INVOICE, 'INV-1004');
    only(viewer, PAYMENT, 'PAY-312', 'PAY-313');
    clear(viewer, INVOICE);
    expect(criteria(viewer)).toEqual({ [PAYMENT]: ['PAY-312', 'PAY-313'] });
    expect(hidden(viewer)).toEqual([2, 3]);
  });

  test('a narrower selection replaces the stored filter, and asks nothing', async () => {
    const viewer = await open({ rows: { 2: 'hidden="1"' } });
    only(viewer, PAYMENT, 'PAY-311', 'PAY-312');
    only(viewer, INVOICE, 'INV-1003');
    only(viewer, PAYMENT, 'PAY-311');
    expect(criteria(viewer)).toEqual({ [PAYMENT]: ['PAY-311'], [INVOICE]: ['INV-1003'] });
    clear(viewer, INVOICE);
    expect(dialogAt(viewer, PAYMENT).state().closed).toBeNull();
  });

  test('a wider selection leaves out the value that the stored filter leaves out', async () => {
    const viewer = await open();
    only(viewer, PAYMENT, 'PAY-311', 'PAY-312');
    only(viewer, INVOICE, 'INV-1004');
    const dialog = dialogAt(viewer, PAYMENT);
    expect(view(dialog).choices.map((x) => [x.label, x.checked, x.locked])).toEqual([
      ['PAY-310', false, true],
      ['PAY-311', true, true],
      ['PAY-312', true, false],
      ['PAY-313', false, false],
    ]);
    dialog.check('PAY-313', true);
    dialog.apply();
    clear(viewer, INVOICE);
    expect(criteria(viewer)).toEqual({ [PAYMENT]: ['PAY-311', 'PAY-312', 'PAY-313'] });
    expect(hidden(viewer)).toEqual([2]);
  });

  test('Select all removes the filter of its column only, and says what stays', async () => {
    const viewer = await open();
    only(viewer, PAYMENT, 'PAY-311', 'PAY-312');
    only(viewer, INVOICE, 'INV-1004');
    const dialog = dialogAt(viewer, PAYMENT);
    dialog.checkAll(view(dialog).allNext);
    dialog.apply();
    expect(criteria(viewer)).toEqual({ [INVOICE]: ['INV-1004'] });
    expect(said(viewer)).toBe(
      `Cleared the filter of the column Payment. Another column filter of the ${asTable ? 'table' : 'list'} ` +
        'is still active. 2 of 4 records do not show.'
    );
    clear(viewer, INVOICE);
    expect(said(viewer)).toBe(`Cleared the ${kind} filter. All 4 records show.`);
    expect(hidden(viewer)).toEqual([]);
  });

  test('a filter action that leaves every record shown says so', async () => {
    // Every payment is for one of these invoices, so the filter of the file hides no record.
    const viewer = await open({ filter: named(INVOICE, 'INV-1001', 'INV-1003', 'INV-1004') });
    only(viewer, PAYMENT, 'PAY-310');
    expect(said(viewer)).toBe(`Applied the ${kind} filter. 3 of 4 records do not show.`);
    clear(viewer, PAYMENT);
    expect(said(viewer)).toBe(
      `Cleared the filter of the column Payment. Another column filter of the ${asTable ? 'table' : 'list'} ` +
        'is still active. All 4 records show.'
    );
    dialogAt(viewer, INVOICE).reapply();
    expect(said(viewer)).toBe(`Applied the ${kind} filter. All 4 records show.`);
    dialogAt(viewer, INVOICE).clear(true);
    expect(said(viewer)).toBe(`Cleared the ${kind} filter. All 4 records show.`);
  });

  test('a clear of a list with one record names that record', async () => {
    const one = async (row = '') => {
      const filter = named(PAYMENT, 'PAY-310');
      const viewer = await open({ ref: 'A1:D2', filter, rows: { 2: row } });
      viewer.select({ row: 1, col: PAYMENT });
      dialogAt(viewer, PAYMENT).clear(true);
      expect(criteria(viewer)).toEqual({});
      return said(viewer);
    };
    expect(await one()).toBe(`Cleared the ${kind} filter. The only record shows.`);
    expect(await one('ht="0" customHeight="1"')).toBe(
      `Cleared the ${kind} filter. 1 of 1 record does not show.`
    );
  });

  test('a list with no record: a table says so, and a worksheet list has no dialog', async () => {
    const viewer = await open({ ref: 'A1:D1', filter: named(PAYMENT, 'PAY-310') });
    viewer.select({ row: 0, col: PAYMENT });
    if (asTable) {
      dialogAt(viewer, PAYMENT).clear(true);
      expect(criteria(viewer)).toEqual({});
      expect(said(viewer)).toBe('Cleared the table filter. There are no records.');
    } else {
      expect(viewer.snapshot().activeWorksheetFilter).toMatchObject({ verified: false });
      expect(openTableDialog(viewer)).toBeNull();
    }
  });

  test('with no other filter, every value selected again leaves no criterion', async () => {
    const viewer = await open();
    const all = ['PAY-310', 'PAY-311', 'PAY-312', 'PAY-313'];
    only(viewer, PAYMENT, ...all);
    expect(viewer.snapshot().canUndo).toBe(false);
    only(viewer, PAYMENT, 'PAY-311');
    only(viewer, PAYMENT, ...all);
    expect(criteria(viewer)).toEqual({});
    expect(hidden(viewer)).toEqual([]);
  });

  test('the blank choice stays out, or stays the only choice', async () => {
    const blank = { cells: { ...TWO, B4: '' } };
    const viewer = await open(blank);
    only(viewer, INVOICE, 'INV-1003');
    only(viewer, PAYMENT, 'PAY-311');
    clear(viewer, INVOICE);
    expect(criteria(viewer)).toEqual({ [PAYMENT]: ['PAY-311'] });
    expect(hidden(viewer)).toEqual([2, 4, 5]);
    const other = await open({ cells: { ...blank.cells, C5: c('C5', 'INV-1005') } });
    only(other, INVOICE, 'INV-1004');
    only(other, PAYMENT, null);
    clear(other, INVOICE);
    expect(criteria(other)).toEqual({ [PAYMENT]: [null] });
    expect(hidden(other)).toEqual([2, 3, 5]);
  });

  test('a value of a record that the file hides stays out when the user cleared it', async () => {
    const viewer = await open({ rows: { 3: 'hidden="1"' } });
    only(viewer, PAYMENT, 'PAY-310', 'PAY-312', 'PAY-313');
    expect(criteria(viewer)).toEqual({ [PAYMENT]: ['PAY-310', 'PAY-312', 'PAY-313'] });
    expect(hidden(viewer)).toEqual([3]);
  });

  test('a selection that shows no record with the other filter changes nothing', async () => {
    const viewer = await open();
    only(viewer, INVOICE, 'INV-1003');
    const { revision } = store(viewer);
    const dialog = dialogAt(viewer, PAYMENT);
    dialog.check('PAY-311', false);
    dialog.apply();
    expect(view(dialog).error).toStartWith('The filter was not changed: it would show no record.');
    dialog.checkAll(false);
    dialog.apply();
    expect(view(dialog).error).toBe('Select at least one value.');
    expect(dialog.state().closed).toBeNull();
    expect(store(viewer).revision).toBe(revision);
  });

  test('a clear that leaves hidden records names the filter that is still active', async () => {
    const viewer = await open({ rows: { 2: 'hidden="1"' } });
    only(viewer, PAYMENT, 'PAY-311', 'PAY-312');
    only(viewer, INVOICE, 'INV-1003');
    const dialog = dialogAt(viewer, PAYMENT);
    dialog.clear(false);
    dialog.answer('clear');
    expect(view(dialog).status).toBe(
      'The filter of this column is cleared. Another column filter is still active. Some records ' +
        'stay hidden.'
    );
    expect(criteria(viewer)).toEqual({ [INVOICE]: ['INV-1003'] });
  });

  test('a hidden record with no height is named, with what to do after it is not hidden', async () => {
    const viewer = await open({ rows: { 3: 'ht="0" customHeight="1"' } });
    only(viewer, PAYMENT, 'PAY-310');
    const dialog = dialogAt(viewer, PAYMENT);
    expect(view(dialog).hiddenNote).toBe(
      '3 of 4 records are hidden. 1 hidden record also has a row height of 0. Row: 3. It still ' +
        'does not show after you clear the filter or show the hidden records. After that, close ' +
        'this dialog and drag the bottom edge of its row heading down.'
    );
  });

  // A waste list: `Payment` holds the ingredient and `Invoice` the reason. Yeast has no reason.
  const [INGREDIENT, REASON] = [PAYMENT, INVOICE];
  const WASTE = {
    ...{ B2: c('B2', 'Butter'), C2: c('C2', 'Spillage') },
    ...{ B3: c('B3', 'Yeast'), C3: '' },
    ...{ B4: c('B4', 'Milk'), C4: c('C4', 'Spillage') },
    ...{ B5: c('B5', 'Butter'), C5: c('C5', 'Expired') },
  };
  const boxes = (dialog: TableDialog) =>
    view(dialog).choices.map((x) => `${x.label}${x.locked ? '!' : ''}${x.checked ? '+' : '-'}`);
  const pressAll = (dialog: TableDialog) => dialog.checkAll(view(dialog).allNext);

  const MIXED: { ingredient: string; before: string[] }[] = [
    { ingredient: 'Butter', before: ['(Blank)!-', 'Expired-', 'Spillage+'] },
    { ingredient: 'Milk', before: ['(Blank)!-', 'Expired!-', 'Spillage+'] },
  ];
  test.each(MIXED)('Select all with $ingredient selects each box', async (o) => {
    const viewer = await open({ cells: WASTE });
    only(viewer, REASON, 'Spillage');
    only(viewer, INGREDIENT, o.ingredient);
    const dialog = dialogAt(viewer, REASON);
    expect(boxes(dialog)).toEqual(o.before);
    expect(view(dialog).all).toBe('mixed');
    pressAll(dialog);
    expect(boxes(dialog)).toEqual(o.before.map((x) => x.replace('-', '+')));
    expect(view(dialog).all).toBe('checked');
    dialog.apply();
    expect(dialog.state().closed).toBe('applied');
    expect(criteria(viewer)).toEqual({ [INGREDIENT]: [o.ingredient] });
    expect(said(viewer)).toStartWith('Cleared the filter of the column Invoice.');
    const saved = await mount(viewer.save()!);
    expect(criteria(saved)).toEqual({ [INGREDIENT]: [o.ingredient] });
    clear(viewer, INGREDIENT);
    expect(criteria(viewer)).toEqual({});
    expect(hidden(viewer)).toEqual([]);
  });

  test('every value that can show, selected one by one, stays a filter without the blank', async () => {
    const viewer = await open({ cells: WASTE });
    only(viewer, REASON, 'Spillage');
    only(viewer, INGREDIENT, 'Butter');
    const dialog = dialogAt(viewer, REASON);
    dialog.check('Expired', true);
    expect(boxes(dialog)).toEqual(['(Blank)!-', 'Expired+', 'Spillage+']);
    expect(view(dialog).all).toBe('mixed');
    dialog.apply();
    clear(viewer, INGREDIENT);
    expect(criteria(viewer)).toEqual({ [REASON]: ['Expired', 'Spillage'] });
    expect(hidden(viewer)).toEqual([3]);
  });

  test('a value cleared after Select all leaves the blank selected, as the boxes say', async () => {
    const viewer = await open({ cells: WASTE });
    only(viewer, REASON, 'Spillage');
    only(viewer, INGREDIENT, 'Butter');
    const dialog = dialogAt(viewer, REASON);
    pressAll(dialog);
    dialog.check('Expired', false);
    expect(boxes(dialog)).toEqual(['(Blank)!+', 'Expired-', 'Spillage+']);
    dialog.apply();
    clear(viewer, INGREDIENT);
    expect(criteria(viewer)).toEqual({ [REASON]: [null, 'Spillage'] });
    expect(hidden(viewer)).toEqual([5]);
  });

  test.each(['Butter', 'Milk'])('with %s, equal boxes give an equal result', async (ingredient) => {
    const viewer = await open({ cells: WASTE });
    only(viewer, REASON, 'Spillage');
    only(viewer, INGREDIENT, ingredient);
    const results = new Map<string, Set<string>>();
    // Each order of up to three presses: 0 is the box for every value.
    for (let n = 0; n < 4 ** 3; n++) {
      const dialog = openTableDialog(viewer)!;
      dialog.setColumn(view(dialog).columns[REASON]!.id);
      for (let rest = n; rest > 0; rest = Math.floor(rest / 4)) {
        const at = view(dialog).choices[(rest % 4) - 1];
        if (at) dialog.check(at.text, !at.checked);
        else pressAll(dialog);
      }
      const shown = boxes(dialog).join(' ');
      const { revision } = store(viewer);
      dialog.apply();
      const result = JSON.stringify([
        ...[dialog.state().closed, view(dialog).error, store(viewer).revision !== revision],
        ...[criteria(viewer), hidden(viewer)],
      ]);
      results.set(shown, (results.get(shown) ?? new Set()).add(result));
      if (store(viewer).revision !== revision) viewer.undo();
    }
    expect(results.size).toBeGreaterThan(3);
    for (const [shown, found] of results) expect([shown, found.size]).toEqual([shown, 1]);
  });

  test('a filter that names every value of the column goes with Select all', async () => {
    const viewer = await open();
    only(viewer, INVOICE, 'INV-1001', 'INV-1003');
    for (const row of [3, 4]) viewer.enterValue('INV-1003', { row, col: INVOICE });
    const dialog = dialogAt(viewer, INVOICE);
    expect(view(dialog).all).toBe('checked');
    pressAll(dialog);
    pressAll(dialog);
    dialog.apply();
    expect(criteria(viewer)).toEqual({});
  });

  test('the question about one hidden record speaks of one record', async () => {
    const viewer = await open({ rows: { 2: 'hidden="1"' } });
    only(viewer, PAYMENT, 'PAY-311');
    const dialog = dialogAt(viewer, PAYMENT);
    dialog.clear(false);
    expect(view(dialog).confirm?.lines).toEqual([
      '1 record was hidden when the workbook opened. Hidden row: 2.',
      'The file does not say if a filter or a person hid it.',
      `If you show hidden records, every hidden row of this ${asTable ? 'table' : 'list'} shows, ` +
        `and all filters of the ${asTable ? 'table' : 'list'} are cleared. The editor cannot ` +
        'select only some of the rows. You can undo this change.',
      'If you clear only the filter, this record stays hidden.',
    ]);
  });

  test('showing hidden records names a clear only when a filter was active', async () => {
    const what = asTable ? 'record' : 'row of the list';
    const count = `The ${asTable ? 'table' : 'list'} has 4 records.`;
    const viewer = await open({ rows: { 2: 'hidden="1"' } });
    const show = () => {
      const dialog = dialogAt(viewer, PAYMENT);
      dialog.askToShow();
      const { lines } = view(dialog).confirm!;
      dialog.answer('show');
      expect(hidden(viewer)).toEqual([]);
      return [lines.some((x) => x.includes('cleared')), view(dialog).status];
    };
    const shows = asTable ? 'Every record shows' : 'Every hidden row of this list shows';
    expect(show()).toEqual([false, `${shows}.`]);
    expect(said(viewer)).toBe(`Showed every hidden ${what}. ${count}`);
    viewer.undo();
    only(viewer, PAYMENT, 'PAY-311');
    const cleared = asTable ? 'all filters of this table are cleared' : 'its filter is cleared';
    expect(show()).toEqual([true, `${shows}, and ${cleared}.`]);
    expect(said(viewer)).toBe(
      `Cleared the ${kind} filter and showed every hidden ${what}. ${count}`
    );
  });
});
