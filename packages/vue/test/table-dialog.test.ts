// The table dialog in happy-dom: the Vue twin of the React adapter's `table-dialog.test.tsx`. Vue
// renders in the next microtask, so a step waits for `nextTick` before it reads the DOM. The rules
// of the model are in core's `table-dialog.test.ts`.

import { afterEach, describe, expect, test } from 'bun:test';
import { fireEvent, waitFor, within } from '@testing-library/react';
import { h, nextTick } from 'vue';
import { c, row } from '../../../scripts/fixtures/builder.ts';
import {
  PEAR,
  items,
  type Options,
} from '../../core/src/store/__tests__/table-edit-filter-helpers.ts';
import { bank } from '../../core/src/store/__tests__/worksheet-filter-helpers.ts';
import { saveXlsx } from '../../core/src/store/package-write/save.ts';
import {
  SheetTabs,
  StatusMessage,
  XlsxEditorContent,
  XlsxEditorContextMenu,
  XlsxEditorMenu,
  XlsxEditorRoot,
  XlsxEditorToolbar,
  XlsxEditorViewport,
  type XlsxEditorInstance,
} from '../src/index.ts';
import { FONTS, change, mount, tabsShow, unmountAll } from './mount.ts';

afterEach(unmountAll);

async function open(options: Options = {}, workbook = saveXlsx(items(options)), sheets = 1) {
  let viewer: XlsxEditorInstance | null = null;
  const view = mount(() =>
    h(
      XlsxEditorRoot,
      { document: workbook, fonts: FONTS, onReady: (v: XlsxEditorInstance) => (viewer = v) },
      {
        default: () =>
          h(XlsxEditorViewport, { style: { height: '400px' } }, () => [
            h(XlsxEditorMenu),
            h(XlsxEditorToolbar),
            h(XlsxEditorContent),
            h(XlsxEditorContextMenu),
            h(StatusMessage),
            h(SheetTabs),
          ]),
      }
    )
  );
  await tabsShow(view, sheets);
  viewer!.select({ row: 1, col: 1 });
  await nextTick();
  const grid = view.container.querySelector('.xlsx-scroller') as HTMLElement;
  const button = view.container.querySelector<HTMLElement>(
    '.xlsx-toolbar [data-slot="table.filter"]'
  )!;
  return { view, viewer: viewer!, grid, button };
}

/** Vue skips an event of the millisecond in which it attached the listener: wait for the next. */
async function settled(): Promise<void> {
  await nextTick();
  const mounted = Date.now();
  while (Date.now() <= mounted) await new Promise((r) => setTimeout(r, 1));
}

/** Open the dialog from the keyboard, as Enter on the focused button does. */
async function openDialog(
  { view, button }: Awaited<ReturnType<typeof open>>,
  name = 'Sort and filter Items'
) {
  button.focus();
  fireEvent.click(button);
  await settled();
  const dialog = view.getByRole('dialog', { name });
  return { dialog, inside: within(dialog) };
}
const box = (inside: ReturnType<typeof within>, name: RegExp | string) =>
  inside.getByRole('checkbox', { name }) as HTMLInputElement;

describe('the table dialog', () => {
  test('every control has a name, and the column list has the focus', async () => {
    const at = await open();
    expect(at.button.getAttribute('aria-label')).toBe('Sort and filter');
    expect(at.button.getAttribute('aria-haspopup')).toBe('dialog');
    const { dialog, inside } = await openDialog(at);
    expect(dialog.getAttribute('data-xlsx-dialog')).toBe('table');
    const column = inside.getByRole('combobox', { name: 'Column' }) as HTMLSelectElement;
    expect(document.activeElement).toBe(column);
    expect([...column.options].map((o) => o.textContent)).toEqual(['Id', 'Name', 'Qty']);
    expect(column.value).toBe('2');
    expect(inside.getByRole('group', { name: 'Sort all records' })).toBeTruthy();
    expect(inside.getByRole('group', { name: 'Show records with these values' })).toBeTruthy();
    expect(inside.getAllByRole('checkbox')).toHaveLength(6);
    expect(box(inside, /^pear\s*1 record$/).checked).toBe(true);
    expect(box(inside, 'Select all').checked).toBe(true);
  });

  test('checks, Apply, and undo: one step, and the keyboard goes to the grid', async () => {
    const at = await open();
    const { inside } = await openDialog(at);
    fireEvent.click(box(inside, 'Select all'));
    await settled();
    fireEvent.click(inside.getByRole('button', { name: 'Apply' }));
    await settled();
    expect(inside.getByRole('alert').textContent).toBe('Select at least one value.');
    fireEvent.click(box(inside, /^pear/));
    await settled();
    expect(box(inside, 'Select all').indeterminate).toBe(true);
    fireEvent.keyDown(box(inside, /^pear/), { key: 'Enter' });
    await settled();
    expect(at.view.queryByRole('dialog')).toBeNull();
    expect(document.activeElement).toBe(at.grid);
    expect(at.button.hasAttribute('data-active')).toBe(true);
    expect(at.button.title).toContain('This table has an active filter.');
    expect(at.view.container.querySelector('.xlsx-status-strip')!.textContent).toContain(
      'The table Items has an active filter'
    );
    at.viewer.undo();
    await nextTick();
    expect(at.viewer.snapshot().filterNotice?.tables).toBe(0);
    expect(at.button.hasAttribute('data-active')).toBe(false);
  });

  test('Escape changes nothing and gives the focus back to the button', async () => {
    const at = await open();
    const { dialog, inside } = await openDialog(at);
    fireEvent.click(box(inside, /^pear/));
    await settled();
    fireEvent.keyDown(dialog, { key: 'Escape' });
    await settled();
    expect(at.view.queryByRole('dialog')).toBeNull();
    expect(document.activeElement).toBe(at.button);
    expect(at.viewer.snapshot().canUndo).toBe(false);
  });

  test('a filter from the file shows, turns the sort off with the reason, and a clear asks', async () => {
    const at = await open({ filter: PEAR });
    expect(at.button.hasAttribute('data-active')).toBe(true);
    const { inside } = await openDialog(at);
    for (const name of ['Sort ascending', 'Sort descending']) {
      const sort = inside.getByRole('button', { name });
      expect(sort.getAttribute('aria-disabled')).toBe('true');
      expect(document.getElementById(sort.getAttribute('aria-describedby')!)!.textContent).toBe(
        'Clear all filters, sort, then filter again. The editor does not sort records while a ' +
          'filter is active.'
      );
      fireEvent.click(sort);
      await settled();
    }
    expect(inside.getByRole('alert').textContent).toBe('');
    expect(at.viewer.snapshot().canUndo).toBe(false);
    // Row 4 is hidden in the file and fails the filter: the question takes the focus.
    const clear = inside.getByRole('button', { name: 'Clear all filters' });
    clear.focus();
    fireEvent.click(clear);
    await settled();
    const question = inside.getByRole('group', { name: 'Clear the filter?' });
    expect(document.activeElement).toBe(question);
    expect(
      document.getElementById(question.getAttribute('aria-describedby')!)!.textContent
    ).toStartWith('1 record was hidden when the workbook opened. Hidden row: 4.');
    expect(inside.queryByRole('button', { name: 'Sort ascending' })).toBeNull();
    expect(inside.queryByRole('button', { name: 'Apply' })).toBeNull();
    expect(at.viewer.snapshot().canUndo).toBe(false);
    fireEvent.click(inside.getByRole('button', { name: 'Clear only the filter' }));
    await settled();
    expect(inside.getAllByRole('status')[0]!.textContent).toBe(
      'The filter is cleared. Some records stay hidden.'
    );
    expect(at.view.container.querySelector('.xlsx-status-strip')!.textContent).toContain(
      'The table Items has hidden records and no active filter.'
    );
    fireEvent.click(inside.getByRole('button', { name: 'Sort ascending' }));
    await settled();
    expect(at.view.queryByRole('dialog')).toBeNull();
    expect(document.activeElement).toBe(at.grid);
  });

  test('hidden records show after a question, and the focus stays in the dialog', async () => {
    const at = await open({ filter: PEAR });
    const { dialog, inside } = await openDialog(at);
    const column = inside.getByRole('combobox', { name: 'Column' });
    const press = async (name: string) => {
      const button = inside.getByRole('button', { name });
      button.focus();
      fireEvent.click(button);
      await settled();
    };
    await press('Show hidden records…');
    expect(document.activeElement).toBe(
      inside.getByRole('group', { name: 'Show hidden records?' })
    );
    // The answer button goes, so the column list takes the focus.
    await press('Go back');
    expect(document.activeElement).toBe(column);
    await press('Show hidden records…');
    await press('Show all hidden records');
    expect(dialog.isConnected).toBe(true);
    expect(document.activeElement).toBe(column);
    expect(inside.getAllByRole('status')[0]!.textContent).toBe(
      'Every record shows, and all filters of this table are cleared.'
    );
    expect(inside.queryByRole('button', { name: 'Show hidden records…' })).toBeNull();
    expect(at.viewer.snapshot().filterNotice).toBeNull();
  });

  test('a clear that stays open moves the focus to the column list', async () => {
    const at = await open();
    const first = await openDialog(at);
    fireEvent.click(box(first.inside, 'Select all'));
    await settled();
    // The record in row 4 is `apple` too, so the clear asks nothing.
    fireEvent.click(box(first.inside, /^Apple/));
    await settled();
    fireEvent.click(first.inside.getByRole('button', { name: 'Apply' }));
    await settled();
    const { inside } = await openDialog(at);
    const clear = inside.getByRole('button', { name: 'Clear all filters' });
    clear.focus();
    fireEvent.click(clear);
    await settled();
    expect(clear.isConnected).toBe(false);
    expect(document.activeElement).toBe(inside.getByRole('combobox', { name: 'Column' }));
  });

  test('a value that can show no record keeps its state and stays in the tab order', async () => {
    const at = await open({
      filter: PEAR,
      name: (r) => (r === 4 ? c('B4', 'kiwi') : undefined),
    });
    const { inside } = await openDialog(at);
    const kiwi = box(inside, /^kiwi\s*0 of 1 record can show$/);
    expect(kiwi.getAttribute('aria-disabled')).toBe('true');
    expect(kiwi.disabled).toBe(false);
    fireEvent.click(kiwi);
    await settled();
    expect(kiwi.checked).toBe(false);
    expect(box(inside, /^pear/).hasAttribute('aria-disabled')).toBe(false);
  });

  test('the pages keep the focus on their button at the last page', async () => {
    const rows = Array.from({ length: 60 }, (_, i) =>
      row(i + 8, [c(`B${i + 8}`, `item ${i}`)])
    ).join('');
    const at = await open({ extraRows: 60, afterRows: rows });
    const { dialog, inside } = await openDialog(at);
    expect(inside.getByText('Values 1 to 50 of 64')).toBeTruthy();
    const list = () => dialog.querySelector('.xlsx-dialog__choices')!;
    const before = list();
    before.scrollTop = 200;
    fireEvent.click(box(inside, /^Fig/));
    await settled();
    // A check keeps the list and its scroll position.
    expect(list()).toBe(before);
    const next = inside.getByRole('button', { name: 'Next values' });
    next.focus();
    fireEvent.click(next);
    await settled();
    expect(inside.getByText('Values 51 to 64 of 64')).toBeTruthy();
    expect(next.getAttribute('aria-disabled')).toBe('true');
    expect(document.activeElement).toBe(next);
    // A new page is a new list, so it does not keep the scroll position of the page before it.
    expect(list().isConnected).toBe(true);
    expect(list()).not.toBe(before);
  });

  test('a column of numbers shows why it has no list, and Apply goes', async () => {
    const at = await open();
    const { inside } = await openDialog(at);
    change(inside.getByRole('combobox') as HTMLSelectElement, '3');
    await nextTick();
    expect(inside.queryAllByRole('checkbox')).toEqual([]);
    expect(inside.getByText(/^This column cannot be filtered\. Cell Data!C2/)).toBeTruthy();
    expect(inside.queryByRole('button', { name: 'Apply' })).toBeNull();
    expect(inside.getByRole('button', { name: 'Close' })).toBeTruthy();
  });

  test('file text renders as text', async () => {
    const at = await open({
      name: (r) => (r === 2 ? c('B2', '<img src=x onerror=alert(1)>') : undefined),
    });
    const { dialog, inside } = await openDialog(at);
    expect(box(inside, /^<img src=x/)).toBeTruthy();
    expect(dialog.querySelector('img')).toBeNull();
  });

  test('the Data menu opens the dialog, and a cell outside a table turns the row off', async () => {
    const at = await open();
    const openMenu = async () => {
      fireEvent.click(at.view.getByRole('menuitem', { name: 'Data' }));
      await settled();
      return at.view.container.querySelector<HTMLElement>(
        '.xlsx-menu-row[data-slot="table.filter"]'
      )!;
    };
    fireEvent.click(await openMenu());
    await settled();
    const dialog = at.view.getByRole('dialog', { name: 'Sort and filter Items' });
    fireEvent.keyDown(dialog, { key: 'Escape' });
    await settled();
    at.viewer.select({ row: 20, col: 8 });
    await nextTick();
    expect((await openMenu()).getAttribute('aria-disabled')).toBe('true');
    expect(at.button.title).toContain(
      'Select a cell in a table or in a list with a worksheet filter.'
    );
    fireEvent.click(at.button);
    await settled();
    expect(at.view.queryByRole('dialog')).toBeNull();
  });

  test('a cancel after a menu goes to the menu title, or to the grid with no title', async () => {
    const at = await open();
    const cancel = async (menu: string) => {
      await settled();
      fireEvent.click(
        at.view.container.querySelector(`${menu} .xlsx-menu-row[data-slot="table.filter"]`)!
      );
      await settled();
      const dialog = at.view.getByRole('dialog', { name: 'Sort and filter Items' });
      fireEvent.click(within(dialog).getByRole('button', { name: 'Cancel' }));
      await settled();
      expect(at.view.queryByRole('dialog')).toBeNull();
    };
    const data = at.view.getByRole('menuitem', { name: 'Data' });
    data.focus();
    fireEvent.keyDown(data, { key: 'ArrowDown' });
    await waitFor(() => expect(document.activeElement).not.toBe(data));
    await cancel('.xlsx-menubar');
    expect(document.activeElement).toBe(data);
    // A context menu has no title, and it leaves the page with its row.
    at.viewer.focus();
    fireEvent.keyDown(at.grid, { key: 'F10', shiftKey: true });
    await cancel('.xlsx-context-menu');
    expect(document.activeElement).toBe(at.grid);
  });
});

describe('the dialog of a list that is not a table', () => {
  test('names the range, filters the payments, and leaves the column names alone', async () => {
    const at = await open({}, saveXlsx(bank()), 2);
    const { inside } = await openDialog(at, 'Sort and filter Bank!A1:D5');
    const column = inside.getByRole('combobox', { name: 'Column' }) as HTMLSelectElement;
    expect(document.activeElement).toBe(column);
    expect([...column.options].map((o) => o.textContent)).toEqual([
      'Paid on',
      'Payment',
      'Invoice',
      'Amount',
    ]);
    expect(document.getElementById(column.getAttribute('aria-describedby')!)!.textContent).toBe(
      'The records are in rows 2 to 5. Row 1 holds the column names.'
    );
    fireEvent.click(box(inside, 'Select all'));
    await settled();
    fireEvent.click(box(inside, /^PAY-313/));
    await settled();
    fireEvent.click(inside.getByRole('button', { name: 'Apply' }));
    await settled();
    expect(at.view.queryByRole('dialog')).toBeNull();
    expect(document.activeElement).toBe(at.grid);
    expect(at.button.title).toContain('This list has an active filter.');
    expect(at.view.container.querySelector('.xlsx-status-strip')!.textContent).toContain(
      'This sheet has an active worksheet filter'
    );
    // PAY-313 in row 5 is the only payment that shows, so the next key goes there.
    expect(at.viewer.snapshot().selection?.active).toEqual({ row: 4, col: 1 });
  });

  test('a selection stays the filter of its column when another column filter goes', async () => {
    const at = await open({}, saveXlsx(bank()), 2);
    const show = async (column: string, value: RegExp) => {
      const { inside } = await openDialog(at, 'Sort and filter Bank!A1:D5');
      change(inside.getByRole('combobox', { name: 'Column' }) as HTMLSelectElement, column);
      await settled();
      fireEvent.click(box(inside, 'Select all'));
      await settled();
      fireEvent.click(box(inside, value));
      await settled();
      fireEvent.click(inside.getByRole('button', { name: 'Apply' }));
      await settled();
    };
    await show('2', /^INV-1003/);
    // PAY-311 is the only payment of that invoice, so no other record is hidden now.
    await show('1', /^PAY-311/);
    const { inside } = await openDialog(at, 'Sort and filter Bank!A1:D5');
    const column = inside.getByRole('combobox', { name: 'Column' }) as HTMLSelectElement;
    change(column, '2');
    await settled();
    fireEvent.click(inside.getByRole('button', { name: 'Clear column filter' }));
    await settled();
    expect(at.view.container.querySelector('.xlsx-live')!.textContent).toBe(
      'Cleared the filter of the column Invoice. Another column filter of the list is still ' +
        'active. 3 of 4 records do not show.'
    );
    const { inside: last } = await openDialog(at, 'Sort and filter Bank!A1:D5');
    expect(
      [...(last.getByRole('combobox', { name: 'Column' }) as HTMLSelectElement).options].map(
        (o) => o.textContent
      )
    ).toEqual(['Paid on', 'Payment (filtered)', 'Invoice', 'Amount']);
    fireEvent.click(last.getByRole('button', { name: 'Clear all filters' }));
    await settled();
    expect(at.view.container.querySelector('.xlsx-live')!.textContent).toBe(
      'Cleared the worksheet filter. All 4 records show.'
    );
  });

  test.each(['Butter', 'Milk'])(
    'with %s, Select all selects a locked blank',
    async (ingredient) => {
      const cells = {
        ...{ B2: c('B2', 'Butter'), C2: c('C2', 'Spillage'), B3: c('B3', 'Yeast'), C3: '' },
        ...{ B4: c('B4', 'Milk'), C4: c('C4', 'Spillage'), B5: c('B5', 'Butter') },
        C5: c('C5', 'Expired'),
      };
      const at = await open({}, saveXlsx(bank({ cells })), 2);
      const dialogOn = async (column: string) => {
        const { inside } = await openDialog(at, 'Sort and filter Bank!A1:D5');
        change(inside.getByRole('combobox', { name: 'Column' }) as HTMLSelectElement, column);
        await settled();
        return inside;
      };
      const press = async (control: HTMLElement) => {
        fireEvent.click(control);
        await settled();
      };
      const apply = (inside: ReturnType<typeof within>) =>
        press(inside.getByRole('button', { name: 'Apply' }));
      for (const [column, value] of [
        ['2', 'Spillage'],
        ['1', ingredient],
      ] as const) {
        const inside = await dialogOn(column);
        await press(box(inside, 'Select all'));
        await press(box(inside, new RegExp(`^${value}`)));
        await apply(inside);
      }
      const inside = await dialogOn('2');
      const all = box(inside, 'Select all');
      const blank = box(inside, /^\(Blank\)/);
      expect([all.indeterminate, blank.checked]).toEqual([true, false]);
      expect(blank.getAttribute('aria-disabled')).toBe('true');
      await press(all);
      expect([all.checked, all.indeterminate, blank.checked]).toEqual([true, false, true]);
      await apply(inside);
      expect(at.view.queryByRole('dialog')).toBeNull();
      expect(at.view.container.querySelector('.xlsx-live')!.textContent).toStartWith(
        'Cleared the filter of the column Invoice. Another column filter of the list is still active.'
      );
    }
  );

  test('a reason above the shown part of the dialog scrolls into view', async () => {
    const at = await open({}, saveXlsx(bank()), 2);
    const { dialog, inside } = await openDialog(at, 'Sort and filter Bank!A1:D5');
    const body = dialog.querySelector<HTMLElement>('.xlsx-dialog__body')!;
    const scrolls: unknown[] = [];
    body.style.overflowY = 'auto';
    Object.defineProperty(body, 'scrollHeight', { configurable: true, value: 900 });
    Object.defineProperty(body, 'clientHeight', { configurable: true, value: 200 });
    body.getBoundingClientRect = () => new DOMRect(0, 500, 300, 200);
    body.scrollBy = ((o: unknown) => void scrolls.push(o)) as typeof body.scrollBy;
    fireEvent.click(box(inside, 'Select all'));
    await settled();
    expect(scrolls).toEqual([]);
    fireEvent.click(inside.getByRole('button', { name: 'Apply' }));
    await settled();
    expect(inside.getByRole('alert').textContent).toBe('Select at least one value.');
    expect(scrolls).toEqual([{ left: 0, top: -500 }]);
    // An equal reason scrolls again.
    fireEvent.click(inside.getByRole('button', { name: 'Apply' }));
    await settled();
    expect(scrolls).toHaveLength(2);
  });

  test('asks before a sort moves a hidden payment, and the answers have the focus', async () => {
    const at = await open({}, saveXlsx(bank({ rows: { 3: 'hidden="1"' } })), 2);
    const { inside } = await openDialog(at, 'Sort and filter Bank!A1:D5');
    const column = inside.getByRole('combobox', { name: 'Column' });
    change(column as HTMLSelectElement, '3');
    await settled();
    fireEvent.click(inside.getByRole('button', { name: 'Sort ascending' }));
    await settled();
    const question = inside.getByRole('group', { name: 'Move hidden records?' });
    expect(document.activeElement).toBe(question);
    expect(
      document.getElementById(question.getAttribute('aria-describedby')!)!.textContent
    ).toStartWith('1 record does not show. Row: 3.');
    expect(inside.queryByRole('button', { name: 'Show all hidden records' })).toBeNull();
    expect(at.viewer.snapshot().canUndo).toBe(false);
    const back = inside.getByRole('button', { name: 'Go back' });
    back.focus();
    fireEvent.click(back);
    await settled();
    expect(document.activeElement).toBe(column);
    fireEvent.click(inside.getByRole('button', { name: 'Sort ascending' }));
    await settled();
    fireEvent.click(inside.getByRole('button', { name: 'Sort all records ascending' }));
    await settled();
    expect(at.view.queryByRole('dialog')).toBeNull();
    expect(document.activeElement).toBe(at.grid);
    expect(at.viewer.snapshot().canUndo).toBe(true);
    expect(at.viewer.snapshot().filterNotice?.hiddenWorksheet).toBe(true);
  });

  test('one selected value of four is partly selected, and each press changes every value', async () => {
    const filter =
      '<filterColumn colId="2"><filters><filter val="INV-1003"/></filters></filterColumn>';
    const hide = 'hidden="1"';
    const file = saveXlsx(bank({ filter, rows: { 2: hide, 4: hide, 5: hide } }));
    const at = await open({}, file, 2);
    at.viewer.select({ row: 2, col: 2 });
    await settled();
    const { inside } = await openDialog(at, 'Sort and filter Bank!A1:D5');
    const all = box(inside, 'Select all');
    const state = () => [all.checked, all.indeterminate, box(inside, /^INV-1003/).checked];
    expect(state()).toEqual([false, true, true]);
    all.focus();
    fireEvent.click(all);
    await settled();
    // The other values can show no record, and the press selects their boxes too.
    expect(state()).toEqual([true, false, true]);
    expect(box(inside, /^INV-1001/).checked).toBe(true);
    expect(box(inside, /^INV-1001/).getAttribute('aria-disabled')).toBe('true');
    fireEvent.click(all);
    await settled();
    expect(state()).toEqual([false, false, false]);
    expect(document.activeElement).toBe(all);
  });

  test('a render that leaves the box partly selected keeps that state in the page', async () => {
    const filter =
      '<filterColumn colId="2"><filters><filter val="INV-1003"/><filter val="INV-1004"/>' +
      '</filters></filterColumn>';
    const hide = 'hidden="1"';
    const file = saveXlsx(bank({ filter, rows: { 2: hide, 5: hide } }));
    const at = await open({}, file, 2);
    at.viewer.select({ row: 2, col: 2 });
    await settled();
    const { inside } = await openDialog(at, 'Sort and filter Bank!A1:D5');
    const all = box(inside, 'Select all');
    fireEvent.click(box(inside, /^INV-1004/));
    await settled();
    expect(all.indeterminate).toBe(true);
    // A browser clears this property on each press of the box.
    all.indeterminate = false;
    fireEvent.click(box(inside, /^INV-1004/));
    await settled();
    expect(box(inside, /^INV-1004/).checked).toBe(true);
    expect([all.checked, all.indeterminate]).toEqual([false, true]);
  });

  test('a sort that moves nothing keeps the dialog, the focus and the values, and says so', async () => {
    const at = await open({}, saveXlsx(bank()), 2);
    const { inside } = await openDialog(at, 'Sort and filter Bank!A1:D5');
    fireEvent.click(box(inside, /^PAY-311/));
    await settled();
    const status = inside.getAllByRole('status')[0]!;
    const sort = inside.getByRole('button', { name: 'Sort ascending' });
    sort.focus();
    fireEvent.click(sort);
    await settled();
    expect(status.isConnected).toBe(true);
    expect(status.textContent).toBe(
      'The records are already in ascending order by Payment. The sort did not change the workbook.'
    );
    expect(document.activeElement).toBe(sort);
    expect(box(inside, /^PAY-311/).checked).toBe(false);
    expect(at.viewer.snapshot().canUndo).toBe(false);
    // The same press puts a new text in the same live region.
    const said = status.firstElementChild;
    fireEvent.click(sort);
    await settled();
    expect(status.firstElementChild).not.toBe(said);
    expect(status.textContent).toStartWith('The records are already');
  });

  test('the question about a payment with no height does not offer to show it', async () => {
    const rows = { 3: 'ht="0" customHeight="1"' };
    const at = await open({}, saveXlsx(bank({ rows })), 2);
    const { inside } = await openDialog(at, 'Sort and filter Bank!A1:D5');
    change(inside.getByRole('combobox') as HTMLSelectElement, '3');
    await settled();
    fireEvent.click(inside.getByRole('button', { name: 'Sort ascending' }));
    await settled();
    const question = inside.getByRole('group', { name: 'Move hidden records?' });
    expect(document.activeElement).toBe(question);
    const text = document.getElementById(question.getAttribute('aria-describedby')!)!.textContent;
    expect(text).toContain('1 record has a row height of 0. This dialog cannot show it.');
    expect(text).not.toContain('To see');
  });

  // The reader of a screen hears what the action did, not the cell that the grid focus enters.
  const RESULTS: readonly (readonly [
    string,
    ReturnType<typeof saveXlsx>,
    number,
    string,
    string,
    RegExp | null,
    string,
  ])[] = [
    [
      'a filter of a worksheet list',
      saveXlsx(bank()),
      2,
      'Sort and filter Bank!A1:D5',
      'Apply',
      /^PAY-311/,
      'Applied the worksheet filter. 1 of 4 records does not show.',
    ],
    [
      'a sort of a worksheet list',
      saveXlsx(bank()),
      2,
      'Sort and filter Bank!A1:D5',
      'Sort descending',
      null,
      'Sorted the list Bank!A1:D5 by Payment, descending.',
    ],
    [
      'a filter of a table',
      saveXlsx(items()),
      1,
      'Sort and filter Items',
      'Apply',
      /^plum/,
      'Applied the table filter. 2 of 6 records do not show.',
    ],
    [
      'a sort of a table',
      saveXlsx(items()),
      1,
      'Sort and filter Items',
      'Sort descending',
      null,
      'Sorted the table Items by Name, descending.',
    ],
  ];
  test.each(RESULTS)('the live region keeps the result of %s', async (...of) => {
    const [, file, sheets, name, press, clear, said] = of;
    const at = await open({}, file, sheets);
    const { inside } = await openDialog(at, name);
    if (clear) fireEvent.click(box(inside, clear));
    await settled();
    const live = at.view.container.querySelector('.xlsx-live')!;
    inside.getByRole('button', { name: press }).click();
    // No timer and no other task runs here, only the microtasks of the press.
    for (let i = 0; i < 20; i++) await Promise.resolve();
    expect(at.view.queryByRole('dialog')).toBeNull();
    expect(document.activeElement).toBe(at.grid);
    await new Promise((done) => setTimeout(done, 60));
    expect(live.textContent).toBe(said);
  });

  test('names a record with no height in a table, and never says that every record shows', async () => {
    const at = await open({
      sheetXml: (xml) => xml.replace('<row r="3"', '<row r="3" ht="0" customHeight="1"'),
    });
    const { inside } = await openDialog(at);
    const column = inside.getByRole('combobox', { name: 'Column' });
    const note = () => document.getElementById(column.getAttribute('aria-describedby')!)!;
    expect(note().textContent).toContain(
      '1 record has a row height of 0, so it does not show. Row: 3.'
    );
    fireEvent.click(inside.getByRole('button', { name: 'Show hidden records…' }));
    await settled();
    fireEvent.click(inside.getByRole('button', { name: 'Show all hidden records' }));
    await settled();
    expect(inside.getAllByRole('status')[0]!.textContent).toBe(
      'Every hidden row shows, except a row with a height of 0.'
    );
    expect(note().textContent).toContain('drag the bottom edge of its row heading down');
    expect(at.view.container.querySelector('.xlsx-live')!.textContent).toEndWith(
      '1 record has a row height of 0 and still does not show.'
    );
  });
});
