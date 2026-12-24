// Apply a format in the More panel. The panel closes, and the next key edits the active cell.
// Cancel returns focus to the list. A command such as Align center keeps the panel open.
// A press on the bar closes the panel, and the grid takes the focus that the panel held.
// A second press on the button of a panel, a list or a menu does the same.
// So does a press on the bar when a keyboard close left the focus on a button of the bar.
// The short date uses format 14 (ECMA-376 Part 1, 18.8.30, x:numFmt, CT_NumFmt).

import { afterEach, describe, expect, test } from 'bun:test';
import { fireEvent, waitFor } from '@testing-library/react';
import { nextTick } from 'vue';
import { items } from '../../core/src/store/__tests__/table-edit-filter-helpers.ts';
import { saveXlsx } from '../../core/src/store/package-write/save.ts';
import { unmountAll } from './mount.ts';
import { groupWidth, openNarrow, pointerPress, stubLayout, workbook } from './toolbar-stubs.ts';
import { toolbarGroups } from '@xlsx-editor.dev/core/editor';

let restore = (): void => {};
const Observer = window.ResizeObserver;
afterEach(() => {
  window.ResizeObserver = Observer;
  unmountAll();
  restore();
});

/** Give the bar a new width, and tell its size watcher. happy-dom has no layout to do it. */
function watchResize() {
  const watchers = new Set<() => void>();
  window.ResizeObserver = class {
    readonly run: () => void;
    constructor(run: ResizeObserverCallback) {
      this.run = () => run([], this);
    }
    observe(el: Element) {
      if (el.classList.contains('xlsx-toolbar')) watchers.add(this.run);
    }
    unobserve() {}
    disconnect() {
      watchers.delete(this.run);
    }
  };
  return async (barWidth: number) => {
    await waitFor(() => expect(watchers.size).toBeGreaterThan(0));
    restore();
    restore = stubLayout(groupWidth, barWidth);
    watchers.forEach((run) => run());
    await nextTick();
  };
}

/** Show the toolbar at the requested width and select the test cell. */
async function openBar(
  barWidth: number,
  groups: number,
  file = workbook(),
  cell = { row: 1, col: 0 }
) {
  restore = stubLayout(groupWidth, barWidth);
  const { view, viewer } = await openNarrow(barWidth, undefined, file);
  const bar = view.getByRole('toolbar');
  await waitFor(() => expect(bar.querySelectorAll('[data-group]').length).toBe(groups));
  const grid = view.container.querySelector<HTMLElement>('.xlsx-scroller')!;
  viewer.select(cell);
  viewer.focus();
  await nextTick();
  const button = (name: string | RegExp) => view.getByRole('button', { name });
  const click = async (el: Element) => {
    fireEvent.click(el);
    await nextTick();
  };
  const press = (name: string | RegExp) => click(button(name));
  const key = async (k: string) => {
    fireEvent.keyDown(document.activeElement!, { key: k });
    await nextTick();
  };
  const panel = () => view.queryByRole('dialog', { name: 'More' });
  /** Open the list or the menu of a button with the keyboard, which then is in it. */
  const enter = async (name: string | RegExp) => {
    const trigger = button(name);
    trigger.focus();
    await key('ArrowDown');
    await waitFor(() => expect(document.activeElement).not.toBe(trigger));
    expect(trigger.parentElement!.contains(document.activeElement)).toBe(true);
    return trigger;
  };
  return { view, viewer, grid, cell, button, click, press, key, panel, enter };
}

/** Open the panel of a narrow bar with a pointer press. */
async function openPanel(barWidth = 400, groups = 5, file = workbook(), cell = { row: 1, col: 0 }) {
  const opened = await openBar(barWidth, groups, file, cell);
  await opened.press('More');
  return opened;
}
type Opened = Awaited<ReturnType<typeof openPanel>>;

/** The panel is closed, and the next typed key edits the active cell. */
async function expectTypingInCell({ viewer, grid, key, panel, cell }: Opened) {
  expect(panel()).toBeNull();
  expect(document.activeElement).toBe(grid);
  await key('2');
  const { editing, editText, selection } = viewer.snapshot();
  expect({ editing, editText }).toEqual({ editing: true, editText: '2' });
  expect(selection?.active).toEqual(cell);
}

/** Open the number format dialog from the panel with the keyboard. */
async function openDialog({ view, button, click, key }: Opened) {
  button(/^Number format/).focus();
  await key('ArrowDown');
  await waitFor(() => expect(document.activeElement?.getAttribute('role')).toBe('option'));
  const more = button('More number formats…');
  more.focus();
  await click(more);
  return view.getByRole('textbox', { name: 'Format code' });
}

describe('the keyboard after a choice in the "More" panel', () => {
  test('a pressed number format closes the panel, and the next key edits the active cell', async () => {
    const opened = await openPanel();
    await opened.press(/^Number format/);
    await opened.click(opened.view.getByRole('option', { name: 'Short date' }));
    expect(opened.viewer.snapshot().canUndo).toBe(true);
    await expectTypingInCell(opened);
    await opened.press('More');
    expect(opened.button('Number format: Short date')).toBeTruthy();
  });

  test('a number format that the keyboard picks does the same', async () => {
    const opened = await openPanel();
    opened.button(/^Number format/).focus();
    await opened.key('ArrowDown');
    await waitFor(() => expect(document.activeElement?.getAttribute('role')).toBe('option'));
    opened.view.getByRole('option', { name: 'Short date' }).focus();
    await opened.key('Enter');
    await expectTypingInCell(opened);
  });

  test('a typed font size and a color do the same, and a refused size keeps the panel', async () => {
    const opened = await openPanel(100, 0);
    await opened.press(/^Font size/);
    const entry = opened.view.getByRole('textbox', { name: /^Type a font size/ });
    entry.focus();
    fireEvent.input(entry, { target: { value: 'x' } });
    await opened.key('Enter');
    expect(document.activeElement).toBe(entry);
    expect(opened.panel()).not.toBeNull();
    fireEvent.input(entry, { target: { value: '14' } });
    await opened.key('Enter');
    await expectTypingInCell(opened);
    opened.viewer.cancelEdit();
    await opened.press('More');
    await opened.press('Fill color options');
    await opened.press('No fill');
    await expectTypingInCell(opened);
  });

  test('a choice commits the open cell edit before the next key', async () => {
    const opened = await openPanel();
    opened.viewer.beginEdit('7');
    await opened.press(/^Number format/);
    await opened.click(opened.view.getByRole('option', { name: 'Number' }));
    expect(opened.panel()).toBeNull();
    expect(opened.viewer.snapshot().editing).toBe(false);
    const content = opened.view.getByRole('textbox', { name: 'Cell content' });
    expect((content as HTMLInputElement).value).toBe('7');
    await expectTypingInCell(opened);
  });

  test('a choice that cannot commit the open cell edit leaves the draft with the keyboard', async () => {
    const opened = await openPanel();
    opened.viewer.beginEdit('=SUM((');
    await opened.press(/^Number format/);
    await opened.click(opened.view.getByRole('option', { name: 'Number' }));
    expect(opened.panel()).toBeNull();
    const { editing, editText } = opened.viewer.snapshot();
    expect({ editing, editText }).toEqual({ editing: true, editText: '=SUM((' });
    expect(opened.grid.contains(document.activeElement)).toBe(true);
  });

  test('Escape closes the list, then the panel, and changes nothing', async () => {
    const opened = await openPanel();
    const trigger = opened.button(/^Number format/);
    trigger.focus();
    await opened.key('ArrowDown');
    await waitFor(() => expect(document.activeElement?.getAttribute('role')).toBe('option'));
    await opened.key('Escape');
    expect(document.activeElement).toBe(trigger);
    expect(opened.panel()).not.toBeNull();
    await opened.key('Escape');
    expect(opened.panel()).toBeNull();
    expect(document.activeElement).toBe(opened.button('More'));
    expect(opened.viewer.snapshot().canUndo).toBe(false);
  });

  test('a command row keeps the panel open for the next command', async () => {
    const opened = await openPanel();
    await opened.press('Align center');
    expect(opened.viewer.snapshot().canUndo).toBe(true);
    expect(opened.panel()).not.toBeNull();
  });

  test('a cancel of the number format dialog goes back to the panel, and Apply to the cell', async () => {
    const opened = await openPanel();
    fireEvent.keyDown(await openDialog(opened), { key: 'Escape' });
    await nextTick();
    expect(opened.panel()).not.toBeNull();
    expect(document.activeElement).toBe(opened.button(/^Number format/));
    const field = await openDialog(opened);
    fireEvent.input(field, { target: { value: '0.000' } });
    fireEvent.keyDown(field, { key: 'Enter' });
    await nextTick();
    expect(opened.view.queryByRole('dialog', { name: 'Number format' })).toBeNull();
    await expectTypingInCell(opened);
  });

  test('a pointer press on Cancel or the backdrop goes back to the panel, and its next key works', async () => {
    const opened = await openPanel();
    const dialog = () => opened.view.queryByRole('dialog', { name: 'Number format' });
    // The dialog's box is empty in happy-dom, so a point beside it is on the backdrop.
    const beside = { clientX: 500, clientY: 500 };
    for (const target of ['Cancel', 'backdrop']) {
      await openDialog(opened);
      if (target === 'Cancel') await pointerPress(opened.button('Cancel'));
      else await pointerPress(dialog()!, beside);
      expect(dialog()).toBeNull();
      expect(opened.panel()).not.toBeNull();
      expect(document.activeElement).toBe(opened.button(/^Number format/));
      await opened.key('ArrowDown');
      await waitFor(() => expect(document.activeElement?.getAttribute('role')).toBe('option'));
      await opened.key('Escape');
    }
    expect(opened.viewer.snapshot().canUndo).toBe(false);
  });

  test('a pointer press on Apply goes to the cell', async () => {
    const opened = await openPanel();
    const field = await openDialog(opened);
    fireEvent.input(field, { target: { value: '0.000' } });
    await pointerPress(opened.button('Apply'));
    expect(opened.viewer.snapshot().canUndo).toBe(true);
    await expectTypingInCell(opened);
  });

  test('a press on the grid after a cancel still closes the panel', async () => {
    const opened = await openPanel();
    await openDialog(opened);
    await pointerPress(opened.button('Cancel'));
    expect(opened.panel()).not.toBeNull();
    await pointerPress(opened.grid);
    expect(opened.panel()).toBeNull();
  });

  // The press of the bar moves no focus, and the panel that held the focus goes.
  test('a press on Bold in the bar after a cancel sets bold, and the next key edits the cell', async () => {
    const opened = await openPanel();
    await openDialog(opened);
    await pointerPress(opened.button('Cancel'));
    expect(document.activeElement).toBe(opened.button(/^Number format/));
    const bold = opened.button(/^Bold/);
    await pointerPress(bold);
    expect(bold.getAttribute('aria-pressed')).toBe('true');
    expect(opened.viewer.snapshot().canUndo).toBe(true);
    await expectTypingInCell(opened);
  });

  test('a press on Bold with a list of the panel open does the same', async () => {
    const opened = await openPanel();
    opened.button(/^Number format/).focus();
    await opened.key('ArrowDown');
    await waitFor(() => expect(document.activeElement?.getAttribute('role')).toBe('option'));
    await pointerPress(opened.button(/^Bold/));
    await expectTypingInCell(opened);
  });

  test('a press on a row of the panel closes its list, and the list button keeps the focus', async () => {
    const opened = await openPanel();
    const trigger = opened.button(/^Number format/);
    trigger.focus();
    await opened.key('ArrowDown');
    await waitFor(() => expect(document.activeElement?.getAttribute('role')).toBe('option'));
    await pointerPress(opened.button('Increase decimal places'));
    expect(opened.view.queryByRole('option')).toBeNull();
    expect(opened.panel()).not.toBeNull();
    expect(document.activeElement).toBe(trigger);
  });

  test('a press on another list of the bar opens it, and it takes the next key', async () => {
    const opened = await openPanel();
    opened.button(/^Number format/).focus();
    await pointerPress(opened.button(/^Font size/));
    expect(opened.panel()).toBeNull();
    expect(document.activeElement).toBe(opened.grid);
    await opened.key('1');
    const entry = opened.view.getByRole('textbox', { name: /^Type a font size/ });
    expect(document.activeElement).toBe(entry);
    expect(opened.viewer.snapshot().editing).toBe(false);
  });

  test('a pressed field and the controls of the host page keep their own focus', async () => {
    const opened = await openPanel();
    const host = document.body.appendChild(document.createElement('div'));
    const open = host.appendChild(document.createElement('button'));
    const keep = host.appendChild(document.createElement('button'));
    keep.addEventListener('mousedown', (e) => e.preventDefault());
    let entries = 0;
    opened.grid.addEventListener('focus', () => (entries += 1));
    const field = opened.view.getByRole('textbox', { name: 'Cell content' });
    try {
      for (const [el, focused] of [
        [field, field],
        [open, open],
        // This control moves no focus, and the editor does not take the keyboard for it.
        [keep, document.body],
      ] as const) {
        opened.button(/^Number format/).focus();
        entries = 0;
        await pointerPress(el);
        expect(opened.panel()).toBeNull();
        expect(document.activeElement).toBe(focused);
        if (el !== field) expect(entries).toBe(0);
        await opened.press('More');
      }
    } finally {
      host.remove();
    }
  });

  test('a mouse open closes the panel, and a cancel goes to the cell when the old focus is gone', async () => {
    const opened = await openPanel();
    opened.button(/^Number format/).focus();
    await opened.key('ArrowDown');
    await waitFor(() => expect(document.activeElement?.getAttribute('role')).toBe('option'));
    const option = document.activeElement!;
    await pointerPress(opened.button('More number formats…'));
    expect(option.isConnected).toBe(false);
    expect(opened.panel()).toBeNull();
    await pointerPress(opened.button('Cancel'));
    await expectTypingInCell(opened);
  });

  // A wide bar has no panel. A bar of 550 pixels takes the field back, and keeps the panel
  // for its last groups.
  test.each([5000, 550])(
    'a cancel goes to the cell when a resize to %d pixels took the control away',
    async (width) => {
      const resize = watchResize();
      const opened = await openPanel();
      const control = opened.button(/^Number format/);
      await openDialog(opened);
      await resize(width);
      expect(control.isConnected).toBe(false);
      expect(opened.view.queryByRole('button', { name: 'More' }) === null).toBe(width === 5000);
      expect(opened.view.getByRole('dialog', { name: 'Number format' })).toBeTruthy();
      await pointerPress(opened.button('Cancel'));
      expect(opened.viewer.snapshot().canUndo).toBe(false);
      await expectTypingInCell(opened);
    }
  );
});

/** The buttons of the bar that open a list, a color picker, or a menu. */
const ALL_GROUPS = toolbarGroups().length;
const TRIGGERS = [/^Number format/, /^Font size/, 'Fill color options', 'Insert and delete'];

describe('the keyboard after a second press on the button that opened a popup', () => {
  test('a press on More after a cancel closes the panel, and the next key edits the cell', async () => {
    const opened = await openPanel(390);
    await openDialog(opened);
    await pointerPress(opened.button('Cancel'));
    expect(document.activeElement).toBe(opened.button(/^Number format/));
    await pointerPress(opened.button('More'));
    expect(opened.viewer.snapshot().canUndo).toBe(false);
    await expectTypingInCell(opened);
  });

  test('a press on More with a list of the panel open does the same', async () => {
    const opened = await openPanel(390);
    await opened.enter(/^Number format/);
    await pointerPress(opened.button('More'));
    await expectTypingInCell(opened);
  });

  test('a list in the panel gives the focus to its button, and the panel stays open', async () => {
    const opened = await openPanel(390);
    const trigger = await opened.enter(/^Number format/);
    await pointerPress(trigger);
    expect(opened.view.queryByRole('option')).toBeNull();
    expect(opened.panel()).not.toBeNull();
    expect(document.activeElement).toBe(trigger);
    await pointerPress(opened.button('More'));
    await expectTypingInCell(opened);
  });

  test.each(TRIGGERS)(
    'a press on %p in the bar closes it, and the next key edits the cell',
    async (name) => {
      const opened = await openBar(5000, ALL_GROUPS);
      const trigger = await opened.enter(name);
      await pointerPress(trigger);
      expect(trigger.getAttribute('aria-expanded')).toBe('false');
      expect(opened.viewer.snapshot().canUndo).toBe(false);
      await expectTypingInCell(opened);
    }
  );

  test('a press gives the keyboard back to an open cell edit', async () => {
    const opened = await openBar(5000, ALL_GROUPS);
    opened.viewer.beginEdit('=SUM((');
    const trigger = opened.button(/^Number format/);
    await pointerPress(trigger);
    await opened.key('ArrowDown');
    await waitFor(() => expect(document.activeElement?.getAttribute('role')).toBe('option'));
    await pointerPress(trigger);
    const { editing, editText, refusal } = opened.viewer.snapshot();
    expect({ editing, editText, refusal }).toEqual({
      editing: true,
      editText: '=SUM((',
      refusal: null,
    });
    expect(opened.grid.contains(document.activeElement)).toBe(true);
    expect(document.activeElement).not.toBe(opened.grid);
  });

  test('Enter on the button closes the list, and the button keeps the focus', async () => {
    const opened = await openBar(5000, ALL_GROUPS);
    const trigger = await opened.enter(/^Number format/);
    trigger.focus();
    await opened.key('Enter');
    expect(trigger.getAttribute('aria-expanded')).toBe('false');
    expect(document.activeElement).toBe(trigger);
  });
});

describe('the keyboard on a button of the bar, after its popup closed', () => {
  /** Close the number format dialog or its list, which leaves the focus on the list button. */
  const leaveOnButton = async (opened: Opened, by: 'Cancel press' | 'Cancel key' | 'Escape') => {
    const list = opened.button(/^Number format/);
    if (by === 'Escape') {
      await opened.enter(/^Number format/);
      await opened.key('Escape');
    } else {
      const field = await openDialog(opened);
      if (by === 'Cancel press') await pointerPress(opened.button('Cancel'));
      else {
        fireEvent.keyDown(field, { key: 'Escape' });
        await nextTick();
      }
    }
    expect(opened.view.queryByRole('dialog', { name: 'Number format' })).toBeNull();
    expect(document.activeElement).toBe(list);
    return list;
  };

  test.each([
    ['Cancel press', /^Bold/],
    ['Cancel key', /^Bold/],
    ['Escape', /^Italic/],
  ] as const)('after %s, a press on %p runs, and the next key edits the cell', async (by, name) => {
    const opened = await openBar(5000, ALL_GROUPS);
    await leaveOnButton(opened, by);
    const control = opened.button(name);
    await pointerPress(control);
    expect(control.getAttribute('aria-pressed')).toBe('true');
    await expectTypingInCell(opened);
  });

  test('a disabled control and the button itself also give the focus to the grid', async () => {
    const opened = await openBar(5000, ALL_GROUPS);
    const undo = opened.button(/^Undo/);
    expect(undo.getAttribute('aria-disabled')).toBe('true');
    await leaveOnButton(opened, 'Escape');
    await pointerPress(undo);
    expect(document.activeElement).toBe(opened.grid);
    const list = await leaveOnButton(opened, 'Escape');
    await pointerPress(list);
    expect(list.getAttribute('aria-expanded')).toBe('true');
    await pointerPress(list);
    expect(list.getAttribute('aria-expanded')).toBe('false');
    await expectTypingInCell(opened);
  });

  test('a key on a control keeps the focus on it', async () => {
    const opened = await openBar(5000, ALL_GROUPS);
    await leaveOnButton(opened, 'Escape');
    const bold = opened.button(/^Bold/);
    bold.focus();
    // Enter on a button sends a click, and no pointer press.
    await opened.click(bold);
    expect(bold.getAttribute('aria-pressed')).toBe('true');
    expect(document.activeElement).toBe(bold);
  });
});

describe('the keyboard after the table dialog of the "More" panel', () => {
  /** Vue skips an event of the millisecond in which it attached the listener: wait for the next. */
  const settled = async () => {
    await nextTick();
    const mounted = Date.now();
    while (Date.now() <= mounted) await new Promise((r) => setTimeout(r, 1));
  };
  /** Open the panel on a table, with B2 active. */
  const openTable = async () => {
    const opened = await openPanel(400, 5, saveXlsx(items()), { row: 1, col: 1 });
    await settled();
    return opened;
  };
  const row = ({ button }: Opened) => button('Sort and filter');
  const dialog = ({ view }: Opened) =>
    view.queryByRole('dialog', { name: 'Sort and filter Items' });
  /** Open the dialog as Enter on the focused row does. */
  const openWithKeyboard = async (opened: Opened) => {
    row(opened).focus();
    fireEvent.click(row(opened));
    await settled();
    expect(dialog(opened)).not.toBeNull();
  };

  test('Escape, Cancel, and the backdrop go back to the row of the open panel', async () => {
    const opened = await openTable();
    const control = row(opened);
    for (const close of [
      () => fireEvent.keyDown(dialog(opened)!, { key: 'Escape' }),
      () => pointerPress(opened.button('Cancel')),
      () => pointerPress(dialog(opened)!, { clientX: 500, clientY: 500 }),
    ]) {
      await openWithKeyboard(opened);
      await close();
      await settled();
      expect(dialog(opened)).toBeNull();
      expect(opened.panel()).not.toBeNull();
      expect(document.activeElement).toBe(control);
    }
    expect(opened.viewer.snapshot().canUndo).toBe(false);
    await pointerPress(opened.grid);
    expect(opened.panel()).toBeNull();
  });

  test.each(['Apply', 'Sort descending'])(
    '%s closes the panel and goes to the cell',
    async (name) => {
      const opened = await openTable();
      await openWithKeyboard(opened);
      if (name === 'Apply')
        await opened.click(opened.view.getByRole('checkbox', { name: /^plum/ }));
      await pointerPress(opened.button(name));
      await settled();
      expect(dialog(opened)).toBeNull();
      expect(opened.viewer.snapshot().canUndo).toBe(true);
      // Core selects the name of the column after a change of the table.
      await expectTypingInCell({ ...opened, cell: { row: 0, col: 1 } });
    }
  );

  test('a mouse open closes the panel, and a cancel goes to the cell', async () => {
    const opened = await openTable();
    await pointerPress(row(opened));
    await settled();
    expect(dialog(opened)).not.toBeNull();
    expect(opened.panel()).toBeNull();
    await pointerPress(opened.button('Cancel'));
    expect(opened.viewer.snapshot().canUndo).toBe(false);
    await expectTypingInCell(opened);
  });

  test('a cancel goes to the cell when a resize took the row away', async () => {
    const resize = watchResize();
    const opened = await openTable();
    const control = row(opened);
    await openWithKeyboard(opened);
    await resize(5000);
    expect(control.isConnected).toBe(false);
    expect(dialog(opened)).not.toBeNull();
    await pointerPress(opened.button('Cancel'));
    await expectTypingInCell(opened);
  });
});
