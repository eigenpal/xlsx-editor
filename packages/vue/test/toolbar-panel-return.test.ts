// Apply a format in the More panel. The panel closes, and the next key edits the active cell.
// Cancel returns focus to the list. A command such as Align center keeps the panel open.
// The short date uses format 14 (ECMA-376 Part 1, 18.8.30, x:numFmt, CT_NumFmt).

import { afterEach, describe, expect, test } from 'bun:test';
import { fireEvent, waitFor } from '@testing-library/react';
import { nextTick } from 'vue';
import { unmountAll } from './mount.ts';
import { groupWidth, openNarrow, stubLayout } from './toolbar-stubs.ts';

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

/**
 * Press `el` as a pointer does: the press comes before the click, and it moves the focus unless
 * a control cancels it. A click alone misses the outside press rule of the panel.
 */
async function pointerPress(el: HTMLElement, at = { clientX: 0, clientY: 0 }) {
  fireEvent.pointerDown(el, at);
  await nextTick();
  if (fireEvent.mouseDown(el, at)) el.focus();
  await nextTick();
  fireEvent.pointerUp(el, at);
  fireEvent.mouseUp(el, at);
  fireEvent.click(el, at);
  await nextTick();
}

/** Open the panel of a narrow bar with a pointer press, with A2, an empty cell, active. */
async function openPanel(barWidth = 400, groups = 5) {
  restore = stubLayout(groupWidth, barWidth);
  const { view, viewer } = await openNarrow(barWidth);
  const bar = view.getByRole('toolbar');
  await waitFor(() => expect(bar.querySelectorAll('[data-group]').length).toBe(groups));
  const grid = view.container.querySelector<HTMLElement>('.xlsx-scroller')!;
  viewer.select({ row: 1, col: 0 });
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
  await press('More');
  return { view, viewer, grid, button, click, press, key, panel };
}
type Opened = Awaited<ReturnType<typeof openPanel>>;

/** The panel is closed, and the next typed key edits A2. */
async function expectTypingInCell({ viewer, grid, key, panel }: Opened) {
  expect(panel()).toBeNull();
  expect(document.activeElement).toBe(grid);
  await key('2');
  const { editing, editText, selection } = viewer.snapshot();
  expect({ editing, editText }).toEqual({ editing: true, editText: '2' });
  expect(selection?.active).toEqual({ row: 1, col: 0 });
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
