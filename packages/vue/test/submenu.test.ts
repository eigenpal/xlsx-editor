// The submenus of the menu bar with a mouse, a touch, and the keyboard, in a simulated DOM
// (`bun run test:dom`). The twin of packages/react/src/__tests__/submenu.test.tsx. Real layout and
// real input are in scripts/verify-demo-submenus.ts.

import { afterEach, describe, expect, test } from 'bun:test';
import { fireEvent, waitFor } from '@testing-library/react';
import { h, nextTick } from 'vue';
import { XlsxEditor, type XlsxEditorInstance } from '../src/index.ts';
import { FONTS, mount, unmountAll } from './mount.ts';
import { stubLayout, workbook } from './toolbar-stubs.ts';

afterEach(unmountAll);

async function open(dir: 'ltr' | 'rtl') {
  let viewer: XlsxEditorInstance | null = null;
  // The bar reads the computed direction, which the simulated DOM does not derive from `dir`.
  const view = mount(() =>
    h('div', { style: { height: '400px', direction: dir } }, [
      h(XlsxEditor, {
        document: workbook(),
        fonts: FONTS,
        onReady: (v: XlsxEditorInstance) => (viewer = v),
      }),
    ])
  );
  await waitFor(() => expect(viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  await nextTick();
  viewer!.focus();
  return { bar: view.getByRole('menubar'), viewer: viewer!, grid: focused() };
}

const trigger = (bar: HTMLElement, id: string) =>
  bar.querySelector<HTMLElement>(`[data-menu="${id}"] > [role="menuitem"]`)!;
const focused = () => document.activeElement as HTMLElement;
const slot = () => focused().dataset.slot;
const expanded = (row: HTMLElement) => row.getAttribute('aria-expanded') === 'true';

/** The submenu row with the label `text`. */
const submenu = (bar: HTMLElement, text: string) =>
  [...bar.querySelectorAll<HTMLElement>('.xlsx-menu-sub > [role="menuitem"]')].find(
    (row) => row.querySelector('.xlsx-menu-label')?.textContent === text
  )!;
/** The panel of a submenu row. */
const panelOf = (row: HTMLElement) =>
  row.parentElement!.querySelector<HTMLElement>(':scope > [role="menu"]')!;

async function key(k: string) {
  fireEvent.keyDown(focused(), { key: k });
  await nextTick();
  await nextTick();
}

/** The events of the pointer `pointerType` over and off the submenu of `row`. */
async function enter(row: HTMLElement, pointerType = 'mouse') {
  fireEvent.pointerEnter(row.parentElement!, { pointerType });
  fireEvent.mouseEnter(row.parentElement!);
  await nextTick();
}
async function leave(row: HTMLElement, pointerType = 'mouse') {
  fireEvent.pointerLeave(row.parentElement!, { pointerType });
  fireEvent.mouseLeave(row.parentElement!);
  await nextTick();
}

/** A mouse press with the pointer on `el`. */
async function press(el: HTMLElement) {
  fireEvent.pointerDown(el, { pointerType: 'mouse' });
  if (fireEvent.mouseDown(el)) el.focus();
  fireEvent.pointerUp(el, { pointerType: 'mouse' });
  fireEvent.mouseUp(el);
  fireEvent.click(el);
  await nextTick();
}

/**
 * A tap on a submenu row, in the order that a browser sends it: the touch enters, presses, and
 * leaves, then the mouse events follow, and a `mouseleave` can come after the click.
 */
async function tap(row: HTMLElement) {
  const wrapper = row.parentElement!;
  const touch = { pointerType: 'touch' };
  fireEvent.pointerEnter(wrapper, touch);
  fireEvent.pointerDown(row, touch);
  fireEvent.pointerUp(row, touch);
  fireEvent.pointerLeave(wrapper, touch);
  fireEvent.mouseEnter(wrapper);
  if (fireEvent.mouseDown(row)) row.focus();
  fireEvent.mouseUp(row);
  fireEvent.click(row);
  fireEvent.mouseLeave(wrapper);
  await nextTick();
  await nextTick();
}

/** Run `check` in a bar so narrow that View, Insert, and Format are in "More menus". */
async function inNarrowBar(check: () => Promise<void>) {
  const restore = stubLayout((el) => (el.dataset.menu ? { width: 60 } : null), 0);
  const width = Object.getOwnPropertyDescriptor(HTMLElement.prototype, 'clientWidth')!;
  Object.defineProperty(HTMLElement.prototype, 'clientWidth', {
    configurable: true,
    get(this: HTMLElement) {
      return this.classList.contains('xlsx-menubar') ? 60 : width.get!.call(this);
    },
  });
  try {
    await check();
  } finally {
    Object.defineProperty(HTMLElement.prototype, 'clientWidth', width);
    restore();
  }
}

/** Move the keyboard with ArrowDown to `row`. */
async function walkTo(row: HTMLElement) {
  for (let i = 0; i < 12 && focused() !== row; i++) await key('ArrowDown');
  expect(focused()).toBe(row);
}

for (const dir of ['ltr', 'rtl'] as const) {
  const [inKey, outKey] = dir === 'rtl' ? ['ArrowLeft', 'ArrowRight'] : ['ArrowRight', 'ArrowLeft'];

  describe(`a submenu, ${dir}`, () => {
    test('the first press after hover keeps it open, and the next press closes it', async () => {
      const { bar, viewer, grid } = await open(dir);
      viewer.beginEdit('gone');
      viewer.commitEdit();
      viewer.select({ row: 0, col: 0 });
      await press(trigger(bar, 'edit'));
      const clear = submenu(bar, 'Clear');
      await enter(clear);
      expect(expanded(clear)).toBe(true);
      await press(clear);
      expect(expanded(clear)).toBe(true);
      expect(panelOf(clear).hidden).toBe(false);
      expect(focused()).toBe(grid);
      await press(clear);
      expect(expanded(clear)).toBe(false);
      expect(panelOf(clear).hidden).toBe(true);
      await press(clear);
      expect(expanded(clear)).toBe(true);
      // The pointer leaves and comes back: hover opens it again, and a press keeps it.
      await leave(clear);
      expect(expanded(clear)).toBe(false);
      await enter(clear);
      await press(clear);
      expect(expanded(clear)).toBe(true);
      expect(focused()).toBe(grid);
      await press(bar.querySelector<HTMLElement>('[data-slot="clear.contents"]')!);
      expect(bar.querySelector('[role="menu"]')).toBeNull();
      expect(viewer.snapshot().activeCell?.content ?? '').toBe('');
    });

    test('a key moves into it after hover, and a later hover moves no focus', async () => {
      const { bar, grid } = await open(dir);
      await press(trigger(bar, 'edit'));
      const clear = submenu(bar, 'Clear');
      await enter(clear);
      expect(focused()).toBe(grid);
      await walkTo(clear);
      expect(expanded(clear)).toBe(true);
      for (const enterKey of [inKey, 'Enter', ' ']) {
        await key(enterKey);
        expect(expanded(clear)).toBe(true);
        expect(slot()).toBe('clear.contents');
        await key('ArrowDown');
        expect(slot()).toBe('clear.formats');
        await key(outKey);
        expect(expanded(clear)).toBe(false);
        expect(focused()).toBe(clear);
        await leave(clear);
        await enter(clear);
        expect(expanded(clear)).toBe(true);
        expect(focused()).toBe(clear);
      }
    });

    for (const how of ['hover, then a key', 'a key alone'] as const)
      test(`opened by ${how}, the pointer leaves: the focus moves to its row, and Escape gives it back to the grid`, async () => {
        const { bar, viewer, grid } = await open(dir);
        const before = viewer.snapshot().selection;
        await press(trigger(bar, 'edit'));
        const clear = submenu(bar, 'Clear');
        if (how === 'hover, then a key') await enter(clear);
        await walkTo(clear);
        await key(inKey);
        expect(slot()).toBe('clear.contents');
        // With a key alone, the pointer crosses the open submenu.
        if (how === 'a key alone') await enter(clear);
        await leave(clear);
        expect(expanded(clear)).toBe(false);
        expect(focused()).toBe(clear);
        await key('Escape');
        expect(bar.querySelector('[role="menu"]')).toBeNull();
        expect(focused()).toBe(grid);
        await key('ArrowDown');
        expect(viewer.snapshot().selection).not.toEqual(before);
      });

    test('the pointer leaves with a cell edit open: Escape gives the keyboard back to the edit', async () => {
      const { bar, viewer } = await open(dir);
      viewer.beginEdit('draft');
      const editor = focused();
      expect(editor.closest('[role="menubar"]')).toBeNull();
      await press(trigger(bar, 'edit'));
      const clear = submenu(bar, 'Clear');
      await enter(clear);
      expect(focused()).toBe(editor);
      await walkTo(clear);
      await key(inKey);
      expect(slot()).toBe('clear.contents');
      await leave(clear);
      expect(focused()).toBe(clear);
      await key('Escape');
      expect(focused()).toBe(editor);
      expect(viewer.snapshot().editing).toBeTruthy();
      expect(viewer.snapshot().editText).toBe('draft');
    });

    test('a press that closes it keeps the keyboard in the menu', async () => {
      const { bar } = await open(dir);
      await press(trigger(bar, 'edit'));
      const clear = submenu(bar, 'Clear');
      await walkTo(clear);
      await key(inKey);
      expect(slot()).toBe('clear.contents');
      await press(clear);
      expect(expanded(clear)).toBe(false);
      expect(focused()).toBe(clear);
    });

    test('a tap opens it, and the next tap closes it', async () => {
      const { bar, grid } = await open(dir);
      await press(trigger(bar, 'edit'));
      const clear = submenu(bar, 'Clear');
      for (const shows of [true, false, true]) {
        await tap(clear);
        expect(expanded(clear)).toBe(shows);
        expect(panelOf(clear).hidden).toBe(!shows);
      }
      expect(focused()).toBe(grid);
      // A pen presses as a touch does, and its hover opens nothing.
      await tap(clear);
      await enter(clear, 'pen');
      expect(expanded(clear)).toBe(false);
    });

    test('one submenu of "More menus" is open at a time', () =>
      inNarrowBar(async () => {
        const { bar } = await open(dir);
        await waitFor(() => expect(bar.querySelector('[data-menu-more]')).not.toBeNull());
        const more = bar.querySelector<HTMLElement>('[data-menu-more] > [role="menuitem"]')!;
        await press(more);
        const [edit, view, insert] = ['Edit', 'View', 'Insert'].map((name) => submenu(bar, name));
        // The keyboard is in View, and the pointer comes over Insert.
        await walkTo(view!);
        await key(inKey);
        expect(panelOf(view!).contains(focused())).toBe(true);
        await enter(insert!);
        expect(expanded(insert!)).toBe(true);
        expect(expanded(view!)).toBe(false);
        expect(focused()).toBe(view!);
        // A key opens View again, and Insert closes with the pointer still over it.
        await key(inKey);
        expect(expanded(view!)).toBe(true);
        expect(expanded(insert!)).toBe(false);
        expect(panelOf(view!).contains(focused())).toBe(true);
        await leave(insert!);
        expect(expanded(view!)).toBe(true);
        // A tap moves from submenu to submenu, and a nested one closes with its parent.
        await tap(edit!);
        expect(expanded(edit!)).toBe(true);
        expect(expanded(view!)).toBe(false);
        expect(focused()).toBe(view!);
        const clear = submenu(bar, 'Clear');
        await tap(clear);
        expect(expanded(clear)).toBe(true);
        expect(expanded(edit!)).toBe(true);
        await tap(insert!);
        expect(expanded(insert!)).toBe(true);
        expect(expanded(edit!)).toBe(false);
        await tap(edit!);
        expect(expanded(edit!)).toBe(true);
        expect(expanded(clear)).toBe(false);
      }));
  });
}
