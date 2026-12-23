/** @jsxImportSource react */
// The submenus of the menu bar with a mouse, a touch, and the keyboard, in a simulated DOM
// (`bun run test:dom`): hover and presses, the keys after hover, where the focus goes when a
// submenu closes, and one open submenu in each menu. Real layout and real input are in
// scripts/verify-demo-submenus.ts. The twin is packages/vue/test/submenu.test.ts.

import { afterEach, describe, expect, test } from 'bun:test';
import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react';
import { XlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { FONTS, stubLayout, workbook } from './toolbar-stubs.tsx';

afterEach(cleanup);

async function open(dir: 'ltr' | 'rtl') {
  let viewer: XlsxEditorInstance | null = null;
  // The bar reads the computed direction, which the simulated DOM does not derive from `dir`.
  const view = render(
    <div style={{ height: 400, direction: dir }}>
      <XlsxEditor document={workbook()} fonts={FONTS} onReady={(v) => (viewer = v)} />
    </div>
  );
  await waitFor(() => expect(viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  act(() => viewer!.focus());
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

const key = (k: string) => fireEvent.keyDown(focused(), { key: k });

/** The events of the pointer `pointerType` over and off the submenu of `row`. */
function enter(row: HTMLElement, pointerType = 'mouse') {
  fireEvent.pointerEnter(row.parentElement!, { pointerType });
  fireEvent.mouseEnter(row.parentElement!);
}
function leave(row: HTMLElement, pointerType = 'mouse') {
  fireEvent.pointerLeave(row.parentElement!, { pointerType });
  fireEvent.mouseLeave(row.parentElement!);
}

/** A mouse press with the pointer on `el`. */
function press(el: HTMLElement) {
  fireEvent.pointerDown(el, { pointerType: 'mouse' });
  if (fireEvent.mouseDown(el)) el.focus();
  fireEvent.pointerUp(el, { pointerType: 'mouse' });
  fireEvent.mouseUp(el);
  fireEvent.click(el);
}

/**
 * A tap on a submenu row, in the order that a browser sends it: the touch enters, presses, and
 * leaves, then the mouse events follow, and a `mouseleave` can come after the click.
 */
function tap(row: HTMLElement) {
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
function walkTo(row: HTMLElement) {
  for (let i = 0; i < 12 && focused() !== row; i++) key('ArrowDown');
  expect(focused()).toBe(row);
}

for (const dir of ['ltr', 'rtl'] as const) {
  const [inKey, outKey] = dir === 'rtl' ? ['ArrowLeft', 'ArrowRight'] : ['ArrowRight', 'ArrowLeft'];

  describe(`a submenu, ${dir}`, () => {
    test('the first press after hover keeps it open, and the next press closes it', async () => {
      const { bar, viewer, grid } = await open(dir);
      act(() => void viewer.beginEdit('gone'));
      act(() => void viewer.commitEdit());
      act(() => void viewer.select({ row: 0, col: 0 }));
      press(trigger(bar, 'edit'));
      const clear = submenu(bar, 'Clear');
      enter(clear);
      expect(expanded(clear)).toBe(true);
      press(clear);
      expect(expanded(clear)).toBe(true);
      expect(panelOf(clear).hidden).toBe(false);
      expect(focused()).toBe(grid);
      press(clear);
      expect(expanded(clear)).toBe(false);
      expect(panelOf(clear).hidden).toBe(true);
      press(clear);
      expect(expanded(clear)).toBe(true);
      // The pointer leaves and comes back: hover opens it again, and a press keeps it.
      leave(clear);
      expect(expanded(clear)).toBe(false);
      enter(clear);
      press(clear);
      expect(expanded(clear)).toBe(true);
      expect(focused()).toBe(grid);
      press(bar.querySelector<HTMLElement>('[data-slot="clear.contents"]')!);
      expect(bar.querySelector('[role="menu"]')).toBeNull();
      expect(viewer.snapshot().activeCell?.content ?? '').toBe('');
    });

    test('a key moves into it after hover, and a later hover moves no focus', async () => {
      const { bar, grid } = await open(dir);
      press(trigger(bar, 'edit'));
      const clear = submenu(bar, 'Clear');
      enter(clear);
      expect(focused()).toBe(grid);
      walkTo(clear);
      expect(expanded(clear)).toBe(true);
      for (const enterKey of [inKey, 'Enter', ' ']) {
        key(enterKey);
        expect(expanded(clear)).toBe(true);
        expect(slot()).toBe('clear.contents');
        key('ArrowDown');
        expect(slot()).toBe('clear.formats');
        key(outKey);
        expect(expanded(clear)).toBe(false);
        expect(focused()).toBe(clear);
        leave(clear);
        enter(clear);
        expect(expanded(clear)).toBe(true);
        expect(focused()).toBe(clear);
      }
    });

    for (const how of ['hover, then a key', 'a key alone'] as const)
      test(`opened by ${how}, the pointer leaves: the focus moves to its row, and Escape gives it back to the grid`, async () => {
        const { bar, viewer, grid } = await open(dir);
        const before = viewer.snapshot().selection;
        press(trigger(bar, 'edit'));
        const clear = submenu(bar, 'Clear');
        if (how === 'hover, then a key') enter(clear);
        walkTo(clear);
        key(inKey);
        expect(slot()).toBe('clear.contents');
        // With a key alone, the pointer crosses the open submenu.
        if (how === 'a key alone') enter(clear);
        leave(clear);
        expect(expanded(clear)).toBe(false);
        expect(focused()).toBe(clear);
        key('Escape');
        expect(bar.querySelector('[role="menu"]')).toBeNull();
        expect(focused()).toBe(grid);
        key('ArrowDown');
        expect(viewer.snapshot().selection).not.toEqual(before);
      });

    test('the pointer leaves with a cell edit open: Escape gives the keyboard back to the edit', async () => {
      const { bar, viewer } = await open(dir);
      act(() => void viewer.beginEdit('draft'));
      const editor = focused();
      expect(editor.closest('[role="menubar"]')).toBeNull();
      press(trigger(bar, 'edit'));
      const clear = submenu(bar, 'Clear');
      enter(clear);
      expect(focused()).toBe(editor);
      walkTo(clear);
      key(inKey);
      expect(slot()).toBe('clear.contents');
      leave(clear);
      expect(focused()).toBe(clear);
      key('Escape');
      expect(focused()).toBe(editor);
      expect(viewer.snapshot().editing).toBeTruthy();
      expect(viewer.snapshot().editText).toBe('draft');
    });

    test('a press that closes it keeps the keyboard in the menu', async () => {
      const { bar } = await open(dir);
      press(trigger(bar, 'edit'));
      const clear = submenu(bar, 'Clear');
      walkTo(clear);
      key(inKey);
      expect(slot()).toBe('clear.contents');
      press(clear);
      expect(expanded(clear)).toBe(false);
      expect(focused()).toBe(clear);
    });

    test('a tap opens it, and the next tap closes it', async () => {
      const { bar, grid } = await open(dir);
      press(trigger(bar, 'edit'));
      const clear = submenu(bar, 'Clear');
      for (const shows of [true, false, true]) {
        tap(clear);
        expect(expanded(clear)).toBe(shows);
        expect(panelOf(clear).hidden).toBe(!shows);
      }
      expect(focused()).toBe(grid);
      // A pen presses as a touch does, and its hover opens nothing.
      tap(clear);
      enter(clear, 'pen');
      expect(expanded(clear)).toBe(false);
    });

    test('one submenu of "More menus" is open at a time', () =>
      inNarrowBar(async () => {
        const { bar } = await open(dir);
        await waitFor(() => expect(bar.querySelector('[data-menu-more]')).not.toBeNull());
        const more = bar.querySelector<HTMLElement>('[data-menu-more] > [role="menuitem"]')!;
        press(more);
        const [edit, view, insert] = ['Edit', 'View', 'Insert'].map((name) => submenu(bar, name));
        // The keyboard is in View, and the pointer comes over Insert.
        walkTo(view!);
        key(inKey);
        expect(panelOf(view!).contains(focused())).toBe(true);
        enter(insert!);
        expect(expanded(insert!)).toBe(true);
        expect(expanded(view!)).toBe(false);
        expect(focused()).toBe(view!);
        // A key opens View again, and Insert closes with the pointer still over it.
        key(inKey);
        expect(expanded(view!)).toBe(true);
        expect(expanded(insert!)).toBe(false);
        expect(panelOf(view!).contains(focused())).toBe(true);
        leave(insert!);
        expect(expanded(view!)).toBe(true);
        // A tap moves from submenu to submenu, and a nested one closes with its parent.
        tap(edit!);
        expect(expanded(edit!)).toBe(true);
        expect(expanded(view!)).toBe(false);
        expect(focused()).toBe(view!);
        const clear = submenu(bar, 'Clear');
        tap(clear);
        expect(expanded(clear)).toBe(true);
        expect(expanded(edit!)).toBe(true);
        tap(insert!);
        expect(expanded(insert!)).toBe(true);
        expect(expanded(edit!)).toBe(false);
        tap(edit!);
        expect(expanded(edit!)).toBe(true);
        expect(expanded(clear)).toBe(false);
      }));
  });
}
