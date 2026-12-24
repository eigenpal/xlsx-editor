/** @jsxImportSource react */
// A press on the demo top bar (`top-bar-press.ts`), in happy-dom (`demo-harness.tsx`). A browser
// moves the focus to the page body on a `mousedown` that nothing stops. happy-dom moves no focus,
// so these tests read whether the press was stopped. The real focus, in both demos, is a step of
// the browser check (`scripts/verify-demo-submenus.ts`).
//
// ECMA-376 describes no pointer or focus, so this file holds the rule: a press on the empty space
// of the top bar leaves the keyboard in the grid, the open cell edit, or the formula bar.

import { afterEach, describe, expect, test } from 'bun:test';
import { act, cleanup } from '@testing-library/react';
import { keepEditorFocus } from '../top-bar-press.ts';
import { mountDemo } from './demo-harness.tsx';

afterEach(cleanup);

const inBar = (selector: string) =>
  document.querySelector<HTMLElement>(`.demo-topbar${selector ? ` ${selector}` : ''}`)!;

/** Presses `el`. Whether the press leaves the focus where it is. */
function keepsFocus(el: Element, button = 0): boolean {
  const e = new MouseEvent('mousedown', { bubbles: true, cancelable: true, button });
  act(() => void el.dispatchEvent(e));
  return e.defaultPrevented;
}

/** The places of the top bar that hold no control. */
const EMPTY = ['', '.demo-topbar__divider', '.demo-topbar__actions', '.demo-file__ext'];

describe('a press on the demo top bar', () => {
  test('on empty space, keeps the focus of the grid, the cell edit, and the formula bar', async () => {
    const demo = await mountDemo();
    act(() => demo.grid.focus());
    for (const place of EMPTY) expect([place, keepsFocus(inBar(place))]).toEqual([place, true]);
    expect(keepsFocus(inBar(''), 2)).toBe(true);

    demo.typeInGrid('=SUM(L11', false);
    const input = document.querySelector<HTMLTextAreaElement>('.xlsx-cell-editor')!;
    expect(document.activeElement).toBe(input);
    expect(keepsFocus(inBar(''))).toBe(true);
    expect([input.hidden, input.value]).toEqual([false, '=SUM(L11']);
    // Escape dismisses the argument hint first. The cell keeps the keyboard and the draft.
    const hint = () => document.querySelector('.xlsx-formula-menu-signature');
    expect(hint()).not.toBeNull();
    demo.key('Escape');
    expect(hint()).toBeNull();
    expect(document.activeElement).toBe(input);
    expect([input.hidden, input.value]).toEqual([false, '=SUM(L11']);
    demo.key('Escape');
    expect(input.hidden).toBe(true);

    for (const field of [demo.content, demo.nameBox]) {
      act(() => field.focus());
      expect(keepsFocus(inBar(''))).toBe(true);
    }
  });

  test('in view only, keeps the focus of the grid', async () => {
    const demo = await mountDemo();
    act(() => demo.viewOnlyBox.click());
    act(() => demo.grid.focus());
    expect(demo.grid.getAttribute('aria-readonly')).toBe('true');
    expect(keepsFocus(inBar(''))).toBe(true);
  });

  test('that closes a menu with the focus in it, leaves the keyboard in the grid', async () => {
    const demo = await mountDemo();
    const edit = inBar('[data-menu="edit"] > [role="menuitem"]');
    act(() => edit.click());
    const row = inBar('[data-menu="edit"] > [role="menu"] [role="menuitem"]');
    act(() => row.focus());
    expect(document.activeElement).toBe(row);
    // A browser sends `pointerdown` first: the menu closes on it and gives the focus to the grid.
    const down = new PointerEvent('pointerdown', { bubbles: true, cancelable: true });
    act(() => void inBar('').dispatchEvent(down));
    expect(edit.getAttribute('aria-expanded')).toBe('false');
    expect(document.activeElement).toBe(demo.grid);
    expect(keepsFocus(inBar(''))).toBe(true);
  });

  test('on a link, a label, or a field, and with the middle button, keeps its default action', async () => {
    const demo = await mountDemo();
    act(() => demo.grid.focus());
    for (const control of ['a.demo-brand', 'a.demo-brand svg', 'label', 'input.demo-file__name'])
      expect([control, keepsFocus(inBar(control))]).toEqual([control, false]);
    expect(keepsFocus(inBar(''), 1)).toBe(false);
  });

  test('with the focus in the workbook name or on the page, moves the focus as before', async () => {
    const demo = await mountDemo();
    act(() => inBar('input.demo-file__name').focus());
    expect(keepsFocus(inBar(''))).toBe(false);
    act(() => demo.viewOnlyBox.focus());
    expect(keepsFocus(inBar(''))).toBe(false);
    act(() => (document.activeElement as HTMLElement).blur());
    expect(keepsFocus(inBar(''))).toBe(false);
  });

  test('works in a shadow root, and leaves the focus of another editor alone', () => {
    const page = (root: ParentNode & Node) => {
      const editor = document.createElement('div');
      editor.className = 'xlsx-editor';
      const bar = document.createElement('header');
      const grid = document.createElement('div');
      grid.className = 'xlsx-surface';
      grid.tabIndex = 0;
      editor.append(bar, grid);
      bar.addEventListener('mousedown', keepEditorFocus);
      root.append(editor);
      return { bar, grid };
    };
    const host = document.createElement('div');
    document.body.append(host);
    try {
      const shadow = page(host.attachShadow({ mode: 'open' }));
      shadow.grid.focus();
      expect(keepsFocus(shadow.bar)).toBe(true);
      const light = document.createElement('div');
      document.body.append(light);
      const [first, second] = [page(light), page(light)];
      second.grid.focus();
      expect([keepsFocus(first.bar), keepsFocus(second.bar)]).toEqual([false, true]);
      light.remove();
    } finally {
      host.remove();
    }
  });
});
