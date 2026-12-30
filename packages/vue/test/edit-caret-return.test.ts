// The caret of an open cell edit after a menu or a toolbar popup closes. The formula bar and the
// cell editor show one edit, each with its own caret. A press that closes a popup, or that follows
// an Escape, gives the keyboard back to the field that had it, at the same caret and selection. A
// digit then goes into the reference `A1` at the caret. See the matching tests in
// packages/react/src/__tests__/edit-caret-return.test.tsx.

import { afterEach, describe, expect, test } from 'bun:test';
import { fireEvent, waitFor } from '@testing-library/react';
import { h, nextTick, shallowRef } from 'vue';
import {
  FormulaBar,
  StatusMessage,
  XlsxEditor,
  XlsxEditorContent,
  XlsxEditorMenu,
  XlsxEditorRoot,
  XlsxEditorToolbar,
  XlsxEditorViewport,
  type XlsxEditorInstance,
} from '../src/index.ts';
import { FONTS, mount, tabsShow, unmountAll } from './mount.ts';
import { groupWidth, pointerPress, stubLayout, workbook } from './toolbar-stubs.ts';

let restore = (): void => {};
afterEach(() => {
  unmountAll();
  restore();
  restore = () => {};
});

const FORMULA = '=SUM(A1)+2';
/** The caret after `A1` in the formula. */
const CARET = 7;
const WIDE = 5000;

/** One editor with a menu bar, a toolbar, a formula bar, and a formula field of the host. */
async function open(barWidth = WIDE) {
  restore();
  restore = stubLayout(groupWidth, barWidth);
  let viewer: XlsxEditorInstance | null = null;
  const book = workbook();
  const formulaBar = shallowRef(true);
  const type = (e: Event) =>
    void viewer?.setEditText((e.currentTarget as HTMLTextAreaElement).value);
  const view = mount(() =>
    h(
      XlsxEditorRoot,
      { document: book, fonts: FONTS, onReady: (e: XlsxEditorInstance) => (viewer = e) },
      () =>
        h(XlsxEditorViewport, { style: { height: '400px' } }, () => [
          h(XlsxEditorMenu),
          h(XlsxEditorToolbar),
          formulaBar.value ? h(FormulaBar) : null,
          h('textarea', { 'aria-label': 'Host field', onInput: type }),
          h(XlsxEditorContent),
          h(StatusMessage),
        ])
    )
  );
  await waitFor(() => expect(viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  await nextTick();
  const $ = (css: string) => view.container.querySelector<HTMLElement>(css)!;
  return {
    viewer: viewer!,
    removeFormulaBar: async () => {
      formulaBar.value = false;
      await nextTick();
    },
    bar: view.getByLabelText('Cell content') as HTMLTextAreaElement,
    hostField: view.getByLabelText('Host field') as HTMLTextAreaElement,
    cell: $('.xlsx-cell-editor') as HTMLTextAreaElement,
    grid: $('.xlsx-scroller'),
    toolbar: $('.xlsx-toolbar'),
    menu: (id: string) => $(`[data-menu="${id}"] > [role="menuitem"]`),
    button: (name: string | RegExp) => view.getByRole('button', { name }),
    option: (name: string) => view.getByRole('option', { name }),
    field: (name: string) => view.getByRole('textbox', { name }),
    popup: () => view.container.querySelector('[role="menubar"] [role="menu"], [data-popup]'),
  };
}
type Opened = Awaited<ReturnType<typeof open>>;

async function key(k: string) {
  fireEvent.keyDown(document.activeElement!, { key: k });
  await nextTick();
  await nextTick();
}

/** Type the formula in `field`, and select from `start` to `end` there. */
async function edit(field: HTMLTextAreaElement, start = CARET, end = start, backward = false) {
  field.focus();
  fireEvent.input(field, { target: { value: FORMULA } });
  await nextTick();
  field.setSelectionRange(start, end, backward ? 'backward' : 'forward');
}

/** Type `text` at the selection of the field that has the keyboard, as a browser does. */
async function typeText(text: string) {
  const el = document.activeElement as HTMLTextAreaElement;
  const next = `${el.value.slice(0, el.selectionStart)}${text}${el.value.slice(el.selectionEnd)}`;
  fireEvent.input(el, { target: { value: next } });
  await nextTick();
}

/** Press `trigger`, and move the keyboard into its popup with ArrowDown. */
async function enter(trigger: HTMLElement) {
  await pointerPress(trigger);
  const from = document.activeElement;
  await key('ArrowDown');
  await waitFor(() => expect(document.activeElement).not.toBe(from));
  expect(trigger.parentElement!.contains(document.activeElement)).toBe(true);
}

/** The keyboard is in `field` at the caret, and a digit goes there. */
async function expectCaret({ viewer, popup }: Opened, field: HTMLElement) {
  expect(popup()).toBeNull();
  expect(document.activeElement).toBe(field);
  await typeText('5');
  expect(viewer.snapshot().editText).toBe('=SUM(A15)+2');
}

type Where = (o: Opened) => HTMLElement;
/** The triggers of a menu, a list, a color picker, and a menu of the toolbar. */
const TRIGGERS: readonly (readonly [string, Where])[] = [
  ['the Edit menu', (o) => o.menu('edit')],
  ['the number format list', (o) => o.button(/^Number format/)],
  ['the fill color picker', (o) => o.button('Fill color options')],
  ['the cells menu', (o) => o.button('Insert and delete')],
];

describe('the caret of a formula bar edit after a popup closes', () => {
  test.each(TRIGGERS)('a second press on %s keeps it', async (_name, of) => {
    const o = await open();
    await edit(o.bar);
    // Twice: the first return keeps the field for the next one.
    for (let i = 0; i < 2; i += 1) {
      await enter(of(o));
      await pointerPress(of(o));
      expect(o.popup()).toBeNull();
      expect(document.activeElement).toBe(o.bar);
    }
    await expectCaret(o, o.bar);
  });

  test.each(TRIGGERS)('a press on the empty toolbar closes %s and keeps it', async (_name, of) => {
    const o = await open();
    await edit(o.bar);
    await enter(of(o));
    await pointerPress(o.toolbar);
    await expectCaret(o, o.bar);
  });

  test.each(TRIGGERS)('Escape in %s and a press on the toolbar keep it', async (_name, of) => {
    const o = await open();
    await edit(o.bar);
    await enter(of(o));
    await key('Escape');
    expect(o.popup()).toBeNull();
    await pointerPress(o.toolbar);
    await expectCaret(o, o.bar);
  });

  test('Escape, and a new press on the same list, open it and close it with the caret kept', async () => {
    const o = await open();
    const list = o.button(/^Number format/);
    await edit(o.bar);
    await enter(list);
    await key('Escape');
    expect(document.activeElement).toBe(list);
    await pointerPress(list);
    expect(list.getAttribute('aria-expanded')).toBe('true');
    expect(document.activeElement).toBe(o.bar);
    await pointerPress(list);
    await expectCaret(o, o.bar);
  });

  test('a press on another popup opens it, and its second press keeps the caret', async () => {
    const o = await open();
    const list = o.button(/^Number format/);
    await edit(o.bar);
    await enter(o.menu('edit'));
    await enter(list);
    await enter(o.menu('format'));
    await pointerPress(o.menu('format'));
    await expectCaret(o, o.bar);
  });

  test('the "More" panel and a list in it keep it', async () => {
    const o = await open(390);
    const more = o.button('More');
    for (const by of ['press', 'toolbar', 'Escape'] as const) {
      await edit(o.bar);
      await enter(more);
      await enter(o.button(/^Number format/));
      if (by === 'Escape') {
        await key('Escape');
        await key('Escape');
        expect(document.activeElement).toBe(more);
      }
      await pointerPress(by === 'press' ? more : o.toolbar);
      await expectCaret(o, o.bar);
      o.viewer.cancelEdit();
    }
  });

  test('a menu row that leaves the edit open keeps it', async () => {
    const o = await open();
    await edit(o.bar);
    await enter(o.menu('view'));
    const row = document.querySelector<HTMLElement>('[role="menu"] [data-slot="view.zoomIn"]')!;
    await pointerPress(row);
    expect(o.viewer.snapshot().zoom).toBeGreaterThan(1);
    await expectCaret(o, o.bar);
  });

  test('a choice that the edit refuses keeps the text and the caret', async () => {
    const o = await open();
    await edit(o.bar);
    fireEvent.input(o.bar, { target: { value: '=SUM((' } });
    await nextTick();
    o.bar.setSelectionRange(5, 5);
    await enter(o.button(/^Number format/));
    fireEvent.click(o.option('Short date'));
    await nextTick();
    expect(o.viewer.snapshot().refusal).not.toBeNull();
    expect(o.popup()).toBeNull();
    expect(document.activeElement).toBe(o.bar);
    expect([o.bar.value, o.bar.selectionStart]).toEqual(['=SUM((', 5]);
  });

  // The dialog commits the edit, so no edit is left to take the keyboard.
  test('after a cancel of the number format dialog, a press gives it to the grid', async () => {
    const o = await open();
    const list = o.button(/^Number format/);
    await edit(o.bar);
    await enter(list);
    const more = o.button('More number formats…');
    more.focus();
    fireEvent.click(more);
    await nextTick();
    fireEvent.keyDown(o.field('Format code'), { key: 'Escape' });
    await nextTick();
    expect(document.activeElement).toBe(list);
    expect(o.viewer.snapshot().editing).toBe(false);
    await pointerPress(o.toolbar);
    expect(document.activeElement).toBe(o.grid);
    await key('5');
    expect(o.viewer.snapshot().editText).toBe('5');
  });

  test('a selection keeps its ends and its direction', async () => {
    const o = await open();
    for (const of of [TRIGGERS[0]![1], TRIGGERS[1]![1]]) {
      await edit(o.bar, 5, CARET, true);
      await enter(of(o));
      await pointerPress(of(o));
      expect(document.activeElement).toBe(o.bar);
      const { selectionStart, selectionEnd, selectionDirection } = o.bar;
      expect([selectionStart, selectionEnd, selectionDirection]).toEqual([5, CARET, 'backward']);
      await typeText('B9');
      expect(o.viewer.snapshot().editText).toBe('=SUM(B9)+2');
    }
  });
});

describe('the field that takes the keyboard after a popup closes', () => {
  test.each(TRIGGERS)('the cell editor keeps its own caret after %s', async (_name, of) => {
    const o = await open();
    // The formula bar had the keyboard before, with no edit and then with an earlier edit.
    o.bar.focus();
    await edit(o.bar);
    o.viewer.cancelEdit();
    void o.viewer.beginEdit();
    await edit(o.cell);
    await enter(of(o));
    await pointerPress(of(o));
    await expectCaret(o, o.cell);
  });

  test('a field of the host that types the edit takes it back', async () => {
    const o = await open();
    await edit(o.hostField);
    await enter(o.menu('edit'));
    await pointerPress(o.menu('edit'));
    await expectCaret(o, o.hostField);
  });

  test('with no open edit, the grid takes it, also after a focus in the formula bar', async () => {
    const o = await open();
    for (const of of [TRIGGERS[0]![1], TRIGGERS[1]![1]]) {
      o.bar.focus();
      await enter(of(o));
      await pointerPress(of(o));
      expect(document.activeElement).toBe(o.grid);
      expect(o.viewer.snapshot().editing).toBe(false);
    }
  });

  test('a formula bar that left the page gives it to the cell editor', async () => {
    const o = await open();
    await edit(o.bar);
    await enter(o.menu('edit'));
    await o.removeFormulaBar();
    expect(o.bar.isConnected).toBe(false);
    await pointerPress(o.menu('edit'));
    expect(document.activeElement).toBe(o.cell);
    expect(o.viewer.snapshot().editText).toBe(FORMULA);
  });

  test('a press on a field of the page and in the grid keep their own rules', async () => {
    const o = await open();
    await edit(o.bar);
    await enter(o.menu('edit'));
    await pointerPress(o.hostField);
    expect(document.activeElement).toBe(o.hostField);
    expect(o.popup()).toBeNull();
    expect(o.viewer.snapshot().editText).toBe(FORMULA);
  });
});

test('two editors keep their own caret', async () => {
  restore = stubLayout(groupWidth, WIDE);
  const viewers: Record<string, XlsxEditorInstance> = {};
  const books: Record<string, Uint8Array> = { a: workbook(), b: workbook() };
  const view = mount(() =>
    ['a', 'b'].map((name) =>
      h('div', { key: name, 'data-test-editor': name, style: { height: '400px' } }, [
        h(XlsxEditor, {
          document: books[name],
          fonts: FONTS,
          onReady: (e: XlsxEditorInstance) => (viewers[name] = e),
        }),
      ])
    )
  );
  await tabsShow(view, 2);
  const $ = (name: string, css: string) =>
    view.container.querySelector<HTMLElement>(`[data-test-editor="${name}"] ${css}`)!;
  const LIST = '[data-slot="number.format"]';
  const field = (name: string) => $(name, '.xlsx-cell-content') as HTMLTextAreaElement;
  const list = (name: string) => {
    const el = $(name, LIST);
    return el.matches('button') ? el : el.querySelector<HTMLElement>('button')!;
  };
  await edit(field('a'));
  await edit(field('b'), 5);
  for (const [name, caret] of [
    ['a', CARET],
    ['b', 5],
  ] as const) {
    field(name).focus();
    await enter(list(name));
    await pointerPress(list(name));
    expect(document.activeElement).toBe(field(name));
    expect(field(name).selectionStart).toBe(caret);
  }
  // A press in the other editor closes the list and moves no focus into either edit.
  await enter(list('b'));
  await pointerPress($('a', '.xlsx-toolbar'));
  expect(document.querySelector('[data-popup]')).toBeNull();
  expect(document.activeElement).not.toBe(field('a'));
  expect(document.activeElement).not.toBe(field('b'));
  expect(viewers.a!.snapshot().editText).toBe(FORMULA);
  expect(viewers.b!.snapshot().editText).toBe(FORMULA);
});
