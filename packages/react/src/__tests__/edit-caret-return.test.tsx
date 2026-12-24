/** @jsxImportSource react */
// The caret of an open cell edit after a menu or a toolbar popup closes. The formula bar and the
// cell editor show one edit, each with its own caret. A press that closes a popup, or that follows
// an Escape, gives the keyboard back to the field that had it, at the same caret and selection. A
// digit then goes into the reference `A1` at the caret. See the matching tests in
// packages/vue/test/edit-caret-return.test.ts.

import { afterEach, describe, expect, test } from 'bun:test';
import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react';
import { XlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { FONTS, groupWidth, pointerPress, stubLayout, workbook } from './toolbar-stubs.tsx';

let restore = (): void => {};
afterEach(() => {
  cleanup();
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
  const tree = (bar: boolean) => (
    <XlsxEditor.Root document={book} fonts={FONTS} onReady={(v) => (viewer = v)}>
      <XlsxEditor.Viewport style={{ height: 400 }}>
        <XlsxEditor.Menu />
        <XlsxEditor.Toolbar />
        {bar ? <XlsxEditor.FormulaBar /> : null}
        <textarea aria-label="Host field" onChange={(e) => type(e.currentTarget.value)} />
        <XlsxEditor.Content />
        <XlsxEditor.StatusMessage />
      </XlsxEditor.Viewport>
    </XlsxEditor.Root>
  );
  const type = (text: string) => void viewer?.setEditText(text);
  const view = render(tree(true));
  await waitFor(() => expect(viewer?.snapshot().status).toBe('ready'), { timeout: 5000 });
  const $ = (css: string) => view.container.querySelector<HTMLElement>(css)!;
  return {
    viewer: viewer!,
    removeFormulaBar: () => view.rerender(tree(false)),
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

const key = (k: string) => fireEvent.keyDown(document.activeElement!, { key: k });

/** Type the formula in `field`, and select from `start` to `end` there. */
function edit(field: HTMLTextAreaElement, start = CARET, end = start, backward = false) {
  act(() => field.focus());
  fireEvent.input(field, { target: { value: FORMULA } });
  field.setSelectionRange(start, end, backward ? 'backward' : 'forward');
}

/** Type `text` at the selection of the field that has the keyboard, as a browser does. */
function typeText(text: string) {
  const el = document.activeElement as HTMLTextAreaElement;
  const next = `${el.value.slice(0, el.selectionStart)}${text}${el.value.slice(el.selectionEnd)}`;
  fireEvent.input(el, { target: { value: next } });
}

/** Press `trigger`, and move the keyboard into its popup with ArrowDown. */
async function enter(trigger: HTMLElement) {
  pointerPress(trigger);
  const from = document.activeElement;
  key('ArrowDown');
  await waitFor(() => expect(document.activeElement).not.toBe(from));
  expect(trigger.parentElement!.contains(document.activeElement)).toBe(true);
}

/** The keyboard is in `field` at the caret, and a digit goes there. */
function expectCaret({ viewer, popup }: Opened, field: HTMLElement) {
  expect(popup()).toBeNull();
  expect(document.activeElement).toBe(field);
  typeText('5');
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
    edit(o.bar);
    // Twice: the first return keeps the field for the next one.
    for (let i = 0; i < 2; i += 1) {
      await enter(of(o));
      pointerPress(of(o));
      expect(o.popup()).toBeNull();
      expect(document.activeElement).toBe(o.bar);
    }
    expectCaret(o, o.bar);
  });

  test.each(TRIGGERS)('a press on the empty toolbar closes %s and keeps it', async (_name, of) => {
    const o = await open();
    edit(o.bar);
    await enter(of(o));
    pointerPress(o.toolbar);
    expectCaret(o, o.bar);
  });

  test.each(TRIGGERS)('Escape in %s and a press on the toolbar keep it', async (_name, of) => {
    const o = await open();
    edit(o.bar);
    await enter(of(o));
    key('Escape');
    expect(o.popup()).toBeNull();
    pointerPress(o.toolbar);
    expectCaret(o, o.bar);
  });

  test('Escape, and a new press on the same list, open it and close it with the caret kept', async () => {
    const o = await open();
    const list = o.button(/^Number format/);
    edit(o.bar);
    await enter(list);
    key('Escape');
    expect(document.activeElement).toBe(list);
    pointerPress(list);
    expect(list.getAttribute('aria-expanded')).toBe('true');
    expect(document.activeElement).toBe(o.bar);
    pointerPress(list);
    expectCaret(o, o.bar);
  });

  test('a press on another popup opens it, and its second press keeps the caret', async () => {
    const o = await open();
    const list = o.button(/^Number format/);
    edit(o.bar);
    await enter(o.menu('edit'));
    await enter(list);
    await enter(o.menu('format'));
    pointerPress(o.menu('format'));
    expectCaret(o, o.bar);
  });

  test('the "More" panel and a list in it keep it', async () => {
    const o = await open(390);
    const more = o.button('More');
    for (const by of ['press', 'toolbar', 'Escape'] as const) {
      edit(o.bar);
      await enter(more);
      await enter(o.button(/^Number format/));
      if (by === 'Escape') {
        key('Escape');
        key('Escape');
        expect(document.activeElement).toBe(more);
      }
      pointerPress(by === 'press' ? more : o.toolbar);
      expectCaret(o, o.bar);
      act(() => o.viewer.cancelEdit());
    }
  });

  test('a menu row that leaves the edit open keeps it', async () => {
    const o = await open();
    edit(o.bar);
    await enter(o.menu('view'));
    const row = document.querySelector<HTMLElement>('[role="menu"] [data-slot="view.zoomIn"]')!;
    pointerPress(row);
    expect(o.viewer.snapshot().zoom).toBeGreaterThan(1);
    expectCaret(o, o.bar);
  });

  test('a choice that the edit refuses keeps the text and the caret', async () => {
    const o = await open();
    edit(o.bar);
    fireEvent.input(o.bar, { target: { value: '=SUM((' } });
    o.bar.setSelectionRange(5, 5);
    await enter(o.button(/^Number format/));
    fireEvent.click(o.option('Short date'));
    expect(o.viewer.snapshot().refusal).not.toBeNull();
    expect(o.popup()).toBeNull();
    expect(document.activeElement).toBe(o.bar);
    expect([o.bar.value, o.bar.selectionStart]).toEqual(['=SUM((', 5]);
  });

  // The dialog commits the edit, so no edit is left to take the keyboard.
  test('after a cancel of the number format dialog, a press gives it to the grid', async () => {
    const o = await open();
    const list = o.button(/^Number format/);
    edit(o.bar);
    await enter(list);
    const more = o.button('More number formats…');
    more.focus();
    fireEvent.click(more);
    fireEvent.keyDown(o.field('Format code'), { key: 'Escape' });
    expect(document.activeElement).toBe(list);
    expect(o.viewer.snapshot().editing).toBe(false);
    pointerPress(o.toolbar);
    expect(document.activeElement).toBe(o.grid);
    key('5');
    expect(o.viewer.snapshot().editText).toBe('5');
  });

  test('a selection keeps its ends and its direction', async () => {
    const o = await open();
    for (const of of [TRIGGERS[0]![1], TRIGGERS[1]![1]]) {
      edit(o.bar, 5, CARET, true);
      await enter(of(o));
      pointerPress(of(o));
      expect(document.activeElement).toBe(o.bar);
      const { selectionStart, selectionEnd, selectionDirection } = o.bar;
      expect([selectionStart, selectionEnd, selectionDirection]).toEqual([5, CARET, 'backward']);
      typeText('B9');
      expect(o.viewer.snapshot().editText).toBe('=SUM(B9)+2');
    }
  });
});

describe('the field that takes the keyboard after a popup closes', () => {
  test.each(TRIGGERS)('the cell editor keeps its own caret after %s', async (_name, of) => {
    const o = await open();
    // The formula bar had the keyboard before, with no edit and then with an earlier edit.
    act(() => o.bar.focus());
    edit(o.bar);
    act(() => o.viewer.cancelEdit());
    act(() => void o.viewer.beginEdit());
    edit(o.cell);
    await enter(of(o));
    pointerPress(of(o));
    expectCaret(o, o.cell);
  });

  test('a field of the host that types the edit takes it back', async () => {
    const o = await open();
    edit(o.hostField);
    await enter(o.menu('edit'));
    pointerPress(o.menu('edit'));
    expectCaret(o, o.hostField);
  });

  test('with no open edit, the grid takes it, also after a focus in the formula bar', async () => {
    const o = await open();
    for (const of of [TRIGGERS[0]![1], TRIGGERS[1]![1]]) {
      act(() => o.bar.focus());
      await enter(of(o));
      pointerPress(of(o));
      expect(document.activeElement).toBe(o.grid);
      expect(o.viewer.snapshot().editing).toBe(false);
    }
  });

  test('a formula bar that left the page gives it to the cell editor', async () => {
    const o = await open();
    edit(o.bar);
    await enter(o.menu('edit'));
    o.removeFormulaBar();
    expect(o.bar.isConnected).toBe(false);
    pointerPress(o.menu('edit'));
    expect(document.activeElement).toBe(o.cell);
    expect(o.viewer.snapshot().editText).toBe(FORMULA);
  });

  test('a press on a field of the page and in the grid keep their own rules', async () => {
    const o = await open();
    edit(o.bar);
    await enter(o.menu('edit'));
    pointerPress(o.hostField);
    expect(document.activeElement).toBe(o.hostField);
    expect(o.popup()).toBeNull();
    expect(o.viewer.snapshot().editText).toBe(FORMULA);
  });
});

test('two editors keep their own caret', async () => {
  restore = stubLayout(groupWidth, WIDE);
  const viewers: Record<string, XlsxEditorInstance> = {};
  const view = render(
    <>
      {['a', 'b'].map((name) => (
        <div key={name} data-test-editor={name} style={{ height: 400 }}>
          <XlsxEditor document={workbook()} fonts={FONTS} onReady={(v) => (viewers[name] = v)} />
        </div>
      ))}
    </>
  );
  await waitFor(() => expect(view.getAllByRole('tab').length).toBe(2), { timeout: 5000 });
  const $ = (name: string, css: string) =>
    view.container.querySelector<HTMLElement>(`[data-test-editor="${name}"] ${css}`)!;
  const LIST = '[data-slot="number.format"]';
  const field = (name: string) => $(name, '.xlsx-cell-content') as HTMLTextAreaElement;
  const list = (name: string) => {
    const el = $(name, LIST);
    return el.matches('button') ? el : el.querySelector<HTMLElement>('button')!;
  };
  edit(field('a'));
  edit(field('b'), 5);
  for (const [name, caret] of [
    ['a', CARET],
    ['b', 5],
  ] as const) {
    act(() => field(name).focus());
    await enter(list(name));
    pointerPress(list(name));
    expect(document.activeElement).toBe(field(name));
    expect(field(name).selectionStart).toBe(caret);
  }
  // A press in the other editor closes the list and moves no focus into either edit.
  await enter(list('b'));
  pointerPress($('a', '.xlsx-toolbar'));
  expect(document.querySelector('[data-popup]')).toBeNull();
  expect(document.activeElement).not.toBe(field('a'));
  expect(document.activeElement).not.toBe(field('b'));
  expect(viewers.a!.snapshot().editText).toBe(FORMULA);
  expect(viewers.b!.snapshot().editText).toBe(FORMULA);
});
