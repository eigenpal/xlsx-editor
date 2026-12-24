// Pick or resize a reference, press F4 and choose a function in the formula bar.
// After each render, check the caret and the text after the reference.

import { afterAll, afterEach, beforeAll, describe, expect, test } from 'bun:test';
import { fireEvent, waitFor } from '@testing-library/react';
import { h, nextTick } from 'vue';
import { strFromU8, unzipSync } from 'fflate';
import { buildXlsx, c, row } from '../../../scripts/fixtures/builder.ts';
import { XlsxEditor, type XlsxEditorInstance } from '../src/index.ts';
import { FONTS, mount, tabsShow, unmountAll } from './mount.ts';

afterEach(unmountAll);

// happy-dom lays nothing out, so the grid has this size.
const SIZE = { clientWidth: 900, clientHeight: 400 };
const dimensions = new Map<string, PropertyDescriptor | undefined>();
beforeAll(() => {
  for (const [key, size] of Object.entries(SIZE)) {
    dimensions.set(key, Object.getOwnPropertyDescriptor(HTMLElement.prototype, key));
    Object.defineProperty(HTMLElement.prototype, key, {
      configurable: true,
      get(this: HTMLElement) {
        return this.classList.contains('xlsx-scroller') ? size : 0;
      },
    });
  }
});
afterAll(() => {
  for (const [key, descriptor] of dimensions) {
    if (descriptor) Object.defineProperty(HTMLElement.prototype, key, descriptor);
    else Reflect.deleteProperty(HTMLElement.prototype, key);
  }
  dimensions.clear();
});

/** `execCommand('insertText')` as a browser runs it: happy-dom has none. */
function insertText(command: string, _ui: boolean, text: string): boolean {
  const el = document.activeElement as HTMLTextAreaElement;
  if (command !== 'insertText' || el.tagName !== 'TEXTAREA') return false;
  const { value, selectionStart: from, selectionEnd: to } = el;
  const set = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value')!.set!;
  // As typing does, past the value that a framework tracks on the element.
  set.call(el, value.slice(0, from) + text + value.slice(to));
  el.setSelectionRange(from + text.length, from + text.length);
  el.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
  return true;
}
const page = document as { execCommand?: unknown };
const originalCommand = Object.getOwnPropertyDescriptor(page, 'execCommand');
afterEach(() => {
  if (originalCommand) Object.defineProperty(page, 'execCommand', originalCommand);
  else delete page.execCommand;
});

/** A pointer event at the middle of a cell of the painted grid. */
function pointer(
  root: Element,
  type: string,
  col: number,
  line: number,
  buttons: number,
  init: PointerEventInit = {}
): void {
  const n = (el: Element | null, side: 'left' | 'top' | 'width' | 'height') =>
    Number.parseFloat((el as HTMLElement).style[side]);
  const heads = root.querySelector('.xlsx-column-heads')!;
  const lines = root.querySelector('.xlsx-row-heads')!;
  const colHead = heads.querySelector(`[data-col="${col}"]`);
  const rowHead = lines.querySelector(`[data-row="${line}"]`);
  root.querySelector('.xlsx-stage')!.dispatchEvent(
    new PointerEvent(type, {
      bubbles: true,
      cancelable: true,
      pointerId: 1,
      pointerType: 'mouse',
      button: type === 'pointermove' ? -1 : 0,
      buttons,
      clientX: n(heads, 'left') + n(colHead, 'left') + n(colHead, 'width') / 2,
      clientY: n(lines, 'top') + n(rowHead, 'top') + n(rowHead, 'height') / 2,
      ...init,
    })
  );
}

const FORMULA = '=SUM(B1:B2)*2';
const workbook = buildXlsx({
  sheets: [
    {
      name: 'First',
      headings: true,
      rows: row(1, [c('B1', 1), c('C1', 2), `<c r="D1"><f>${FORMULA.slice(1)}</f><v>2</v></c>`]),
    },
    { name: 'Second', headings: true, rows: row(1, [c('A1', 1)]) },
  ],
});

async function open(onSave?: (bytes: Uint8Array) => void) {
  let editor: XlsxEditorInstance | null = null;
  const view = mount(() =>
    h('div', { style: { height: '400px' } }, [
      h(XlsxEditor, {
        document: workbook,
        fonts: FONTS,
        onReady: (v: XlsxEditorInstance) => (editor = v),
        ...(onSave ? { onSave } : {}),
      }),
    ])
  );
  await tabsShow(view);
  const root = view.container;
  const ed = editor! as XlsxEditorInstance;
  ed.select({ row: 0, col: 3 });
  await waitFor(() => expect(root.querySelector('[data-row="6"]')).not.toBeNull());
  const field = view.getByLabelText('Cell content') as HTMLTextAreaElement;
  field.focus();
  const send = async (
    type: string,
    col: number,
    line: number,
    buttons: number,
    init?: PointerEventInit
  ) => {
    pointer(root, type, col, line, buttons, init);
    await nextTick();
  };
  const press = async (key: string) => {
    fireEvent.keyDown(field, { key });
    await nextTick();
  };
  return { ed, field, send, press, root };
}

test('a suggested function waits for the choice of the user', async () => {
  const { ed, field, press } = await open();
  page.execCommand = insertText;
  const type = async (text: string) => {
    field.setSelectionRange(0, field.value.length);
    insertText('insertText', false, text);
    await nextTick();
  };
  const row = () => document.querySelector('.xlsx-formula-menu-group [role="option"]');
  await type('=IF(B1>0,AVERGE');
  expect(document.querySelector('.xlsx-formula-menu-advice')?.textContent).toBe(
    'Did you mean? To choose, press Down Arrow, then Enter.'
  );
  expect(row()?.getAttribute('aria-selected')).toBe('false');
  expect(field.hasAttribute('aria-activedescendant')).toBe(false);
  await press('ArrowDown');
  expect(field.getAttribute('aria-activedescendant')).toBe(row()!.id);
  await press('Enter');
  expect(field.value).toBe('=IF(B1>0,AVERAGE(');
  // With no choice, Enter keeps the text of the user.
  await type('=total');
  expect(row()?.textContent).toStartWith('SUM(');
  await press('Enter');
  expect(ed.snapshot().editing).toBe(false);
  ed.select({ row: 0, col: 3 });
  await nextTick();
  expect(field.value).toBe('=total');
});

test('a stored formula shows its references with and without the keyboard in the field', async () => {
  const { ed, field, root } = await open();
  const shown = () =>
    ['ink-mark', 'outline'].map((name) => root.querySelectorAll(`.xlsx-formula-${name}`).length);
  expect(shown()).toEqual([1, 1]);
  expect(ed.snapshot().editing).toBe(false);
  ed.select({ row: 0, col: 1 });
  await nextTick();
  expect(shown()).toEqual([0, 0]);
  ed.select({ row: 0, col: 3 });
  await waitFor(() => expect(shown()).toEqual([1, 1]));
  field.blur();
  expect(shown()).toEqual([1, 1]);
  // The keyboard is not in the field: each selected formula still gets its marks.
  ed.select({ row: 0, col: 1 });
  expect(shown()).toEqual([0, 0]);
  ed.select({ row: 0, col: 3 });
  await waitFor(() => expect(shown()).toEqual([1, 1]));
  expect(ed.snapshot().editing).toBe(false);
  expect(ed.snapshot().canUndo).toBe(false);
});

test('the field of another workbook takes a function', async () => {
  const { ed, field, root } = await open();
  await ed.load(workbook);
  await nextTick();
  const next = root.querySelector('.xlsx-cell-content') as HTMLTextAreaElement;
  expect(next === field).toBe(false);
  next.focus();
  next.value = '=su';
  next.setSelectionRange(3, 3);
  fireEvent.input(next);
  await nextTick();
  fireEvent.keyDown(next, { key: 'Tab' });
  await nextTick();
  expect([next.value, ed.snapshot().editing]).toEqual(['=SUM(', true]);
});

/** Type `text` in the field, with the caret at `at`. */
async function typeText(field: HTMLTextAreaElement, text: string, at: number) {
  field.value = text;
  field.setSelectionRange(at, at);
  fireEvent.input(field);
  await nextTick();
  field.setSelectionRange(at, at);
}

test('the arrow keys pick a range in the field, and Enter commits it', async () => {
  const { ed, field, press } = await open();
  ed.select({ row: 1, col: 3 });
  await nextTick();
  await typeText(field, '=SUM(', 5);
  await press('ArrowLeft');
  fireEvent.keyDown(field, { key: 'ArrowUp', shiftKey: true });
  await nextTick();
  expect([field.value, field.selectionStart]).toEqual(['=SUM(C1:C2', 10]);
  expect(ed.snapshot().editText).toBe('=SUM(C1:C2');
  // After F2 the browser moves the caret.
  await press('F2');
  expect(fireEvent.keyDown(field, { key: 'ArrowLeft' })).toBe(true);
  await typeText(field, '=SUM(C1:C2)', 11);
  await press('Enter');
  ed.select({ row: 1, col: 3 });
  await nextTick();
  expect(ed.snapshot().activeCell?.content).toBe('=SUM(C1:C2)');
});

test('Left and Right in the open function list move the caret and keep the formula', async () => {
  const { ed, field, root } = await open();
  ed.select({ row: 1, col: 3 });
  await nextTick();
  const cell = root.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement;
  for (const input of [cell, field]) {
    if (input === cell) ed.beginEdit('', 'enter');
    input.focus();
    await typeText(input, '=SUM(L11)', 4);
    fireEvent.keyUp(input, { key: 'M' });
    await nextTick();
    expect(document.querySelectorAll('[role="option"]').length).toBeGreaterThan(1);
    // The browser moves the caret at a key that keeps its default. The list closes at once.
    for (const [key, to] of [
      ['ArrowRight', 5],
      ['ArrowRight', 6],
      ['ArrowLeft', 5],
    ] as const) {
      expect(fireEvent.keyDown(input, { key })).toBe(true);
      await nextTick();
      input.setSelectionRange(to, to);
      fireEvent.keyUp(input, { key });
      await nextTick();
    }
    const s = ed.snapshot();
    expect([input.value, input.selectionStart, s.editText]).toEqual(['=SUM(L11)', 5, '=SUM(L11)']);
    expect([s.selection?.active, s.canUndo]).toEqual([{ row: 1, col: 3 }, false]);
    expect(document.activeElement).toBe(input);
    ed.cancelEdit();
    await nextTick();
  }
});

test('F1 hides the function help of the cell and of the field, and keeps the formula', async () => {
  const { ed, field, root } = await open();
  ed.select({ row: 1, col: 3 });
  await nextTick();
  const cell = root.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement;
  const notes = () => document.querySelectorAll('.xlsx-formula-help-note').length;
  for (const input of [cell, field]) {
    if (input === cell) ed.beginEdit('', 'enter');
    input.focus();
    await typeText(input, '=SUMIF(', 7);
    expect(notes()).toBe(1);
    for (const shown of [0, 1]) {
      fireEvent.keyDown(input, { key: 'F1' });
      await nextTick();
      expect([notes(), input.value, ed.snapshot().canUndo]).toEqual([shown, '=SUMIF(', false]);
    }
    expect(document.activeElement).toBe(input);
    ed.cancelEdit();
    await nextTick();
  }
});

test('after Enter refuses a call with no digits, Left moves the caret to add them', async () => {
  const { ed, field, root } = await open();
  ed.select({ row: 1, col: 3 });
  await nextTick();
  const cell = root.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement;
  for (const input of [cell, field]) {
    if (input === cell) ed.beginEdit('', 'enter');
    input.focus();
    await typeText(input, '=ROUND(B1)', 10);
    fireEvent.keyDown(input, { key: 'Enter' });
    await nextTick();
    expect(ed.snapshot().refusal?.code).toBe('formula-syntax');
    // The browser moves the caret at a key that keeps its default.
    expect(fireEvent.keyDown(input, { key: 'ArrowLeft' })).toBe(true);
    await nextTick();
    input.setSelectionRange(9, 9);
    fireEvent.keyUp(input, { key: 'ArrowLeft' });
    await nextTick();
    const s = ed.snapshot();
    expect([input.value, input.selectionStart, s.editText]).toEqual([
      '=ROUND(B1)',
      9,
      '=ROUND(B1)',
    ]);
    expect([s.selection?.active, document.activeElement === input]).toEqual([
      { row: 1, col: 3 },
      true,
    ]);
    await typeText(input, '=ROUND(B1,2)', 11);
    expect(ed.snapshot().refusal).toBeNull();
    fireEvent.keyDown(input, { key: 'Enter' });
    await nextTick();
    ed.select({ row: 1, col: 3 });
    await nextTick();
    expect(ed.snapshot().activeCell?.content).toBe('=ROUND(B1,2)');
    ed.undo();
    await nextTick();
    expect(ed.snapshot().activeCell?.content).toBe('');
  }
});

test('the field shows what the arrow keys do, and a press on the cue keeps the caret', async () => {
  const { ed, field, press, root } = await open();
  const cue = root.querySelector('.xlsx-cell-content-keys') as HTMLElement;
  expect([cue.textContent, cue.hasAttribute('data-open')]).toEqual(['', false]);
  ed.select({ row: 1, col: 3 });
  await nextTick();
  await typeText(field, '=SUM(', 5);
  expect(cue.title).toBe('Arrow keys pick cells. F2: move in text');
  await press('F2');
  expect(cue.title).toBe('Arrow keys move in the text. F2: pick cells');
  await press('F2');
  // A render that adds the line count keeps the words of the engine.
  await typeText(field, '=SUM(\n', 5);
  expect(root.querySelector('.xlsx-cell-content-lines')?.textContent).toBe('2 lines');
  expect(cue.isConnected && cue.textContent).toContain('Arrow keys');
  const title = cue.title;
  fireEvent.mouseDown(cue.firstElementChild!);
  await nextTick();
  expect([field.selectionStart, field.selectionEnd, cue.title]).toEqual([5, 5, title]);
  expect(document.activeElement).toBe(field);
  ed.cancelEdit();
  await nextTick();
  expect([cue.textContent, cue.hasAttribute('data-open')]).toEqual(['', false]);
});

test('one pick changes the matching references that the user asked for, with no function key', async () => {
  const { ed, field, send, root } = await open();
  const press = async (key: string, init = {}) => {
    fireEvent.keyDown(field, { key, ...init });
    await nextTick();
  };
  const cue = root.querySelector('.xlsx-cell-content-keys') as HTMLElement;
  ed.select({ row: 1, col: 3 });
  await nextTick();
  await typeText(field, '=B1+B1*C1&"B1"', 14);
  field.setSelectionRange(1, 3);
  field.dispatchEvent(new Event('select'));
  await nextTick();
  await press('E', { ctrlKey: true, shiftKey: true });
  expect(cue.hasAttribute('data-repeats')).toBe(true);
  await press('e', { ctrlKey: true });
  expect(cue.title).toBe('2 matches change together. F2: pick cells');
  await press('e', { ctrlKey: true });
  expect(cue.title).toBe('2 matches change together. Esc: stop');
  await send('pointerdown', 1, 2, 1);
  await send('pointermove', 2, 3, 1);
  await send('pointerup', 2, 3, 0);
  expect([field.value, ed.snapshot().editText]).toEqual(Array(2).fill('=B3:C4+B3:C4*C1&"B1"'));
  await press('z', { ctrlKey: true });
  expect([field.value, field.selectionStart, field.selectionEnd]).toEqual(['=B1+B1*C1&"B1"', 1, 3]);
  await press('Escape');
  expect([cue.hasAttribute('data-repeats'), ed.snapshot().editing]).toEqual([false, true]);
  await send('pointerdown', 1, 2, 1);
  await send('pointerup', 1, 2, 0);
  expect(field.value).toBe('=B3+B1*C1&"B1"');
  const ids = field.getAttribute('aria-describedby')!.split(' ');
  const hint = ids.map((id) => document.getElementById(id)?.textContent).join(' ');
  expect(hint).toContain('Control+E does the same as F2.');
});

test('a selected reference of an unchanged formula shows what F2 does, and opens no edit', async () => {
  const { ed, field, press, root } = await open();
  const cue = root.querySelector('.xlsx-cell-content-keys') as HTMLElement;
  const lines = () =>
    [...cue.querySelectorAll('.xlsx-cell-content-keys-brief > span')].map((l) => l.textContent);
  const before = ed.snapshot();
  field.setSelectionRange(5, 7);
  field.dispatchEvent(new Event('select'));
  await nextTick();
  expect(cue.title).toBe('Arrow keys move in the text. F2: pick cells');
  expect(lines()).toEqual(['Arrows: in text', 'F2: pick cells']);
  await press('F2');
  expect(cue.title).toBe('Arrow keys pick cells. F2: move in text');
  expect(lines()).toEqual(['Arrows: pick', 'F2: move in text']);
  expect(root.querySelector('[aria-live="polite"]')?.textContent).toContain(
    'Arrow keys pick cells.'
  );
  const after = ed.snapshot();
  expect([after.editing, after.revision]).toEqual([false, before.revision]);
  expect([field.value, field.selectionStart, field.selectionEnd]).toEqual([FORMULA, 5, 7]);
  expect(document.activeElement).toBe(field);
  // The argument hint of the function can have a description there too.
  const ids = field.getAttribute('aria-describedby')!.split(' ');
  const hint = ids.map((id) => document.getElementById(id)?.textContent).join(' ');
  expect(hint).toContain('Select a reference and press F2 to replace it with an arrow key.');
  await press('ArrowDown');
  expect([ed.snapshot().editing, field.value]).toEqual([true, '=SUM(B2:B2)*2']);
  ed.cancelEdit();
  await nextTick();
  expect([field.value, ed.snapshot().revision]).toEqual([FORMULA, before.revision]);
});

test('a pick of the cell that a stored formula already names moves on with the next key', async () => {
  const { ed, field, root } = await open();
  const press = async (key: string, init = {}) => {
    fireEvent.keyDown(field, { key, ...init });
    await nextTick();
  };
  const shown = () => [field.value, field.selectionStart, field.selectionEnd];
  const cue = root.querySelector('.xlsx-cell-content-keys') as HTMLElement;
  /** D2 with `C2` selected in its stored formula, after a move down from C2 and back. */
  const pick = async () => {
    ed.select({ row: 1, col: 3 });
    await nextTick();
    field.focus();
    field.setSelectionRange(1, 3);
    await press('F2');
    expect([...shown(), ed.snapshot().editing]).toEqual(['=C2*2', 1, 3, false]);
    await press('ArrowDown');
    expect([...shown(), ed.snapshot().editText]).toEqual(['=C3*2', 3, 3, '=C3*2']);
    await press('ArrowUp');
    expect([...shown(), ed.snapshot().editing]).toEqual(['=C2*2', 3, 3, true]);
    expect(ed.snapshot().formulaHistory).toBeUndefined();
    expect(cue.title).toBe('Arrow keys pick cells. F2: move in text');
  };
  ed.select({ row: 1, col: 3 });
  await nextTick();
  await typeText(field, '=C2*2', 5);
  await press('Enter');
  const before = ed.snapshot().revision;
  await pick();
  await press('Escape');
  expect(document.activeElement).not.toBe(field);
  await pick();
  await press('ArrowLeft');
  expect([...shown(), ed.snapshot().editText]).toEqual(['=B2*2', 3, 3, '=B2*2']);
  await press('ArrowLeft');
  expect(shown()).toEqual(['=A2*2', 3, 3]);
  await press('Escape');
  await pick();
  await press('ArrowLeft', { shiftKey: true });
  expect(shown()).toEqual(['=B2:C2*2', 6, 6]);
  await press('Escape');
  ed.select({ row: 1, col: 3 });
  await nextTick();
  const { activeCell, editing, revision } = ed.snapshot();
  expect([activeCell?.content, editing, revision]).toEqual(['=C2*2', false, before]);
});

test('the arrow keys correct a formula through the renders of the field', async () => {
  const { ed, field } = await open();
  const press = async (key: string, init = {}) => {
    fireEvent.keyDown(field, { key, ...init });
    await nextTick();
  };
  const show = async (row: number) => {
    ed.select({ row, col: 3 });
    await nextTick();
  };
  await show(1);
  await typeText(field, '=SUM(', 5);
  await press('ArrowLeft');
  await press('Enter');
  expect(field.getAttribute('aria-invalid')).toBe('true');
  // A refused commit keeps the pick, and the refusal goes with the next key.
  await press('ArrowDown', { shiftKey: true });
  expect([field.value, field.selectionStart]).toEqual(['=SUM(C2:C3', 10]);
  expect(field.hasAttribute('aria-invalid')).toBe(false);
  await press('ArrowUp', { ctrlKey: true });
  expect([field.value, field.selectionStart]).toEqual(['=SUM(C1', 7]);
  ed.cancelEdit();
  // D1 holds a formula: a typed operator takes a pick, and F2 replaces a selected range.
  await show(0);
  field.focus();
  const typed = `${FORMULA}+`;
  field.value = typed;
  field.setSelectionRange(typed.length, typed.length);
  field.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText' }));
  await nextTick();
  await press('ArrowDown');
  expect([field.value, ed.snapshot().editText]).toEqual([`${FORMULA}+D2`, `${FORMULA}+D2`]);
  field.setSelectionRange(5, 10);
  await press('F2');
  await press('ArrowLeft');
  expect([field.value, field.selectionStart]).toEqual(['=SUM(A1)*2+D2', 7]);
  await press('Enter');
  await show(0);
  expect(ed.snapshot().activeCell?.content).toBe('=SUM(A1)*2+D2');
});

/** One click of a press on a sheet tab: `detail` 2 is the second click of a double-click. */
async function pressTab(tab: Element, detail = 1) {
  // A press on the bar of the tabs leaves the keyboard where it is.
  expect(fireEvent.mouseDown(tab, { detail })).toBe(false);
  fireEvent.mouseUp(tab, { detail });
  fireEvent.click(tab, { detail });
  if (detail === 2) fireEvent.doubleClick(tab, { detail });
  await nextTick();
}

test('a sheet tab keeps the caret of the field, and the first tab brings the edit back', async () => {
  const { ed, field, send, root } = await open();
  await typeText(field, '=SUM(,C2', 5);
  for (const sheet of [1, 0]) {
    await pressTab(root.querySelectorAll('[role="tab"]')[sheet]!);
    expect(document.activeElement).toBe(field);
    expect([field.value, field.selectionStart, field.selectionEnd]).toEqual(['=SUM(,C2', 5, 5]);
    expect([ed.snapshot().activeSheet, ed.snapshot().editing]).toEqual([sheet, true]);
  }
  await send('pointerdown', 1, 3, 1);
  await send('pointerup', 1, 3, 0);
  expect([field.value, ed.snapshot().editText]).toEqual(['=SUM(B4,C2', '=SUM(B4,C2']);
});

test('a sheet tab over a selected reference opens its edit, and a cell there replaces it', async () => {
  const { ed, field, send, root } = await open();
  const { revision, activeCell } = ed.snapshot();
  expect(activeCell?.content).toBe(FORMULA);
  // The stored formula of D1, with its one argument selected.
  field.focus();
  field.setSelectionRange(5, 10);
  await pressTab(root.querySelectorAll('[role="tab"]')[1]!);
  expect(document.activeElement).toBe(field);
  expect([field.value, field.selectionStart, field.selectionEnd]).toEqual([FORMULA, 5, 10]);
  expect([ed.snapshot().activeSheet, ed.snapshot().editSheet]).toEqual([1, 0]);
  await waitFor(() => expect(root.querySelector('[aria-label="Worksheet Second"]')).not.toBeNull());
  await send('pointerdown', 0, 0, 1);
  await send('pointerup', 0, 0, 0);
  const next = '=SUM(Second!A1)*2';
  expect([field.value, ed.snapshot().editText, field.selectionStart]).toEqual([next, next, 14]);
  expect(document.activeElement).toBe(field);
  await fireEvent.keyDown(field, { key: 'Enter' });
  const s = ed.snapshot();
  expect([s.activeSheet, s.editing, s.revision]).toEqual([0, false, revision + 1]);
  ed.select({ row: 0, col: 3 });
  expect(ed.snapshot().activeCell?.content).toBe(next);
});

test('a double-click on another tab keeps a picked reference and starts no rename', async () => {
  const { ed, field, send, root } = await open();
  await typeText(field, '=', 1);
  await send('pointerdown', 1, 1, 1);
  await send('pointerup', 1, 1, 0);
  const { revision } = ed.snapshot();
  const tab = root.querySelectorAll('[role="tab"]')[1]!;
  await pressTab(tab);
  await pressTab(tab, 2);
  expect(root.querySelector('.xlsx-sheet-rename')).toBeNull();
  expect([field.value, field.selectionStart, field.selectionEnd]).toEqual(['=B2', 3, 3]);
  expect(document.activeElement).toBe(field);
  const s = ed.snapshot();
  expect([s.activeSheet, s.editing, s.revision]).toEqual([1, true, revision]);
  // A complete formula still commits, the sheet shows, and its rename starts.
  await pressTab(root.querySelectorAll('[role="tab"]')[0]!);
  await typeText(field, '=B2*2', 5);
  await pressTab(tab);
  await pressTab(tab, 2);
  expect([ed.snapshot().activeSheet, ed.snapshot().editing]).toEqual([1, false]);
  expect(root.querySelector('.xlsx-sheet-rename')).not.toBeNull();
});

test('a double-click on the shown tab and the add button keep an empty argument open', async () => {
  const { ed, field, root } = await open();
  await typeText(field, '=SUM(B2,)', 8);
  const { revision } = ed.snapshot();
  const tab = root.querySelectorAll('[role="tab"]')[0]!;
  await pressTab(tab);
  await pressTab(tab, 2);
  expect(root.querySelector('.xlsx-sheet-rename')).toBeNull();
  const add = root.querySelector('[aria-label="Add a sheet"]')!;
  expect(fireEvent.mouseDown(add)).toBe(false);
  fireEvent.click(add);
  await nextTick();
  const s = ed.snapshot();
  expect([s.sheets.length, s.editing, s.revision]).toEqual([2, true, revision]);
  expect(s.refusal?.code).toBe('edit-pending');
  expect([field.value, field.selectionStart, field.selectionEnd]).toEqual(['=SUM(B2,)', 8, 8]);
  expect(document.activeElement).toBe(field);
});

test('no exit stores an incomplete function name, and the field gives the reason', async () => {
  page.execCommand = insertText;
  const saved: Uint8Array[] = [];
  const { ed, field, send, root } = await open((bytes) => saved.push(bytes));
  await typeText(field, '=su', 3);
  const { revision } = ed.snapshot();
  const down = async (init: KeyboardEventInit) => {
    fireEvent.keyDown(field, init);
    await nextTick();
  };
  const exits: (() => Promise<unknown>)[] = [
    () => down({ key: 'Tab', shiftKey: true }),
    () => down({ key: 'Enter', shiftKey: true }),
    () => send('pointerdown', 1, 4, 1),
    () => pressTab(root.querySelectorAll('[role="tab"]')[1]!),
    () => down({ key: 's', ctrlKey: true }),
  ];
  for (const exit of exits) {
    ed.dismissRefusal();
    await nextTick();
    await exit();
    const s = ed.snapshot();
    expect([field.value, s.editText, s.revision, s.activeSheet]).toEqual([
      '=su',
      '=su',
      revision,
      0,
    ]);
    expect([s.refusal?.code, s.selectionRef]).toEqual(['unfinished-name', 'D1']);
    expect([document.activeElement === field, field.getAttribute('aria-invalid')]).toEqual([
      true,
      'true',
    ]);
    const ids = field.getAttribute('aria-describedby')!.split(' ');
    const words = ids.map((id) => document.getElementById(id)?.textContent).join(' ');
    expect(words).toContain('su ');
    expect(words).toContain('Finish the function name');
  }
  expect([saved.length, ed.snapshot().refusal?.command]).toEqual([0, 'save']);
  await down({ key: 'Tab' });
  expect([field.value, field.getAttribute('aria-invalid')]).toEqual(['=SUM(', null]);
  await typeText(field, '=SUM(B1)', 8);
  await down({ key: 's', ctrlKey: true });
  await waitFor(() => expect(saved.length).toBe(1));
  ed.select({ row: 0, col: 3 });
  expect(ed.snapshot().activeCell?.content).toBe('=SUM(B1)');
});

test('Shift and a press extend a stored range from its first cell, and the file has it', async () => {
  page.execCommand = insertText;
  const saved: Uint8Array[] = [];
  const { ed, field, send, root } = await open((bytes) => saved.push(bytes));
  const cell = root.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement;
  const down = async (at: Element, init: KeyboardEventInit) => {
    fireEvent.keyDown(at, init);
    await nextTick();
  };
  await down(root.querySelector('.xlsx-scroller')!, { key: 'F2' });
  expect(document.activeElement).toBe(cell);
  cell.setSelectionRange(10, 10);
  await send('pointerdown', 1, 5, 1, { shiftKey: true });
  await send('pointerup', 1, 5, 0, { shiftKey: true });
  expect([cell.value, field.value, ed.snapshot().editText]).toEqual(Array(3).fill('=SUM(B1:B6)*2'));
  expect([cell.selectionStart, cell.selectionEnd]).toEqual([10, 10]);
  expect([document.activeElement === cell, ed.snapshot().selectionRef]).toEqual([true, 'D1']);
  await down(cell, { key: 'Enter' });
  ed.select({ row: 0, col: 3 });
  expect(ed.snapshot().activeCell?.content).toBe('=SUM(B1:B6)*2');
  await down(field, { key: 's', ctrlKey: true });
  await waitFor(() => expect(saved.length).toBe(1));
  const xml = strFromU8(unzipSync(saved[0]!)['xl/worksheets/sheet1.xml']!);
  expect(xml).toContain('<f>SUM(B1:B6)*2</f>');
});


test('a drag on another sheet writes its name, and Enter goes back and writes the cell', async () => {
  const { ed, field, send, press, root } = await open();
  const tabs = () => [...root.querySelectorAll('[role="tab"]')] as HTMLElement[];
  const marks = () => tabs().map((tab) => tab.hasAttribute('data-open-formula'));
  const { revision } = ed.snapshot();
  await typeText(field, '=SUM(', 5);
  expect(marks()).toEqual([false, false]);
  await pressTab(tabs()[1]!);
  expect(marks()).toEqual([true, false]);
  expect(tabs()[0]!.title).toBe('First. The open formula is on this sheet.');
  expect(tabs()[1]!.getAttribute('aria-selected')).toBe('true');
  await waitFor(() => expect(root.querySelector('[aria-label="Worksheet Second"]')).not.toBeNull());
  await send('pointerdown', 0, 0, 1);
  await send('pointermove', 0, 2, 1);
  await send('pointerup', 0, 2, 0);
  expect([field.value, field.selectionStart]).toEqual(['=SUM(Second!A1:A3', 17]);
  await typeText(field, '=SUM(Second!A1:A3)', 18);
  expect([document.activeElement === field, ed.snapshot().revision]).toEqual([true, revision]);
  await press('Enter');
  const s = ed.snapshot();
  expect([s.activeSheet, s.editSheet, s.revision]).toEqual([0, null, revision + 1]);
  expect(marks()).toEqual([false, false]);
  ed.select({ row: 0, col: 3 });
  expect(ed.snapshot().activeCell?.content).toBe('=SUM(Second!A1:A3)');
});

test('a modifier press on another sheet adds an argument, and Undo removes only that one', async () => {
  const { ed, field, send, press, root } = await open();
  const { revision } = ed.snapshot();
  const add = { ctrlKey: true };
  await typeText(field, '=SUM(', 5);
  await send('pointerdown', 1, 0, 1);
  await send('pointerup', 1, 0, 0);
  await pressTab(root.querySelectorAll('[role="tab"]')[1]!);
  await waitFor(() => expect(root.querySelector('[aria-label="Worksheet Second"]')).not.toBeNull());
  await send('pointerdown', 0, 0, 1, add);
  await send('pointermove', 0, 2, 1, add);
  await send('pointerup', 0, 2, 0, add);
  expect([field.value, field.selectionStart]).toEqual(['=SUM(B1,Second!A1:A3', 20]);
  fireEvent.keyDown(field, { key: 'z', ctrlKey: true });
  await nextTick();
  expect([field.value, ed.snapshot().activeSheet]).toEqual(['=SUM(B1', 1]);
  fireEvent.keyDown(field, { key: 'y', ctrlKey: true });
  await nextTick();
  await typeText(field, '=SUM(B1,Second!A1:A3)', 21);
  await press('Enter');
  const s = ed.snapshot();
  expect([s.activeSheet, s.editSheet, s.revision]).toEqual([0, null, revision + 1]);
  ed.select({ row: 0, col: 3 });
  expect(ed.snapshot().activeCell?.content).toBe('=SUM(B1,Second!A1:A3)');
});

test('a save and a press on another sheet keep the formula and name Enter and Escape', async () => {
  const saved: Uint8Array[] = [];
  const { ed, field, send, root } = await open((bytes) => saved.push(bytes));
  const { revision } = ed.snapshot();
  const down = async (init: KeyboardEventInit) => {
    fireEvent.keyDown(field, init);
    await nextTick();
  };
  const status = () => root.querySelector('.xlsx-status-strip')?.textContent ?? '';
  const keys = 'Press Enter to finish it or Escape to cancel it, then';
  const text = '=SUM(Second!A1)';
  for (const finish of ['Escape', 'Enter']) {
    await typeText(field, '=SUM(', 5);
    await pressTab(root.querySelectorAll('[role="tab"]')[1]!);
    await waitFor(() =>
      expect(root.querySelector('[aria-label="Worksheet Second"]')).not.toBeNull()
    );
    await send('pointerdown', 0, 0, 1);
    await send('pointerup', 0, 0, 0);
    await typeText(field, text, text.length);
    const exits: readonly (readonly [() => Promise<unknown>, string])[] = [
      [
        () => down({ key: 's', ctrlKey: true }),
        `The workbook was not saved: a cell edit is still open. ${keys} save again.`,
      ],
      [
        () => send('pointerdown', 1, 4, 1),
        `The command was not applied: a cell edit is still open. ${keys} try again.`,
      ],
    ];
    for (const [exit, message] of exits) {
      await exit();
      const s = ed.snapshot();
      expect([field.value, s.editText, s.revision]).toEqual([text, text, revision]);
      expect([s.activeSheet, s.editSheet, saved.length]).toEqual([1, 0, 0]);
      expect([document.activeElement === field, field.getAttribute('aria-invalid')]).toEqual([
        true,
        null,
      ]);
      await waitFor(() => expect(status()).toContain(message));
    }
    await down({ key: finish });
    const s = ed.snapshot();
    expect([s.activeSheet, s.editing, s.refusal]).toEqual([0, false, null]);
    ed.select({ row: 0, col: 3 });
    await nextTick();
    expect(ed.snapshot().activeCell?.content).toBe(finish === 'Enter' ? text : FORMULA);
    field.focus();
  }
  await down({ key: 's', ctrlKey: true });
  await waitFor(() => expect(saved.length).toBe(1));
});

test('a rename and the add button keep a formula that shows another sheet, also a complete one', async () => {
  const { ed, field, send, root } = await open();
  const { revision } = ed.snapshot();
  await typeText(field, '=SUM(', 5);
  const tab = root.querySelectorAll('[role="tab"]')[1]!;
  await pressTab(tab);
  await waitFor(() => expect(root.querySelector('[aria-label="Worksheet Second"]')).not.toBeNull());
  await send('pointerdown', 0, 0, 1);
  await send('pointerup', 0, 0, 0);
  for (const text of ['=SUM(Second!A1', '=SUM(Second!A1)']) {
    if (field.value !== text) await typeText(field, text, text.length);
    await pressTab(tab);
    if (text.endsWith(')')) expect(ed.snapshot().editSheet).toBe(0);
    await pressTab(tab, 2);
    expect(root.querySelector('.xlsx-sheet-rename')).toBeNull();
    expect(ed.snapshot().refusal?.code).toBe('edit-pending');
    ed.dismissRefusal();
    const add = root.querySelector('[aria-label="Add a sheet"]')!;
    expect(fireEvent.mouseDown(add)).toBe(false);
    fireEvent.click(add);
    await nextTick();
    const s = ed.snapshot();
    expect([s.refusal?.code, s.sheets.length, s.revision]).toEqual(['edit-pending', 2, revision]);
    expect([s.activeSheet, s.editSheet, field.value]).toEqual([1, 0, text]);
    expect([document.activeElement === field, field.selectionStart]).toEqual([true, text.length]);
  }
});

test('Escape in the field goes back to the first sheet, with its cell and its text', async () => {
  const { ed, field, send, press, root } = await open();
  const { revision, selection } = ed.snapshot();
  await typeText(field, '=', 1);
  await pressTab(root.querySelectorAll('[role="tab"]')[1]!);
  await waitFor(() => expect(root.querySelector('[aria-label="Worksheet Second"]')).not.toBeNull());
  await send('pointerdown', 0, 0, 1);
  await send('pointerup', 0, 0, 0);
  expect(field.value).toBe('=Second!A1');
  await press('Escape');
  const s = ed.snapshot();
  expect([s.activeSheet, s.editing, s.revision]).toEqual([0, false, revision]);
  expect([s.selection, field.value]).toEqual([selection, FORMULA]);
});

/** The bar while the open formula shows another sheet: its cell, the caret, and the list. */
function remote(root: Element) {
  const text = (name: string) => root.querySelector(name)?.textContent ?? null;
  const over = root.querySelector('.xlsx-cell-content-box .xlsx-formula-ink-over');
  const bar = root.querySelector('.xlsx-cell-content')!;
  const ids = bar.getAttribute('aria-describedby')?.split(' ') ?? [];
  return {
    cell: (root.querySelector('.xlsx-name-box') as HTMLInputElement).value,
    edited: text('.xlsx-formula-origin'),
    described: ids.some((id) => document.getElementById(id)?.className === 'xlsx-formula-origin'),
    /** The text before the caret that the bar shows for the cell editor. */
    before: over?.querySelector('.xlsx-formula-ink-caret') ? over.firstChild!.textContent : null,
    listed: root.querySelector('.xlsx-formula-menu:not([data-away]) [role="listbox"]') !== null,
  };
}

for (const where of ['grid', 'bar'] as const)
  test(`a formula from the ${where} shows its cell and takes a nested function on another sheet`, async () => {
    page.execCommand = insertText;
    const { ed, field, send, root } = await open();
    const { revision } = ed.snapshot();
    const typed =
      where === 'bar' ? field : (root.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement);
    const down = async (key: string) => {
      fireEvent.keyDown(typed, { key });
      await Bun.sleep(40);
    };
    const put = async (text: string) => {
      insertText('insertText', false, text);
      await Bun.sleep(40);
    };
    if (where === 'grid') ed.beginEdit('', 'enter');
    else field.select();
    await nextTick();
    await put('=su');
    await down('Tab');
    expect(field.value).toBe('=SUM(');
    expect(remote(root)).toMatchObject({ cell: 'D1', edited: null, before: null });
    await pressTab(root.querySelectorAll('[role="tab"]')[1]!);
    await waitFor(() =>
      expect(root.querySelector('[aria-label="Worksheet Second"]')).not.toBeNull()
    );
    await send('pointerdown', 0, 0, 1);
    await send('pointerup', 0, 0, 0);
    await put(',rou');
    const shown = { cell: 'D1', edited: 'Editing D1 on First', described: true };
    expect(remote(root)).toEqual({
      ...shown,
      before: where === 'grid' ? '=SUM(Second!A1,rou' : null,
      listed: true,
    });
    expect(root.querySelectorAll('.xlsx-cell-content-box .xlsx-formula-ink-mark').length).toBe(1);
    await down('ArrowDown');
    await down('ArrowUp');
    await down('Tab');
    const after = '=SUM(Second!A1,ROUND(';
    expect([field.value, ed.snapshot().editText]).toEqual([after, after]);
    expect(remote(root)).toEqual({
      ...shown,
      before: where === 'grid' ? after : null,
      listed: false,
    });
    expect([document.activeElement === typed, ed.snapshot().refusal]).toEqual([true, null]);
    expect([ed.snapshot().activeSheet, ed.snapshot().revision]).toEqual([1, revision]);
    await send('pointerdown', 0, 1, 1);
    await send('pointerup', 0, 1, 0);
    await put(',2))');
    await down('Enter');
    const s = ed.snapshot();
    expect([s.activeSheet, s.editing, s.revision]).toEqual([0, false, revision + 1]);
    expect(remote(root)).toMatchObject({ edited: null, described: false, before: null });
    ed.select({ row: 0, col: 3 });
    expect(ed.snapshot().activeCell?.content).toBe('=SUM(Second!A1,ROUND(Second!A2,2))');
  });

for (const typing of [true, false])
  describe(`a formula bar ${typing ? 'with' : 'without'} the insert command`, () => {
    test('a drag replaces the selected reference and keeps the caret and the suffix', async () => {
      if (typing) page.execCommand = insertText;
      const { ed, field, send, press } = await open();
      expect(ed.snapshot().editing).toBe(false);
      field.setSelectionRange(5, 10);
      await send('pointerdown', 2, 1, 1);
      await send('pointermove', 2, 5, 1);
      await send('pointerup', 2, 5, 0);
      expect([field.value, ed.snapshot().editText]).toEqual(Array(2).fill('=SUM(C2:C6)*2'));
      expect([field.selectionStart, field.selectionEnd]).toEqual([10, 10]);
      expect(document.activeElement).toBe(field);
      expect(ed.snapshot().selection?.active).toEqual({ row: 0, col: 3 });
      await press('F4');
      expect(field.value).toBe('=SUM($C$2:$C$6)*2');
      expect([field.selectionStart, field.selectionEnd]).toEqual([14, 14]);
      await press('Enter');
      expect(ed.undo().ok).toBe(true);
      ed.select({ row: 0, col: 3 });
      expect(ed.snapshot().activeCell?.content).toBe(FORMULA);
    });

    test('a press with Control adds an argument, and Alt changes nothing', async () => {
      if (typing) page.execCommand = insertText;
      const { ed, field, send } = await open();
      await typeText(field, '=SUM(', 5);
      for (const [line, init] of [[1], [4, { ctrlKey: true }], [5, { altKey: true }]] as const) {
        await send('pointerdown', 1, line, 1, init);
        await send('pointerup', 1, line, 0, init);
      }
      expect([field.value, ed.snapshot().editText]).toEqual(Array(2).fill('=SUM(B2,B5'));
      expect([field.selectionStart, field.selectionEnd]).toEqual([10, 10]);
      expect(ed.snapshot().refusal?.code).toBe('formula-reference');
      expect(field.getAttribute('aria-invalid')).not.toBe('true');
    });

    test('a press with Control adds an argument at the caret of a stored formula', async () => {
      if (typing) page.execCommand = insertText;
      const { ed, field, send, press } = await open();
      field.setSelectionRange(10, 10);
      const { revision } = ed.snapshot();
      await send('pointerdown', 1, 4, 1, { ctrlKey: true });
      await send('pointerup', 1, 4, 0, { ctrlKey: true });
      expect([field.value, ed.snapshot().editText]).toEqual(Array(2).fill('=SUM(B1:B2,B5)*2'));
      expect([field.selectionStart, field.selectionEnd]).toEqual([13, 13]);
      expect([ed.snapshot().selectionRef, ed.snapshot().revision]).toEqual(['D1', revision]);
      expect(document.activeElement).toBe(field);
      await press('Enter');
      expect(ed.snapshot().revision).toBe(revision + 1);
      ed.select({ row: 0, col: 3 });
      expect(ed.snapshot().activeCell?.content).toBe('=SUM(B1:B2,B5)*2');
    });

    test('a drag with Control after the last parenthesis adds a range before it', async () => {
      if (typing) page.execCommand = insertText;
      const { ed, field, send, press } = await open();
      await typeText(field, '=SUM(B1:B2)', 11);
      const { revision } = ed.snapshot();
      await send('pointerdown', 1, 3, 1, { ctrlKey: true });
      await send('pointermove', 1, 5, 1, { ctrlKey: true });
      await send('pointerup', 1, 5, 0, { ctrlKey: true });
      const next = '=SUM(B1:B2,B4:B6)';
      expect([field.value, ed.snapshot().editText]).toEqual([next, next]);
      expect([field.selectionStart, field.selectionEnd]).toEqual([17, 17]);
      expect([ed.snapshot().selectionRef, ed.snapshot().revision]).toEqual(['D1', revision]);
      expect(document.activeElement).toBe(field);
      await press('Enter');
      expect(ed.snapshot().revision).toBe(revision + 1);
      ed.select({ row: 0, col: 3 });
      expect(ed.snapshot().activeCell?.content).toBe(next);
    });

    test('a press changes a stored formula after its last parenthesis, or at a selected number', async () => {
      if (typing) page.execCommand = insertText;
      const { ed, field, send, press } = await open();
      const again = async () => {
        await press('Enter');
        ed.select({ row: 0, col: 3 });
        await nextTick();
        field.focus();
        expect(ed.snapshot().editing).toBe(false);
      };
      await typeText(field, '=SUM(B1,100)', 12);
      await again();
      field.setSelectionRange(12, 12);
      await send('pointerdown', 1, 4, 1, { ctrlKey: true });
      await send('pointerup', 1, 4, 0, { ctrlKey: true });
      expect([field.value, ed.snapshot().editText]).toEqual(Array(2).fill('=SUM(B1,100,B5)'));
      expect([field.selectionStart, field.selectionEnd]).toEqual([15, 15]);
      await again();
      expect(field.value).toBe('=SUM(B1,100,B5)');
      field.setSelectionRange(8, 11);
      await send('pointerdown', 2, 2, 1);
      await send('pointerup', 2, 2, 0);
      expect([field.value, ed.snapshot().editText]).toEqual(Array(2).fill('=SUM(B1,C3,B5)'));
      expect([field.selectionStart, field.selectionEnd]).toEqual([10, 10]);
      expect(document.activeElement).toBe(field);
      expect(ed.snapshot().selectionRef).toBe('D1');
      await again();
      expect(ed.snapshot().activeCell?.content).toBe('=SUM(B1,C3,B5)');
      // Where the formula takes no reference, the field keeps the keyboard and the message shows.
      await typeText(field, '=ROUND(B1,0)', 12);
      await again();
      field.setSelectionRange(12, 12);
      await send('pointerdown', 1, 4, 1, { ctrlKey: true });
      await send('pointerup', 1, 4, 0, { ctrlKey: true });
      expect([field.value, ed.snapshot().selectionRef]).toEqual(['=ROUND(B1,0)', 'D1']);
      expect(ed.snapshot().refusal?.code).toBe('formula-reference');
      expect(document.activeElement).toBe(field);
    });

    test('Escape in a drag restores the text, and Tab takes a function', async () => {
      if (typing) page.execCommand = insertText;
      const { ed, field, send, press, root } = await open();
      field.setSelectionRange(5, 10);
      await send('pointerdown', 2, 1, 1);
      await send('pointermove', 2, 4, 1);
      await press('Escape');
      await send('pointerup', 2, 4, 0);
      expect([field.value, ed.snapshot().editing]).toEqual([FORMULA, true]);
      expect([field.selectionStart, field.selectionEnd]).toEqual([5, 10]);
      field.value = '=su';
      field.setSelectionRange(3, 3);
      fireEvent.input(field);
      await nextTick();
      expect(root.querySelectorAll('[role="option"]').length).toBeGreaterThan(1);
      await press('Tab');
      expect([field.value, ed.snapshot().editing]).toEqual(['=SUM(', true]);
      expect([field.selectionStart, document.activeElement === field]).toEqual([5, true]);
    });
  });

test('a drag of the lower edge of a reference resizes it, and Undo and Escape put it back', async () => {
  const { ed, field, send, press, root } = await open();
  page.execCommand = insertText;
  await typeText(field, '=SUM(B1:B2)*3', 13);
  const stage = root.querySelector<HTMLElement>('.xlsx-stage')!;
  const line = root.querySelector<HTMLElement>('.xlsx-row-heads [data-row="1"]')!;
  const heads = root.querySelector<HTMLElement>('.xlsx-row-heads')!;
  const n = Number.parseFloat;
  const edge = { clientY: n(heads.style.top) + n(line.style.top) + n(line.style.height) };
  await send('pointermove', 1, 1, 0, edge);
  expect(stage.dataset.formulaEdge).toBe('row');
  expect(stage.querySelectorAll('.xlsx-formula-edge').length).toBe(1);
  await send('pointerdown', 1, 1, 1, edge);
  await send('pointermove', 1, 4, 1);
  await send('pointerup', 1, 4, 0);
  expect([field.value, ed.snapshot().editText]).toEqual(['=SUM(B1:B5)*3', '=SUM(B1:B5)*3']);
  expect(field.selectionStart).toBe(13);
  expect([document.activeElement === field, ed.snapshot().canUndo]).toEqual([true, false]);
  fireEvent.keyDown(field, { key: 'z', ctrlKey: true });
  await nextTick();
  expect(field.value).toBe('=SUM(B1:B2)*3');
  await press('Escape');
  expect([ed.snapshot().editing, ed.snapshot().activeCell?.content]).toEqual([false, FORMULA]);
});
