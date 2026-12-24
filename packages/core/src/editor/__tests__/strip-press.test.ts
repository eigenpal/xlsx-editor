// A message covers the cell of a double-click (`strip-press.ts`). The first press commits a draft,
// and the message of the commit takes room over the last rows, or over the first rows, where a layout
// of a host has the strip in a box below the grid or above it. The browser then sends the next events
// of the same series to the message. They act on the cell that the user pressed: it stays the
// active cell (`x:selection/@activeCell`, `CT_Selection`, ECMA-376 Part 1, 18.3.1.78). The
// standard does not describe a pointer. happy-dom lays nothing out, so each test names the target
// of an event. `scripts/verify-demo-double-click.ts` does it with a real mouse in both demos.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { flushEditor } from './flush-editor.ts';

const fontsDir = join(
  dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', import.meta.dir)),
  'assets'
);
const FONTS = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute' as const,
  },
];

let editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const e of editors) e.destroy();
  editors = [];
});

const PAYMENTS = Array.from({ length: 12 }, (_, i) => i + 1)
  .map((r) => row(r, [c(`A${r}`, `PAY-${r}`), c(`B${r}`, 100 + r)]))
  .join('');

/**
 * An editor with a draft of 55 in B3, and with a message in its status strip, which is above the
 * grid or `below` it.
 */
async function mount(below = false) {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const root = doc.createElement('div');
  root.className = 'xlsx-editor';
  root.innerHTML =
    '<div class="xlsx-status-strip"><div class="xlsx-notice"><span>Text</span>' +
    '<button>Act</button></div></div><div class="viewport"></div>';
  // The page can hold the editor in an element that takes the focus.
  root.tabIndex = -1;
  doc.body.appendChild(root);
  if (below) root.append(root.firstElementChild!);
  const size = { height: 400 };
  const message = root.querySelector('span')!;
  const action = root.querySelector('button')!;
  const editor = createXlsxEditor({ fonts: FONTS });
  editors.push(editor);
  editor.attach(root.querySelector('.viewport') as HTMLElement);
  const scroller = root.querySelector('.xlsx-scroller') as HTMLElement;
  const stage = root.querySelector('.xlsx-stage') as HTMLElement;
  const input = root.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => size.height });
  await editor.load(buildXlsx({ sheets: [{ name: 'Payments', headings: true, rows: PAYMENTS }] }));
  flushEditor(editor);
  const W = win as unknown as typeof globalThis;
  const key = (k: string) =>
    scroller.dispatchEvent(
      new W.KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true })
    );
  const n = (v: string) => Number.parseFloat(v);
  /** The middle of a cell in column B, as the first paint shows it. */
  const at = (r: number) => {
    const head = (axis: 'col' | 'row', i: number) =>
      root.querySelector(`.xlsx-head[data-${axis}="${i}"]`) as HTMLElement;
    const [col, line] = [head('col', 1), head('row', r - 1)];
    return {
      x: n(col.parentElement!.style.left) + n(col.style.left) + n(col.style.width) / 2,
      y: n(line.parentElement!.style.top) + n(line.style.top) + n(line.style.height) / 2,
    };
  };
  const b1 = at(1);
  /** Sends one event, and returns whether the browser does its own action for it. */
  const send = (type: string, on: Element, detail = 0, init: PointerEventInit = {}, p = b1) => {
    const Type = type.startsWith('pointer') ? W.PointerEvent : W.MouseEvent;
    const base = { bubbles: true, cancelable: true, button: 0, pointerId: 1, detail };
    const event = new Type(type, { ...base, clientX: p.x, clientY: p.y, ...init });
    on.dispatchEvent(event);
    flushEditor(editor);
    return !event.defaultPrevented;
  };
  /** The events of one click that the browser counts as `detail`; returns whether it focuses. */
  const click = (on: Element, detail: number, init: PointerEventInit = {}, p = b1) => {
    send('pointerdown', on, 0, init, p);
    const focuses = send('mousedown', on, detail, init, p);
    send('pointerup', on, 0, init, p);
    send('mouseup', on, detail, init, p);
    send('click', on, detail, init, p);
    if (detail === 2) send('dblclick', on, detail, init, p);
    return focuses;
  };
  const draft = (text: string) => {
    editor.select({ row: 2, col: 1 });
    flushEditor(editor);
    key('5');
    input.value = text;
    expect(editor.snapshot().editing).toBe(true);
  };
  draft('55');
  const text = (r: number) => {
    editor.select({ row: r - 1, col: 1 });
    return editor.snapshot().activeCell?.content;
  };
  const state = () => {
    const { editing, selectionRef } = editor.snapshot();
    return { editing, selectionRef };
  };
  return {
    editor,
    scroller,
    size,
    stage,
    input,
    message,
    action,
    at,
    send,
    click,
    key,
    draft,
    text,
    state,
  };
}

describe('a message covers the cell of the first press', () => {
  test('a double-click edits that cell, and undo takes each edit back', async () => {
    const m = await mount();
    m.click(m.stage, 1);
    expect(m.state()).toEqual({ editing: false, selectionRef: 'B1' });
    // The press leaves the focus on the grid.
    expect(m.click(m.message, 2)).toBe(false);
    expect(m.state()).toEqual({ editing: true, selectionRef: 'B1' });
    expect([m.input.value, m.input.selectionStart, m.input.selectionEnd]).toEqual(['101', 3, 3]);
    m.input.value = '1019';
    m.editor.commitEdit();
    expect([1, 2, 3].map(m.text)).toEqual(['1019', '102', '55']);
    m.editor.undo();
    m.editor.undo();
    expect([1, 2, 3].map(m.text)).toEqual(['101', '102', '103']);
    expect(m.editor.snapshot().canUndo).toBe(false);
  });

  test('below the grid, a message over the last row leaves the double-click on its cell', async () => {
    const m = await mount(true);
    // Row 12 is the last one that shows.
    m.size.height = 20 + 12 * 20;
    flushEditor(m.editor);
    const b12 = m.at(12);
    m.click(m.stage, 1, {}, b12);
    expect(m.state()).toEqual({ editing: false, selectionRef: 'B12' });
    // The message takes its room at the release, and the grid scrolls to keep B12 in view.
    m.size.height -= 29;
    flushEditor(m.editor);
    expect(m.scroller.scrollTop).toBeGreaterThan(0);
    expect(m.click(m.message, 2, {}, b12)).toBe(false);
    expect(m.state()).toEqual({ editing: true, selectionRef: 'B12' });
    expect(m.input.value).toBe('112');
    expect(m.click(m.message, 3, {}, b12)).toBe(false);
    expect([m.input.selectionStart, m.input.selectionEnd]).toEqual([0, 3]);
    m.input.value = '9';
    m.editor.commitEdit();
    expect([3, 11, 12].map(m.text)).toEqual(['55', '111', '9']);
  });

  test('a third click selects the whole text, also of a draft', async () => {
    const m = await mount();
    m.click(m.stage, 1);
    m.click(m.message, 2);
    m.input.value = '1017';
    for (const detail of [3, 4]) {
      expect(m.click(m.message, detail)).toBe(false);
      expect(m.state()).toEqual({ editing: true, selectionRef: 'B1' });
      expect([m.input.value, m.input.selectionStart, m.input.selectionEnd]).toEqual(['1017', 0, 4]);
    }
  });

  test('a double tap edits that cell: the mouse events of the first tap are on the message', async () => {
    const m = await mount();
    const touch = { pointerType: 'touch' };
    m.send('pointerdown', m.stage, 0, touch);
    m.send('pointerup', m.stage, 0, touch);
    expect(m.state()).toEqual({ editing: false, selectionRef: 'B1' });
    expect(m.send('mousedown', m.message, 1)).toBe(false);
    m.send('click', m.message, 1);
    m.click(m.message, 2, touch);
    expect(m.state()).toEqual({ editing: true, selectionRef: 'B1' });
  });

  test('a tap picks a reference after a press on a message, even if the message covers the tap', async () => {
    const m = await mount();
    const touch = { pointerType: 'touch' };
    m.input.value = '=SUM(';
    expect(m.click(m.message, 1)).toBe(true);
    m.send('pointerdown', m.stage, 0, touch);
    m.send('pointerup', m.stage, 0, touch);
    expect(m.send('mousedown', m.message, 1)).toBe(false);
    expect(m.input.value).toBe('=SUM(B1');
    expect(m.state()).toEqual({ editing: true, selectionRef: 'B3' });
    expect(m.click(m.message, 1)).toBe(true);
  });

  test('a refused commit keeps its draft and the focus', async () => {
    const m = await mount();
    // No reference can go after the number, so the press asks for a commit.
    m.input.value = '=ROUND(101';
    m.click(m.stage, 1);
    expect(m.editor.snapshot().refusal?.code).toBe('unreadable-formula');
    expect(m.click(m.message, 2)).toBe(false);
    expect(m.state()).toEqual({ editing: true, selectionRef: 'B3' });
    expect(m.input.value).toBe('=ROUND(101');
  });

  test('a formula that takes the first press keeps its reference and the focus', async () => {
    const m = await mount();
    m.input.value = '=SUM(';
    m.click(m.stage, 1);
    expect([m.input.value, m.editor.snapshot().refusal]).toEqual(['=SUM(B1', null]);
    for (const detail of [2, 3]) expect(m.click(m.message, detail)).toBe(false);
    expect(m.state()).toEqual({ editing: true, selectionRef: 'B3' });
    expect([m.input.value, m.input.selectionStart, m.input.selectionEnd]).toEqual([
      '=SUM(B1',
      7,
      7,
    ]);
    // A new series on the message selects its text.
    expect(m.click(m.message, 1)).toBe(true);
  });

  test('in view mode, the double-click refuses the edit', async () => {
    const m = await mount();
    m.editor.cancelEdit();
    m.editor.setMode('view');
    flushEditor(m.editor);
    m.click(m.stage, 1);
    m.click(m.message, 2);
    expect(m.editor.snapshot()).toMatchObject({ editing: false, refusal: { code: 'view-mode' } });
  });
});

describe('a press on a message that edits no cell', () => {
  test('a new series on the message selects its text, also after a double-click on a cell', async () => {
    const m = await mount();
    m.click(m.stage, 1);
    for (const detail of [1, 2, 3]) expect(m.click(m.message, detail)).toBe(true);
    expect(m.state()).toEqual({ editing: false, selectionRef: 'B1' });
    m.click(m.stage, 1);
    m.click(m.stage, 2);
    expect(m.state()).toEqual({ editing: true, selectionRef: 'B1' });
    m.input.setSelectionRange(1, 1);
    for (const detail of [1, 2, 3]) expect(m.click(m.message, detail)).toBe(true);
    expect([m.input.selectionStart, m.input.selectionEnd]).toEqual([1, 1]);
  });

  test('an action in the message is only that action', async () => {
    const m = await mount();
    let acted = 0;
    m.action.addEventListener('click', () => void (acted += 1));
    m.click(m.stage, 1);
    for (const detail of [2, 3]) expect(m.click(m.action, detail)).toBe(true);
    expect(acted).toBe(2);
    expect(m.state()).toEqual({ editing: false, selectionRef: 'B1' });
  });

  test.each([
    ['Shift', { shiftKey: true }],
    ['Control', { ctrlKey: true }],
    ['Command', { metaKey: true }],
  ])('%s with the second press', async (_, init) => {
    const m = await mount();
    m.click(m.stage, 1);
    expect(m.click(m.message, 2, init)).toBe(false);
    expect(m.state()).toEqual({ editing: false, selectionRef: 'B1' });
  });

  test('a release at the place of another cell', async () => {
    const m = await mount();
    m.click(m.stage, 1);
    m.click(m.message, 2, {}, m.at(2));
    expect(m.state()).toEqual({ editing: false, selectionRef: 'B1' });
  });

  test('a key that selects another cell between the presses', async () => {
    const m = await mount();
    m.click(m.stage, 1);
    m.key('ArrowDown');
    m.click(m.message, 2);
    expect(m.state()).toEqual({ editing: false, selectionRef: 'B2' });
  });

  test('a secondary press keeps the menu of the browser', async () => {
    const m = await mount();
    m.click(m.stage, 1);
    expect(m.send('mousedown', m.message, 1, { button: 2 })).toBe(true);
  });

  test('a detached editor listens no more', async () => {
    const m = await mount();
    m.click(m.stage, 1);
    m.editor.detach();
    expect(m.click(m.message, 2)).toBe(true);
  });
});
