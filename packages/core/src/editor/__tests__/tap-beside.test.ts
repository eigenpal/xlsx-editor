// A tap on a cell beside the open cell editor (`tapsBeside`, `cell-editor.ts`). A finger covers
// more than one point, so a browser can send the tap to the text field near it, and only the point
// of the event says where the user tapped. The tap commits the draft and selects that cell (the
// active cell, `x:selection/@activeCell`, `CT_Selection`, ECMA-376 Part 1, 18.3.1.78), as a mouse
// press does. A tap on the field itself places the caret. The standard does not describe a pointer.
// happy-dom lays nothing out, so each test names the target of an event and the element at its
// point. `scripts/verify-demo-double-click.ts` does it with real taps in both demos.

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

/** An editor with a draft of 55 in B3, in a page or in a shadow root of it. */
async function mount(shadow = false) {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const outer = doc.body.appendChild(doc.createElement('div'));
  const root = (shadow ? outer.attachShadow({ mode: 'open' }) : doc) as Document | ShadowRoot;
  const host = doc.createElement('div');
  (shadow ? root : outer).appendChild(host);
  const editor = createXlsxEditor({ fonts: FONTS });
  editors.push(editor);
  editor.attach(host);
  const q = (selector: string) => host.querySelector<HTMLElement>(selector)!;
  const [scroller, grid] = [q('.xlsx-scroller'), q('.xlsx-grid')];
  const input = q('.xlsx-cell-editor') as HTMLTextAreaElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
  await editor.load(buildXlsx({ sheets: [{ name: 'Payments', headings: true, rows: PAYMENTS }] }));
  flushEditor(editor);
  /** The element that the page shows at the point of the tap. */
  let seen: Element | null = null;
  root.elementFromPoint = () => seen;
  const W = win as unknown as typeof globalThis;
  const n = (v: string) => Number.parseFloat(v);
  /** The middle of a cell in column B. */
  const at = (r: number) => {
    const head = (axis: 'col' | 'row', i: number) => q(`.xlsx-head[data-${axis}="${i}"]`);
    const [col, line] = [head('col', 1), head('row', r - 1)];
    return {
      x: n(col.parentElement!.style.left) + n(col.style.left) + n(col.style.width) / 2,
      y: n(line.parentElement!.style.top) + n(line.style.top) + n(line.style.height) / 2,
    };
  };
  /** Sends one event, to the field if it shows, and returns whether the browser acts on it too. */
  const send = (type: string, detail: number, p: { x: number; y: number }, pointerType: string) => {
    const Type = type.startsWith('pointer') ? W.PointerEvent : W.MouseEvent;
    const event = new Type(type, {
      ...{ bubbles: true, cancelable: true, button: 0, pointerId: 1, detail, pointerType },
      ...{ clientX: p.x, clientY: p.y },
    });
    // After the commit the field is hidden: the browser sends the click to the grid.
    (input.hidden && !type.startsWith('pointer') ? grid : input).dispatchEvent(event);
    flushEditor(editor);
    return !event.defaultPrevented;
  };
  /** A press at the middle of B`r` that the browser sends to the field, with `on` at its point. */
  const press = (r: number, on: Element | null, detail = 1, pointerType = 'touch') => {
    seen = on;
    const own = send('pointerdown', 0, at(r), pointerType);
    send('pointerup', 0, at(r), pointerType);
    send('click', detail, at(r), pointerType);
    if (detail === 2) send('dblclick', detail, at(r), pointerType);
    return own;
  };
  const draft = (text: string) => {
    editor.select({ row: 2, col: 1 });
    editor.beginEdit(text);
    flushEditor(editor);
    input.setSelectionRange(1, 1);
  };
  draft('55');
  const state = () => {
    const { editing, selectionRef } = editor.snapshot();
    return { editing, selectionRef, text: input.hidden ? null : input.value };
  };
  const texts = () =>
    [2, 3, 4].map((r) => {
      editor.select({ row: r - 1, col: 1 });
      return editor.snapshot().activeCell?.content;
    });
  const active = () => (root as Document).activeElement;
  return { editor, scroller, grid, input, outer, at, send, press, draft, state, texts, active };
}
const DRAFT = { editing: true, selectionRef: 'B3', text: '55' };

describe('a tap on a cell beside the cell editor', () => {
  test.each([
    ['in a page', false],
    ['in a shadow root', true],
  ])('commits the draft and selects that cell, %s', async (_, shadow) => {
    const m = await mount(shadow);
    // The browser sends no `mousedown`, which would move the focus and the caret.
    expect(m.press(2, m.grid)).toBe(false);
    expect(m.state()).toEqual({ editing: false, selectionRef: 'B2', text: null });
    expect(m.active()).toBe(m.scroller);
    expect(m.texts()).toEqual(['102', '55', '104']);
  });

  test('a double tap edits that cell, and undo takes each edit back', async () => {
    const m = await mount();
    m.press(2, m.grid);
    m.press(2, m.grid, 2);
    expect(m.state()).toEqual({ editing: true, selectionRef: 'B2', text: '102' });
    m.input.value = '1029';
    m.editor.commitEdit();
    expect(m.texts()).toEqual(['1029', '55', '104']);
    m.editor.undo();
    m.editor.undo();
    expect(m.texts()).toEqual(['102', '103', '104']);
  });

  test('when the store refuses the commit, the draft keeps its text, caret and focus', async () => {
    const m = await mount();
    m.draft('=1+');
    for (const detail of [1, 2]) {
      expect(m.press(2, m.grid, detail)).toBe(false);
      expect(m.state()).toEqual({ ...DRAFT, text: '=1+' });
      expect([m.input.selectionStart, m.input.selectionEnd]).toEqual([1, 1]);
      expect(m.active()).toBe(m.input);
    }
  });

  test('a tap far from the field keeps a refused draft in the same way', async () => {
    const m = await mount();
    m.draft('=1+');
    const { x, y } = m.at(10);
    const W = m.input.ownerDocument.defaultView as unknown as typeof globalThis;
    const init = { bubbles: true, cancelable: true, pointerId: 1, pointerType: 'touch' };
    const down = new W.PointerEvent('pointerdown', { ...init, clientX: x, clientY: y });
    m.grid.dispatchEvent(down);
    m.grid.dispatchEvent(new W.PointerEvent('pointerup', { ...init, clientX: x, clientY: y }));
    expect(down.defaultPrevented).toBe(true);
    expect(m.state()).toEqual({ ...DRAFT, text: '=1+' });
    expect(m.active()).toBe(m.input);
  });

  test('a finger that pans from there keeps the draft', async () => {
    const m = await mount();
    m.press(2, m.input);
    const [from, to] = [m.at(2), m.at(8)];
    // The point of the finger is on the grid from here.
    (m.input.ownerDocument as Document).elementFromPoint = () => m.grid;
    m.send('pointerdown', 0, from, 'touch');
    m.send('pointermove', 0, to, 'touch');
    m.send('pointerup', 0, to, 'touch');
    expect(m.state()).toEqual(DRAFT);
  });
});

describe('a press that belongs to the cell editor', () => {
  test('a tap and a double tap on the field place the caret', async () => {
    const m = await mount();
    for (const detail of [1, 2, 3]) expect(m.press(3, m.input, detail)).toBe(true);
    expect(m.state()).toEqual(DRAFT);
  });

  test('a tap outside the grid stays where the browser sent it', async () => {
    const m = await mount();
    for (const on of [m.outer, null]) expect(m.press(2, on)).toBe(true);
    expect(m.state()).toEqual(DRAFT);
  });

  test('a mouse press has an exact target', async () => {
    const m = await mount();
    expect(m.press(2, m.grid, 1, 'mouse')).toBe(true);
    expect(m.state()).toEqual(DRAFT);
  });
});
