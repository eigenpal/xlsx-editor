// Which double-clicks edit a cell (`double-press.ts`). A browser sends `dblclick` after the
// second release when the two presses are near each other in time and place, also when a press
// was a drag. Each case sends the pointer events of the presses, with a paint after each one, and
// then the `dblclick` that a browser sends for them.
//
// Two plain presses on one cell edit the active cell (`x:selection/@activeCell`, `CT_Selection`,
// ECMA-376 Part 1, 18.3.1.78). A drag selects a range (`@sqref`), and the next Delete clears it.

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

const INVOICES = Array.from({ length: 12 }, (_, i) => i + 1)
  .map((r) => row(r, [c(`A${r}`, `INV-${r}`), c(`B${r}`, `PAY-${r}`), c(`C${r}`, 100 + r)]))
  .join('');

interface Point {
  readonly x: number;
  readonly y: number;
}

async function mount() {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.appendChild(host);
  const editor = createXlsxEditor({ fonts: FONTS });
  editors.push(editor);
  editor.attach(host);
  const scroller = host.querySelector('.xlsx-scroller') as HTMLElement;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 800 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 400 });
  const sheet = { headings: true, rows: INVOICES };
  await editor.load(
    buildXlsx({
      sheets: [
        { name: 'Invoices', ...sheet, merges: ['B8:C9'] },
        { name: 'Paid', ...sheet },
      ],
    })
  );
  flushEditor(editor);
  const W = win as unknown as typeof globalThis;
  const stage = host.querySelector('.xlsx-stage') as HTMLElement;
  const input = host.querySelector('.xlsx-cell-editor') as HTMLTextAreaElement;
  const n = (v: string) => Number.parseFloat(v);
  const edge = (axis: 'col' | 'row', i: number, side: 'left' | 'top', size: 'width' | 'height') => {
    const head = host.querySelector(`.xlsx-head[data-${axis}="${i}"]`) as HTMLElement;
    return n(head.parentElement!.style[side]) + n(head.style[side]) + n(head.style[size]);
  };
  /** A point `inset` pixels left of and above the bottom right corner of a cell. */
  const at = (ref: string, inset = 8): Point => ({
    x: edge('col', ref.charCodeAt(0) - 65, 'left', 'width') - inset,
    y: edge('row', Number(ref.slice(1)) - 1, 'top', 'height') - inset,
  });
  const send = (type: string, p: Point, init: PointerEventInit = {}) => {
    const base = { bubbles: true, cancelable: true, clientX: p.x, clientY: p.y, button: 0 };
    const Type = type === 'dblclick' ? W.MouseEvent : W.PointerEvent;
    stage.dispatchEvent(new Type(type, { ...base, pointerId: 1, ...init }));
    flushEditor(editor);
  };
  /** A press at the first point, a move to each other point, and a release at the last one. */
  const press = (path: readonly Point[], init: PointerEventInit = {}) => {
    send('pointerdown', path[0]!, init);
    for (const p of path.slice(1)) send('pointermove', p, init);
    send('pointerup', path.at(-1)!, init);
  };
  const key = (k: string) =>
    scroller.dispatchEvent(
      new W.KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true })
    );
  const text = (ref: string) => {
    editor.select({ row: Number(ref.slice(1)) - 1, col: ref.charCodeAt(0) - 65 });
    return editor.snapshot().activeCell?.content;
  };
  return { editor, input, at, send, press, key, text };
}

describe('two plain presses on one cell', () => {
  test('edit the whole text in place, and typed text commits', async () => {
    const m = await mount();
    m.press([m.at('B2')]);
    m.press([m.at('B2')]);
    expect(m.editor.snapshot().editing).toBe(false);
    m.send('dblclick', m.at('B2'));
    expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'B2' });
    expect(m.input.value).toBe('PAY-2');
  });

  test('edit it when the pointer moves inside the cell', async () => {
    const m = await mount();
    const [a, b] = [m.at('B2', 8), m.at('B2', 5)];
    m.press([a, b]);
    m.press([b, a]);
    m.send('dblclick', a);
    expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'B2' });
  });

  test('edit a merged cell, also with a press on another cell of its range', async () => {
    const m = await mount();
    const [a, b] = [m.at('B9', 1), m.at('C9', 30)];
    m.press([a, b]);
    m.press([b, a]);
    m.send('dblclick', a);
    expect(m.editor.snapshot().editing).toBe(true);
    expect(m.input.value).toBe('PAY-8');
  });

  test('edit it with two taps', async () => {
    const m = await mount();
    const touch = { pointerType: 'touch' };
    m.press([m.at('B2')], touch);
    m.press([m.at('B2')], touch);
    m.send('dblclick', m.at('B2'));
    expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'B2' });
  });

  test('edit it after an earlier drag', async () => {
    const m = await mount();
    m.press([m.at('B2'), m.at('C4')]);
    m.press([m.at('B2')]);
    m.press([m.at('B2')]);
    m.send('dblclick', m.at('B2'));
    expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'B2' });
  });
});

describe('a double-click whose presses select more than one cell opens no editor', () => {
  test('a drag of the second press keeps its range, and Delete clears it', async () => {
    const m = await mount();
    m.press([m.at('B2')]);
    m.press([m.at('B2'), m.at('C3'), m.at('C4')]);
    m.send('dblclick', m.at('C4'));
    expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef: 'B2:C4' });
    m.key('Delete');
    expect(['B2', 'C4', 'B5'].map(m.text)).toEqual(['', '', 'PAY-5']);
  });

  test('a drag that comes back to its cell', async () => {
    const m = await mount();
    m.press([m.at('B2')]);
    m.press([m.at('B2'), m.at('C4'), m.at('B2')]);
    m.send('dblclick', m.at('B2'));
    expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef: 'B2' });
    m.key('Delete');
    expect(['B2', 'C4'].map(m.text)).toEqual(['', '104']);
  });

  test('a drag of the first press', async () => {
    const m = await mount();
    m.press([m.at('B2'), m.at('C4'), m.at('B2')]);
    m.press([m.at('B2')]);
    m.send('dblclick', m.at('B2'));
    expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef: 'B2' });
  });

  test.each([
    ['both presses', true],
    ['the second press', false],
  ])('Shift with %s', async (_, first) => {
    const m = await mount();
    m.editor.select({ row: 1, col: 0 });
    m.press([m.at('C4')], { shiftKey: first });
    m.press([m.at('C4')], { shiftKey: true });
    m.send('dblclick', m.at('C4'), { shiftKey: true });
    const selectionRef = first ? 'A2:C4' : 'C4';
    expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef });
  });

  test('Control, which adds a range', async () => {
    const m = await mount();
    m.editor.select({ row: 1, col: 0 });
    m.press([m.at('C4')], { ctrlKey: true });
    m.press([m.at('C4')], { ctrlKey: true });
    m.send('dblclick', m.at('C4'), { ctrlKey: true });
    expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef: 'A2 C4' });
  });

  test('presses a few pixels apart on two cells select the second cell', async () => {
    const m = await mount();
    const near = m.at('B2', 1);
    const next = { x: near.x + 2, y: near.y };
    m.press([near]);
    expect(m.editor.snapshot().selectionRef).toBe('B2');
    m.press([next]);
    m.send('dblclick', next);
    expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef: 'C2' });
  });

  test('presses on the same address of two sheets', async () => {
    const m = await mount();
    m.press([m.at('B2')]);
    m.editor.setActiveSheet(1);
    flushEditor(m.editor);
    m.press([m.at('B2')]);
    m.send('dblclick', m.at('B2'));
    expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef: 'B2' });
  });

  test('a selection that a key moved during the second press', async () => {
    const m = await mount();
    m.press([m.at('B2')]);
    m.send('pointerdown', m.at('B2'));
    m.key('ArrowDown');
    m.send('pointerup', m.at('B2'));
    m.send('dblclick', m.at('B2'));
    expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef: 'B3' });
  });
});
