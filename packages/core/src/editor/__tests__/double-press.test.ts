// Which double-clicks edit a cell (`double-press.ts`). A browser sends `dblclick` after the
// second release when the two presses are near each other in time and place, also when a press
// was a drag. Each case sends the pointer events of the presses, with a paint after each one, and
// then the `dblclick` that a browser sends for them.
//
// Two plain presses on one cell edit the active cell (`x:selection/@activeCell`, `CT_Selection`,
// ECMA-376 Part 1, 18.3.1.78). A drag selects a range (`@sqref`), and the next Delete clears it.
//
// The grid can move between the presses: a message takes room above it, or a row (`x:row/@ht`,
// `CT_Row`, 18.3.1.73) gets taller. The browser sends the second press at the same window point,
// on another cell. happy-dom lays nothing out, so a test moves the stage by hand (`shift`).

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
  let top = 0;
  const rect = stage.getBoundingClientRect();
  stage.getBoundingClientRect = () => ({ ...rect, left: 0, top }) as DOMRect;
  /** The page moves the grid down by `by` pixels, or up. */
  const shift = (by: number) => void (top += by);
  const n = (v: string) => Number.parseFloat(v);
  const edge = (axis: 'col' | 'row', i: number, side: 'left' | 'top', size: 'width' | 'height') => {
    const head = host.querySelector(`.xlsx-head[data-${axis}="${i}"]`) as HTMLElement;
    return n(head.parentElement!.style[side]) + n(head.style[side]) + n(head.style[size]);
  };
  /** A point `inset` pixels left of and above the bottom right corner of a cell. */
  const at = (ref: string, inset = 8): Point => ({
    x: edge('col', ref.charCodeAt(0) - 65, 'left', 'width') - inset,
    y: top + edge('row', Number(ref.slice(1)) - 1, 'top', 'height') - inset,
  });
  const send = (type: string, p: Point, init: PointerEventInit = {}) => {
    const base = { bubbles: true, cancelable: true, clientX: p.x, clientY: p.y, button: 0 };
    const Type = type.endsWith('click') ? W.MouseEvent : W.PointerEvent;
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
  /** Opens `ref` with a key, and types `value` in the cell editor, with no commit. */
  const draft = (ref: string, value: string) => {
    editor.select({ row: Number(ref.slice(1)) - 1, col: ref.charCodeAt(0) - 65 });
    flushEditor(editor);
    key('5');
    input.value = value;
    expect(editor.snapshot().editing).toBe(true);
  };
  const wheel = () => scroller.dispatchEvent(new W.WheelEvent('wheel', { deltaY: 1 }));
  return { editor, host, input, at, send, press, key, text, shift, draft, wheel };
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

describe('the grid moves between two presses at one place', () => {
  // The room of one line and of two lines of messages, and the end of a message.
  for (const by of [29, 47, -29])
    test(`by ${by} pixels after a commit: the pressed cell opens, and only it takes the text`, async () => {
      const m = await mount();
      m.draft('C3', '-400');
      const c5 = m.at('C5');
      m.press([c5]);
      expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef: 'C5' });
      m.shift(by);
      m.press([c5]);
      const other = m.editor.snapshot().selectionRef!;
      expect(other).not.toBe('C5');
      const was = `${100 + Number(other.slice(1))}`;
      m.send('dblclick', c5);
      expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'C5' });
      expect(m.input.value).toBe('105');
      m.input.value = '1059';
      m.editor.commitEdit();
      expect(['C3', 'C5'].map(m.text)).toEqual(['-400', '1059']);
      if (other !== 'C3') expect(m.text(other)).toBe(was);
    });

  test('a commit makes a row above taller', async () => {
    const m = await mount();
    m.draft('B2', 'PAY-2\ntwo\nthree');
    const b6 = m.at('B6');
    m.press([b6]);
    m.press([b6]);
    expect(m.editor.snapshot().selectionRef).not.toBe('B6');
    m.send('dblclick', b6);
    expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'B6' });
    expect(m.input.value).toBe('PAY-6');
  });

  test('two taps, and a merged cell', async () => {
    const m = await mount();
    const b9 = m.at('B9');
    m.press([b9], { pointerType: 'touch' });
    m.shift(47);
    m.press([b9], { pointerType: 'touch' });
    expect(m.editor.snapshot().selectionRef).not.toBe('B8:C9');
    m.send('dblclick', b9);
    expect(m.editor.snapshot().editing).toBe(true);
    expect(m.input.value).toBe('PAY-8');
  });

  test('small moves of the pointer during each press', async () => {
    const m = await mount();
    // After the shift, C4 is under the pointer: the move must not extend the selection to it.
    const at = m.at('C5');
    const near = { x: at.x + 2, y: at.y + 2 };
    m.draft('C3', '-400');
    m.send('pointerdown', at);
    m.shift(29);
    m.send('pointermove', near);
    m.send('pointerup', near);
    expect(m.editor.snapshot().selectionRef).toBe('C5');
    m.press([near, at]);
    m.send('dblclick', at);
    expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'C5' });
  });

  test.each([
    ['the middle of a column heading', 12],
    ['the edge of a column heading', 1],
  ])('the second press is on %s: no size changes', async (_, inset) => {
    const m = await mount();
    const c1 = m.at('C1', inset);
    const width = () => (m.host.querySelector('[data-col="2"]') as HTMLElement).style.width;
    const was = width();
    m.press([c1]);
    m.shift(20);
    m.press([c1]);
    expect(m.editor.snapshot().selectionRef).toBe(inset === 1 ? 'C1' : 'C1:C1048576');
    m.send('dblclick', c1);
    expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'C1' });
    expect(width()).toBe(was);
  });

  test('a press becomes a drag at 4 pixels', async () => {
    const m = await mount();
    const near = m.at('B2', 1);
    m.press([near, { x: near.x + 3, y: near.y }]);
    expect(m.editor.snapshot().selectionRef).toBe('B2');
    m.press([near, { x: near.x + 4, y: near.y }]);
    expect(m.editor.snapshot().selectionRef).toBe('B2:C2');
  });

  test('with no dblclick, the second press selects the cell that shows there', async () => {
    const m = await mount();
    const c5 = m.at('C5');
    m.press([c5]);
    m.shift(29);
    const shown = m.at('C4');
    expect(Math.abs(shown.y - c5.y)).toBeLessThan(12);
    m.press([c5]);
    expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef: 'C4' });
    m.key('Delete');
    expect(['C4', 'C5'].map(m.text)).toEqual(['', '105']);
  });

  const between: [string, (m: Awaited<ReturnType<typeof mount>>) => void][] = [
    ['a wheel', (m) => m.wheel()],
    ['a key that moves the selection', (m) => void m.key('ArrowDown')],
    ['a zoom', (m) => m.editor.setZoom(110)],
    ['a new row', (m) => void m.editor.insertRows()],
  ];
  test.each(between)('after %s, the second press is another aim', async (_, act) => {
    const m = await mount();
    const c5 = m.at('C5');
    m.press([c5]);
    act(m);
    flushEditor(m.editor);
    m.shift(29);
    m.press([c5]);
    const { selectionRef } = m.editor.snapshot();
    m.send('dblclick', c5);
    expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef });
  });

  test.each([
    ['a drag', { path: true }],
    ['Shift', { init: { shiftKey: true } }],
    ['Control', { init: { ctrlKey: true } }],
  ] as const)('the second press with %s selects, and opens no editor', async (_, how) => {
    const m = await mount();
    const c5 = m.at('C5');
    const far = 'path' in how ? [{ x: c5.x, y: m.at('C7').y }] : [];
    m.press([c5]);
    m.shift(29);
    m.press([c5, ...far], 'init' in how ? how.init : {});
    const { selectionRef } = m.editor.snapshot();
    expect(selectionRef).not.toBe('C5');
    m.send('dblclick', far[0] ?? c5);
    expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef });
  });

  test('presses on two cells of the first paint select the second cell', async () => {
    const m = await mount();
    const near = m.at('B5', 1);
    const next = { x: near.x + 2, y: near.y };
    m.press([near]);
    m.shift(29);
    m.press([next]);
    m.send('dblclick', next);
    expect(m.editor.snapshot().editing).toBe(false);
    expect(m.editor.snapshot().selectionRef).toStartWith('C');
  });

  test('a refused commit keeps its draft open', async () => {
    const m = await mount();
    // After a number, the draft takes no reference: the press commits, and the store refuses.
    m.draft('C3', '=SUM(1');
    const c5 = m.at('C5');
    m.press([c5]);
    m.shift(29);
    m.press([c5]);
    m.send('dblclick', c5);
    expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'C3' });
    expect(m.input.value).toBe('=SUM(1');
  });

  test('in view mode, the pressed cell is selected and refuses the edit', async () => {
    const m = await mount();
    m.editor.setMode('view');
    flushEditor(m.editor);
    const c5 = m.at('C5');
    m.press([c5]);
    m.shift(29);
    m.press([c5]);
    m.send('dblclick', c5);
    const refusal = { code: 'view-mode' };
    expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef: 'C5', refusal });
  });
});

describe('a third click after the grid moved the open editor away', () => {
  /** A draft in C3, and a double-click on C5 whose first press moves the grid. */
  const opened = async () => {
    const m = await mount();
    m.draft('C3', '-400');
    const c5 = m.at('C5');
    const click = (detail: number, init: PointerEventInit = {}) => {
      m.press([c5], init);
      if (detail === 1) m.shift(29);
      m.send('click', c5, { ...init, detail });
      if (detail === 2) m.send('dblclick', c5, { detail });
    };
    click(1);
    click(2);
    expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'C5' });
    return { ...m, c5, click };
  };

  test('selects the whole text of the pressed cell, and undo steps stay the same', async () => {
    const m = await opened();
    for (const detail of [3, 4]) {
      m.click(detail);
      expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'C5' });
      expect([m.input.value, m.input.selectionStart, m.input.selectionEnd]).toEqual(['105', 0, 3]);
    }
    // Some browsers send `dblclick` for the fourth click too.
    m.send('dblclick', m.c5, { detail: 4 });
    expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'C5' });
    m.input.value = '9';
    m.editor.commitEdit();
    expect(['C3', 'C4', 'C5'].map(m.text)).toEqual(['-400', '104', '9']);
    m.editor.undo();
    m.editor.undo();
    expect(['C3', 'C4', 'C5'].map(m.text)).toEqual(['103', '104', '105']);
    expect(m.editor.snapshot().canUndo).toBe(false);
  });

  test('a later click, which starts a new count, selects the cell that shows there', async () => {
    const m = await opened();
    m.click(1);
    expect(m.editor.snapshot()).toMatchObject({ editing: false, selectionRef: 'C4' });
  });

  test.each(['two cells', 'a column heading'])('a later third click on %s', async (where) => {
    const m = await opened();
    m.editor.commitEdit();
    // No double-click of this series edits a cell, so C5 stays closed.
    const at = where === 'two cells' ? m.at('B7', 1) : { ...m.at('B7'), y: 33 };
    const next = where === 'two cells' ? { x: at.x + 2, y: at.y } : at;
    for (const [detail, p] of [
      [1, at],
      [2, next],
      [3, next],
    ] as const) {
      m.press([p]);
      m.send('click', p, { detail });
      if (detail === 2) m.send('dblclick', p, { detail });
    }
    const { editing, selectionRef } = m.editor.snapshot();
    expect(editing).toBe(false);
    expect(selectionRef).toMatch(where === 'two cells' ? /^C\d$/ : /^B1:B1048576$/);
  });

  test.each([
    ['Shift', (m: Awaited<ReturnType<typeof opened>>) => m.click(3, { shiftKey: true })],
    [
      'a wheel before it',
      (m: Awaited<ReturnType<typeof opened>>) => {
        m.wheel();
        m.click(3);
      },
    ],
  ] as const)('with %s, it opens no editor', async (_, act) => {
    const m = await opened();
    act(m);
    expect(m.editor.snapshot().editing).toBe(false);
    expect(m.editor.snapshot().selectionRef).not.toBe('C5');
  });

  test('a text that the store refuses stays open', async () => {
    const m = await opened();
    // A press after the number attempts to commit the incomplete call.
    m.input.value = '=SUM(1';
    m.click(3);
    expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'C5' });
    expect(m.input.value).toBe('=SUM(1');
  });

  test('a third click at an empty argument picks the cell and keeps the original edit', async () => {
    const m = await opened();
    m.input.value = '=SUM(';
    m.click(3);
    expect(m.editor.snapshot()).toMatchObject({ editing: true, selectionRef: 'C5' });
    expect(m.input.value).toBe('=SUM(C4');
  });
});
