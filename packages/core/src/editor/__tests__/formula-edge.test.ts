// A drag of the edge of a reference of an open formula (`formula-edge.ts`), in a happy-dom window:
// the reference takes the new corner, and the rest of the text, the caret, and the workbook stay.
// A cell reference is a column and a row, each with or without the absolute marker `$`
// (`A1-reference`, ECMA-376 Part 1, 18.17.2.3.1), and a sheet name can come before it (18.17.2.3).
// The standard does not say how an editor takes a reference from the pointer, so these tests hold
// the rules.

import { afterEach, describe, expect, test } from 'bun:test';
import { c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { flushEditor } from './flush-editor.ts';
import {
  active,
  at,
  caret,
  click,
  content,
  destroyEditors,
  draft,
  drag,
  hovers,
  key,
  open,
  OTHER,
  pointer,
  press,
  release,
  revision,
  SHEET,
  type,
  type Mounted,
  type Options,
} from './formula-draft-mount.ts';

afterEach(destroyEditors);

type Side = 'top' | 'bottom' | 'left' | 'right';
type Opened = Awaited<ReturnType<typeof open>>;

/** The point on the line of one side of the cell `ref`, or where two sides meet. */
function edge(m: Mounted, ref: string, ...sides: Side[]) {
  const n = (v: string) => Number.parseFloat(v);
  const col = m.host.querySelector(`[data-col="${ref.charCodeAt(0) - 65}"]`) as HTMLElement;
  const line = m.host.querySelector(`[data-row="${Number(ref.slice(1)) - 1}"]`) as HTMLElement;
  const { clientX, clientY } = at(m, ref);
  const [w, h] = [n(col.style.width) / 2, n(line.style.height) / 2];
  const x = sides.includes('left') ? -w : sides.includes('right') ? w : 0;
  const y = sides.includes('top') ? -h : sides.includes('bottom') ? h : 0;
  return { clientX: clientX + x, clientY: clientY + y };
}

/** Take the edge at `from` and hold it over the cell `to`. */
function pull(m: Mounted, from: PointerEventInit, to: string): void {
  press(m, to, from);
  drag(m, to);
  flushEditor(m.editor);
}
/** Drag the edge at `from` to the cell `to`. */
function resize(m: Mounted, from: PointerEventInit, to: string): void {
  pull(m, from, to);
  release(m, to);
  flushEditor(m.editor);
}
const over = (m: Mounted, place: PointerEventInit, init: PointerEventInit = {}) =>
  pointer(m, 'pointermove', 'A1', { buttons: 0, ...place, ...init });
const cursor = (m: Mounted) => m.stage.dataset.formulaEdge;
const bars = (m: Mounted) => m.host.querySelectorAll('.xlsx-formula-edge').length;
const undo = (m: Opened) => key(m.field, 'z', { ctrlKey: true });
const redo = (m: Opened) => key(m.field, 'y', { ctrlKey: true });

for (const where of ['cell', 'bar'] as const)
  describe(`an edge of a reference, from the ${where}`, () => {
    test('the lower edge extends the range, and only a commit writes the workbook', async () => {
      const m = await open(where, '=SUM(B1:B3)*2');
      const before = revision(m);
      pull(m, edge(m, 'B3', 'bottom'), 'B5');
      expect(draft(m)).toBe('=SUM(B1:B5)*2');
      release(m, 'B5');
      flushEditor(m.editor);
      expect(draft(m)).toBe('=SUM(B1:B5)*2');
      expect(active(m)).toEqual({ row: 0, col: 3 });
      expect(m.doc.activeElement).toBe(m.field);
      expect(revision(m)).toBe(before);
      // The adapter has the Enter and the Escape of the formula bar.
      m.editor.commitEdit();
      flushEditor(m.editor);
      expect(revision(m)).not.toBe(before);
      expect(content(m, 'D1')).toBe('=SUM(B1:B5)*2');
    });

    test('each side and each corner moves its own lines', async () => {
      const cases: [string, Side[], string, string][] = [
        ['B2', ['top'], 'B1', 'B1:C4'],
        ['C4', ['bottom'], 'C3', 'B2:C3'],
        ['B3', ['left'], 'A3', 'A2:C4'],
        ['C3', ['right'], 'E3', 'B2:E4'],
        ['C4', ['bottom', 'right'], 'E6', 'B2:E6'],
        ['B2', ['top', 'left'], 'A1', 'A1:C4'],
        ['C2', ['top', 'right'], 'E1', 'B1:E4'],
        ['B4', ['bottom', 'left'], 'A6', 'A2:C6'],
        // Past the opposite side, the two change places.
        ['C4', ['bottom'], 'C1', 'B1:C2'],
      ];
      for (const [ref, sides, to, want] of cases) {
        const m = await open(where, '=SUM(B2:C4)');
        resize(m, edge(m, ref, ...sides), to);
        expect(draft(m)).toBe(`=SUM(${want})`);
      }
    });

    test('Undo and Redo take the drag as one step', async () => {
      const m = await open(where, '=SUM(B1:B3)*2');
      resize(m, edge(m, 'B3', 'bottom'), 'B5');
      undo(m);
      expect(draft(m)).toBe('=SUM(B1:B3)*2');
      redo(m);
      expect(draft(m)).toBe('=SUM(B1:B5)*2');
    });

    test('Escape in the drag puts the text back, and the edit stays open', async () => {
      const m = await open(where, '=SUM(B1:B3)*2');
      const before = revision(m);
      pull(m, edge(m, 'B3', 'bottom'), 'B5');
      key(m.field, 'Escape');
      flushEditor(m.editor);
      expect(draft(m)).toBe('=SUM(B1:B3)*2');
      drag(m, 'B6');
      release(m, 'B6');
      expect(draft(m)).toBe('=SUM(B1:B3)*2');
      expect(cursor(m)).toBeUndefined();
      m.editor.cancelEdit();
      flushEditor(m.editor);
      expect(draft(m)).toBeNull();
      expect(revision(m)).toBe(before);
      expect(content(m, 'D1')).toBe('');
    });
  });

describe('the text around the reference', () => {
  const cases: [string, string, Side, string, string][] = [
    ['every `$` marker stays', '=SUM($B$1:B$3)', 'bottom', 'B5', '=SUM($B$1:B$5)'],
    ['a sheet name stays', '=SUM(Costs!B1:$B3)', 'bottom', 'B5', '=SUM(Costs!B1:$B5)'],
    ['the other terms stay', '=B2+SUM(B1:B3, 7)/C1', 'bottom', 'B5', '=B2+SUM(B1:B5, 7)/C1'],
    ['one cell grows to a range', '=SUM($B3)', 'bottom', 'B5', '=SUM($B3:$B5)'],
  ];
  for (const [name, text, side, to, want] of cases)
    test(name, async () => {
      const m = await open('cell', text);
      resize(m, edge(m, 'B3', side), to);
      expect(draft(m)).toBe(want);
    });

  test('a range that ends on one cell keeps the markers of its first cell, and Undo has both', async () => {
    const m = await open('cell', '=SUM($B1:B$3)');
    resize(m, edge(m, 'B3', 'bottom'), 'B1');
    expect(draft(m)).toBe('=SUM($B1)');
    undo(m);
    expect(draft(m)).toBe('=SUM($B1:B$3)');
  });

  test('the caret stays before and after the reference', async () => {
    for (const [from, to] of [
      [3, 3],
      [13, 13],
    ] as const) {
      const m = await open('bar', '=SUM(B1:B3)*2');
      m.field.setSelectionRange(from, from);
      m.doc.dispatchEvent(new (m.doc.defaultView!.Event as typeof Event)('selectionchange'));
      resize(m, edge(m, 'B3', 'bottom'), 'B5');
      expect(caret(m.field)).toEqual([to, to]);
    }
  });

  test('a reference that returns to its place has its own text again', async () => {
    const m = await open('cell', '=SUM(B3:B1)');
    pull(m, edge(m, 'B3', 'bottom'), 'B5');
    expect(draft(m)).toBe('=SUM(B1:B5)');
    drag(m, 'B3', edge(m, 'B3', 'bottom'));
    flushEditor(m.editor);
    expect(draft(m)).toBe('=SUM(B3:B1)');
    release(m, 'B3', edge(m, 'B3', 'bottom'));
    expect(draft(m)).toBe('=SUM(B3:B1)');
  });

  test('the user goes on with the text after the drag', async () => {
    const m = await open('cell', '=SUM(B1:B3)');
    resize(m, edge(m, 'B3', 'bottom'), 'B5');
    type(m.field, '*2');
    expect(draft(m)).toBe('=SUM(B1:B5)*2');
  });

  test('of two references on one line, the one at the caret moves', async () => {
    const m = await open('cell', '=SUM(B1:B3)+SUM(B2:B3');
    resize(m, edge(m, 'B3', 'bottom'), 'B5');
    expect(draft(m)).toBe('=SUM(B1:B3)+SUM(B2:B5');
  });

  test('a reference on another sheet has no edge here', async () => {
    const m = await open('cell', '=SUM(Other!B1:B3)', { sheets: [SHEET, OTHER] });
    over(m, edge(m, 'B3', 'bottom'));
    expect(cursor(m)).toBeUndefined();
  });
});

describe('the hover', () => {
  test('an edge shows its cursor and its bar, and the middle of a cell shows none', async () => {
    const m = await open('cell', '=SUM(B1:B3)');
    const want: [Side[], string, number][] = [
      [['bottom'], 'row', 1],
      [['right'], 'column', 1],
      [['bottom', 'right'], 'falling', 2],
      [['bottom', 'left'], 'rising', 2],
    ];
    for (const [sides, name, count] of want) {
      over(m, edge(m, 'B3', ...sides));
      expect([cursor(m), bars(m)]).toEqual([name, count]);
      over(m, at(m, 'B3'));
      expect([cursor(m), bars(m)]).toEqual([undefined, 0]);
    }
  });

  test('the cue goes when the pointer leaves the grid, and when the edit ends', async () => {
    const m = await open('cell', '=SUM(B1:B3)');
    over(m, edge(m, 'B3', 'bottom'));
    m.stage.dispatchEvent(new (m.doc.defaultView!.Event as typeof Event)('pointerleave'));
    expect([cursor(m), bars(m)]).toEqual([undefined, 0]);
    over(m, edge(m, 'B3', 'bottom'));
    expect(bars(m)).toBe(1);
    key(m.field, 'Escape');
    flushEditor(m.editor);
    expect([cursor(m), bars(m)]).toEqual([undefined, 0]);
  });

  test('an edge takes the place of the cells that a press writes', async () => {
    const m = await open('cell', '=SUM(B1:B3,');
    over(m, at(m, 'B3'));
    expect(hovers(m)).toBe(1);
    over(m, edge(m, 'B3', 'bottom'));
    expect([hovers(m), cursor(m)]).toEqual([0, 'row']);
  });

  test('a touch and a modifier key find no edge', async () => {
    const m = await open('cell', '=SUM(B1:B3)');
    for (const init of [{ pointerType: 'touch' }, { shiftKey: true }, { ctrlKey: true }]) {
      over(m, edge(m, 'B3', 'bottom'), init);
      expect(cursor(m)).toBeUndefined();
    }
  });

  test('a formula that is not open for edit has no edge', async () => {
    const m = await open('cell', '=SUM(B1:B3)');
    key(m.field, 'Enter');
    flushEditor(m.editor);
    m.editor.select({ row: 0, col: 3 });
    flushEditor(m.editor);
    over(m, edge(m, 'B3', 'bottom'));
    expect(cursor(m)).toBeUndefined();
    resize(m, edge(m, 'B3', 'bottom'), 'B5');
    expect(content(m, 'D1')).toBe('=SUM(B1:B3)');
  });
});

describe('the other gestures', () => {
  test('the middle of a cell of the range is a pick, as before', async () => {
    const m = await open('cell', '=SUM(B1:B3,');
    click(m, 'B3');
    expect(draft(m)).toBe('=SUM(B1:B3,B3');
  });

  test('a press on an edge with no move is a pick of its cell', async () => {
    const m = await open('cell', '=SUM(B1:B3,');
    const { clientX, clientY } = edge(m, 'B3', 'bottom');
    click(m, 'B3', { clientX, clientY: clientY - 1 });
    expect(draft(m)).toBe('=SUM(B1:B3,B3');
  });

  test('where the formula takes no pick, a press with no move changes nothing', async () => {
    const m = await open('cell', '=SUM(B1:B3)');
    const before = revision(m);
    click(m, 'B3', edge(m, 'B3', 'bottom'));
    flushEditor(m.editor);
    expect(draft(m)).toBe('=SUM(B1:B3)');
    expect(caret(m.field)).toEqual([11, 11]);
    expect(revision(m)).toBe(before);
    // The press made no undo step: the browser has the key, for the typed text.
    expect(undo(m).defaultPrevented).toBe(false);
  });

  test('a pick after a resize adds nothing to the resized reference', async () => {
    const m = await open('cell', '=SUM(B1:B3)+');
    resize(m, edge(m, 'B3', 'bottom'), 'B5');
    click(m, 'C1');
    expect(draft(m)).toBe('=SUM(B1:B5)+C1');
  });

  test('a lost pointer puts the text back', async () => {
    const m = await open('cell', '=SUM(B1:B3)');
    pull(m, edge(m, 'B3', 'bottom'), 'B5');
    pointer(m, 'pointercancel', 'B5');
    flushEditor(m.editor);
    expect(draft(m)).toBe('=SUM(B1:B3)');
    expect(cursor(m)).toBeUndefined();
  });
});

describe('the lines of the sheet', () => {
  const sheet = (more: Partial<FixtureSheet>): Options => ({ sheets: [{ ...SHEET, ...more }] });

  test('whole columns move only their columns', async () => {
    const m = await open('cell', '=SUM(B:C)');
    over(m, edge(m, 'B1', 'top'));
    expect(cursor(m)).toBeUndefined();
    resize(m, edge(m, 'C3', 'right'), 'E5');
    expect(draft(m)).toBe('=SUM(B:E)');
  });

  test('whole rows move only their rows', async () => {
    const m = await open('cell', '=SUM(2:3)');
    resize(m, edge(m, 'B3', 'bottom'), 'C5');
    expect(draft(m)).toBe('=SUM(2:5)');
  });

  test('a merged range under the pointer comes in whole', async () => {
    const m = await open('cell', '=SUM(B1:B3)', sheet({ merges: ['B5:C6'] }));
    resize(m, edge(m, 'B3', 'bottom'), 'B5');
    expect(draft(m)).toBe('=SUM(B1:C6)');
  });

  test('a hidden last row stays until the pointer comes to another row', async () => {
    const rows =
      row(1, [c('B1', 1)]) + '<row r="3" hidden="1"><c r="B3"><v>3</v></c></row>' + row(5, []);
    const m = await open('cell', '=SUM(B1:B3)', sheet({ rows }));
    pull(m, edge(m, 'B2', 'bottom'), 'B2');
    expect(draft(m)).toBe('=SUM(B1:B3)');
    drag(m, 'B5');
    flushEditor(m.editor);
    expect(draft(m)).toBe('=SUM(B1:B5)');
  });
});
