// A run of Tab moves stays in the row of the record when it passes a merged range. Enter after it
// goes to the row under the record, or keeps the active cell when no row shows there. The next value
// then never goes to the row above, or over the first cell of the record. The content of a merged
// range "is always stored in the top left cell" (`x:mergeCells`, `CT_MergeCells`, ECMA-376 Part 1,
// 18.3.1.55), so a run in its lower row makes a cell of an upper row active. The standard states no
// keys: these are rules of the editor. Each case enters its values through the grid keys and
// through the formula bar commands.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import type { EditMove, XlsxEditorInstance } from '../index.ts';
import {
  child,
  formatCellRef,
  MAX_ROWS,
  readXlsx,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
} from '../../store/index.ts';
import { flushEditor } from './flush-editor.ts';
import { mountConnected } from './connected-mount.ts';

let viewers: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const v of viewers) v.destroy();
  viewers = [];
});

const KEYS: Readonly<Record<EditMove, readonly [string, boolean]>> = {
  down: ['Enter', false],
  up: ['Enter', true],
  right: ['Tab', false],
  left: ['Tab', true],
};

async function open(sheet: Partial<FixtureSheet>, go: string) {
  const bytes = buildXlsx({ sheets: [{ name: 'S', rows: '', ...sheet }] });
  const { viewer: v, win, input, scroller } = await mountConnected(viewers, bytes);
  const W = win as unknown as typeof globalThis;
  const key = (k: string, shiftKey = false) => {
    const el = v.snapshot().editing ? input : scroller;
    const left = el.dispatchEvent(
      new W.KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true, shiftKey })
    );
    flushEditor(v);
    return !left;
  };
  expect(v.selectReference(go).ok).toBe(true);
  return {
    v,
    /** The move alone, with no typed text. False when the key goes on to the browser. */
    press: (move: EditMove) => key(...KEYS[move]),
    /** Enter one digit and move, by keys in the grid or by the commands of the formula bar. */
    enter: {
      grid(digit: string, move: EditMove) {
        key(digit);
        key(...KEYS[move]);
      },
      bar(digit: string, move: EditMove) {
        expect([v.setEditText(digit).ok, v.commitEdit(move).ok]).toEqual([true, true]);
        flushEditor(v);
      },
    },
    active: () => v.snapshot().activeCell?.ref,
    /** The words of the live region. */
    said: () => win.document.querySelector('.xlsx-live')?.textContent,
    /** The cells that hold a value in the saved workbook. */
    values() {
      const r = readXlsx(v.save()!);
      if (!r.ok) throw new Error('the saved file did not open');
      const part = xmlPartOf(r.pkg, workbookIndex(r.pkg)!.sheets[0]!.partName)!;
      const out: Record<string, string> = {};
      for (const e of sheetIndex(part).cells.values()) {
        const text = child(e.el, 'x:v')?.children[0];
        if (text?.type === 'text') out[formatCellRef(e)] = text.value;
      }
      return out;
    },
  };
}

const TALL = { merges: ['C2:C3'] };
const hiddenCol = (n: number) => `<cols><col min="${n}" max="${n}" width="9" hidden="1"/></cols>`;

/** What the case shows, the sheet, the first cell, the moves, and the cells that take 1, 2, 3... */
const CASES: readonly (readonly [
  string,
  Partial<FixtureSheet>,
  string,
  readonly EditMove[],
  readonly string[],
])[] = [
  [
    'a run that ends on a tall merged range',
    TALL,
    'A2',
    ['right', 'right', 'down', 'down'],
    ['A2', 'B2', 'C2', 'A3'],
  ],
  [
    'a run in the lower row of a merged range',
    TALL,
    'A3',
    ['right', 'right', 'down', 'down'],
    ['A3', 'B3', 'C2', 'A4'],
  ],
  [
    'a run that goes on past the merged range',
    TALL,
    'A3',
    ['right', 'right', 'right', 'down', 'down'],
    ['A3', 'B3', 'C2', 'D3', 'A4'],
  ],
  [
    'a run past two merged ranges that start in different rows',
    { merges: ['B1:B3', 'C2:D4'] },
    'A3',
    ['right', 'right', 'right', 'right', 'down', 'down'],
    ['A3', 'B1', 'C2', 'E3', 'F3', 'A4'],
  ],
  [
    'a run back with Shift+Tab past two merged ranges',
    { merges: ['B1:B3', 'C2:D4'] },
    'E3',
    ['left', 'left', 'left', 'down', 'down'],
    ['E3', 'C2', 'B1', 'A3', 'E4'],
  ],
  [
    'a run past a merged range, and back over it',
    TALL,
    'B3',
    ['right', 'right', 'left', 'left', 'down', 'down'],
    ['B3', 'C2', 'D3', 'C2', 'B3', 'B4'],
  ],
  [
    'a run past a merged range and a hidden column',
    { merges: ['C2:C3'], cols: hiddenCol(4) },
    'B3',
    ['right', 'right', 'down', 'down'],
    ['B3', 'C2', 'E3', 'B4'],
  ],
  [
    'a run past a merged range whose first column is hidden',
    { merges: ['B2:C3'], cols: hiddenCol(2) },
    'A3',
    ['right', 'right', 'down', 'down'],
    ['A3', 'B2', 'D3', 'A4'],
  ],
  [
    'a run back with Shift+Tab onto the merged range',
    TALL,
    'D3',
    ['left', 'down', 'down'],
    ['D3', 'C2', 'D4'],
  ],
  [
    'a run that ends on a wide merged range',
    { merges: ['B2:D2'] },
    'A2',
    ['right', 'down', 'down'],
    ['A2', 'B2', 'A3'],
  ],
  [
    'a run that starts on a merged range, from its lower cell',
    { merges: ['A2:A3', 'C2:C3'] },
    'A3',
    ['right', 'right', 'down', 'down'],
    ['A2', 'B2', 'C2', 'A4'],
  ],
  [
    'a hidden row after the record',
    { merges: ['C2:C3'], rows: row(3, [], 'hidden="1"') },
    'A2',
    ['right', 'right', 'down', 'down'],
    ['A2', 'B2', 'C2', 'A4'],
  ],
  [
    'a merged range whose first row is hidden',
    { merges: ['C2:C3'], rows: row(2, [], 'hidden="1"') },
    'A3',
    ['right', 'right', 'down', 'down'],
    ['A3', 'B3', 'C2', 'A4'],
  ],
  [
    'a merged range whose first column is hidden',
    { merges: ['B2:C3'], cols: hiddenCol(2) },
    'A3',
    ['right', 'down', 'down'],
    ['A3', 'B2', 'A4'],
  ],
];

const LAST = MAX_ROWS;
/** The sheet, the first cell, the cell that Enter stays in, and the cell after it in the record. */
const ENDS: readonly (readonly [string, Partial<FixtureSheet>, string, string, string])[] = [
  ['the last row', {}, `A${LAST}`, `C${LAST}`, `D${LAST}`],
  [
    'the lower row of a merged range',
    { merges: [`C${LAST - 1}:C${LAST}`] },
    `A${LAST}`,
    `C${LAST - 1}`,
    `D${LAST}`,
  ],
  [
    'a merged first cell that ends in the last row',
    { merges: [`A${LAST - 1}:A${LAST}`] },
    `A${LAST - 1}`,
    `C${LAST - 1}`,
    `D${LAST - 1}`,
  ],
  [
    'all rows after it are hidden',
    {
      merges: ['C2:C3'],
      rows: [1, 2, 3].map((n) => row(n, [], 'ht="15" customHeight="1"')).join(''),
      formatPr: 'defaultRowHeight="0" customHeight="1"',
    },
    'A3',
    'C2',
    'D3',
  ],
];

for (const by of ['grid', 'bar'] as const)
  describe(`entries by ${by}: each value takes its own cell`, () => {
    for (const [name, sheet, go, moves, cells] of CASES)
      test(name, async () => {
        const s = await open(sheet, go);
        moves.forEach((move, i) => s.enter[by](String(i + 1), move));
        // A cell that the run enters twice keeps its last value.
        expect(s.values()).toEqual(Object.fromEntries(cells.map((ref, i) => [ref, String(i + 1)])));
        for (const _ of moves) s.v.undo();
        expect(s.values()).toEqual({});
      });

    test('Shift+Enter goes up from the merged range, and ends the run', async () => {
      const s = await open(TALL, 'A3');
      s.enter[by]('1', 'right');
      s.enter[by]('2', 'right');
      s.enter[by]('3', 'up');
      expect(s.active()).toBe('C1');
      s.enter[by]('4', 'down');
      expect(s.active()).toBe('C2');
    });

    for (const [name, sheet, go, last, next] of ENDS)
      test(`no row shows under the record: ${name}`, async () => {
        const s = await open(sheet, go);
        const first = s.active()!;
        s.enter[by]('1', 'right');
        s.enter[by]('2', 'right');
        s.enter[by]('3', 'down');
        const record = { [first]: '1', [`B${go.slice(1)}`]: '2', [last]: '3' };
        expect([s.active(), s.v.snapshot().editing, s.values()]).toEqual([last, false, record]);
        // The live region names the cell that stays active, with its new value.
        expect(s.said()).toContain(last);
        expect(s.said()).toContain('3');
        // The record goes on: Enter again stays, and Tab goes to the next cell of its row.
        s.press('down');
        expect(s.active()).toBe(last);
        s.press('right');
        expect(s.active()).toBe(next);
        s.enter[by]('4', 'down');
        expect([s.active(), s.values()]).toEqual([next, { ...record, [next]: '4' }]);
        s.v.undo();
        expect([s.active(), s.values()]).toEqual([next, record]);
      });

    test('a selection of many cells keeps its range and its order', async () => {
      const s = await open(TALL, 'A2:C3');
      for (const [i, ref] of ['B2', 'C2', 'A3', 'B3', 'A2'].entries()) {
        s.enter[by](String(i + 1), 'right');
        expect([s.active(), s.v.snapshot().selectionRef]).toEqual([ref, 'A2:C3']);
      }
      expect(s.values()).toEqual({ A2: '1', B2: '2', C2: '3', A3: '4', B3: '5' });
    });
  });

test('Tab past a merged range in the last column leaves the grid from the lower row too', async () => {
  const s = await open({ merges: ['XFD2:XFD3'] }, 'XFC3');
  expect([s.press('right'), s.active()]).toEqual([true, 'XFD2']);
  expect([s.press('right'), s.active()]).toEqual([false, 'XFD2']);
});

test('with no typed text, Enter after Tab goes to the same cells', async () => {
  for (const [go, next] of [
    ['A2', 'A3'],
    ['A3', 'A4'],
  ] as const) {
    const s = await open(TALL, go);
    for (const move of ['right', 'right', 'down'] as const) s.press(move);
    expect([go, s.active()]).toEqual([go, next]);
  }
});
