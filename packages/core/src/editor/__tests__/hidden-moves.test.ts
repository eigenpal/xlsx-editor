// The keys never leave the active cell on a hidden cell while another cell shows, however many rows
// or columns are hidden (`x:row/@hidden`, `CT_Row`, ECMA-376 Part 1, 18.3.1.73, and
// `x:col/@hidden`, `CT_Col`, 18.3.1.13), so a second entry never replaces the first one. The
// standard states no keys, so the rules are rules of the editor. Each case types through the grid
// and reads the cells again.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import en from '../../../../i18n/en.json';
import {
  createWorkbookFileSession,
  memoryRecoveryStore,
  type WorkbookDestination,
  type XlsxEditorInstance,
} from '../index.ts';
import type { EditRefusal } from '../cell-input.ts';
import { editingOf } from '../editing-registry.ts';
import { heldEntry } from '../held-entry.ts';
import {
  child,
  formatCellRef,
  parseCellRef,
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

const HIDDEN = 'hidden="1"';
const at = (ref: string) => {
  const { row: r, col } = parseCellRef(ref)!;
  return { row: r, col };
};
const hiddenRows = (from: number, to: number) =>
  Array.from({ length: to - from + 1 }, (_, i) => row(from + i, [], HIDDEN)).join('');
const hiddenCols = (min: number, max: number) =>
  `<cols><col min="${min}" max="${max}" width="9" hidden="1"/></cols>`;
const BACK = { shiftKey: true };
const MOD = { ctrlKey: true };

async function open(sheet: Partial<FixtureSheet>, go?: string) {
  const bytes = buildXlsx({ sheets: [{ name: 'S', headings: true, rows: '', ...sheet }] });
  const { viewer: v, win, input, scroller } = await mountConnected(viewers, bytes);
  const W = win as unknown as typeof globalThis;
  /**
   * Press a key where the keyboard is: in the open cell editor, else on the grid. False when the
   * editor took it, as `dispatchEvent`.
   */
  const key = (k: string, init: KeyboardEventInit = {}) => {
    const el = v.snapshot().editing ? input : scroller;
    const left = el.dispatchEvent(
      new W.KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true, ...init })
    );
    flushEditor(v);
    return left;
  };
  const stage = scroller.ownerDocument.querySelector('.xlsx-stage') as HTMLElement;
  const rowHeads = () => [...stage.querySelectorAll<HTMLElement>('.xlsx-head[data-row]')];
  const s = {
    v,
    key,
    /** Type one digit and press `k`. */
    type(digit: string, k: string, init: KeyboardEventInit = {}) {
      key(digit);
      expect([digit, v.snapshot().refusal?.code, v.snapshot().editing]).toEqual([
        digit,
        undefined,
        true,
      ]);
      key(k, init);
    },
    /** The row headings of the window, from the top. */
    heads: () => rowHeads().map((el) => el.textContent),
    /** The column headings of the window, from the left. */
    columns: () => [...stage.querySelectorAll('.xlsx-head[data-col]')].map((el) => el.textContent),
    /** Press the middle of a row heading, where the grid paints it. */
    pressHead(name: string) {
      const el = rowHeads().find((h) => h.textContent === name)!;
      const [top, height] = [parseFloat(el.style.top), parseFloat(el.style.height)];
      const init = { bubbles: true, cancelable: true, button: 0, pointerId: 1, clientX: 5 };
      const clientY = parseFloat(el.parentElement!.style.top) + top + height / 2;
      stage.dispatchEvent(new W.PointerEvent('pointerdown', { ...init, clientY }));
      stage.dispatchEvent(new W.PointerEvent('pointerup', { ...init, clientY }));
      flushEditor(v);
    },
    /** The cell texts of the window. */
    shown: () =>
      Object.fromEntries(
        [...stage.querySelectorAll<HTMLElement>('[data-cell]')].map((el) => [
          el.dataset.cell,
          el.textContent,
        ])
      ),
    active: () => v.snapshot().activeCell?.ref,
    /** The text of the live region. */
    live: () => scroller.ownerDocument.querySelector('[aria-live]')?.textContent,
    ref: () => v.snapshot().selectionRef,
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
  if (go) expect(v.selectReference(go).ok).toBe(true);
  return s;
}

describe('a run of more than 4,096 hidden rows', () => {
  const LONG = { rows: hiddenRows(2, 5000) };

  test('Enter in B:B goes past it, and the second value does not replace the first', async () => {
    const s = await open(LONG, 'B:B');
    s.type('1', 'Enter');
    expect([s.active(), s.ref()]).toEqual(['B5001', 'B1:B1048576']);
    s.type('2', 'Enter');
    expect(s.values()).toEqual({ B1: '1', B5001: '2' });
    s.key('Enter', BACK);
    s.key('Enter', BACK);
    expect(s.active()).toBe('B1');
    // Back from the first cell, Enter wraps to the last row.
    s.key('Enter', BACK);
    expect(s.active()).toBe('B1048576');
    s.key('Enter');
    expect(s.active()).toBe('B1');
  });

  test('the grid shows each value, and a press on the second row takes the row after the run', async () => {
    const s = await open(LONG, 'B:B');
    s.type('1', 'Enter');
    s.type('2', 'Enter');
    expect(s.heads().slice(0, 3)).toEqual(['1', '5001', '5002']);
    expect(s.shown()).toEqual({ B1: '1', B5001: '2' });
    s.pressHead('5001');
    expect(s.ref()).toBe('A5001:XFD5001');
  });

  test('Enter, Tab and the arrows from one cell stop only on a cell that shows', async () => {
    const s = await open(LONG, 'A1');
    s.type('1', 'Enter');
    expect(s.active()).toBe('A5001');
    s.type('2', 'Enter', BACK);
    expect(s.active()).toBe('A1');
    s.key('ArrowDown');
    expect(s.active()).toBe('A5001');
    s.key('ArrowUp');
    expect(s.active()).toBe('A1');
    s.key('ArrowDown', BACK);
    expect(s.ref()).toBe('A1:A5001');
    expect(s.values()).toEqual({ A1: '1', A5001: '2' });
  });

  test('Page Down, Page Up, Mod+Home and Mod with an arrow go past it too', async () => {
    const s = await open({ rows: LONG.rows + row(5003, [c('A5003', 3)]) }, 'A1');
    s.key('PageDown');
    expect(s.active()).toBe('A5001');
    s.key('PageUp');
    expect(s.active()).toBe('A1');
    s.key('ArrowDown', MOD);
    expect(s.active()).toBe('A5003');
    s.key('ArrowUp', MOD);
    expect(s.active()).toBe('A1');
    const top = await open({ rows: hiddenRows(1, 5000) }, 'C6000');
    top.key('Home', MOD);
    expect(top.active()).toBe('A5001');
  });

  test('a run of hidden columns: Tab and the arrows in both directions', async () => {
    const s = await open({ cols: hiddenCols(2, 9000) }, '3:3');
    s.type('1', 'Tab');
    s.type('2', 'Tab', BACK);
    expect(s.active()).toBe('A3');
    expect(s.values()).toEqual({ A3: '1', [formatCellRef({ row: 2, col: 9000 })]: '2' });
    s.v.select(at('A3'));
    s.key('ArrowRight');
    expect(s.active()).toBe(formatCellRef({ row: 2, col: 9000 }));
    s.key('ArrowLeft');
    expect(s.active()).toBe('A3');
  });

  test('rows that no x:row states, to the far end of the sheet', async () => {
    const tall = 'ht="15" customHeight="1"';
    const s = await open(
      {
        rows: row(1, [], tall) + row(900_000, [], tall),
        formatPr: 'defaultRowHeight="0" customHeight="1"',
      },
      'B:B'
    );
    s.type('1', 'Enter');
    s.type('2', 'Enter');
    expect(s.values()).toEqual({ B1: '1', B900000: '2' });
    expect(s.active()).toBe('B1');
    s.v.select(at('B1'));
    s.key('ArrowDown', MOD);
    expect(s.active()).toBe('B900000');
    // No row after it shows, so Enter stays, as in the last row of a sheet.
    s.key('Enter');
    expect(s.active()).toBe('B900000');
  });
});

describe('a merged range whose first row or column is hidden', () => {
  /** A title over B:D, whose first column is hidden. */
  const TITLE = { cols: hiddenCols(1, 2), merges: ['B1:D1'] };

  for (const [name, k, init] of [
    ['Enter', 'Enter', {}],
    ['Arrow Down', 'ArrowDown', {}],
    ['Page Down', 'PageDown', {}],
    ['Mod+Arrow Down', 'ArrowDown', MOD],
  ] as const)
    test(`${name} from the title goes to the first column that shows`, async () => {
      const s = await open(TITLE, 'B1');
      s.key(k, init);
      expect(s.active()?.[0]).toBe('C');
      s.type('7', 'ArrowDown');
      expect(Object.keys(s.values()).map((ref) => ref[0])).toEqual(['C']);
      expect(s.active()?.[0]).toBe('C');
    });

  test('an entry in the title, then in the cell under it, and back', async () => {
    const s = await open(TITLE, 'B1');
    s.type('1', 'Enter');
    s.type('2', 'Enter', BACK);
    expect(s.active()).toBe('B1');
    expect(s.values()).toEqual({ B1: '1', C2: '2' });
  });

  test('Enter after Tab goes back to the first column that shows under the title', async () => {
    const s = await open(TITLE, 'B1');
    s.type('1', 'Tab');
    s.type('2', 'Tab');
    s.type('3', 'Enter');
    expect(s.active()).toBe('C2');
  });

  test('under a title, another merged range takes the entry in its first cell', async () => {
    const s = await open({ ...TITLE, merges: ['B1:D1', 'B2:D3'] }, 'B1');
    s.type('1', 'Enter');
    s.type('2', 'Enter');
    expect([s.values(), s.active()]).toEqual([{ B1: '1', B2: '2' }, 'C4']);
  });

  test('a merged range of rows whose first row is hidden: Tab and the arrows', async () => {
    const s = await open({ rows: row(6, [], HIDDEN), merges: ['B6:B8'] }, 'B6');
    s.type('1', 'Tab');
    expect(s.active()).toBe('C7');
    s.key('ArrowLeft');
    expect(s.active()).toBe('B6');
    s.key('Tab', BACK);
    expect(s.active()).toBe('A7');
    s.key('Tab');
    s.key('Home');
    expect(s.active()).toBe('A7');
  });

  test('Shift with an arrow keeps the hidden corner of the range', async () => {
    const s = await open({ cols: hiddenCols(2, 2) }, 'A1:B2');
    s.key('ArrowDown', BACK);
    expect(s.ref()).toBe('A1:B3');
    s.v.selectReference('A:B');
    s.key('ArrowDown', BACK);
    expect(s.ref()).toBe('A1:B1048576');
  });

  test('Enter and Tab inside a selection visit the title once, in both directions', async () => {
    const s = await open(TITLE, 'A1:D3');
    const visit = (k: string, init: KeyboardEventInit = {}) =>
      Array.from({ length: 5 }, () => (s.key(k, init), s.active()));
    expect(s.active()).toBe('B1');
    expect(visit('Enter')).toEqual(['C2', 'C3', 'D2', 'D3', 'B1']);
    expect(visit('Enter', BACK)).toEqual(['D3', 'D2', 'C3', 'C2', 'B1']);
    expect(visit('Tab')).toEqual(['C2', 'D2', 'C3', 'D3', 'B1']);
    expect(visit('Tab', BACK)).toEqual(['D3', 'C3', 'D2', 'C2', 'B1']);
    expect(s.ref()).toBe('A1:D3');
  });
});

describe('whole rows, whole columns and the whole sheet over a merged range that shows in part', () => {
  /** Columns A and B are hidden, and a title over B:D still shows. */
  const TITLE = {
    cols: hiddenCols(1, 2),
    merges: ['B1:D1'],
    rows: row(1, [c('A1', 11), c('B1', 22)]),
  };
  /** Rows 1 and 2 are hidden, and a title over rows 2 to 4 still shows. */
  const SIDE = {
    merges: ['A2:A4'],
    rows: row(1, [c('A1', 11)], HIDDEN) + row(2, [c('A2', 22)], HIDDEN),
  };
  type Open = Awaited<ReturnType<typeof open>>;
  const refer = (ref: string) => (s: Open) => void s.v.selectReference(ref);
  const all = (s: Open) => s.key('a', MOD);

  for (const [name, sheet, go, title, second] of [
    ['1:1', TITLE, refer('1:1'), 'B1', 'E1'],
    ['1:2', TITLE, refer('1:2'), 'B1', 'C2'],
    ['Mod+A over a title', TITLE, all, 'B1', 'C2'],
    ['A:A', SIDE, refer('A:A'), 'A2', 'A5'],
    ['A:B', SIDE, refer('A:B'), 'A2', 'A5'],
    ['Mod+A beside a title', SIDE, all, 'A2', 'A5'],
  ] as const)
    test(`${name}: the title takes the entry, and the selection stays`, async () => {
      const s = await open(sheet);
      go(s);
      const range = s.ref();
      expect(s.active()).toBe(title);
      s.type('7', 'Enter');
      expect([s.active(), s.ref()]).toEqual([second, range]);
      s.type('8', 'Enter');
      expect(s.values()).toEqual({ A1: '11', [title]: '7', [second]: '8' });
      s.v.undo();
      s.v.undo();
      expect(s.values()).toEqual({ A1: '11', [title]: '22' });
    });

  test('a title whose first cell is outside the band takes no entry: the next cell does', async () => {
    const rows = await open({ cols: hiddenCols(1, 1), merges: ['B1:D2'] }, '2:2');
    rows.type('7', 'Enter');
    expect([rows.values(), rows.active()]).toEqual([{ E2: '7' }, 'F2']);
    const cols = await open({ rows: row(1, [], HIDDEN), merges: ['A2:B4'] }, 'B:B');
    cols.type('7', 'Enter');
    expect([cols.values(), cols.active()]).toEqual([{ B5: '7' }, 'B6']);
  });

  test('the shown row of a title whose first row is hidden: no value goes under the title', async () => {
    const title = row(1, [c('A1', 777)], HIDDEN);
    const s = await open({ rows: title, merges: ['A1:D2'] }, '2:2');
    s.type('7', 'Enter');
    expect([s.values(), s.active(), s.ref()]).toEqual([{ A1: '777', E2: '7' }, 'F2', 'A2:XFD2']);
    const cols = await open({ cols: hiddenCols(1, 1), merges: ['A1:B4'] }, 'B:B');
    cols.type('7', 'Enter');
    expect([cols.values(), cols.active()]).toEqual([{ B5: '7' }, 'B6']);
  });

  test('a band that merged ranges from outside it cover whole refuses the entry', async () => {
    const s = await open({ cols: hiddenCols(1, 1), merges: ['A1:XFD2'] }, '2:2');
    s.key('7');
    expect([s.v.snapshot().refusal?.code, s.values()]).toEqual(['hidden-entry', {}]);
  });

  describe('when the band shows no cell but the ones under a title', () => {
    const tall = 'ht="15" customHeight="1"';
    /** `A1:D2` over the shown row 2, with every column after D hidden. */
    const ROW = {
      rows: row(1, [c('A1', 11)], HIDDEN) + row(3, [c('A3', 33)]),
      cols: hiddenCols(5, 16384),
      merges: ['A1:D2'],
    };
    /** `A1:B4` over the shown column B, with every row after 4 hidden. */
    const COLUMN = {
      rows:
        row(1, [c('A1', 11), c('C1', 33)], tall) + [2, 3, 4].map((r) => row(r, [], tall)).join(''),
      formatPr: 'defaultRowHeight="0" customHeight="1"',
      cols: hiddenCols(1, 1),
      merges: ['A1:B4'],
    };
    const cases = [
      ['a row', ROW, '2:2', 'A2', 'A3'],
      ['a column', COLUMN, 'B:B', 'B1', 'C1'],
      ['a row, with nothing hidden before it', { merges: ['A1:XFD2'] }, '2:2', 'A2', 'A3'],
    ] as const;
    for (const [name, sheet, band, covered, next] of cases)
      test(`${name}: each way to type is refused, and nothing changes`, async () => {
        const s = await open(sheet, band);
        const before = s.values();
        const opened = s.v.snapshot().revision;
        expect(s.active()).toBe(covered);
        const refusal = { code: 'hidden-entry', subject: covered } as const;
        for (const k of ['7', '=', 'Backspace', 'F2', 'Process']) {
          s.v.dismissRefusal();
          s.key(k);
          expect([k, s.v.snapshot().refusal, s.v.snapshot().editing]).toEqual([k, refusal, false]);
        }
        expect(s.v.setEditText('7')).toEqual({ ok: false, refusal });
        expect(s.v.paste({ text: '7' })).toMatchObject({ refusal: { code: 'merged-range' } });
        const { canUndo, revision } = s.v.snapshot();
        expect([canUndo, revision, s.values()]).toEqual([false, opened, before]);
        // The title still takes an entry, and so does the next cell that shows.
        s.v.select(at(covered));
        expect(s.active()).toBe('A1');
        s.type('8', 'Escape');
        s.v.selectReference(next);
        s.type('9', 'Enter');
        expect(s.values()).toEqual({ ...before, [next]: '9' });
        s.v.undo();
        expect(s.values()).toEqual(before);
      });
  });

  test('a band that Shift extends keeps its first row, and never leaves a covered cell active', async () => {
    const s = await open({ cols: hiddenCols(1, 2), merges: ['B3:D6'] }, '5:5');
    // B3 is outside row 5, so the next cell is active. The band then grows up to row 2.
    expect(s.active()).toBe('E5');
    for (let k = 0; k < 3; k += 1) s.key('ArrowUp', BACK);
    expect(s.ref()).toBe('A2:XFD5');
    // Shift+Enter goes back to the title. The band then shrinks to rows 4 and 5, which leave it out.
    for (let k = 0; k < 5; k += 1) s.key('Enter', BACK);
    expect(s.active()).toBe('B3');
    for (let k = 0; k < 2; k += 1) s.key('ArrowDown', BACK);
    expect([s.ref(), s.active()]).toEqual(['A4:XFD5', 'E5']);
    s.v.selectReference('3:5');
    expect(s.active()).toBe('B3');
    s.key('ArrowDown', BACK);
    expect([s.ref(), s.active()]).toEqual(['A3:XFD6', 'B3']);
  });
});

test('Shift with an arrow extends a band that a reference names, with no scroll to its far end', async () => {
  const s = await open({ merges: ['A2:B5'] }, '2:2');
  s.key('ArrowDown', BACK);
  expect([s.ref(), s.columns()[0]]).toEqual(['A2:XFD3', 'A']);
  s.key('ArrowUp', BACK);
  s.key('ArrowUp', BACK);
  expect(s.ref()).toBe('A1:XFD2');
  s.v.selectReference('B:B');
  s.key('ArrowRight', BACK);
  expect([s.ref(), s.heads()[0]]).toEqual(['B1:C1048576', '1']);
});

describe('Enter and Tab in a selection', () => {
  test('one that shows one cell is one cell: the keys leave it', async () => {
    const s = await open({ rows: hiddenRows(2, 5) }, 'A1:A5');
    s.type('1', 'Enter');
    s.type('2', 'Enter');
    expect(s.values()).toEqual({ A1: '1', A6: '2' });
    s.v.selectReference('B1:B5');
    s.type('3', 'Tab');
    expect(s.ref()).toBe('C1');
  });

  test('one that shows no cell: the keys leave it when no entry was refused in it', async () => {
    const s = await open({ rows: hiddenRows(2, 5) }, 'A2:B5');
    expect([s.active(), s.ref()]).toEqual(['A2', 'A2:B5']);
    s.key('Enter');
    expect(s.ref()).toBe('A6');
    s.v.selectReference('A2:B5');
    s.key('Enter', BACK);
    expect(s.ref()).toBe('A1');
  });

  test('of several ranges: a range that shows no cell is passed', async () => {
    const s = await open({ rows: hiddenRows(4, 5) }, 'A1 A4:B5 C6:C7 A2');
    const visit = (init: KeyboardEventInit) =>
      Array.from({ length: 4 }, () => (s.key('Enter', init), s.active()));
    expect(s.active()).toBe('A2');
    expect(visit({})).toEqual(['A1', 'C6', 'C7', 'A2']);
    expect(visit(BACK)).toEqual(['C7', 'C6', 'A1', 'A2']);
    expect(s.ref()).toBe('A1 A4:B5 C6:C7 A2');
  });

  test('of the whole sheet with one column that shows', async () => {
    const cols =
      '<cols><col min="1" max="2" width="9" hidden="1"/><col min="4" max="16384" width="9" hidden="1"/></cols>';
    const s = await open({ cols, rows: hiddenRows(2, 5000) });
    s.key('a', MOD);
    s.type('1', 'Tab');
    s.type('2', 'Enter');
    expect(s.values()).toEqual({ C1: '1', C5001: '2' });
    expect(s.active()).toBe('C5002');
  });

  test('of a sheet that shows no cell: nothing moves and nothing changes', async () => {
    const s = await open(
      { rows: hiddenRows(1, 3), formatPr: 'defaultRowHeight="0" customHeight="1"' },
      'B:B'
    );
    for (const k of ['Enter', '7', 'ArrowDown', 'ArrowUp', 'PageDown', 'Home']) s.key(k);
    expect(s.v.snapshot().canUndo).toBe(false);
    s.key('7');
    expect(s.v.snapshot().refusal?.code).toBe('hidden-entry');
  });

  test('before a frozen band, where no record hides a cell, visits its own cells', async () => {
    const s = await open(
      {
        viewAttrs: 'topLeftCell="A10"',
        viewChildren: '<pane ySplit="2" topLeftCell="A12" activePane="bottomLeft" state="frozen"/>',
      },
      'B1:B2'
    );
    s.type('1', 'Enter');
    s.type('2', 'Enter');
    expect(s.values()).toEqual({ B1: '1', B2: '2' });
  });
});

describe('after a refused entry, Enter and Tab stay, so the next value replaces no other cell', () => {
  /** The title `A1:D2` over the shown row 2, records under it, and every column after D hidden. */
  const TITLE = {
    rows:
      row(1, [c('A1', 11)], HIDDEN) + row(3, [c('A3', 31), c('B3', 32)]) + row(4, [c('A4', 41)]),
    cols: hiddenCols(5, 16384),
    merges: ['A1:D2'],
  };
  /** Records in rows 1, 6, and 7, and the hidden records 2 to 5 between them. */
  const FILTERED = {
    rows:
      row(1, [c('A1', 1), c('B1', 10)]) +
      [2, 3, 4, 5].map((r) => row(r, [c(`A${r}`, r)], HIDDEN)).join('') +
      row(6, [c('A6', 6)]) +
      row(7, [c('A7', 7)]),
  };
  const KEYS = [
    ['Enter', 'Enter', {}],
    ['Enter of the keypad', 'Enter', { code: 'NumpadEnter', location: 3 }],
    ['Shift+Enter', 'Enter', BACK],
    ['Tab', 'Tab', {}],
    ['Shift+Tab', 'Tab', BACK],
  ] as const;
  type Open = Awaited<ReturnType<typeof open>>;
  const refer = (ref: string) => (s: Open) => void s.v.selectReference(ref);
  const refusalAt = (subject: string): EditRefusal => ({ code: 'hidden-entry', subject });
  const cases = [
    ['a press on the heading of the row of a title', TITLE, (s: Open) => s.pressHead('2'), 'A2'],
    ['a row that shows only a title', TITLE, refer('2:2'), 'A2'],
    ['a hidden column', TITLE, refer('E:E'), 'E1'],
    ['a hidden row', FILTERED, refer('3:3'), 'A3'],
    ['one hidden cell', FILTERED, refer('A3'), 'A3'],
    ['hidden cells', FILTERED, refer('A2:B5'), 'A2'],
    // A range from code keeps its hidden first cell active, although cells after it show.
    ['a range that shows a cell', FILTERED, (s: Open) => s.v.select(at('A3'), at('B7')), 'A3'],
  ] as const;
  for (const [name, sheet, go, active] of cases)
    test(`${name}: every value is refused, with its message`, async () => {
      const s = await open(sheet);
      const before = s.values();
      for (const [label, k, init] of KEYS) {
        go(s);
        const held = [s.ref(), active, refusalAt(active)];
        const now = () => [s.ref(), s.active(), s.v.snapshot().refusal];
        for (const digit of ['7', '8']) {
          s.key(digit);
          s.key(k, init);
          expect([label, ...now()]).toEqual([label, ...held]);
        }
        // A held key stays too.
        s.key(k, { ...init, repeat: true });
        expect([label, ...now()]).toEqual([label, ...held]);
      }
      expect([s.v.snapshot().canUndo, s.values()]).toEqual([false, before]);
    });

  test('a key that only moves, a press, or a reference goes on, and the next value lands', async () => {
    const s = await open(TITLE);
    const before = s.values();
    const goes = [
      ['an arrow', () => s.key('ArrowDown'), 'A3'],
      ['a press', () => s.pressHead('3'), 'A3'],
      ['a reference', () => refer('B3')(s), 'B3'],
      ['Page Down', () => s.key('PageDown'), undefined],
    ] as const;
    for (const [name, go, lands] of goes) {
      s.pressHead('2');
      s.key('7');
      s.key('Enter');
      go();
      expect([name, s.v.snapshot().refusal]).toEqual([name, null]);
      const active = s.active()!;
      if (lands) expect([name, active]).toEqual([name, lands]);
      s.type('9', 'Enter');
      expect([name, s.values()]).toEqual([name, { ...before, [active]: '9' }]);
      s.v.undo();
      expect(s.values()).toEqual(before);
    }
  });

  test('a message that the page dismissed holds no key', async () => {
    const s = await open(FILTERED, 'A3');
    s.key('7');
    s.v.dismissRefusal();
    s.key('Enter');
    expect(s.active()).toBe('A6');
  });

  test('with no refused entry, the keys go past blank and hidden records as before', async () => {
    const s = await open(FILTERED);
    const visit = (from: string, k: string, init: KeyboardEventInit = {}) => {
      s.v.selectReference(from);
      s.key(k, init);
      return s.active();
    };
    expect(visit('A3', 'Enter')).toBe('A6');
    expect(visit('A3', 'Enter', BACK)).toBe('A1');
    expect(visit('A3', 'Tab')).toBe('B6');
    expect(visit('A1', 'Enter')).toBe('A6');
    expect(visit('A7', 'Enter')).toBe('A8');
    expect(visit('A8', 'Enter')).toBe('A9');
    // Another refusal, such as a clear of a selection that shows no cell, holds no key.
    s.v.selectReference('A3');
    s.key('Delete');
    expect(s.v.snapshot().refusal?.code).toBe('hidden-cells');
    s.key('Enter');
    expect(s.active()).toBe('A6');
    s.v.setMode('view');
    s.key('7');
    expect(s.v.snapshot().refusal?.code).toBe('view-mode');
    s.key('Enter');
    expect(s.active()).toBe('A7');
  });

  test('Escape keeps the message and the cell, and the next Tab leaves the grid', async () => {
    const s = await open(FILTERED, 'A3');
    const held = ['A3', refusalAt('A3')];
    const now = () => [s.active(), s.v.snapshot().refusal];
    s.key('7');
    s.key('Escape');
    expect(now()).toEqual(held);
    s.key('Enter');
    expect(now()).toEqual(held);
    s.key('Escape');
    // The browser takes the key: it moves the focus to the next control.
    expect(s.key('Tab')).toBe(true);
    expect(now()).toEqual(held);
    expect(s.key('Tab')).toBe(false);
  });

  test('each value and each key that ends it say the message again, and a held key once', async () => {
    const s = await open(FILTERED, 'A3');
    const said = en.editing.refused['hidden-entry'].replace('{subject}', 'A3');
    const heard: string[] = [];
    let last = s.live();
    for (const [k, init] of [
      ['7', {}],
      ['Enter', {}],
      ['Enter', { repeat: true }],
      ['8', {}],
      ['Enter', {}],
    ] as const) {
      s.key(k, init);
      if (s.live() !== last) heard.push(k);
      last = s.live();
      expect(last?.trim()).toBe(said);
    }
    expect(heard).toEqual(['7', 'Enter', '8', 'Enter']);
  });

  test('commitEdit with a move, as the formula bar calls it, is refused in the same way', async () => {
    const s = await open(TITLE, '2:2');
    const refusal = refusalAt('A2');
    expect(s.v.setEditText('7')).toMatchObject({ ok: false, refusal });
    for (const move of ['down', 'up', 'right', 'left'] as const)
      expect(s.v.commitEdit(move)).toMatchObject({ ok: false, refusal });
    expect(() => s.v.commitEdit('sideways' as 'down')).toThrow(TypeError);
    expect([s.active(), s.ref()]).toEqual(['A2', 'A2:XFD2']);
    s.key('ArrowDown');
    expect(s.v.commitEdit('down').ok).toBe(true);
    expect(s.active()).toBe('A4');
  });

  test('a cell that shows again holds no key, although the message still shows', async () => {
    const s = await open(FILTERED, 'A3');
    s.key('7');
    const target = editingOf(s.v)!.target!;
    const refuse = (refusal: EditRefusal) => ({ ok: false, refusal }) as const;
    const refusal = refusalAt('A3');
    expect(heldEntry({ held: refusal, target, refuse })).toEqual({ ok: false, refusal });
    const shown = { ...target, selection: { ...target.selection, active: at('A6') } };
    expect(heldEntry({ held: refusal, target: shown, refuse })).toBeNull();
    expect(heldEntry({ held: refusal, target: null, refuse })).toBeNull();
  });

  // A save can run between the refused text and the key after it: the user presses Control+S, or
  // the host saves on a timer. The text is still not entered.
  const failsToSave = (s: Open) => {
    const { store } = editingOf(s.v)!.target!;
    store.saveCopy = () => {
      throw new Error('no copy');
    };
    return () => Reflect.deleteProperty(store, 'saveCopy');
  };
  const saves = [
    ['save()', (s: Open) => void expect(s.v.save()).not.toBeNull()],
    ['saveInTasks()', async (s: Open) => void expect(await s.v.saveInTasks()).not.toBeNull()],
    [
      'a refused save, then a good one',
      (s: Open) => {
        const mend = failsToSave(s);
        expect(s.v.save()).toBeNull();
        mend();
        expect(s.v.save()).not.toBeNull();
      },
    ],
  ] as const;
  for (const [name, save] of saves)
    test(`${name} after a refused entry keeps the message, and the next value replaces nothing`, async () => {
      const s = await open(TITLE);
      const before = s.values();
      for (const [label, k, init] of KEYS) {
        s.pressHead('2');
        s.key('7');
        const { refusal } = s.v.snapshot();
        await save(s);
        // The same object: the `rejection` event does not fire again.
        expect(s.v.snapshot().refusal).toBe(refusal);
        s.key(k, init);
        s.key('8');
        await save(s);
        s.key(k, init);
        const now = [label, s.active(), s.ref(), s.v.snapshot().refusal];
        expect(now).toEqual([label, 'A2', 'A2:XFD2', refusalAt('A2')]);
      }
      expect([s.v.snapshot().canUndo, s.values()]).toEqual([false, before]);
      // The user goes on with an arrow, and the next value lands.
      s.key('ArrowDown');
      expect(s.v.snapshot().refusal).toBeNull();
      s.type('9', 'Enter');
      expect(s.values()).toEqual({ ...before, A3: '9' });
    });

  test('a refused save shows its own message, and the keys still stay', async () => {
    const s = await open(TITLE, '2:2');
    const before = s.values();
    s.key('7');
    const mend = failsToSave(s);
    expect(s.v.save()).toBeNull();
    expect(s.v.snapshot().refusal).toMatchObject({ code: 'save-failed', command: 'save' });
    s.key('Enter');
    expect([s.active(), s.v.snapshot().refusal]).toEqual(['A2', refusalAt('A2')]);
    // A page that dismisses the message of the save, as the toolbar does when an open ends, shows
    // the message of the entry again. A second dismissal lets the key go on.
    s.v.save();
    s.v.dismissRefusal();
    expect(s.v.snapshot().refusal).toEqual(refusalAt('A2'));
    s.key('Enter');
    expect(s.active()).toBe('A2');
    s.v.dismissRefusal();
    expect(s.v.snapshot().refusal).toBeNull();
    s.key('Enter');
    expect(s.active()).toBe('A3');
    mend();
    expect(s.values()).toEqual(before);
  });

  for (const mode of ['recovery', 'destination'] as const)
    test(`the autosave of a file session (${mode}) after a refused entry holds the keys too`, async () => {
      const s = await open({});
      const recovery = memoryRecoveryStore();
      let writes = 0;
      const destination: WorkbookDestination = {
        version: async () => `v${writes}`,
        write: async () => ({ ok: true, version: `v${(writes += 1)}` }),
      };
      let run: (() => void) | null = null;
      const session = createWorkbookFileSession(s.v, {
        id: 'tab',
        recovery: { store: recovery, maxCopies: 3, maxBytes: 10_000_000 },
        autosave: { mode, delayMs: 1000, schedule: (f) => ((run = f), () => (run = null)) },
      });
      const bytes = buildXlsx({ sheets: [{ name: 'S', ...TITLE }] });
      expect((await session.open(bytes, { destination, version: 'v0' })).ok).toBe(true);
      flushEditor(s.v);
      expect(s.v.enterValue('5', at('C3')).ok).toBe(true);
      const before = s.values();
      s.v.selectReference('2:2');
      s.key('7');
      expect(s.v.snapshot().refusal).toEqual(refusalAt('A2'));
      run!();
      const written = async () =>
        mode === 'recovery' ? (await recovery.list()).length : session.state().save?.savedRevision;
      for (let i = 0; i < 50 && (await written()) !== 1; i += 1) await Bun.sleep(2);
      expect(await written()).toBe(1);
      for (const k of ['Enter', '8', 'Enter', '8', 'Tab']) s.key(k);
      expect([s.active(), s.v.snapshot().refusal]).toEqual(['A2', refusalAt('A2')]);
      expect(s.values()).toEqual(before);
      session.close();
    });

  test('after a save, a move goes on, and so does a key after the message was dismissed', async () => {
    const goes = [
      ['an arrow', (s: Open) => s.key('ArrowDown'), 'A3'],
      ['a press', (s: Open) => s.pressHead('4'), 'A4'],
      ['a reference', refer('B3'), 'B3'],
      ['a dismissal and Enter', (s: Open) => (s.v.dismissRefusal(), s.key('Enter')), 'A3'],
    ] as const;
    for (const [name, go, lands] of goes) {
      const s = await open(TITLE, '2:2');
      const before = s.values();
      s.key('7');
      s.v.save();
      go(s);
      expect([name, s.active(), s.v.snapshot().refusal]).toEqual([name, lands, null]);
      s.type('9', 'Enter');
      expect([name, s.values()]).toEqual([name, { ...before, [lands]: '9' }]);
    }
  });

  test('after a save, Escape keeps the message, the next Tab leaves, and each key says it', async () => {
    const s = await open(FILTERED, 'A3');
    const said = en.editing.refused['hidden-entry'].replace('{subject}', 'A3');
    const heard: string[] = [];
    for (const k of ['7', 'Enter', '8', 'Tab']) {
      const last = s.live();
      s.key(k);
      if (s.live() !== last) heard.push(k);
      expect(s.live()?.trim()).toBe(said);
      s.v.save();
    }
    expect(heard).toEqual(['7', 'Enter', '8', 'Tab']);
    s.key('Escape');
    expect([s.active(), s.v.snapshot().refusal]).toEqual(['A3', refusalAt('A3')]);
    expect(s.key('Tab')).toBe(true);
    expect(s.active()).toBe('A3');
    // The hint of Escape took the place of the message, so the next key that stays says it again.
    expect(s.live()).toBe(en.grid.exitHint);
    expect([s.key('Tab'), s.live()]).toEqual([false, said]);
  });

  test('a save still clears every other refusal, and holds no key for it', async () => {
    const s = await open(FILTERED, 'A3');
    s.key('7');
    // Another refused command takes the place of the entry, as before.
    s.key('Delete');
    expect(s.v.snapshot().refusal?.code).toBe('hidden-cells');
    s.v.save();
    expect(s.v.snapshot().refusal).toBeNull();
    s.key('Enter');
    expect(s.active()).toBe('A6');
  });
});

describe('several references', () => {
  test('whole rows and columns are the ones that the text names, as in one reference', async () => {
    const TITLED = {
      rows: row(1, [c('A1', 11)], HIDDEN) + row(3, [c('A3', 33)]) + row(4, [c('A4', 44)]),
      cols: hiddenCols(5, 16384),
      merges: ['A1:D2'],
    };
    const s = await open(TITLED, '4:4 2:2');
    expect([s.ref(), s.active()]).toEqual(['A4:XFD4 A2:XFD2', 'A2']);
    s.key('7');
    s.key('Enter');
    expect(s.v.snapshot().refusal).toEqual({ code: 'hidden-entry', subject: 'A2' });
    expect(s.values()).toEqual({ A1: '11', A3: '33', A4: '44' });
    // The other order: row 4 takes the entry.
    s.v.selectReference('2:2 4:4');
    s.type('9', 'Enter');
    expect(s.values()).toEqual({ A1: '11', A3: '33', A4: '9' });
  });

  test('a clear of whole columns keeps the columns that a title over them reaches', async () => {
    const s = await open(
      {
        rows: row(1, [c('B1', 1)]) + row(2, [c('A2', 2), c('B2', 3), c('C2', 4), c('D2', 5)]),
        merges: ['B1:D1'],
      },
      'A:A C:C'
    );
    expect([s.ref(), s.active()]).toEqual(['A1:A1048576 C1:C1048576', 'C2']);
    s.key('Delete');
    expect(s.values()).toEqual({ B1: '1', B2: '3', D2: '5' });
    // Shift with an arrow extends the last band, with no scroll to its far end.
    s.key('ArrowRight', BACK);
    expect([s.ref(), s.heads()[0]]).toEqual(['A1:A1048576 C1:D1048576', '1']);
  });
});

describe('a typed range whose first cell is hidden', () => {
  const FILTERED = { rows: hiddenRows(6, 8) };

  test('the first cell that shows takes the entry, and the range stays', async () => {
    const s = await open(FILTERED, 'A6:C10');
    expect([s.active(), s.ref()]).toEqual(['A9', 'A6:C10']);
    s.type('1', 'Enter');
    s.type('2', 'Enter');
    expect(s.values()).toEqual({ A9: '1', A10: '2' });
    // The range extends from the corner that the user typed.
    s.v.selectReference('A6:C10');
    s.key('ArrowDown', BACK);
    expect([s.active(), s.ref()]).toEqual(['A9', 'A6:C11']);
  });

  test('the last range of several takes the active cell, and one hidden cell keeps it', async () => {
    const s = await open(FILTERED, 'C1 A6:C10');
    expect([s.active(), s.ref()]).toEqual(['A9', 'C1 A6:C10']);
    for (const ref of ['A7', 'C1 A7']) {
      expect(s.v.selectReference(ref).ok).toBe(true);
      expect([s.active(), s.ref()]).toEqual(['A7', ref]);
      s.key('7');
      expect(s.v.snapshot().refusal?.code).toBe('hidden-entry');
    }
    expect(s.values()).toEqual({});
  });

  test('a range from code keeps the cell that the code names', async () => {
    const s = await open(FILTERED);
    s.v.select(at('A6'), at('C10'));
    expect(s.active()).toBe('A6');
  });
});
