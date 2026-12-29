// The key table over a recording host: Shift with an arrow or Page key extends a band of whole
// rows or columns as a band, so the structural keys still act on the extended band. Enter after
// a run of Tab moves goes down to the column where the run started (`tab-return.ts`).

import { describe, expect, test } from 'bun:test';
import type { GridPoint, GridSelection } from '../../contracts/index.ts';
import { handleGridKey, type GridKeyHost } from '../grid-keys.ts';
import { selectBand, selectCell } from '../selection.ts';
import { selectionRef } from '../editor-model.ts';
import { TabReturn } from '../tab-return.ts';
import { linesOf } from './lines-of.ts';

function host(start: GridSelection) {
  const calls: string[] = [];
  const h = {
    selection: start,
    focusCell: start.active,
    merges: [],
    hidden: () => linesOf(),
    pageRows: 10,
    // Row 3 holds content in columns B and E; every other row is empty.
    facts: () => ({
      lastRow: 5,
      lastCol: 5,
      row: (r: number) => {
        const cols = r === 2 ? [1, 4] : [];
        return {
          size: cols.length,
          has: (v: number) => cols.includes(v),
          next: (v: number) => cols.find((at) => at >= v),
          prev: (v: number) => cols.filter((at) => at <= v).at(-1),
        };
      },
    }),
    dataEdge: (from: GridPoint) => from,
    select(anchor: GridPoint, focus?: GridPoint) {
      const sel = selectCell(0, anchor, []);
      const end = focus ?? anchor;
      h.selection = {
        ...sel,
        range: {
          start: { row: Math.min(anchor.row, end.row), col: Math.min(anchor.col, end.col) },
          end: { row: Math.max(anchor.row, end.row), col: Math.max(anchor.col, end.col) },
        },
      };
      h.focusCell = end;
    },
    setSelection(selection: GridSelection, focus: GridPoint) {
      h.selection = selection;
      h.focusCell = focus;
    },
    selectAll: () => calls.push('selectAll'),
    zoomStep: (d: number) => calls.push(`zoom ${d}`),
    setZoom: () => calls.push('setZoom'),
    cycleSheet: () => calls.push('cycleSheet'),
    undo: () => calls.push('undo'),
    redo: () => calls.push('redo'),
    beginEdit: () => calls.push('beginEdit'),
    clearValues: () => calls.push('clearValues'),
    toggleFormat: () => calls.push('toggleFormat'),
    structure: (name: string) => calls.push(name),
    holdsEntry: () => false,
  };
  return { h: h as GridKeyHost & typeof h, calls };
}

const grid = {} as EventTarget;
const press = (h: GridKeyHost, key: string, mods: Partial<KeyboardEvent> = {}) =>
  handleGridKey(
    h,
    {
      key,
      target: grid,
      shiftKey: false,
      ctrlKey: false,
      metaKey: false,
      altKey: false,
      isComposing: false,
      keyCode: 0,
      preventDefault: () => undefined,
      ...mods,
    } as unknown as KeyboardEvent,
    grid
  );

describe('Shift extends a band as a band', () => {
  test('rows: Shift+Down and Shift+Page Down keep whole rows, and Mod+- deletes them', () => {
    const { h, calls } = host(selectBand(0, 'rows', 1, 1));
    press(h, 'ArrowDown', { shiftKey: true });
    expect(selectionRef(h.selection)).toBe('A2:XFD3');
    press(h, 'PageDown', { shiftKey: true });
    expect(selectionRef(h.selection)).toBe('A2:XFD13');
    press(h, 'ArrowRight', { shiftKey: true });
    expect(selectionRef(h.selection)).toBe('A2:XFD13');
    press(h, '-', { ctrlKey: true });
    expect(calls).toEqual(['deleteRows']);
  });

  test('columns: Shift+Right keeps whole columns, and Mod+- deletes them', () => {
    const { h, calls } = host(selectBand(0, 'columns', 1, 1));
    press(h, 'ArrowRight', { shiftKey: true });
    expect(selectionRef(h.selection)).toBe('B1:C1048576');
    press(h, 'PageDown', { shiftKey: true });
    expect(selectionRef(h.selection)).toBe('B1:C1048576');
    press(h, 'ArrowLeft', { shiftKey: true });
    press(h, 'ArrowLeft', { shiftKey: true });
    expect(selectionRef(h.selection)).toBe('A1:B1048576');
    press(h, '-', { ctrlKey: true });
    expect(calls).toEqual(['deleteColumns']);
  });

  test('a cell range still extends as a range', () => {
    const { h } = host(selectCell(0, { row: 1, col: 1 }, []));
    press(h, 'ArrowDown', { shiftKey: true });
    expect(selectionRef(h.selection)).toBe('B2:B3');
  });
});

describe('End goes to the last cell of the row that holds content', () => {
  const at = (row: number, col: number) => selectCell(0, { row, col }, []);
  /** Whether the key was taken from the browser, which would scroll the grid. */
  const taken = (h: GridKeyHost, mods: Partial<KeyboardEvent> = {}) => {
    let prevented = false;
    press(h, 'End', { ...mods, preventDefault: () => void (prevented = true) });
    return prevented;
  };

  test('from before it, from it, and from past it', () => {
    for (const col of [0, 4, 9]) {
      const { h } = host(at(2, col));
      expect(taken(h)).toBe(true);
      expect(selectionRef(h.selection)).toBe('E3');
    }
  });

  test('in an empty row, the cell stays and the browser does not scroll', () => {
    const { h } = host(at(8, 3));
    expect(taken(h)).toBe(true);
    expect(selectionRef(h.selection)).toBe('D9');
  });

  test('Shift extends from the anchor, and a band of rows stays a band', () => {
    const cell = host(at(2, 2));
    expect(taken(cell.h, { shiftKey: true })).toBe(true);
    expect(selectionRef(cell.h.selection)).toBe('C3:E3');
    expect(cell.h.selection.active).toEqual({ row: 2, col: 2 });
    const band = host(selectBand(0, 'rows', 2, 2));
    expect(taken(band.h, { shiftKey: true })).toBe(true);
    expect(selectionRef(band.h.selection)).toBe('A3:XFD3');
  });

  test('a hidden last cell takes no selection', () => {
    const { h } = host(at(2, 0));
    Object.assign(h, { hidden: () => linesOf({ col: (i) => i === 4 }) });
    press(h, 'End');
    expect(selectionRef(h.selection)).toBe('B3');
  });

  test('a key in a text field is left to the field', () => {
    const { h } = host(at(2, 0));
    expect(taken(h, { target: {} as EventTarget })).toBe(false);
    expect(taken(h, { target: {} as EventTarget, ctrlKey: true })).toBe(false);
    expect(selectionRef(h.selection)).toBe('A3');
  });
});

describe('the Tab return column', () => {
  const at = (row: number, col: number) => selectCell(0, { row, col }, []);
  const withRun = (start: GridSelection) => {
    const made = host(start);
    return { h: Object.assign(made.h, { tabReturn: new TabReturn() }) };
  };

  test('Enter after Tab moves goes down to the column where the run started', () => {
    const { h } = withRun(at(24, 4));
    press(h, 'Tab');
    press(h, 'Tab');
    expect(h.selection.active).toEqual({ row: 24, col: 6 });
    press(h, 'Enter');
    expect(h.selection.active).toEqual({ row: 25, col: 4 });
    // The run ended: the next Enter goes straight down.
    press(h, 'Tab');
    press(h, 'ArrowDown');
    press(h, 'Enter');
    expect(h.selection.active).toEqual({ row: 27, col: 5 });
  });

  test('an arrow move or Shift+Enter ends the run', () => {
    const { h } = withRun(at(10, 2));
    press(h, 'Tab');
    press(h, 'ArrowRight');
    press(h, 'Enter');
    expect(h.selection.active).toEqual({ row: 11, col: 4 });
    press(h, 'Tab');
    press(h, 'Enter', { shiftKey: true });
    press(h, 'Enter');
    expect(h.selection.active).toEqual({ row: 11, col: 5 });
  });

  test('Shift+Tab keeps the run column', () => {
    const { h } = withRun(at(3, 3));
    press(h, 'Tab');
    press(h, 'Tab');
    press(h, 'Tab', { shiftKey: true });
    press(h, 'Enter');
    expect(h.selection.active).toEqual({ row: 4, col: 3 });
  });
});
