// The outlines of the references of an open formula: where each part shows, that the cost does not
// follow the size of a range, and the life of the layer in the stage. The class is driven
// directly, in happy-dom, over a view map with a real axis index.

import { describe, expect, test } from 'bun:test';
import { Window } from 'happy-dom';
import type { GridRange } from '../../contracts/index.ts';
import { AxisIndex, type AxisSegment } from '../../layout/axis.ts';
import type { GridMetrics, SheetGeometry } from '../../layout/index.ts';
import { MAX_COLS, MAX_ROWS } from '../../store/index.ts';
import { FormulaOutlines } from '../formula-outlines.ts';
import type { PaintedGrid } from '../grid-resize.ts';
import type { ViewState } from '../view-map.ts';

const HEAD = { width: 40, height: 20 };

const newStage = (): HTMLElement => {
  const doc = new Window().document as unknown as Document;
  const stage = doc.createElement('div');
  for (const name of ['xlsx-grid', 'xlsx-overlay', 'xlsx-heads']) {
    const el = doc.createElement('div');
    el.className = name;
    stage.append(el);
  }
  doc.body.append(stage);
  return stage;
};

/** Cells of 20 by 10 points in a window of 200 by 100 points. */
function gridOf(
  over: Partial<ViewState> & {
    readonly scale?: number;
    readonly hiddenRows?: readonly AxisSegment[];
  } = {},
  stage = newStage()
): PaintedGrid {
  const { scale = 1, hiddenRows = [], ...view } = over;
  const map: ViewState = {
    geometry: {
      columns: new AxisIndex(MAX_COLS, 20, []),
      rows: new AxisIndex(MAX_ROWS, 10, hiddenRows),
    } as unknown as SheetGeometry,
    frozen: { rows: 0, cols: 0, firstRow: 0, firstCol: 0 },
    scrollX: 0,
    scrollY: 0,
    width: 200,
    height: 100,
    ...view,
  };
  const box = {
    scale,
    headWidth: HEAD.width,
    headHeight: HEAD.height,
    width: HEAD.width + map.width * scale,
    height: HEAD.height + map.height * scale,
  };
  return { stage, box, map, metrics: {} as GridMetrics };
}

const range = (r0: number, c0: number, r1 = r0, c1 = c0): GridRange => ({
  start: { row: r0, col: c0 },
  end: { row: r1, col: c1 },
});
const ref = (at: GridRange, color = 0) => ({ range: at, color, start: 1, end: 3 });

const layerOf = (stage: HTMLElement) => stage.querySelector<HTMLElement>('.xlsx-formula-outlines');
const partsOf = (stage: HTMLElement) => [...(layerOf(stage)?.children ?? [])] as HTMLElement[];

/** A part as `x,y width x height`, then its lines: top, right, bottom, left. The height has the
 *  part of the bottom line that is below the range. */
function placed(el: HTMLElement): string {
  const n = (name: string) => Number.parseFloat(el.style.getPropertyValue(name));
  const lines = ['top', 'right', 'bottom', 'left'].map((s) => n(`--xlsx-outline-${s}`));
  return `${n('left')},${n('top')} ${n('width')}x${n('height')} ${lines.join(' ')}`;
}

/** The parts that `at` gives on a grid, as its only reference. */
function shown(grid: PaintedGrid, at: GridRange): string[] {
  new FormulaOutlines().show(grid, [ref(at)], null, null);
  return partsOf(grid.stage).map(placed);
}

describe('where the outline of a reference shows', () => {
  test('in the body, with the scroll and the zoom', () => {
    expect(shown(gridOf(), range(1, 1, 2, 3))).toEqual(['20,10 60x21 2 2 2 2']);
    expect(shown(gridOf({ scrollX: 10, scrollY: 5 }), range(1, 1))).toEqual(['10,5 20x11 2 2 2 2']);
    expect(shown(gridOf({ scale: 2.5 }), range(1, 1, 2, 3))).toEqual(['50,25 150x51 2 2 2 2']);
  });

  test('a side that the window cuts has no line', () => {
    expect(shown(gridOf({ scrollX: 30, scrollY: 15 }), range(1, 1, 3, 2))).toEqual([
      '0,0 30x26 0 2 2 0',
    ]);
    expect(shown(gridOf(), range(8, 8, 20, 20))).toEqual(['160,80 40x20 2 0 0 2']);
    expect(shown(gridOf(), range(50, 50))).toEqual([]);
  });

  test('each frozen pane shows its part, with no line on a seam', () => {
    const frozen = { rows: 2, cols: 1, firstRow: 0, firstCol: 0 };
    expect(shown(gridOf({ frozen }), range(1, 0, 3, 2))).toEqual([
      '0,10 20x10 2 0 0 2',
      '0,20 20x21 0 0 2 2',
      '20,10 40x10 2 2 0 0',
      '20,20 40x21 0 2 2 0',
    ]);
    // The body scrolled away under the frozen rows: only the frozen part stays.
    expect(shown(gridOf({ frozen, scrollY: 300 }), range(1, 0, 3, 0))).toEqual([
      '0,10 20x10 2 2 0 2',
    ]);
    // A cell that the frozen rows hide in part does not reach over the seam.
    expect(shown(gridOf({ frozen, scrollY: 9 }), range(2, 1))).toEqual(['20,20 20x1 0 2 1 2']);
  });

  test('cells before the frozen band, and a band past the window, give no part', () => {
    const frozen = { rows: 2, cols: 0, firstRow: 9, firstCol: 0 };
    expect(shown(gridOf({ frozen }), range(0, 0, 8, 0))).toEqual([]);
    expect(shown(gridOf({ frozen }), range(0, 0, 9, 0))).toEqual(['0,0 20x11 0 2 2 2']);
    const tall = { rows: 30, cols: 0, firstRow: 0, firstCol: 0 };
    expect(shown(gridOf({ frozen: tall }), range(20, 0, 21, 0))).toEqual([]);
  });

  test('hidden rows take no room, and a range of hidden rows has no part', () => {
    const grid = gridOf({ hiddenRows: [{ first: 2, last: 3, size: 0 }] });
    expect(shown(grid, range(2, 0, 3, 0))).toEqual([]);
    expect(shown(grid, range(1, 0, 4, 0))).toEqual(['0,10 20x21 2 2 2 2']);
  });

  test('the lines of a cell smaller than its lines stay inside it', () => {
    expect(shown(gridOf({ scale: 0.1 }), range(1, 1))).toEqual(['2,1 2x1 0.5 1 0.5 1']);
  });
});

describe('the bottom line', () => {
  /** The bottom of the last row of `at` less the top of the line under it, for the caret one. */
  const inside = (grid: PaintedGrid, at: GridRange, cellBottom: number): number => {
    new FormulaOutlines().show(grid, [ref(at)], null, 0);
    const el = partsOf(grid.stage).at(-1)!;
    const n = (name: string) => Number.parseFloat(el.style.getPropertyValue(name));
    expect(n('--xlsx-outline-bottom')).toBe(3);
    return cellBottom - (n('top') + n('height') - 3);
  };

  test('is at full width with one pixel in the last row, at each zoom', () => {
    for (const scale of [0.5, 1, 2.5])
      expect(inside(gridOf({ scale }), range(1, 1, 4, 1), 50 * scale)).toBe(1);
  });

  test('stays in the window when the range ends at its foot', () => {
    expect(inside(gridOf(), range(1, 1, 9, 1), 100)).toBe(3);
    expect(inside(gridOf({ height: 101 }), range(1, 1, 9, 1), 100)).toBe(2);
  });
});

describe('the cost of a reference', () => {
  test('a reference to the whole sheet takes one element and the lookups of one cell', () => {
    const lookups = (at: GridRange) => {
      let count = 0;
      const counted = (size: number) => ({
        offsetOf: (i: number) => (count += 1) && i * size,
        // The size of a line, or a walk over the lines, is no part of an outline.
        sizeOf: () => expect.unreachable(),
        indexAt: () => expect.unreachable(),
      });
      const geometry = { columns: counted(20), rows: counted(10) } as unknown as SheetGeometry;
      const grid = gridOf({ geometry });
      expect(shown(grid, at)).toHaveLength(1);
      return count;
    };
    const all = range(0, 0, MAX_ROWS - 1, MAX_COLS - 1);
    expect(lookups(all)).toBe(lookups(range(0, 0)));
    expect(shown(gridOf(), all)).toEqual(['0,0 200x100 2 0 0 2']);
  });

  test('at most 64 references have an outline, with the one at the caret', () => {
    const grid = gridOf();
    const many = Array.from({ length: 5000 }, (_, i) => ref(range(i % 10, 0, i, 9)));
    const outlines = new FormulaOutlines();
    outlines.show(grid, many, null, null);
    expect(partsOf(grid.stage)).toHaveLength(64);
    outlines.show(grid, many, null, 4000);
    expect(partsOf(grid.stage)).toHaveLength(64);
    expect(partsOf(grid.stage).at(-1)!.className).toContain('--active');
  });
});

describe('the outlines of one formula', () => {
  test('each has its color, the caret one is thicker and later, and the hover is last', () => {
    const grid = gridOf();
    const refs = [ref(range(0, 0), 3), ref(range(2, 2), 5)];
    new FormulaOutlines().show(grid, refs, range(4, 4), 0);
    expect(partsOf(grid.stage).map((el) => [el.className, placed(el)])).toEqual([
      ['xlsx-formula-outline xlsx-formula-color-5', '40,20 20x11 2 2 2 2'],
      [
        'xlsx-formula-outline xlsx-formula-outline--active xlsx-formula-color-3',
        '0,0 20x12 3 3 3 3',
      ],
      ['xlsx-formula-outline xlsx-formula-outline--hover', '80,40 20x11 2 2 2 2'],
    ]);
  });

  test('a repeated range has one outline, the one at the caret when it is one of them', () => {
    const grid = gridOf();
    const refs = [ref(range(0, 0)), ref(range(0, 0)), ref(range(0, 0))];
    const outlines = new FormulaOutlines();
    outlines.show(grid, refs, null, null);
    expect(partsOf(grid.stage)).toHaveLength(1);
    outlines.show(grid, refs, null, 2);
    expect(partsOf(grid.stage)).toHaveLength(1);
    expect(partsOf(grid.stage)[0]!.className).toContain('--active');
  });
});

describe('the layer', () => {
  test('lies over the selection and under the headings, over the grid area only', () => {
    const grid = gridOf({ scale: 2 });
    new FormulaOutlines().show(grid, [ref(range(0, 0))], null, null);
    const layer = layerOf(grid.stage)!;
    expect(layer.previousElementSibling?.className).toBe('xlsx-overlay');
    expect(layer.nextElementSibling?.className).toBe('xlsx-heads');
    expect(layer.getAttribute('aria-hidden')).toBe('true');
    const { left, top, width, height } = layer.style;
    expect([left, top, width, height]).toEqual(['40px', '20px', '400px', '200px']);
  });

  test('a pointer move keeps the elements of the references, and a scroll moves them', () => {
    const stage = newStage();
    const outlines = new FormulaOutlines();
    const refs = [ref(range(1, 1)), ref(range(2, 2), 1)];
    outlines.show(gridOf({}, stage), refs, range(4, 4), null);
    const before = partsOf(stage);
    outlines.show(gridOf({}, stage), refs, range(5, 5, 6, 6), null);
    expect(partsOf(stage).map((el, i) => el === before[i])).toEqual([true, true, true]);
    expect(placed(partsOf(stage)[2]!)).toBe('100,50 40x21 2 2 2 2');
    outlines.show(gridOf({ scrollY: 10 }, stage), refs, null, null);
    expect(partsOf(stage).map(placed)).toEqual(['20,0 20x11 2 2 2 2', '40,10 20x11 2 2 2 2']);
  });

  test('clear removes all of it, also twice, and a later formula shows again', () => {
    const { stage, ...rest } = gridOf();
    const outlines = new FormulaOutlines();
    outlines.clear();
    outlines.show({ stage, ...rest }, [ref(range(0, 0))], range(1, 1), 0);
    outlines.clear();
    outlines.clear();
    expect(layerOf(stage)).toBeNull();
    expect(stage.childElementCount).toBe(3);
    outlines.show({ stage, ...rest }, [ref(range(0, 0))], null, null);
    expect(partsOf(stage)).toHaveLength(1);
    // A formula with no reference on this sheet leaves no layer.
    outlines.show({ stage, ...rest }, [], null, null);
    expect(layerOf(stage)).toBeNull();
  });

  test('follows the grid to a new stage in another document', () => {
    const [first, second] = [gridOf(), gridOf()];
    const outlines = new FormulaOutlines();
    outlines.show(first, [ref(range(0, 0))], null, null);
    outlines.show(second, [ref(range(0, 0))], null, null);
    expect(layerOf(first.stage)).toBeNull();
    expect(layerOf(second.stage)!.ownerDocument).toBe(second.stage.ownerDocument);
    expect(partsOf(second.stage).map(placed)).toEqual(['0,0 20x11 2 2 2 2']);
  });
});
