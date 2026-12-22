// Home, End, and Mod+Home on a sheet with frozen rows and columns (`x:pane`, `CT_Pane`, ECMA-376
// Part 1, 18.3.1.66). The standard states no keys, so this file is the evidence for them. End goes
// to the last cell of the row that holds content, and never leaves the scroll to the browser.
// Mod+Home selects the first cell, which is in a frozen pane, and scrolls the other pane back to
// its start on each axis. Home does the same for the columns only, and keeps the scroll of the rows.
// The engine is driven directly, in happy-dom.

import { afterEach, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { flushEditor } from './flush-editor.ts';
import type { FontSource } from '../../layout/index.ts';

const fontsDir = join(
  dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', import.meta.dir)),
  'assets'
);
const FONTS: FontSource[] = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute',
  },
];

const editors: XlsxEditorInstance[] = [];
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy();
});

const PANES = {
  rows: '<pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/>',
  columns: '<pane xSplit="1" topLeftCell="B1" activePane="topRight" state="frozen"/>',
  both: '<pane xSplit="1" ySplit="3" topLeftCell="B4" activePane="bottomRight" state="frozen"/>',
  none: '',
};

/** Rows 1 to 14 with content in columns A to J, and row 20 with content in column AZ. */
async function open(
  pane: keyof typeof PANES,
  more: { rows?: string; merges?: string[]; cols?: string } = {}
) {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const host = doc.createElement('div');
  doc.body.append(host);
  const editor = createXlsxEditor({ fonts: FONTS });
  editors.push(editor);
  editor.attach(host);
  let rows = '';
  for (let r = 1; r <= 14; r += 1)
    rows += row(
      r,
      [...'ABCDEFGHIJ'].map((col) => c(`${col}${r}`, r))
    );
  rows += row(20, [c('A20', 1), c('AZ20', 2)]);
  await editor.load(
    buildXlsx({ sheets: [{ name: 'S', rows, headings: true, viewChildren: PANES[pane], ...more }] })
  );
  const scroller = host.querySelector<HTMLElement>('.xlsx-scroller')!;
  Object.defineProperty(scroller, 'clientWidth', { get: () => 600 });
  Object.defineProperty(scroller, 'clientHeight', { get: () => 300 });
  // The second paint applies the opening scroll of `@topLeftCell`.
  flushEditor(editor);
  flushEditor(editor);
  const W = win as unknown as typeof globalThis;
  /** Press a key on the grid; true when the browser keeps its own action, such as a scroll. */
  const key = (k: string, init: Record<string, unknown> = {}, on: Element = scroller) => {
    const left = on.dispatchEvent(
      new W.KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true, ...init })
    );
    flushEditor(editor);
    return left;
  };
  /** Scroll the container, as the wheel or a scroll bar does. */
  const scrollTo = (left: number, top: number) => {
    [scroller.scrollLeft, scroller.scrollTop] = [left, top];
    scroller.dispatchEvent(new W.Event('scroll'));
    flushEditor(editor);
  };
  const at = () => [scroller.scrollLeft, scroller.scrollTop];
  const ref = () => editor.snapshot().selectionRef;
  /** The row and column headings that show. */
  const heads = (side: 'row' | 'column') =>
    [...host.querySelectorAll(`.xlsx-${side}-heads .xlsx-head`)].map((h) => h.textContent);
  return { editor, host, scroller, key, scrollTo, at, ref, heads };
}

describe('Mod+Home with a frozen pane', () => {
  for (const pane of ['rows', 'columns', 'both', 'none'] as const)
    for (const mod of ['ctrlKey', 'metaKey'] as const)
      test(`${pane}, ${mod}: A1 is active and both axes are at their start`, async () => {
        const s = await open(pane);
        s.editor.select({ row: 10, col: 6 });
        s.scrollTo(900, 2000);
        expect(s.at()).toEqual([900, 2000]);
        expect(s.key('Home', { [mod]: true })).toBe(false);
        expect(s.ref()).toBe('A1');
        expect(s.at()).toEqual([0, 0]);
        // The first rows and columns after the band show, not empty cells.
        expect(s.heads('row')).toContain('4');
        expect(s.heads('column')).toContain('B');
      });

  test('it scrolls back also when A1 is already active', async () => {
    const s = await open('both');
    s.editor.select({ row: 0, col: 0 });
    s.scrollTo(900, 2000);
    s.key('Home', { ctrlKey: true });
    expect(s.at()).toEqual([0, 0]);
  });

  test('with Shift, the selection extends to A1 and the pane scrolls back', async () => {
    const s = await open('both');
    s.editor.select({ row: 10, col: 6 });
    s.scrollTo(900, 2000);
    s.key('Home', { ctrlKey: true, shiftKey: true });
    expect(s.ref()).toBe('A1:G11');
    expect(s.editor.snapshot().activeCell?.ref).toBe('G11');
    expect(s.at()).toEqual([0, 0]);
  });

  test('a press on a cell of the band still keeps the scroll', async () => {
    const s = await open('both');
    s.scrollTo(900, 2000);
    s.editor.select({ row: 0, col: 0 });
    flushEditor(s.editor);
    expect(s.at()).toEqual([900, 2000]);
  });

  test('the first row after the band can be hidden', async () => {
    const s = await open('rows', {
      rows: row(1, [c('A1', 1)]) + row(4, [c('A4', 1)], 'hidden="1"') + row(5, [c('A5', 1)]),
    });
    s.scrollTo(0, 2000);
    s.key('Home', { ctrlKey: true });
    expect(s.ref()).toBe('A1');
    expect(s.at()).toEqual([0, 0]);
    expect(s.heads('row')).toContain('5');
  });
});

describe('Home with a frozen pane', () => {
  // Rows 4 and below scroll; at a scroll of 100, row 11 shows.
  for (const pane of ['rows', 'columns', 'both', 'none'] as const)
    test(`${pane}: the columns go to their start, and the rows keep their scroll`, async () => {
      const s = await open(pane);
      s.editor.select({ row: 10, col: 6 });
      s.scrollTo(900, 100);
      expect(s.key('Home')).toBe(false);
      expect(s.ref()).toBe('A11');
      expect(s.at()).toEqual([0, 100]);
      expect(s.heads('column')).toContain('B');
      expect(s.heads('row')).toContain('11');
    });

  test('it comes back from the far column that End went to, and keeps the row', async () => {
    const s = await open('both');
    s.editor.select({ row: 19, col: 0 });
    flushEditor(s.editor);
    const top = s.at()[1]!;
    s.key('End');
    expect(s.at()[0]).toBeGreaterThan(0);
    s.key('Home');
    expect(s.ref()).toBe('A20');
    expect(s.at()).toEqual([0, top]);
  });

  test('in a frozen row, the rows below keep their scroll', async () => {
    const s = await open('both');
    s.editor.select({ row: 1, col: 6 });
    s.scrollTo(900, 2000);
    s.key('Home');
    expect(s.ref()).toBe('A2');
    expect(s.at()).toEqual([0, 2000]);
    // Mod+Home, from the same place, scrolls both axes back.
    s.scrollTo(900, 2000);
    s.key('Home', { ctrlKey: true });
    expect(s.ref()).toBe('A1');
    expect(s.at()).toEqual([0, 0]);
  });

  test('a row out of view comes into view', async () => {
    const s = await open('both');
    s.editor.select({ row: 10, col: 6 });
    s.scrollTo(900, 2000);
    s.key('Home');
    expect(s.at()[0]).toBe(0);
    expect(s.at()[1]).toBeLessThan(2000);
    expect(s.heads('row')).toContain('11');
  });

  test('it scrolls back also when the first cell of the row is already active', async () => {
    const s = await open('columns');
    s.editor.select({ row: 10, col: 0 });
    s.scrollTo(900, 100);
    s.key('Home');
    expect(s.ref()).toBe('A11');
    expect(s.at()).toEqual([0, 100]);
  });

  test('Shift+Home extends to the first cell of the row and scrolls the columns back', async () => {
    const s = await open('both');
    s.editor.select({ row: 10, col: 6 });
    s.scrollTo(900, 100);
    s.key('Home', { shiftKey: true });
    expect(s.ref()).toBe('A11:G11');
    expect(s.editor.snapshot().activeCell?.ref).toBe('G11');
    expect(s.at()).toEqual([0, 100]);
  });

  test('a hidden frozen column takes no selection, and a hidden column after the band is no stop', async () => {
    const hidden = (col: number) =>
      `<cols><col min="${col}" max="${col}" width="9" hidden="1" customWidth="1"/></cols>`;
    // Column A is the frozen band, and it is hidden: the first shown column is B, in the body.
    const band = await open('columns', { cols: hidden(1) });
    band.editor.select({ row: 10, col: 6 });
    band.scrollTo(900, 100);
    band.key('Home');
    expect(band.ref()).toBe('B11');
    expect(band.at()).toEqual([0, 100]);
    // Column B, the first column after the band, is hidden: column C shows next to the band.
    const body = await open('columns', { cols: hidden(2) });
    body.editor.select({ row: 10, col: 6 });
    body.scrollTo(900, 100);
    body.key('Home');
    expect(body.ref()).toBe('A11');
    expect(body.at()).toEqual([0, 100]);
    expect(body.heads('column')).toContain('C');
  });
});

describe('End with a frozen pane', () => {
  test('it goes to the last cell with content in the row, and brings the row into view', async () => {
    const s = await open('both');
    s.editor.select({ row: 10, col: 6 });
    expect(s.key('End')).toBe(false);
    expect(s.ref()).toBe('J11');
    s.scrollTo(0, 2000);
    s.key('End');
    expect(s.ref()).toBe('J11');
    expect(s.heads('row')).toContain('11');
    expect(s.heads('column')).toContain('J');
  });

  test('a far last cell scrolls the columns only', async () => {
    const s = await open('both');
    s.editor.select({ row: 19, col: 0 });
    flushEditor(s.editor);
    const top = s.at()[1];
    s.key('End');
    expect(s.ref()).toBe('AZ20');
    expect(s.at()[0]).toBeGreaterThan(0);
    expect(s.at()[1]).toBe(top!);
    expect(s.heads('column')).toContain('AZ');
    // Mod+Home comes back from there.
    s.key('Home', { ctrlKey: true });
    expect(s.at()).toEqual([0, 0]);
  });

  test('in an empty row that shows, neither the cell nor the scroll moves', async () => {
    const s = await open('both');
    s.editor.select({ row: 16, col: 3 });
    flushEditor(s.editor);
    const before = s.at();
    expect(s.key('End')).toBe(false);
    expect(s.ref()).toBe('D17');
    expect(s.at()).toEqual(before);
  });

  test('in an empty row out of view, the cell stays and comes into view', async () => {
    const s = await open('both');
    s.editor.select({ row: 16, col: 3 });
    s.scrollTo(0, 2000);
    expect(s.heads('row')).not.toContain('17');
    s.key('End');
    expect(s.ref()).toBe('D17');
    expect(s.heads('row')).toContain('17');
  });

  test('Shift+End extends the selection to it', async () => {
    const s = await open('both');
    s.editor.select({ row: 10, col: 6 });
    s.key('End', { shiftKey: true });
    expect(s.ref()).toBe('G11:J11');
    expect(s.editor.snapshot().activeCell?.ref).toBe('G11');
  });

  test('a merged range at the end of the row is selected as one cell', async () => {
    const s = await open('both', {
      rows: row(6, [c('A6', 1), c('H6', 2)]),
      merges: ['H6:J7'],
    });
    s.editor.select({ row: 5, col: 0 });
    s.key('End');
    expect(s.ref()).toBe('H6:J7');
    expect(s.editor.snapshot().activeCell?.ref).toBe('H6');
  });

  test('the live region says the cell that End selects', async () => {
    const s = await open('both');
    s.editor.select({ row: 10, col: 6 });
    s.key('End');
    expect(s.host.querySelector('.xlsx-live')?.textContent).toContain('J11');
  });

  test('view mode moves with both keys', async () => {
    const s = await open('both');
    s.editor.setMode('view');
    s.editor.select({ row: 10, col: 6 });
    s.key('End');
    expect(s.ref()).toBe('J11');
    s.scrollTo(900, 2000);
    s.key('Home', { ctrlKey: true });
    expect(s.at()).toEqual([0, 0]);
  });
});

test('the cell editor keeps End and Mod+Home for its caret', async () => {
  const s = await open('both');
  s.editor.select({ row: 10, col: 6 });
  s.key('F2');
  const input = s.host.querySelector('textarea')!;
  expect(s.key('End', {}, input)).toBe(true);
  expect(s.key('Home', { ctrlKey: true }, input)).toBe(true);
  expect(s.ref()).toBe('G11');
  expect(s.editor.snapshot().editText).toBe('11');
});
