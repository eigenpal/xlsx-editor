// The totals of a selection with rows or columns before a frozen band (`selection-totals.ts`). A
// line before the band (`x:sheetView/@topLeftCell`, `CT_SheetView`, ECMA-376 Part 1, 18.3.1.87, with
// `x:pane`, `CT_Pane`, 18.3.1.66) is out of the window, as a line that is scrolled away. No record
// hides it, so its numbers count, as a copy and a clear of the selection read them. A line that
// `x:row/@hidden` (`CT_Row`, 18.3.1.73) or `x:col/@hidden` (`CT_Col`, 18.3.1.13) hides does not
// count, before or after the band. The workbooks are synthetic.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row, type FixtureSheet } from '../../../../../scripts/fixtures/builder.ts';
import { EN_US } from '../../cascade/index.ts';
import type { GridSelection } from '../../contracts/index.ts';
import { readXlsx, workbookIndex } from '../../store/index.ts';
import { workProbeTestRecorder } from '../../store/work-probe.ts';
import { selectionTotalsSlice, selectionTotalsView } from '../chrome-status.ts';
import { englishText } from '../english.ts';
import { createXlsxEditor, type XlsxEditorInstance } from '../index.ts';
import { readSqref } from '../selection-ranges.ts';
import { readSelectionTotals } from '../selection-totals.ts';

const bytesOf = (sheet: Partial<FixtureSheet>, calcPr?: string) =>
  buildXlsx({ sheets: [{ name: 'S', rows: '', ...sheet }], ...(calcPr ? { calcPr } : {}) });

function open(sheet: Partial<FixtureSheet>, calcPr?: string) {
  const read = readXlsx(bytesOf(sheet, calcPr));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  const index = workbookIndex(read.pkg)!;
  return { pkg: read.pkg, index, partName: index.sheets[0]!.partName };
}

function totals(o: ReturnType<typeof open>, sqref: string) {
  const range = readSqref(sqref)[0]!;
  const active = range.start;
  const selection: GridSelection = { sheetIndex: 0, active, anchor: active, range };
  return readSelectionTotals(o.pkg, o.index, o.partName, selection, EN_US);
}

/** The sum and the count, or the reason. */
function brief(o: ReturnType<typeof open>, sqref: string) {
  const t = totals(o, sqref);
  if (!t) return null;
  return t.kind === 'totals' ? [t.sum, t.count] : t.reason;
}

/** Rows 1 and 2 are before the band, which is row 3. */
const ROWS_BEFORE = {
  viewAttrs: 'topLeftCell="A3"',
  viewChildren: '<pane ySplit="1" topLeftCell="A4" activePane="bottomLeft" state="frozen"/>',
};
/** Columns A and B are before the band, which is column C. */
const COLUMNS_BEFORE = {
  viewAttrs: 'topLeftCell="C1"',
  viewChildren: '<pane xSplit="1" topLeftCell="D1" activePane="topRight" state="frozen"/>',
};
const BOTH_BEFORE = {
  viewAttrs: 'topLeftCell="C3"',
  viewChildren:
    '<pane xSplit="1" ySplit="1" topLeftCell="D4" activePane="bottomRight" state="frozen"/>',
};
const AMOUNTS = [100, 200, undefined, 4, 5, 6, 7];
/** The amounts in column B, with the attributes of some rows. */
const down = (attrs: Readonly<Record<number, string>> = {}) =>
  AMOUNTS.map((v, i) => row(i + 1, [c(`B${i + 1}`, v ?? 'Amount')], attrs[i + 1] ?? '')).join('');
/** The amounts in row 2. */
const across = row(
  2,
  AMOUNTS.map((v, i) => c(`${String.fromCharCode(65 + i)}2`, v ?? 'Amount'))
);

describe('rows and columns before a frozen band', () => {
  test('the rows before the band count, in a range and in the entire column', () => {
    const o = open({ ...ROWS_BEFORE, rows: down() });
    // The rows from the band on give 22 only.
    expect(brief(o, 'B3:B7')).toEqual([22, 4]);
    expect(brief(o, 'B1:B7')).toEqual([322, 6]);
    expect(brief(o, 'B1:B1048576')).toEqual([322, 6]);
    expect(brief(o, 'A1:XFD1048576')).toEqual([322, 6]);
    expect(brief(o, 'B1:B2')).toEqual([300, 2]);
  });

  test('the columns before the band count, in a range and in the entire row', () => {
    const o = open({ ...COLUMNS_BEFORE, rows: across });
    expect(brief(o, 'C2:G2')).toEqual([22, 4]);
    expect(brief(o, 'A2:G2')).toEqual([322, 6]);
    expect(brief(o, 'A2:XFD2')).toEqual([322, 6]);
    expect(brief(o, 'A1:B1048576')).toEqual([300, 2]);
  });

  test('a row or a column that its record hides does not count, before or after the band', () => {
    const column = (n: number) => `<cols><col min="${n}" max="${n}" width="9" hidden="1"/></cols>`;
    const rows = open({
      ...ROWS_BEFORE,
      rows: down({ 1: 'hidden="1"', 5: 'hidden="1"', 6: 'ht="0" customHeight="1"' }),
      beforeMerges: '<autoFilter ref="B3:B7"/>',
    });
    for (const ref of ['B1:B7', 'B1:B1048576', 'A1:XFD1048576'])
      expect(brief(rows, ref)).toEqual([211, 3]);
    const first = open({ ...COLUMNS_BEFORE, cols: column(1), rows: across });
    const last = open({ ...COLUMNS_BEFORE, cols: column(7), rows: across });
    for (const ref of ['A2:G2', 'A2:XFD2', 'A1:XFD1048576']) {
      expect(brief(first, ref)).toEqual([222, 5]);
      expect(brief(last, ref)).toEqual([315, 5]);
    }
  });

  test('a band on both axes, with a hidden row and a hidden column before it', () => {
    // Each number is a digit place of its own: 1 to 16 in column A, 100 to 1600 in column C.
    const grid = (hide: boolean) =>
      open({
        ...BOTH_BEFORE,
        ...(hide ? { cols: '<cols><col min="2" max="2" width="9" hidden="1"/></cols>' } : {}),
        rows: [1, 2, 3, 4, 5]
          .map((r) => {
            const unit = 2 ** (r - 1);
            const cells = [c(`A${r}`, unit), c(`B${r}`, unit * 10), c(`C${r}`, unit * 100)];
            return row(r, cells, hide && r === 2 ? 'hidden="1"' : '');
          })
          .join(''),
      });
    for (const ref of ['A1:C5', 'A1:C1048576', 'A1:XFD1048576']) {
      expect(brief(grid(false), ref)).toEqual([31 * 111, 15]);
      expect(brief(grid(true), ref)).toEqual([29 * 101, 8]);
    }
  });

  test('a merged range that starts before the band counts once', () => {
    const o = open({ ...ROWS_BEFORE, rows: down(), merges: ['B2:B4'] });
    expect(brief(o, 'B1:B7')).toEqual([318, 5]);
  });

  test('a computed amount before the band keeps the exact sum and its rounding rule', () => {
    const net = 100 / 1.23;
    const o = open({
      ...ROWS_BEFORE,
      rows:
        row(1, [c('B1', net, { f: '100/1.23' })]) +
        row(2, [c('B2', 100 - net, { f: '100-B1' })]) +
        row(4, [c('B4', -100)]) +
        row(5, [c('B5', 0)]),
    });
    expect(totals(o, 'B1:B5')).toMatchObject({ sum: 0, average: 0, count: 4, approximate: false });
    const small = open({
      ...ROWS_BEFORE,
      rows:
        row(1, [c('B1', 1e-12), c('C1', 5)]) + row(4, [c('B4', 4.35)]) + row(5, [c('B5', -4.35)]),
    });
    expect(brief(small, 'B1:B5')).toEqual([1e-12, 3]);
  });

  test('a result before the band that is not available withholds the totals', () => {
    const sheet = (first: string) => ({
      ...ROWS_BEFORE,
      rows: row(1, [first]) + row(4, [c('B4', 4)]) + row(5, [c('B5', 5)]),
    });
    const formula = sheet(c('B1', 8, { f: 'B4*2' }));
    const old = open(formula, 'fullCalcOnLoad="1"');
    expect(brief(open(formula), 'B1:B5')).toEqual([17, 3]);
    expect(brief(old, 'B1:B5')).toBe('stale');
    expect(brief(old, 'B1:B1048576')).toBe('stale');
    expect(brief(old, 'B3:B5')).toEqual([9, 2]);
    expect(brief(open(sheet(c('B1', undefined, { f: 'B4*2' }))), 'B1:B5')).toBe('incomplete');
    expect(brief(open(sheet(c('B1', '#N/A', { t: 'e' }))), 'B1:B5')).toBe('error');
  });

  test('an entire column of a long sheet reads its own cells only, and no frozen band', () => {
    const count = 5000;
    const o = open({
      ...ROWS_BEFORE,
      rows: Array.from({ length: count }, (_, i) =>
        row(i + 1, [c(`A${i + 1}`, 1), c(`B${i + 1}`, 2)], i === 1 ? 'hidden="1"' : '')
      ).join(''),
    });
    const probe = workProbeTestRecorder();
    probe.reset();
    expect(brief(o, 'B1:B1048576')).toEqual([2 * (count - 1), count - 1]);
    const work = probe.snapshot();
    // The column, and each of its cells. The hidden row takes a step too.
    expect(work.selectionTotalSteps).toBe(count + 1);
    expect(work.hiddenLinesBuilds).toBe(0);
    expect(work.hiddenLinesRows).toBe(0);
  });
});

describe('the editor', () => {
  let editor: XlsxEditorInstance | null = null;
  afterEach(() => editor?.destroy());

  test('the total, a copy, and a clear agree on the rows before the band', async () => {
    const e = (editor = createXlsxEditor());
    await e.load(bytesOf({ ...ROWS_BEFORE, rows: down() }));
    const shown = () => {
      const v = selectionTotalsView(selectionTotalsSlice(e.snapshot()), englishText);
      return v.message ?? v.items.map((i) => `${i.label} ${i.value}`).join(', ');
    };
    const total = 'Sum 322, Average 53.67, Count 6';
    for (const last of [7, 1_048_576]) {
      const select = () => e.select({ row: 0, col: 1 }, { row: last - 1, col: 1 });
      select();
      expect(shown()).toBe(total);
      const copy = e.copy();
      // A copy of an entire column is too large. A clear takes it.
      if (last === 7)
        expect(copy.ok && copy.content.text).toBe('100\r\n200\r\nAmount\r\n4\r\n5\r\n6\r\n7');
      else expect(copy.ok || copy.refusal.code).toBe('copy-too-large');
      expect(e.clearValues().ok).toBe(true);
      expect(shown()).toBe('');
      e.undo();
      select();
      expect(shown()).toBe(total);
    }
  });
});
