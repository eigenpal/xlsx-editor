// The automatic row height of connected formula results (`row-results.ts`). A formula cell keeps
// its cached `x:v` (ECMA-376 Part 1, 18.3.1.40 and 18.3.1.96); a result reader shows another
// value. In a cell that wraps its text, the row fits the result as it fits the same stored value.
// Each workbook is a small synthetic fixture; the heights come from the substitute measurer.

import { beforeAll, beforeEach, describe, expect, test } from 'bun:test';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../../store/package/package.ts';
import { sheetIndex } from '../../store/workbook/sheet-index.ts';
import { sharedStringItems, workbookIndex } from '../../store/workbook/workbook-index.ts';
import type { CellValue } from '../../cascade/index.ts';
import type { FormulaResultReader, ResultRows } from '../formula-result.ts';
import { PRINT_PROFILE, SCREEN_PROFILE, type GridProfile } from '../metrics.ts';
import { mergedRanges } from '../panes.ts';
import { rowAutoHeight } from '../row-height.ts';
import { MAX_RESULT_ROWS, rowResultsTestRecorder } from '../row-results.ts';
import { layoutSheet } from '../sheet-layout.ts';
import type { TextMeasurer } from '../text/measurer.ts';
import { substituteMeasurer } from './test-fonts.ts';

const LONG = 'A long text that wraps inside its cell';
const WRAP =
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">' +
  '<alignment wrapText="1"/></xf>';
const VIEW = { width: 420, height: 300, scrollX: 0, scrollY: 0 };

interface Sheet {
  /** The cached value of the formula cell A1. */
  readonly text: string;
  /** The cell format index of A1: 1 wraps, 0 does not. */
  readonly s?: number;
  readonly rowAttrs?: string;
  readonly formatPr?: string;
  readonly merges?: readonly string[];
  /** More rows after row 1. */
  readonly more?: string;
}

function workbook(sheet: Sheet): XlsxPackage {
  const a1 = `<c r="A1" s="${sheet.s ?? 1}" t="str"><f>B1</f><v>${sheet.text}</v></c>`;
  const read = readXlsx(
    buildXlsx({
      sheets: [
        {
          name: 'Items',
          rows: row(1, [a1], sheet.rowAttrs) + (sheet.more ?? ''),
          ...(sheet.formatPr ? { formatPr: sheet.formatPr } : {}),
          ...(sheet.merges ? { merges: sheet.merges } : {}),
        },
      ],
      styles: { cellXfs: [WRAP] },
    })
  );
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

/** A reader that gives `value` for every formula cell, with rows and a view object (null: none). */
function reader(
  value: CellValue | null,
  rows: ResultRows | null = { top: 0, bottom: 9 },
  view: object | null = {}
): FormulaResultReader {
  const read = (_row: number, _col: number, formula: boolean) => (formula ? value : undefined);
  return Object.assign(read, rows ? { rows } : {}, view ? { view } : {});
}

const text = (t: string): CellValue => ({ kind: 'string', text: t });

let measurer: TextMeasurer;
beforeAll(async () => {
  measurer = await substituteMeasurer();
});
const recorder = rowResultsTestRecorder();
beforeEach(() => recorder.reset());

function layout(pkg: XlsxPackage, resultAt?: FormulaResultReader, profile = SCREEN_PROFILE) {
  const out = layoutSheet(pkg, 'Items', VIEW, { measurer, profile, resultAt });
  if (!out) throw new Error('no layout');
  return out;
}
const height = (pkg: XlsxPackage, resultAt?: FormulaResultReader, at = 0, p?: GridProfile) =>
  layout(pkg, resultAt, p).geometry.rows.sizeOf(at);

describe('a wrapped result takes the height of the same stored value', () => {
  for (const [name, profile] of [
    ['screen', SCREEN_PROFILE],
    ['print', PRINT_PROFILE],
  ] as const)
    test(`${name} profile: grows and shrinks`, () => {
      const short = workbook({ text: 'x' });
      const long = workbook({ text: LONG });
      const one = height(short, undefined, 0, profile);
      const many = height(long, undefined, 0, profile);
      expect(many).toBeGreaterThan(one);
      expect(height(short, reader(text(LONG)), 0, profile)).toBe(many);
      expect(height(long, reader(text('x')), 0, profile)).toBe(one);
    });

  test('the rows after a changed row move with it', () => {
    const more = row(2, ['<c r="A2"><v>1</v></c>']);
    const pkg = workbook({ text: 'x', more });
    const base = layout(pkg).geometry.rows;
    const patched = layout(pkg, reader(text(LONG))).geometry.rows;
    const grown = patched.sizeOf(0) - base.sizeOf(0);
    expect(grown).toBeGreaterThan(0);
    expect(patched.sizeOf(1)).toBe(base.sizeOf(1));
    expect(patched.offsetOf(1)).toBe(base.offsetOf(1) + grown);
  });
});

describe('controls: the heights of the stored values', () => {
  test('no reader, or a reader without rows or a view object', () => {
    const pkg = workbook({ text: 'x' });
    const base = layout(pkg).geometry;
    expect(layout(pkg, reader(text(LONG), null)).geometry.rows).toBe(base.rows);
    expect(layout(pkg, reader(text(LONG), { top: 0, bottom: 9 }, null)).geometry.rows).toBe(
      base.rows
    );
    expect(recorder.builds).toBe(0);
  });

  test('a cell that does not wrap', () => {
    const pkg = workbook({ text: 'x', s: 0 });
    const base = layout(pkg).geometry;
    expect(layout(pkg, reader(text(LONG))).geometry.rows).toBe(base.rows);
    expect(recorder.changed).toBe(0);
  });

  test('a withheld result keeps the stored value', () => {
    const pkg = workbook({ text: LONG });
    expect(height(pkg, reader(null))).toBe(height(pkg));
  });

  test('an explicit row height, a hidden row and a custom default height', () => {
    for (const sheet of [
      { text: 'x', rowAttrs: 'ht="30" customHeight="1"' },
      { text: 'x', rowAttrs: 'hidden="1"' },
      { text: 'x', formatPr: 'defaultRowHeight="20" customHeight="1"' },
    ]) {
      const pkg = workbook(sheet);
      expect([sheet, height(pkg, reader(text(LONG)))]).toEqual([sheet, height(pkg)]);
    }
  });

  test('a cell inside a merged range', () => {
    const pkg = workbook({ text: 'x', merges: ['A1:B1'] });
    expect(height(pkg, reader(text(LONG)))).toBe(height(pkg));
  });

  test('a row outside the rows of the reader', () => {
    const pkg = workbook({ text: 'x' });
    expect(height(pkg, reader(text(LONG), { top: 1, bottom: 5 }))).toBe(height(pkg));
    expect(recorder.visited).toBe(0);
  });

  test('a reader that names more rows than the bound changes no height', () => {
    const pkg = workbook({ text: 'x' });
    const rows = { top: 0, bottom: MAX_RESULT_ROWS };
    expect(height(pkg, reader(text(LONG), rows))).toBe(height(pkg));
    expect(recorder.visited).toBe(0);
    const bounded = { top: 0, bottom: MAX_RESULT_ROWS - 1 };
    expect(height(pkg, reader(text(LONG), bounded))).toBeGreaterThan(height(pkg));
    expect(recorder.visited).toBe(1);
  });
});

describe('identity and caches', () => {
  test('the same view object gives the same geometry; another view measures again', () => {
    const pkg = workbook({ text: 'x', more: row(3, ['<c r="A3"><v>1</v></c>']) });
    const view = {};
    const first = layout(pkg, reader(text(LONG), undefined, view)).geometry;
    const again = layout(pkg, reader(text(LONG), undefined, view)).geometry;
    expect(again).toBe(first);
    expect(recorder.builds).toBe(1);
    // Only the rows that exist are visited: rows 1 and 3. Row 3 has no wrapped cell and keeps
    // its base size.
    expect(recorder.visited).toBe(2);
    expect(recorder.changed).toBe(1);
    const next = layout(pkg, reader(text('x'))).geometry;
    expect(recorder.builds).toBe(2);
    expect(next.rows.sizeOf(0)).toBe(height(pkg));
  });

  test('a result height does not enter the cache of the fitted heights', () => {
    const pkg = workbook({ text: 'x' });
    const index = workbookIndex(pkg)!;
    const sheet = sheetIndex(xmlPartOf(pkg, index.sheets[0]!.partName)!);
    const el = sheet.rows.get(0)!;
    const { columns } = layout(pkg).geometry;
    const ctx = { measurer, profile: SCREEN_PROFILE, maxDigitWidth: 7 };
    const merges = mergedRanges(sheet.root);
    const items = sharedStringItems(pkg, index);
    const auto = (read?: FormulaResultReader) =>
      rowAutoHeight(pkg, index, items, ctx, 15, merges, read)(el, 0, columns);
    const stored = auto()!;
    expect(auto(reader(text(LONG)))).toBeGreaterThan(stored);
    expect(auto()).toBe(stored);
  });

  test('the base geometry and its cache by profile stay those of the stored values', () => {
    const pkg = workbook({ text: 'x' });
    const base = layout(pkg).geometry;
    const patched = layout(pkg, reader(text(LONG))).geometry;
    expect(patched.rows).not.toBe(base.rows);
    expect(patched.columns).toBe(base.columns);
    expect(layout(pkg).geometry).toBe(base);
    expect(base.rows.sizeOf(0)).toBe(height(workbook({ text: 'x' })));
  });
});
