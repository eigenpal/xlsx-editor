// Runtime evidence for the reads of the layout geometry (change `workbook-action-performance`,
// task 2.3): the cache of the geometry (`layout/sheet-layout.ts#geometryOf`), the row axis that it
// builds or derives (`layout/row-axis-delta.ts#sheetGeometryOf`), and the height function of the
// rows without `@ht` (`layout/row-height.ts#rowAutoHeight`). Each reads the cell formats of the
// styles part, and the first two read the shared string items. A check opens a workbook, lays
// out its window once, makes one edit through `WorkbookDocumentStore.transact`, and lays out
// again. The result is the size of the first rows and the offset after them, and the work is the
// row axis builds, derivations and copies. The measurer is the fixed one of `layout-checks.ts`.
// Each expected result equals the layout of the saved bytes of the edited workbook read again.
// Each layout call passes its sheet name, window, profile and measurer identity as arguments, so
// the input digest covers them; a window that gives the same result still changes the digest.
//
// The content, by ECMA-376 Part 1: a column width `x:col/@width` (18.3.1.13, `CT_Col`), a cell
// format `x:xf` (18.8.45, `CT_Xf`) with `x:alignment/@wrapText` (18.8.1, `CT_CellAlignment`),
// shared string cells `x:c/@t="s"` (18.3.1.4, `CT_Cell`) with their items `x:si` (18.4.8,
// `CT_Rst`), and a font size `x:font/x:sz` (18.8.22, `CT_Font`) that a format edit writes into a
// new styles part.

import { c, row, type FixtureWorkbook } from '../../fixtures/builder.ts';
import type { XlsxPackage } from '../../../packages/core/src/store/package/package.ts';
import { WorkbookDocumentStore } from '../../../packages/core/src/store/store/document-store.ts';
import type { WorkbookOp } from '../../../packages/core/src/store/store/ops.ts';
import { PRINT_PROFILE, type GridProfile } from '../../../packages/core/src/layout/metrics.ts';
import { layoutSheet } from '../../../packages/core/src/layout/sheet-layout.ts';
import { FIXED_MEASURER } from './layout-checks.ts';
import { consumerId, sheet, type StoreCase } from './kit.ts';

const GEOMETRY_IDS = [
  consumerId('layout/sheet-layout.ts', 'geometryOf', 'store.sharedStringItems', 1),
  consumerId('layout/sheet-layout.ts', 'geometryOf', 'store.styleLists', 1),
  consumerId('layout/row-height.ts', 'rowAutoHeight', 'store.styleLists', 1),
  consumerId('layout/row-axis-delta.ts', 'sheetGeometryOf', 'store.sharedStringItems', 1),
  consumerId('layout/row-axis-delta.ts', 'sheetGeometryOf', 'store.styleLists', 1),
];

/** The consumer IDs of the geometry, each with the calls that every record must show. */
export const GEOMETRY_CONSUMERS: Readonly<Record<string, readonly string[]>> = Object.fromEntries(
  GEOMETRY_IDS.map((id) => [id, ['layoutSheet', 'rowAxisBuilds']])
);

/** The window of the layouts of a check. The sizes of the first rows do not depend on it. */
export interface GeometryWindow {
  readonly sheet: string;
  readonly view: {
    readonly width: number;
    readonly height: number;
    readonly scrollX: number;
    readonly scrollY: number;
  };
  readonly profile: GridProfile;
  /** The identity of the measurer: only the fixed one of `layout-checks.ts`. */
  readonly measurer: 'fixed';
}

export const GEOMETRY_WINDOW: GeometryWindow = {
  sheet: 'S',
  view: { width: 400, height: 200, scrollX: 0, scrollY: 0 },
  profile: PRINT_PROFILE,
  measurer: 'fixed',
};
const WRAP =
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">' +
  '<alignment wrapText="1"/></xf>';

/**
 * A number in A1, a shared string in A2, and in B3 a wrapped shared string of six words in a
 * column of four characters. Rows 4 and 5 hold numbers.
 */
const geometryBook: FixtureWorkbook = {
  sheets: [
    {
      ...sheet(
        'S',
        row(1, [c('A1', 1)]) +
          row(2, [c('A2', 0, { t: 's' })]) +
          row(3, [c('B3', 1, { s: 1, t: 's' })]) +
          row(4, [c('A4', 4)]) +
          row(5, [c('A5', 5)])
      ),
      cols: '<cols><col min="2" max="2" width="4" customWidth="1"/></cols>',
    },
  ],
  strings: ['label', 'one two three four five six'],
  styles: { cellXfs: [WRAP] },
};

/** The sizes of rows 1 to 6 and the offset of row 7, from a layout of a window. */
function rows(
  pkg: XlsxPackage,
  name: string,
  view: GeometryWindow['view'],
  profile: GridProfile,
  measurer: GeometryWindow['measurer']
): number[] {
  if (measurer !== 'fixed') throw new Error('the geometry checks use the fixed measurer');
  const out = layoutSheet(pkg, name, view, { measurer: FIXED_MEASURER, profile });
  if (!out) throw new Error(`the check workbook has no sheet ${name}`);
  const axis = out.geometry.rows;
  return [...Array.from({ length: 6 }, (_, r) => axis.sizeOf(r)), axis.offsetOf(6)];
}

/** Lays out, applies `op` (none for a cold layout), and lays out again, in `w`. */
const editRun =
  (op: WorkbookOp | undefined, w: GeometryWindow): StoreCase['run'] =>
  ([pkg], call) => {
    const first = call('layoutSheet', rows)(pkg!, w.sheet, w.view, w.profile, w.measurer);
    if (!op) return first;
    const store = new WorkbookDocumentStore(pkg!);
    const result = call('transact', (o: WorkbookOp) => store.transact([o]))(op);
    if (!result.ok) throw new Error(`the check edit was refused: ${result.rejection.code}`);
    // The edited package is not a workbook of the check, so it stays out of the arguments.
    const after = (
      name: string,
      view: GeometryWindow['view'],
      profile: GridProfile,
      measurer: GeometryWindow['measurer']
    ) => rows(store.package, name, view, profile, measurer);
    return call('layoutAfter', after)(w.sheet, w.view, w.profile, w.measurer);
  };

const value = (ref: string, v: number | string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'S',
  ref,
  value: typeof v === 'number' ? { type: 'number', value: v } : { type: 'string', value: v },
});

/** The cases in the window `w`. */
export const geometryCases = (w: GeometryWindow = GEOMETRY_WINDOW): readonly StoreCase[] => [
  {
    // The first layout builds the row axis: B3 breaks into lines at its column width.
    check: 'layout.geometry.cold',
    ids: GEOMETRY_IDS,
    books: [geometryBook],
    expected: {
      result: [12, 12, 109, 12, 12, 12, 169],
      work: { rowAxisBuilds: 1, rowAxisDeltas: 0, rowAxisFallbacks: 0 },
    },
    run: editRun(undefined, w),
  },
  {
    // A number in B3 replaces the wrapped text: the axis is derived, and row 3 shrinks to the
    // default size. Its segment was the only one, so the new axis builds no block.
    check: 'layout.geometry.derived-number',
    ids: GEOMETRY_IDS,
    books: [geometryBook],
    expected: {
      result: [12, 12, 12, 12, 12, 12, 72],
      work: { rowAxisBuilds: 1, rowAxisDeltas: 1, rowAxisFallbacks: 0, rowAxisBlocksCopied: 0 },
    },
    run: editRun(value('B3', 3), w),
  },
  {
    // A longer new text in B3 appends a shared string item: the item list extends the earlier
    // one, so the axis is derived, and row 3 grows.
    check: 'layout.geometry.derived-string',
    ids: GEOMETRY_IDS,
    books: [geometryBook],
    expected: {
      result: [12, 12, 242, 12, 12, 12, 302],
      work: { rowAxisBuilds: 1, rowAxisDeltas: 1, rowAxisFallbacks: 0, rowAxisBlocksCopied: 1 },
    },
    run: editRun(value('B3', 'one two three four five six seven eight nine ten eleven twelve'), w),
  },
  {
    // A new font size writes a new styles part: every row reads it, so the axis is built again.
    check: 'layout.geometry.font-rebuild',
    ids: GEOMETRY_IDS,
    books: [geometryBook],
    expected: {
      result: [22, 12, 109, 12, 12, 12, 179],
      work: { rowAxisBuilds: 2, rowAxisDeltas: 0, rowAxisFallbacks: 1 },
    },
    run: editRun({ op: 'applyFormat', sheet: 'S', ref: 'A1', patch: { fontSize: 22 } }, w),
  },
];

export const GEOMETRY_CASES: readonly StoreCase[] = geometryCases();
