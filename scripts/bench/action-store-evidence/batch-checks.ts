// Runtime evidence for the store reads of a run of cell writes (`store/store/cell-batch.ts`), which
// a clear of many parts, a paste and a fill use: `collectWrites` reads the present cells and the
// array formula ranges, and `setCellValues` reads the present cells, the rows and the cell
// formats. Each site has a positive check and a fault control with another outcome. A result names
// cells by their reference, read from the XML of the result, never from a cache of the store.
//
// Beside the work counters, a result pins two visit counts (`observeBatch`): the array ranges that
// the run reads, and the present cells that it looks up. A run reads each array range once,
// whatever the number of its writes, so a scan for each write changes the outcome of the check.
//
// The content, by ECMA-376 Part 1: an array formula `x:f/@t="array"` with `@ref` (18.3.1.40,
// `CT_CellFormula`), a row format `x:row/@s` with `@customFormat` that a new cell of the row takes
// (18.3.1.73, `CT_Row`) as an index into `x:cellXfs` (18.8.10, `CT_CellXfs`), and a formula that
// only a choice of `mc:AlternateContent` holds (Part 3, 9.2).

import type { FixtureWorkbook } from '../../fixtures/builder.ts';
import type { XlsxPackage } from '../../../packages/core/src/store/package/package.ts';
import { setCellValues } from '../../../packages/core/src/store/store/cell-batch.ts';
import type { CellInput, WorkbookOp } from '../../../packages/core/src/store/store/ops.ts';
import { RowItemList } from '../../../packages/core/src/store/store/row-item-list.ts';
import { sheetIndex } from '../../../packages/core/src/store/workbook/sheet-index.ts';
import { cellsOf } from './edit-checks.ts';
import { consumerId, sheet, sheetXml, type StoreCase } from './kit.ts';

const site = (symbol: string, reader: string, n: number) =>
  consumerId('store/store/cell-batch.ts', symbol, `store.${reader}`, n);

/** The present cells of `collectWrites`, by itself and through `setCellValues`. */
export const COLLECT_CELLS = site('collectWrites', 'sheetIndex', 1);
export const BATCH_COLLECT = site('setCellValues', 'sheetIndex', 1);
/** The present cells whose children a write cannot keep, then the rows and their formats. */
export const BATCH_PRESENT = site('setCellValues', 'sheetIndex', 2);
export const BATCH_ROWS = site('setCellValues', 'sheetIndex', 3);
export const BATCH_STYLES = site('setCellValues', 'styleLists', 1);

const BATCH_CALLS = ['setCellValues', 'sheetIndexBuilds', 'arrayRangesBuilds'];

/** The consumer IDs of the run, each with the calls that every record must show. */
export const BATCH_CONSUMERS: Readonly<Record<string, readonly string[]>> = {
  [COLLECT_CELLS]: BATCH_CALLS,
  [BATCH_COLLECT]: BATCH_CALLS,
  [BATCH_PRESENT]: BATCH_CALLS,
  [BATCH_ROWS]: BATCH_CALLS,
  [BATCH_STYLES]: BATCH_CALLS,
};

export type CellWrite = Extract<WorkbookOp, { op: 'setCellValue' }>;

export const write = (ref: string, value: CellInput): CellWrite => ({
  op: 'setCellValue',
  sheet: 'S',
  ref,
  value,
});
export const number = (ref: string, value: number) => write(ref, { type: 'number', value });
export const empty = (ref: string) => write(ref, { type: 'empty' });

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const WRAPPED =
  `<c r="B3"><mc:AlternateContent xmlns:mc="${MC}" xmlns:x14="urn:example:x14">` +
  '<mc:Choice Requires="x14"><f>1+1</f></mc:Choice></mc:AlternateContent></c>';

/**
 * Rows with a number in A and an array formula in D over D and E of the row. Row 2 has the row
 * format `format`, and the workbook has the cell formats 0 and 1. With `wrapped`, B3 holds its
 * formula only in a choice of `mc:AlternateContent`.
 */
export const batchBook = (rows: number, format = 1, wrapped = false): FixtureWorkbook => ({
  sheets: [
    sheet(
      'S',
      Array.from({ length: rows }, (_, i) => {
        const r = i + 1;
        return (
          `<row r="${r}"${r === 2 ? ` s="${format}" customFormat="1"` : ''}>` +
          `<c r="A${r}"><v>${r}</v></c>${wrapped && r === 3 ? WRAPPED : ''}` +
          `<c r="D${r}"><f t="array" ref="D${r}:E${r}">A${r}*2</f><v>${2 * r}</v></c></row>`
        );
      }).join('')
    ),
  ],
  strings: ['old'],
  styles: { cellXfs: ['<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0"/>'] },
});

/** What a run read: the array ranges, and the lookups of a present cell. */
export interface BatchReads {
  readonly arrays: number;
  readonly cells: number;
}

/**
 * Run `read` and count the array ranges that it takes from the list of the sheet, and the cells
 * that it looks up in the index of the first sheet of `pkg`. The counts come from the list and the
 * index that the store itself reads, so they hold whatever function reads them.
 */
export function observeBatch<T>(
  pkg: XlsxPackage,
  read: () => T
): { readonly value: T; readonly reads: BatchReads } {
  const { cells } = sheetIndex(sheetXml(pkg));
  const get = cells.get.bind(cells);
  const own = Object.getOwnPropertyDescriptor(cells, 'get');
  const list = RowItemList.prototype;
  const walk = list[Symbol.iterator];
  let arrays = 0;
  let lookups = 0;
  Object.defineProperty(cells, 'get', {
    configurable: true,
    value: (key: number) => {
      lookups += 1;
      return get(key);
    },
  });
  list[Symbol.iterator] = function* (this: RowItemList<unknown>) {
    for (const item of { [Symbol.iterator]: () => walk.call(this) }) {
      arrays += 1;
      yield item;
    }
  };
  try {
    const value = read();
    return { value, reads: { arrays, cells: lookups } };
  } finally {
    list[Symbol.iterator] = walk;
    if (own) Object.defineProperty(cells, 'get', own);
    else Reflect.deleteProperty(cells, 'get');
  }
}

/** The result of a run: null when it gives the ops back, or the cells, the undo ops and flags. */
export function batchResult(pkg: XlsxPackage, r: ReturnType<typeof setCellValues>): unknown {
  if (!r) return null;
  if (!r.ok) return { refused: r.rejection.code };
  return {
    cells: cellsOf(r.pkg, pkg),
    inverse: r.inverse.map((op) => (op.op === 'restoreRow' ? `row ${op.row}` : op.op)),
    value: r.value,
    formula: r.formula,
  };
}

const run =
  (ops: readonly CellWrite[]): StoreCase['run'] =>
  ([pkg], call) => {
    const { value, reads } = observeBatch(pkg!, () =>
      call('setCellValues', setCellValues)(pkg!, ops)
    );
    return { result: batchResult(pkg!, value), reads };
  };

/** Two runs in one call of the check: the second one on the result of the first, or beside it. */
const twice =
  (from: 'result' | 'same') =>
  (pkg: XlsxPackage, first: readonly CellWrite[], second: readonly CellWrite[]) => {
    const r = setCellValues(pkg, first);
    if (!r?.ok) throw new Error('the first run does not apply');
    const base = from === 'result' ? r.pkg : pkg;
    return batchResult(base, setCellValues(base, second));
  };

/** The array formula cell of a row, which no run changes. */
const arrayCell = (r: number) => `D${r}||array::A${r}*2|${2 * r}`;

/** Five writes of four cells. */
export const WRITES: readonly CellWrite[] = [
  number('A1', 10),
  number('C2', 7),
  empty('A3'),
  write('C3', { type: 'string', value: 'new' }),
  number('A1', 11),
];
/** The result of `WRITES`: the last write of A1 wins, and C3 has the shared string of index 1. */
const written = (c2: string) => ({
  cells: ['A1|||11', arrayCell(1), 'A2|||2', c2, arrayCell(2), 'C3|||1', arrayCell(3)],
  inverse: ['row 1', 'row 2', 'row 3'],
  value: true,
  formula: false,
});
const BUILT_ONCE = { sheetIndexBuilds: 1, arrayRangesBuilds: 1 };

/** The rows of the run on many rows, and as many array ranges. */
const MANY = Array.from({ length: 64 }, (_, i) => i + 1);

export const BATCH_CASES: readonly StoreCase[] = [
  {
    // C2 takes the row format. Each of the 5 writes looks up its cell, and each of the 4 written
    // cells is looked up once more.
    check: 'store.batch.values.mixed',
    ids: [COLLECT_CELLS, BATCH_COLLECT, BATCH_PRESENT, BATCH_ROWS, BATCH_STYLES],
    books: [batchBook(3)],
    expected: {
      result: { result: written('C2|1||7'), reads: { arrays: 3, cells: 9 } },
      work: { ...BUILT_ONCE, arrayRangesVisits: 6 },
    },
    run: run(WRITES),
  },
  {
    // E3 has no cell, but the array range D3:E3 holds it: the run gives every op back.
    check: 'store.batch.values.array-range',
    ids: [COLLECT_CELLS, BATCH_COLLECT],
    books: [batchBook(3)],
    expected: {
      result: { result: null, reads: { arrays: 3, cells: 6 } },
      work: { ...BUILT_ONCE, arrayRangesVisits: 6 },
    },
    run: run([...WRITES, number('E3', 1)]),
  },
  {
    // A write can neither keep nor replace the child of B3, which only the present cell shows.
    check: 'store.batch.values.wrapped-cell',
    ids: [COLLECT_CELLS, BATCH_COLLECT, BATCH_PRESENT],
    books: [batchBook(3, 1, true)],
    expected: {
      result: { result: null, reads: { arrays: 3, cells: 4 } },
      work: { ...BUILT_ONCE, arrayRangesVisits: 7 },
    },
    run: run([number('A3', 1), number('B3', 7)]),
  },
  {
    // The row format is past the cell formats, so the new cell C2 takes format 0.
    check: 'store.batch.values.format-past',
    ids: [BATCH_ROWS, BATCH_STYLES],
    books: [batchBook(3, 5)],
    expected: {
      result: { result: written('C2|||7'), reads: { arrays: 3, cells: 9 } },
      work: { ...BUILT_ONCE, arrayRangesVisits: 6 },
    },
    run: run(WRITES),
  },
  {
    // 64 writes and 64 array ranges: the run reads 64 ranges, and a scan for each write 4,096.
    // The empty A2 keeps a cell of format 0, because its row has another format.
    check: 'store.batch.values.many',
    ids: [COLLECT_CELLS, BATCH_COLLECT, BATCH_PRESENT, BATCH_ROWS],
    books: [batchBook(MANY.length)],
    expected: {
      result: {
        result: {
          cells: MANY.flatMap((r) => (r === 2 ? ['A2|0||', arrayCell(r)] : [arrayCell(r)])),
          inverse: MANY.map((r) => `row ${r}`),
          value: true,
          formula: false,
        },
        reads: { arrays: MANY.length, cells: 2 * MANY.length },
      },
      work: { ...BUILT_ONCE, arrayRangesVisits: 2 * MANY.length },
    },
    run: run(MANY.map((r) => empty(`A${r}`))),
  },
  {
    // The second run is on the first revision too: it reuses the index and the array ranges, and
    // shows no write of the first run.
    check: 'store.batch.values.same-revision',
    ids: [COLLECT_CELLS, BATCH_COLLECT, BATCH_PRESENT, BATCH_ROWS],
    books: [batchBook(3)],
    expected: {
      result: {
        cells: [arrayCell(1), 'A2|||2', arrayCell(2), 'A3|||9', arrayCell(3)],
        inverse: ['row 1', 'row 3'],
        value: true,
        formula: false,
      },
      work: { ...BUILT_ONCE, arrayRangesVisits: 6 },
    },
    run: ([pkg], call) =>
      call('setCellValues', twice('same'))(pkg!, WRITES, [empty('A1'), number('A3', 9)]),
  },
  {
    // The second run is on the result of the first: it sees its cells, so C2 becomes empty and C3
    // stays. Each run derives one index from the changed rows. The array ranges of the new
    // revision are built once, for the whole run.
    check: 'store.batch.values.next-revision',
    ids: [COLLECT_CELLS, BATCH_COLLECT, BATCH_PRESENT, BATCH_ROWS],
    books: [batchBook(3)],
    expected: {
      result: {
        cells: [arrayCell(1), 'A2|||2', 'C2|1||', arrayCell(2), 'A3|||9', 'C3|||1', arrayCell(3)],
        inverse: ['row 1', 'row 2', 'row 3'],
        value: true,
        formula: false,
      },
      work: { sheetIndexBuilds: 1, sheetIndexDeltas: 2, arrayRangesBuilds: 2 },
    },
    run: ([pkg], call) =>
      call('setCellValues', twice('result'))(pkg!, WRITES, [
        empty('A1'),
        empty('C2'),
        number('A3', 9),
      ]),
  },
];
