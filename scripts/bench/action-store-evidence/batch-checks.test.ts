// The evidence of a run of cell writes (`batch-checks.ts`): the inventory names the same readers,
// each reader has distinct outcomes, and a fault in one read or a scan for each write changes the
// outcome. The result of a run equals the result of its ops one by one.
import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { buildXlsx, type FixtureWorkbook } from '../../fixtures/builder.ts';
import { readXlsx } from '../../../packages/core/src/store/package/package.ts';
import { setCellValues } from '../../../packages/core/src/store/store/cell-batch.ts';
import { arrayFormulaIn } from '../../../packages/core/src/store/store/cells.ts';
import { applyOps } from '../../../packages/core/src/store/store/ops.ts';
import { cellKey, sheetIndex } from '../../../packages/core/src/store/workbook/sheet-index.ts';
import { buildInventory, memoryTree } from '../action-inventory/index.ts';
import {
  BATCH_CASES,
  BATCH_COLLECT,
  BATCH_CONSUMERS,
  BATCH_PRESENT,
  BATCH_ROWS,
  BATCH_STYLES,
  COLLECT_CELLS,
  WRITES,
  batchBook,
  batchResult,
  empty,
  number,
  observeBatch,
  type CellWrite,
} from './batch-checks.ts';
import { cellsOf } from './edit-checks.ts';
import { sheetXml, type StoreCase } from './kit.ts';
import { STORE_CASES, storeChecks, verifyStoreChecks } from './store-checks.ts';

const ids = Object.keys(BATCH_CONSUMERS);
const open = (book: FixtureWorkbook) => {
  const read = readXlsx(buildXlsx(book));
  if (!read.ok) throw new Error('the generated workbook does not open');
  return read.pkg;
};
const caseOf = (name: string) => BATCH_CASES.find((k) => k.check === `store.batch.values.${name}`)!;
/** The problems of the batch evidence when one case runs `run` in place of its own. */
const faulty = (name: string, run: StoreCase['run']) =>
  verifyStoreChecks(
    storeChecks(BATCH_CASES.map((k) => (k === caseOf(name) ? { ...k, run } : k))),
    ids
  );

describe('the evidence of a run of cell writes', () => {
  test('the inventory names the same readers, and the run reaches one through collectWrites', () => {
    const paths = [
      'store/index.ts',
      'store/workbook/sheet-index.ts',
      'store/workbook/workbook-index.ts',
      'store/store/cell-batch.ts',
    ].map((p) => 'packages/core/src/' + p);
    const files = Object.fromEntries(
      paths.map((p) => [p, readFileSync(join(import.meta.dir, '../../..', p), 'utf8')])
    );
    const head = buildInventory(memoryTree('readers', files));
    const file = 'packages/core/src/store/store/cell-batch.ts#';
    const mine = head.consumers.filter((c) => c.site.startsWith(file));
    expect(mine.map((c) => c.id).sort()).toEqual([...ids].sort());
    for (const c of mine)
      expect(c.via).toEqual(c.id === BATCH_COLLECT ? [file + 'collectWrites'] : []);
  });

  test('the registered cases verify each read with distinct results and inputs', () => {
    const records = storeChecks(STORE_CASES.filter((k) => BATCH_CASES.includes(k)));
    expect(verifyStoreChecks(records, ids)).toEqual([]);
    expect(records).toEqual(storeChecks(BATCH_CASES));
    for (const id of [COLLECT_CELLS, BATCH_COLLECT, BATCH_PRESENT, BATCH_ROWS, BATCH_STYLES]) {
      const mine = records.filter((r) => r.id === id);
      expect(new Set(mine.map((r) => r.actual.split(';')[0])).size).toBe(mine.length);
      expect(new Set(mine.map((r) => r.inputDigest)).size).toBe(mine.length);
    }
  });

  test('a run and its ops one by one give the same cells', () => {
    for (const [book, ops] of [
      [batchBook(3), WRITES],
      [batchBook(3, 5), WRITES],
      [batchBook(20), Array.from({ length: 20 }, (_, i) => empty(`A${i + 1}`))],
    ] as const) {
      const pkg = open(book);
      const batch = setCellValues(pkg, ops);
      let single = pkg;
      for (const op of ops) {
        const r = applyOps(single, [op]);
        if (!r.ok) throw new Error(r.rejection.code);
        single = r.pkg;
      }
      if (!batch?.ok) throw new Error('the run does not apply');
      expect(cellsOf(batch.pkg, pkg)).toEqual(cellsOf(single, pkg));
    }
  });
});

describe('the visits of a run', () => {
  const clearA = (writes: number) => Array.from({ length: writes }, (_, i) => empty(`A${i + 1}`));

  test('grow with the writes and with the array ranges, never with their product', () => {
    for (const arrays of [32, 256])
      for (const writes of [2, 32]) {
        const pkg = open(batchBook(arrays));
        const { value, reads } = observeBatch(pkg, () => setCellValues(pkg, clearA(writes)));
        expect(value?.ok).toBe(true);
        expect([arrays, writes, reads]).toEqual([arrays, writes, { arrays, cells: 2 * writes }]);
      }
  });

  test('a scan of the array ranges for each write fails the evidence with the same cells', () => {
    const ops = clearA(64);
    const run: StoreCase['run'] = ([pkg], call) => {
      const { value, reads } = observeBatch(pkg!, () => {
        const part = sheetXml(pkg!);
        for (let row = 1; row < ops.length; row += 1) arrayFormulaIn(part, row, 0, row, 0);
        return call('setCellValues', setCellValues)(pkg!, ops);
      });
      expect(reads).toEqual({ arrays: 64 * 64, cells: 128 });
      return { result: batchResult(pkg!, value), reads };
    };
    const problems = faulty('many', run);
    expect(problems).toContain(`${COLLECT_CELLS} store.batch.values.many: outcome is not verified`);
    expect(problems.length).toBe(caseOf('many').ids.length);
  });

  test('the counts restore the readers, also after a throw', () => {
    const pkg = open(batchBook(3));
    const { cells } = sheetIndex(sheetXml(pkg));
    const before = Object.getOwnPropertyDescriptor(cells, 'get');
    expect(() =>
      observeBatch(pkg, () => {
        throw new Error('stop');
      })
    ).toThrow('stop');
    expect(Object.getOwnPropertyDescriptor(cells, 'get')).toEqual(before);
    const again = observeBatch(pkg, () => setCellValues(pkg, WRITES));
    expect(again.reads).toEqual({ arrays: 3, cells: 9 });
  });
});

describe('a stale read of a present cell', () => {
  /** Run `ops` while the lookup number `at` of the cell in row `row` and column `col` finds none. */
  function stale(book: FixtureWorkbook, ops: readonly CellWrite[], cell: [number, number], at = 1) {
    const pkg = open(book);
    const { cells } = sheetIndex(sheetXml(pkg));
    const get = cells.get.bind(cells);
    const own = Object.getOwnPropertyDescriptor(cells, 'get');
    let seen = 0;
    Object.defineProperty(cells, 'get', {
      configurable: true,
      value: (key: number) => {
        if (key === cellKey(...cell) && (seen += 1) === at) return undefined;
        return get(key);
      },
    });
    try {
      return batchResult(pkg, setCellValues(pkg, ops));
    } finally {
      if (own) Object.defineProperty(cells, 'get', own);
      else Reflect.deleteProperty(cells, 'get');
    }
  }

  const SHARED: FixtureWorkbook = {
    sheets: [
      {
        name: 'S',
        rows:
          '<row r="1"><c r="A1"><f t="shared" si="0" ref="A1:A2">B1</f><v>1</v></c></row>' +
          '<row r="2"><c r="A2"><f t="shared" si="0"/><v>2</v></c></row>',
      },
    ],
  };

  test('in collectWrites loses the master of a shared formula', () => {
    const ops = [number('A1', 7), number('B1', 8)];
    const pkg = open(SHARED);
    expect(batchResult(pkg, setCellValues(pkg, ops))).toBeNull();
    // The first lookup is the one of `collectWrites`. Without it, the child has no master.
    expect(stale(SHARED, ops, [0, 0], 1)).toMatchObject({
      cells: ['A1|||7', 'B1|||8', 'A2||shared:0:|2'],
    });
    expect(stale(SHARED, ops, [0, 0], 2)).toBeNull();
  });

  test('in setCellValues loses content that a write cannot keep', () => {
    const ops = [number('A3', 1), number('B3', 7)];
    const wrapped = batchBook(3, 1, true);
    expect(stale(wrapped, ops, [2, 1], 1)).toBeNull();
    expect(stale(wrapped, ops, [2, 1], 2)).not.toBeNull();
  });
});
