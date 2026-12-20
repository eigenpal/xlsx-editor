// The history effects that `applyOps` applies after the ops, with no inverse op (change
// `workbook-action-performance`, task 4.3): the drop of the calculation chain and the stale flag
// of the workbook part. An undo can drop a chain, or set the flag, that the entry does not hold;
// the charge models both. A later formula edit can set the flag in the workbook part that an
// earlier entry restores; that entry keeps room for it. The store reserves the larger redo
// charge of an entry that created the shared string table. The charge counts the cells that it
// reads to find a formula and a changed value.
//
// The content, by ECMA-376 Part 1: `x:calcChain` (`CT_CalcChain`, 18.6.2), `x:calcPr`
// (`CT_CalcPr`, 18.2.2), `x:row` (`CT_Row`, 18.3.1.73) and `x:c` (`CT_Cell`, 18.3.1.4).

import { describe, expect, test } from 'bun:test';
import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { readXlsx, type XlsxPackage } from '../package/package.ts';
import type { Element, Node } from '../package/tree.ts';
import { rowChange } from '../store/calc.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { applyOps, type WorkbookOp } from '../store/ops.ts';
import { CHARGE_FACTOR, inverseCharge, sharedStringsGrowth } from '../store/history-charge.ts';
import type { HistoryCharge } from '../store/history-record.ts';
import { workProbeTestRecorder } from '../work-probe.ts';
import { boundOf, history, movesOf, value } from './history-charge-helpers.ts';

const probe = workProbeTestRecorder();

const NS_X = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
/** A calculation chain part that names B1 of the first sheet. */
const CHAIN: NonNullable<FixtureWorkbook['extraParts']>[number] = [
  'xl/calcChain.xml',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml',
  new TextEncoder().encode(`<calcChain xmlns="${NS_X}"><c r="B1" i="1"/></calcChain>`),
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain',
];

function read(book: FixtureWorkbook): XlsxPackage {
  const r = readXlsx(buildXlsx(book));
  if (!r.ok) throw new Error('the workbook did not read');
  return r.pkg;
}

/** S!A1 = 1, S!B1 = A1*2, T!A1 = 3; with `chain`, a calculation chain part. */
const formulaBook = (chain: boolean, calcPr?: string) =>
  read({
    sheets: [
      { name: 'S', rows: row(1, [c('A1', 1), c('B1', 2, { f: 'A1*2' })]) },
      { name: 'T', rows: row(1, [c('A1', 3)]) },
    ],
    ...(chain ? { extraParts: [CHAIN] } : {}),
    ...(calcPr ? { calcPr } : {}),
  });

/** S!A1 = 1, T!A1 = 3: no formula; with `calcPr`, those attributes of `x:calcPr`. */
const plainBook = (calcPr?: string) =>
  read({
    sheets: [
      { name: 'S', rows: row(1, [c('A1', 1)]) },
      { name: 'T', rows: row(1, [c('A1', 3)]) },
    ],
    ...(calcPr ? { calcPr } : {}),
  });

const addN: WorkbookOp = { op: 'addSheet', name: 'N', index: 1 };
const delT: WorkbookOp = { op: 'deleteSheet', sheet: 'T' };
const renameT: WorkbookOp = { op: 'renameSheet', sheet: 'T', name: 'U' };
const formulaC1: WorkbookOp = {
  op: 'setCellValue',
  sheet: 'S',
  ref: 'C1',
  value: { type: 'formula', text: 'A1*2' },
};

function predict(pkg: XlsxPackage, ops: readonly WorkbookOp[]) {
  const r = applyOps(pkg, ops);
  if (!r.ok) throw new Error(`refused: ${r.rejection.code}`);
  return { charge: inverseCharge(r.inverse, r.pkg), after: r.pkg, inverse: r.inverse };
}

/** The bytes of the label and the reference edit of the entry of `ops` on `pkg`. */
function metaOf(pkg: XlsxPackage, ops: readonly WorkbookOp[], charge: HistoryCharge): number {
  const free = new WorkbookDocumentStore(pkg);
  expect(free.transact(ops).ok).toBe(true);
  return history.of(free).bytes - charge.undo;
}

const admits = (h: HistoryCharge) => Math.max(h.undo, h.redo, h.again, h.redoAgain) + h.staleRoom;

describe('the calculation chain that an undo drops', () => {
  const cases: [string, WorkbookOp[]][] = [
    ['add', [addN]],
    ['delete', [delT]],
    ['add and value', [addN, value('B1', 6)]],
    ['delete and value', [delT, value('B1', 6)]],
    ['add and clear', [addN, { op: 'clearValues', sheet: 'S', ref: 'B1' }]],
    ['value and delete', [value('B1', 6), delT]],
    ['text', [value('B1', 'abc')]],
    ['add and text', [addN, value('B1', 'abc')]],
    ['text and add', [value('B1', 'abc'), addN]],
  ];
  for (const chain of [false, true])
    for (const [name, ops] of cases)
      test(`${name}, ${chain ? 'with' : 'with no'} chain: each move holds its charge`, () => {
        const pkg = formulaBook(chain);
        movesOf(pkg, ops);
        const { charge, after, inverse } = predict(pkg, ops);
        expect(charge.undo).toBeLessThanOrEqual(boundOf(inverse, after));
        // The least limit that admits the entry keeps it through each move.
        const store = new WorkbookDocumentStore(pkg, {
          historyByteLimit: admits(charge) + metaOf(pkg, ops, charge) + 1,
        });
        expect(store.transact(ops).ok).toBe(true);
        for (const move of ['undo', 'redo', 'undo', 'redo'] as const) {
          expect(store[move]().ok).toBe(true);
          expect(history.of(store).entries).toBe(1);
        }
      });
});

describe('the stale flag that a later formula edit sets', () => {
  test('an entry that restores an unflagged workbook part keeps room for the flag', () => {
    const { charge } = predict(plainBook(), [addN]);
    // One restore of the workbook part: an `x:calcPr` attribute, its value and its reference.
    expect(charge.staleRoom).toBe(Math.ceil((64 + (32 + 2) + 8) * CHARGE_FACTOR));
    expect(predict(plainBook('calcId="191029" fullCalcOnLoad="1"'), [addN]).charge.staleRoom).toBe(
      0
    );
    expect(predict(plainBook(), [value('A1', 2)]).charge.staleRoom).toBe(0);
  });

  const cases: [string, WorkbookOp[]][] = [
    ['add', [addN]],
    ['rename and text', [renameT, value('B1', 'abc')]],
    ['rename and add', [renameT, addN]],
    ['add and text', [addN, value('B1', 'abc')]],
  ];
  for (const [name, ops] of cases)
    test(`${name}: the room is charged, and the earlier entry keeps its moves`, () => {
      const pkg = plainBook();
      const { charge } = predict(pkg, ops);
      const meta = metaOf(pkg, ops, charge);
      expect(charge.staleRoom).toBeGreaterThan(0);
      const short = new WorkbookDocumentStore(pkg, {
        historyByteLimit: admits(charge) - charge.staleRoom + meta + 1,
      });
      expect(short.transact(ops)).toMatchObject({
        ok: false,
        rejection: { code: 'history-limit' },
      });
      const store = new WorkbookDocumentStore(pkg, {
        historyByteLimit: admits(charge) + meta + 1,
      });
      expect(store.transact(ops).ok).toBe(true);
      expect(store.transact([formulaC1]).ok).toBe(true);
      expect(store.undo().ok).toBe(true);
      expect(store.canUndo).toBe(true);
      // Both stacks share the limit: the formula redo, the farthest, can go first. The earlier
      // entry, which now holds flagged copies of the workbook part, stays.
      for (const move of ['undo', 'redo', 'undo', 'redo'] as const) {
        expect(store[move]().ok).toBe(true);
        expect(move === 'undo' ? store.canRedo : store.canUndo).toBe(true);
      }
    });
});

describe('the redo that the shared string table reserves', () => {
  const cases: [string, WorkbookOp[]][] = [
    ['add', [addN, value('B1', 'abc')]],
    ['rename', [{ op: 'renameSheet', sheet: 'T', name: 'U' }, value('B1', 'abc')]],
  ];
  const append = [value('A1', 'b'.repeat(220))];
  for (const [name, ops] of cases)
    for (const extra of [-1, 1, 200])
      test(`${name}, ${extra} bytes past the reservation: an offered redo is kept`, () => {
        const pkg = formulaBook(false);
        const { charge, after } = predict(pkg, ops);
        const appended = applyOps(after, append);
        if (!appended.ok) throw new Error('the append was refused');
        const reserve =
          Math.max(charge.redo, charge.redoAgain) +
          charge.staleRoom +
          sharedStringsGrowth(after, appended.pkg) +
          metaOf(pkg, ops, charge);
        const store = new WorkbookDocumentStore(pkg, { historyByteLimit: reserve + extra });
        expect(store.transact(ops).ok).toBe(true);
        expect(store.transact(append).ok).toBe(true);
        expect(store.undo().ok).toBe(true);
        // Below the reservation, the append drops the entry when it commits; at it, the entry
        // stays, with each later move.
        expect(store.canUndo).toBe(extra > 0);
        if (!store.canUndo) return;
        for (const move of ['undo', 'redo', 'undo', 'redo'] as const) {
          expect(store[move]().ok).toBe(true);
          expect(move === 'undo' ? store.canRedo : store.canUndo).toBe(true);
        }
        expect(store.undo().ok).toBe(true);
        expect(store.canRedo).toBe(true);
      });

  // After a redo, the entry is reserved again, with the room for a stale flag: an append with a
  // formula sets the flag, and the later redo entry holds the flagged workbook part.
  const flagging: WorkbookOp[] = [
    value('A1', 'b'.repeat(220)),
    { op: 'setCellValue', sheet: 'S', ref: 'C1', value: { type: 'formula', text: 'A1&"x"' } },
  ];
  for (const [name, ops] of cases)
    test(`${name}, then an undo, a redo and an append with a formula: an offered redo is kept`, () => {
      const pkg = plainBook();
      const { charge, after } = predict(pkg, ops);
      const appended = applyOps(after, flagging);
      if (!appended.ok) throw new Error('the append was refused');
      const reserve =
        Math.max(charge.redo, charge.redoAgain) +
        charge.staleRoom +
        sharedStringsGrowth(after, appended.pkg) +
        metaOf(pkg, ops, charge);
      const lost: number[] = [];
      for (let limit = reserve - 300; limit <= reserve + 100; limit += 2) {
        const store = new WorkbookDocumentStore(pkg, { historyByteLimit: limit });
        if (!store.transact(ops).ok) continue;
        expect(store.undo().ok && store.redo().ok).toBe(true);
        expect(store.transact(flagging).ok && store.undo().ok).toBe(true);
        if (!store.canUndo) continue;
        for (const move of ['undo', 'redo', 'undo', 'redo', 'undo'] as const)
          if (!store[move]().ok || !(move === 'undo' ? store.canRedo : store.canUndo)) {
            lost.push(limit);
            break;
          }
      }
      expect(lost).toEqual([]);
    });
});

describe('the work of the chain, stale and formula checks', () => {
  const column = (i: number) =>
    (i >= 26 ? String.fromCharCode(64 + Math.floor(i / 26)) : '') +
    String.fromCharCode(65 + (i % 26));
  /** A sheet S of one row of `width` numbers; with `formula`, the last cell holds a formula. */
  const rowBook = (width: number, formula: boolean, calcPr?: string, first = 0) =>
    read({
      sheets: [
        {
          name: 'S',
          rows: row(
            1,
            Array.from({ length: width }, (_, i) =>
              formula && i === width - 1
                ? c(`${column(i)}1`, 2, { f: 'A1*2' })
                : c(`${column(i)}1`, i === 0 ? first : i)
            )
          ),
        },
      ],
      ...(calcPr ? { calcPr } : {}),
    });
  const rowOf = (pkg: XlsxPackage): Element => {
    const part = pkg.parts.get('/xl/worksheets/sheet1.xml');
    if (part?.kind !== 'xml') throw new Error('no sheet part');
    const data = part.xml.root.children.find(
      (k) => k.type === 'element' && k.local === 'sheetData'
    );
    const first = data?.type === 'element' ? data.children[0] : undefined;
    if (first?.type !== 'element') throw new Error('no row');
    return first;
  };
  /** A copy of `node` whose lists count each item that a read reads into `reads`. */
  const countedCopy = (node: Node, reads: { n: number }): Node => {
    const counted = <T extends object>(items: T): T =>
      new Proxy(items, {
        get(t, k, r) {
          if (typeof k === 'string' && /^\d+$/.test(k)) reads.n += 1;
          return Reflect.get(t, k, r);
        },
      });
    return node.type === 'element'
      ? {
          ...node,
          attrs: counted(node.attrs),
          children: counted(node.children.map((k) => countedCopy(k, reads))),
        }
      : node;
  };
  /** The slots that the charge of `ops` on `pkg` counts, with warm indexes, and the package. */
  function slotsOf(pkg: XlsxPackage, ops: readonly WorkbookOp[]) {
    const r = applyOps(pkg, ops);
    if (!r.ok) throw new Error(`refused: ${r.rejection.code}`);
    inverseCharge(r.inverse, r.pkg);
    probe.reset();
    inverseCharge(r.inverse, r.pkg);
    return { slots: probe.snapshot().historyChargeSlots, after: r.pkg };
  }
  /** The slots that `rowChange` counts for the rows of two packages. */
  const rowChangeSlots = (a: XlsxPackage, b: XlsxPackage) => {
    let slots = 0;
    rowChange(rowOf(a), rowOf(b), (n) => (slots += n));
    return slots;
  };
  const renameS: WorkbookOp = { op: 'renameSheet', sheet: 'S', name: 'X' };

  test('setting the stale flag counts the attributes it reads and copies', () => {
    const work = (attrs: string) => {
      const pkg = formulaBook(false, 'calcId="191029" ' + attrs);
      const name = '/xl/workbook.xml';
      const part = pkg.parts.get(name);
      if (part?.kind !== 'xml') throw new Error('no workbook part');
      const reads = { n: 0 };
      const root = countedCopy(part.xml.root, reads);
      if (root.type !== 'element') throw new Error('no root');
      const parts = new Map(pkg.parts).set(name, { ...part, xml: { ...part.xml, root } });
      const r = applyOps({ parts }, [addN, value('B1', 'abc')]);
      if (!r.ok) throw new Error('refused');
      inverseCharge(r.inverse, r.pkg);
      reads.n = 0;
      probe.reset();
      inverseCharge(r.inverse, r.pkg);
      return { slots: probe.snapshot().historyChargeSlots, reads: reads.n };
    };
    const small = work('');
    const large = work(
      'calcMode="auto" iterate="1" iterateCount="20" iterateDelta="0.05" ' +
        'refMode="A1" calcOnSave="1" concurrentCalc="1" forceFullCalc="0"'
    );
    expect(large.reads).toBeGreaterThan(small.reads);
    expect(large.slots - small.slots).toBeGreaterThanOrEqual(large.reads - small.reads);
  });

  test('the comparison counts both lists of rich text runs', () => {
    // x:r (CT_RElt, ECMA-376 Part 1, 18.4.4). The two rows share no element.
    const runs = Array.from({ length: 40 }, (_, i) => `<r><t>run${i}</t></r>`).join('');
    const rows = row(1, [`<c r="A1" t="inlineStr"><is>${runs}</is></c>`]);
    const source = rowOf(read({ sheets: [{ name: 'S', rows }] }));
    const reads = { n: 0 };
    const a = countedCopy(source, reads);
    const b = countedCopy(source, reads);
    if (a.type !== 'element' || b.type !== 'element') throw new Error('no row');
    let slots = 0;
    reads.n = 0;
    expect(rowChange(a, b, (n) => (slots += n))).toEqual({ value: false, formula: false });
    expect(reads.n).toBeGreaterThan(240);
    expect(slots).toBeGreaterThanOrEqual(reads.n);
  });

  // Rows with no shared node: each cell is compared, and each item read is counted. The slots
  // are also pinned: a count that a nested compare drops is still above the items read.
  const PINNED: Record<string, number> = {
    'false false 8': 104,
    'false true 8': 96,
    'true false 8': 75,
    'true true 8': 100,
    'false false 48': 584,
    'false true 48': 576,
    'true false 48': 395,
    'true true 48': 580,
  };
  for (const formula of [false, true])
    for (const same of [false, true])
      for (const width of [8, 48])
        test(`rowChange, row of ${width}, formula ${formula}, same ${same}: each read counts`, () => {
          const reads = { n: 0 };
          const a = countedCopy(rowOf(rowBook(width, formula, undefined, 1)), reads);
          const b = countedCopy(rowOf(rowBook(width, formula, undefined, same ? 1 : 2)), reads);
          let slots = 0;
          reads.n = 0;
          rowChange(a as Element, b as Element, (n) => (slots += n));
          expect(slots).toBeGreaterThanOrEqual(reads.n);
          expect(slots).toBe(PINNED[`${formula} ${same} ${width}`]!);
        });

  test('the stale check counts the row that it compares', () => {
    // The undo of a clear of the only formula, with a rename, puts the formula back with a value
    // change: in a workbook without the stale flag, the check compares the row; with it, not.
    const width = 48;
    const ops: WorkbookOp[] = [
      { op: 'clearValues', sheet: 'S', ref: `${column(width - 1)}1` },
      renameS,
    ];
    const pkg = rowBook(width, true);
    const unflagged = slotsOf(pkg, ops);
    const flagged = slotsOf(rowBook(width, true, 'calcId="191029" fullCalcOnLoad="1"'), ops);
    expect(unflagged.slots - flagged.slots).toBeGreaterThanOrEqual(
      rowChangeSlots(unflagged.after, pkg)
    );
  });

  test('the chain check counts the row that it compares', () => {
    // An added sheet puts back the relationship parts: the chain check compares the edited row.
    // Its slots grow with the row, as the slots of rowChange do.
    const grow = [8, 48].map((width) => {
      const pkg = rowBook(width, false);
      const alone = slotsOf(pkg, [value('A1', 77)]);
      const both = slotsOf(pkg, [value('A1', 77), addN]);
      return { added: both.slots - alone.slots, row: rowChangeSlots(both.after, pkg) };
    });
    expect(grow[1]!.added - grow[0]!.added).toBeGreaterThanOrEqual(grow[1]!.row - grow[0]!.row);
  });

  for (const width of [8, 24, 48])
    for (const formula of [false, true])
      test(`a rename and an edit of the first or the last value, row of ${width}, formula ${formula}: each read counts`, () => {
        const work = (edited: number) => {
          const reads = { n: 0 };
          const pkg = rowBook(width, formula);
          const name = '/xl/worksheets/sheet1.xml';
          const part = pkg.parts.get(name);
          if (part?.kind !== 'xml') throw new Error('no sheet part');
          const root = countedCopy(part.xml.root, reads);
          if (root.type !== 'element') throw new Error('no root');
          const proxied: XlsxPackage = {
            ...pkg,
            parts: new Map(pkg.parts).set(name, { ...part, xml: { ...part.xml, root } }),
          };
          const r = applyOps(proxied, [value(`${column(edited)}1`, 77), renameS]);
          if (!r.ok) throw new Error('refused');
          inverseCharge(r.inverse, r.pkg);
          reads.n = 0;
          probe.reset();
          inverseCharge(r.inverse, r.pkg);
          return { reads: reads.n, slots: probe.snapshot().historyChargeSlots };
        };
        const first = work(0);
        const last = work(width - (formula ? 2 : 1));
        expect(last.slots - first.slots).toBeGreaterThanOrEqual(last.reads - first.reads);
      });
});
