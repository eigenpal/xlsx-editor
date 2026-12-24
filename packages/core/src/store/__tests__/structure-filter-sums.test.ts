// A total beside a list with a sheet filter (`x:autoFilter`, ECMA-376 Part 1, 18.3.1.2) that adds one
// cell for each record. Its text (`CT_CellFormula`, 18.3.1.40) names each cell, so a new record at an
// end of the list would be missing with no error value. The store must refuse that insert, and take
// each formula that keeps the right records (`structure/record-sums.ts`).

import { describe, expect, test } from 'bun:test';
import { readXlsx } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { RecordCells, type RecordRead } from '../structure/record-cells.ts';
import { sumAtEnd } from '../structure/record-sums.ts';
import {
  AMOUNTS,
  NEW,
  after,
  book,
  chain,
  clearNamed,
  insert,
  insertAt,
  outcomes,
  valueOf,
  type Cells,
} from './structure-filter-helpers.ts';

const ROWS = [2, 3, 4, 5];
const OK = ['ok', 'ok', 'ok', 'ok'];
const each = (col: string, f: (r: number) => string, rows = ROWS): Cells =>
  Object.fromEntries(rows.map((r) => [`${col}${r}`, f(r)]));
const sum = (col: string, from: number, to: number) =>
  Array.from({ length: to - from + 1 }, (_, k) => `${col}${from + k}`).join('+');
const formula = (ref: string, text: string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Bank',
  ref,
  value: { type: 'formula', text },
});
const pay = (at: number): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Bank',
  ref: `C${at}`,
  value: { type: 'number', value: NEW },
});

/** The amounts in C, the amounts out in B, the balance in D, and the net amounts in F. E is empty. */
const NET: Cells = {
  ...AMOUNTS,
  ...each('D', (r) => `SUM(C$1:C${r})-SUM(B$1:B${r})`),
  ...each('F', (r) => `C${r}-B${r}`),
};
const TOTAL = sum('F', 2, 5);

describe('a total of single net amounts beside the list', () => {
  test('refuses a new first record before it changes the workbook', () => {
    const store = book({ ...NET, H3: TOTAL, H4: 'H3*2' });
    const before = store.package;
    const bytes = saveXlsx(before);
    for (const ops of [[insert(2)], [insert(2), pay(2)], [pay(5), insert(2)]]) {
      const r = store.transact(ops);
      expect(r.ok ? 'ok' : [r.rejection.code, r.rejection.about?.name]).toEqual([
        'filter-record-chain',
        'Bank!H3',
      ]);
      expect([store.package === before, store.canUndo, store.canRedo]).toEqual([
        true,
        false,
        false,
      ]);
    }
    expect(saveXlsx(store.package)).toEqual(bytes);
    expect(['H3', 'D5'].map((ref) => valueOf(store.package, 'Bank', ref))).toEqual([150, 150]);
  });

  test('refuses each record in each row beside the list and in each way to write it', () => {
    const forms = [
      TOTAL,
      'F5+F4+F3+F2',
      'SUM(F2,F3,F4,F5)',
      '$F$2+$F$3+$F$4+$F$5',
      'F$2+F3+F$4+F5',
      'F2*2+F3*2+F4*2+F5*2',
      '$F$2*2+$F$3*2+$F$4*2+$F$5*2',
      'Bank!F2+Bank!F3+Bank!F4+Bank!F5',
    ];
    for (const f of forms)
      for (const host of ['H2', 'H3', 'H5', 'J4'])
        expect([f, ...outcomes(() => book({ ...NET, [host]: f }))]).toEqual([
          f,
          ...ROWS.map(() => chain(`Bank!${host}`)),
        ]);
    // A range takes a record between its ends, but not one above the single cell.
    for (const f of ['F2+SUM(F3:F5)', 'SUM(F3:F5)+F2', 'F2+F3+SUM(F4:F5)'])
      expect([f, outcomes(() => book({ ...NET, H3: f }))[0]]).toEqual([f, chain('Bank!H3')]);
  });

  test('refuses through a copy of the net amounts, and for a share of the total', () => {
    const copy = each('H', (r) => `F${r}`);
    expect(outcomes(() => book({ ...NET, ...copy, J3: sum('H', 2, 5) }))).toEqual(
      ROWS.map(() => chain('Bank!J3'))
    );
    const share = each('H', (r) => `F${r}/(F$2+F$3+F$4+F$5)`);
    expect(outcomes(() => book({ ...NET, ...share }))).toEqual(ROWS.map(() => chain('Bank!H2')));
  });

  test('refuses a total that is copied down, which is no balance of each record', () => {
    for (const H3 of [sum('F', 3, 6), TOTAL])
      for (const ref of ['A1:D5', 'A1:D8']) {
        const filter = `<autoFilter ref="${ref}"/>`;
        const make = () => book({ ...NET, H2: TOTAL, H3 }, {}, { filter });
        expect([H3, ref, outcomes(make)[0]]).toEqual([H3, ref, chain('Bank!H2')]);
      }
  });

  test('refuses a record directly below the last amount when the filter has empty rows', () => {
    const filter = '<autoFilter ref="A1:D8"/>';
    const net = { ...AMOUNTS, ...each('F', (r) => `C${r}-B${r}`) };
    for (const f of [TOTAL, '$F$2*2+$F$3*2+$F$4*2+$F$5*2', 'F5+SUM(F2:F4)']) {
      const make = () => book({ ...net, H3: f }, {}, { filter });
      const { refused } = insertAt(make, 6);
      expect([f, refused?.code, refused?.about?.name]).toEqual([
        f,
        'filter-record-chain',
        'Bank!H3',
      ]);
      // The rows further down are not next to the records, as for a total of the list.
      expect([7, 8].map((at) => insertAt(make, at).refused)).toEqual([undefined, undefined]);
    }
  });

  test('the step of the message gives a total with the new record, also after a reopen', () => {
    for (const at of ROWS) {
      const store = book({ ...NET, H3: TOTAL });
      expect(clearNamed(store, at)).toEqual(['Bank!H3']);
      const host = `H${after(at, 3)}`;
      const ops = [
        pay(at),
        formula(`F${at}`, `C${at}-B${at}`),
        formula(`D${at}`, `SUM(C$1:C${at})-SUM(B$1:B${at})`),
        formula(host, sum('F', 2, 6)),
      ];
      expect(store.transact(ops).ok).toBe(true);
      const read = readXlsx(saveXlsx(store.package));
      if (!read.ok) throw new Error(JSON.stringify(read.error));
      expect([at, ...[host, 'D6'].map((ref) => valueOf(read.pkg, 'Bank', ref))]).toEqual([
        at,
        150 + NEW,
        150 + NEW,
      ]);
      for (let k = 0; k < 3; k += 1) store.undo();
      expect([at, valueOf(store.package, 'Bank', 'H3')]).toEqual([at, 150]);
    }
  });
});

describe('forms beside the list that take a new first record', () => {
  /** Each older record keeps the value of its formula in H, and its balance follows the record. */
  const keeps = (cells: Cells, filter = 'A1:D5') => {
    const make = () => book(cells, {}, { filter: `<autoFilter ref="${filter}"/>` });
    const { refused, pkg } = insertAt(make, 2);
    expect([cells, refused]).toEqual([cells, undefined]);
    const old = make().package;
    for (const ref of Object.keys(cells).filter((ref) => ref.startsWith('H'))) {
      const moved = `H${after(2, Number(ref.slice(1)))}`;
      expect([cells, ref, valueOf(pkg!, 'Bank', moved)]).toEqual([
        cells,
        ref,
        valueOf(old, 'Bank', ref),
      ]);
    }
  };

  test('a sum or a comparison of neighbor records that each record repeats', () => {
    keeps({ ...NET, ...each('H', (r) => `F${r - 1}+F${r}`, [3, 4, 5]) });
    keeps({ ...NET, ...each('H', (r) => sum('F', r - 2, r), [4, 5]) });
    keeps({ ...NET, ...each('H', (r) => `F${r}+F${r + 1}`, [2, 3, 4]) });
    keeps({ ...NET, ...each('H', (r) => `F${r}-F${r - 1}`, [3, 4, 5]) });
  });

  test('a balance with the newest record first', () => {
    const forms = [
      (r: number) => `F${r}+SUM(F${r + 1}:F$6)`,
      (r: number) => sum('F', r, 5),
      (r: number) => (r === 5 ? 'F5' : `H${r + 1}+F${r}`),
      (r: number) => `SUM(F${r}:F$5)`,
    ];
    for (const f of forms) keeps({ ...NET, ...each('H', f) });
    // An empty row between two records is no end of the balance.
    const rows = [2, 4, 5];
    const gap = { C2: 10, C4: 40, C5: 80, ...each('F', (r) => `C${r}`, rows) };
    keeps({ ...gap, ...each('H', forms[0]!, rows) }, 'A1:D6');
  });

  test('a typed rate and a typed fee', () => {
    const rates: Cells = { ...NET, N2: 2, N3: 5 };
    for (const f of [(r: number) => `F${r}*$N$2+$N$3`, (r: number) => `F${r}-$N$2-$N$3`])
      expect(outcomes(() => book({ ...rates, ...each('H', f) }))).toEqual(OK);
  });

  test('a total of ranges, and an opening balance that links to the balance of the list', () => {
    expect(outcomes(() => book({ ...NET, H2: 'SUM(F$1:F$5)', H3: 'H2*2' }))).toEqual(OK);
    // `Report!A4` opens record 4 with the balance of record 3, which takes a new first record.
    const { pkg, refused } = insertAt(() => book(NET, { A4: 'Bank!D3' }), 2);
    expect(refused).toBeUndefined();
    expect(valueOf(pkg!, 'Report', 'A4')).toBe(NEW + 30);
  });
});

describe('the work of the check', () => {
  const AT = 1;
  const cell = (row: number, col: number): RecordRead => ({
    top: row,
    bottom: row,
    left: col,
    right: col,
    relative: true,
  });
  /** `records` records with an amount in column 2, a net amount in 5, and the formulas `more`. */
  const list = (records: number, more: (row: number) => readonly [number, RecordRead[]][]) => {
    const cells = new RecordCells(AT, {
      left: 0,
      right: 3,
      filterLeft: 0,
      filterRight: 3,
      top: 1,
      bottom: records,
      after: 1,
      second: 2,
      edges: new Map([[2, { below: 1 }]]),
      data: new Map([2, 5, 7].map((col) => [col, { below: 1 }])),
      records,
    });
    for (let row = 1; row <= records; row += 1)
      for (const [col, reads] of [[5, [cell(row, 2)]] as const, ...more(row)])
        cells.add({ row, col }, reads, new Set());
    return cells;
  };

  test('formulas that read only their own record cost no steps from record to record', () => {
    const cells = list(200_000, (row) => [[7, [cell(row, 5)]]]);
    expect([sumAtEnd(cells, AT), cells.full]).toEqual([undefined, false]);
  });

  test('a total in a long list is found', () => {
    const all = Array.from({ length: 2000 }, (_, k) => cell(k + 1, 5));
    const cells = list(2000, (row) => (row === 900 ? [[7, all]] : []));
    const found = sumAtEnd(cells, AT);
    expect([found?.row, found?.col, cells.full]).toEqual([900, 7, false]);
  });

  test('more reads than the store follows end the check', () => {
    // Each formula names the first record in 700 columns, and each column is one more check.
    const wide = Array.from({ length: 700 }, (_, k) => cell(1, 10 + k));
    const cells = new RecordCells(AT, {
      ...list(1, () => []).area.scope,
      bottom: 50,
      data: new Map(wide.map((r) => [r.left, { below: 1 }])),
    });
    for (const r of wide) cells.add({ row: 1, col: r.left }, [cell(1, 2)], new Set());
    for (let row = 1; row <= 50; row += 1) cells.add({ row, col: 5 }, wide, new Set());
    expect([sumAtEnd(cells, AT), cells.full]).toEqual([undefined, true]);
  });
});
