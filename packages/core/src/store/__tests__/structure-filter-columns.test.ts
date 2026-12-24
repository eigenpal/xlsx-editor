// A balance in a sheet filter (`x:autoFilter`, ECMA-376 Part 1, 18.3.1.2) can take the amounts of the
// records through other columns, in the list or beside it. A new record must not be left out of it.

import { describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { columnLetters } from '../cell-ref.ts';
import { RecordCells, type ListScope, type RecordRead } from '../structure/record-cells.ts';
import { op, storeOf } from './structure-helpers.ts';
import {
  AMOUNTS,
  NEW,
  after,
  book,
  chain,
  ends,
  insert,
  insertAt,
  outcomes,
  starts,
  type Cells,
  valueOf,
} from './structure-filter-helpers.ts';

describe('a balance that takes the amounts through other columns', () => {
  const OUT: Cells = { D2: 1, D3: 2, D4: 4, D5: 8 };
  const each = (col: string, f: (r: number) => string, from = 2): Cells =>
    Object.fromEntries([2, 3, 4, 5].filter((r) => r >= from).map((r) => [`${col}${r}`, f(r)]));
  /** The columns of the net amount, its copy, the opening balance, and the closing balance. */
  const LAYOUTS = ['EFGH', 'FGHI', 'FHJL'];
  /** One or two columns between the amounts and the balance. */
  const helpers = (net: string, copy: string, two: boolean): Cells => ({
    ...each(net, (r) => `C${r}-D${r}`),
    ...(two ? each(copy, (r) => `${net}${r}`) : {}),
  });
  const filters = ['A1:D5', 'A1:E5', 'A1:L5'].map((ref) => `<autoFilter ref="${ref}"/>`);
  const outcomesOf = (cells: Cells, filter: string) =>
    outcomes(() => book({ ...AMOUNTS, ...OUT, ...cells }, {}, { filter }));
  const refused = (cells: Cells, rows = [2, 3, 4, 5]) => {
    for (const filter of filters) {
      const got = outcomesOf(cells, filter);
      for (const at of rows)
        expect([cells, filter, at, got[at - 2]?.split(' ')[0]]).toEqual([
          cells,
          filter,
          at,
          'filter-record-chain',
        ]);
    }
  };

  // One test for each layout, so none of them does many inserts.
  for (const layout of LAYOUTS)
    for (const two of [false, true])
      test(`an opening balance that adds the net amount above it: ${layout}, ${two ? 'two columns' : 'one column'}`, () => {
        const [net, copy, opening, closing] = [...layout] as [string, string, string, string];
        const amount = two ? copy : net;
        for (const $ of ['', '$']) {
          const steps = [
            (r: number) => `${opening}${$}${r - 1}+${amount}${$}${r - 1}`,
            (r: number) => `${opening}${r - 1}+${amount}${$}${r}`,
            (r: number) => `${closing}${$}${r - 1}`,
          ];
          for (const step of steps)
            refused({
              ...helpers(net, copy, two),
              [`${opening}2`]: 0,
              ...each(opening, step, 3),
              ...each(closing, (r) => `${opening}${r}+${amount}${r}`),
            });
        }
      });

  test('a balance that starts at the total and subtracts the net amount', () => {
    for (const [net, copy, opening, closing] of LAYOUTS.map((l) => [...l] as string[]))
      for (const two of [false, true]) {
        const amount = two ? copy : net;
        const total = { [`${closing}2`]: 'SUM(C$1:C$5)' };
        const cells = { ...helpers(net!, copy!, two), ...total };
        refused({ ...cells, ...each(closing!, (r) => `${closing}${r - 1}-${amount}${r}`, 3) });
        refused({
          ...cells,
          ...each(opening!, (r) => `${closing}${r - 1}`, 3),
          ...each(closing!, (r) => `${opening}${r}-${amount}${r}`, 3),
        });
      }
  });

  test('an amount with a `$` row in the record that the balance continues', () => {
    refused({ H2: 'SUM(C$1:C$5)', H3: 'H2-$C$2', H4: 'H3-$C$3', H5: '$H$4-$C$4' });
    refused({ H2: 0, H3: 'H2+$C$2', H4: 'H$3+C$3', H5: '$H4+$C$4' });
  });

  test('a row of text is between two records', () => {
    const cells = { C2: 10, B3: 1, C4: 40, C5: 80, F2: 'C2', F4: 'C4', F5: 'C5' };
    const got = outcomes(() =>
      book({ ...cells, G2: 0, G4: 'G2+F2', G5: 'G4+F4', H2: 'G2+F2', H4: 'G4+F4', H5: 'G5+F5' })
    );
    expect(got.map((o) => o.split(' ')[0])).toEqual(Array(4).fill('filter-record-chain'));
  });

  test('two balances that take turns, at the first record too', () => {
    for (const [a, b] of [
      ['C', 'C'],
      ['C', 'F'],
      ['F', 'F'],
    ])
      for (const by of [-1, 0])
        refused({
          ...helpers('F', 'I', false),
          G2: 'C2',
          H2: 'C2',
          ...each('G', (r) => `H${r - 1}+${a}${r + by}`, 3),
          ...each('H', (r) => `G${r - 1}+${b}${r + by}`, 3),
        });
  });

  test('the change of a net amount skips the new record, as the change of an amount does', () => {
    const change = each('G', (r) => `F${r}-F${r - 1}`, 3);
    refused({ ...helpers('F', 'H', false), ...change }, [3, 4, 5]);
  });

  test('a balance, a summary, a rate and a side list with a net amount take the record', () => {
    const net = helpers('F', 'G', false);
    const safe: Cells[] = [
      { ...net, ...each('G', (r) => `SUM(C$1:C${r})-SUM(D$1:D${r})`), I2: 'G5', I4: 'G5' },
      { ...net, I2: 'SUM(C$1:C$5)', I3: 'SUM(D$1:D$5)', I4: 'I2-I3', I5: 'I4*2' },
      { ...net, I2: 'SUM(C$1:C$5)', I3: 'I2*2', I4: 'I2+I3' },
      { ...net, I2: 3, ...each('G', (r) => `F${r}*$I$2`), ...each('H', (r) => `F${r}+G${r}`) },
      { ...net, I2: 'SUM(C$1:C$5)', ...each('G', (r) => `F${r}/$I$2`) },
      { ...net, K2: 1, ...each('K', (r) => `K${r - 1}+1`, 3), ...each('L', (r) => `K${r}*2`) },
    ];
    for (const cells of safe)
      expect([cells, outcomesOf(cells, filters[0]!)]).toEqual([cells, ['ok', 'ok', 'ok', 'ok']]);
    // The closing balance and its link, and the net of the two totals.
    for (const [cells, ref] of [[safe[0]!, 'I4'] as const, [safe[1]!, 'I4'] as const])
      for (const at of [2, 3, 4, 5]) {
        const make = () => book({ ...AMOUNTS, ...OUT, ...cells }, {}, { filter: filters[0]! });
        const { pkg } = insertAt(make, at);
        expect([ref, at, valueOf(pkg!, 'Bank', `I${after(at, 4)}`)]).toEqual([ref, at, 135 + NEW]);
      }
  });
});

describe('a net amount with an empty column before it, read from outside the records', () => {
  const OUT: Cells = { D2: 1, D3: 2, D4: 4, D5: 8 };
  const rows = [2, 3, 4, 5];
  const each = (col: string, f: (r: number) => string, by = 0): Cells =>
    Object.fromEntries(rows.map((r) => [`${col}${r + by}`, f(r)]));
  const NET: Cells = { ...AMOUNTS, ...OUT, ...each('F', (r) => `C${r}-D${r}`) };
  const ok = ['ok', 'ok', 'ok', 'ok'];
  const all = (code: string) => Array<string>(4).fill(code);
  const codes = (bank: Cells, report: Cells = {}, names?: string) =>
    outcomes(() => book(bank, report, names ? { names } : {})).map((o) => o.split(' ')[0]!);

  test('a balance on another sheet is refused, also with `$` and through more columns', () => {
    const more = { ...NET, K1: 1, ...each('H', (r) => `F${r}*$K$1`), ...each('J', (r) => `H${r}`) };
    for (const f of [
      (r: number) => `B${r - 1}+Bank!F${r}`,
      (r: number) => `B${r - 1}+Bank!$F$${r}`,
      (r: number) => `SUM(B${r - 1},Bank!F${r})`,
      (r: number) => `B${r - 1}+Bank!H${r}`,
      (r: number) => `B${r - 1}+Bank!J${r}`,
    ])
      expect([f(3), codes(more, { B1: 0, ...each('B', f) })]).toEqual([
        f(3),
        all('filter-record-chain'),
      ]);
    const make = () => book(NET, { B1: 0, ...each('B', (r) => `B${r - 1}+Bank!F${r}`) });
    expect(outcomes(make)[2]).toBe(chain('Report!B3'));
  });

  test('a `$` cell of a net amount that touches the filter is an amount too', () => {
    const cells = { ...AMOUNTS, ...OUT, ...each('E', (r) => `C${r}-D${r}`) };
    const report = { B1: 0, ...each('B', (r) => `B${r - 1}+Bank!$E$${r}`) };
    expect(codes(cells, report)).toEqual(all('filter-record-chain'));
  });

  test('the order of the sheets does not matter', () => {
    const report = rows.map((r) => row(r, [c(`B${r}`, 0, { f: `B${r - 1}+Bank!F${r}` })])).join('');
    const bank = rows
      .map((r) => row(r, [c(`C${r}`, r), c(`D${r}`, 1), c(`F${r}`, 0, { f: `C${r}-D${r}` })]))
      .join('');
    const store = storeOf({
      sheets: [
        { name: 'Report', rows: report },
        { name: 'Bank', rows: bank, beforeMerges: '<autoFilter ref="A1:D5"/>' },
      ],
    });
    const r = store.transact([insert(4)]);
    expect(r.ok ? 'ok' : `${r.rejection.code} ${r.rejection.about?.name}`).toBe(chain('Report!B3'));
  });

  test('a balance below the list, down a column or along a row', () => {
    const down = { ...NET, G11: 0, ...each('G', (r) => `G${r + 9}+F${r}`, 10) };
    expect(outcomes(() => book(down))).toEqual([
      chain('Bank!G13'),
      chain('Bank!G13'),
      chain('Bank!G13'),
      chain('Bank!G14'),
    ]);
    const along = { ...NET, H12: 'F2', I12: 'H12+F3', J12: 'I12+F4', K12: 'J12+F5' };
    expect(codes(along)).toEqual(all('filter-record-chain'));
  });

  test('a total follows the rules of a total of the list', () => {
    expect(outcomes(() => book({ ...NET, F7: 'SUM(F2:F5)' }))).toEqual([
      starts('Bank!F7'),
      'ok',
      'ok',
      'ok',
    ]);
    expect(outcomes(() => book({ ...NET, H3: 'SUM(F2:F4)+F5' }))[3]).not.toBe('ok');
    expect(outcomes(() => book(NET, { A1: 'SUM(Bank!F2:F4)' }))[3]).toBe(ends('Report!A1'));
    expect(codes(NET, { A1: 'Bank!F2+Bank!F3+Bank!F4+Bank!F5' })).toEqual(
      all('filter-record-chain')
    );
    const name = '<definedName name="Net">Bank!$F$2:$F$5</definedName>';
    expect(codes(NET, {}, name)).toEqual(['filter-range-start', 'ok', 'ok', 'ok']);
    // From the header row, each position takes the record once its net amount is filled in.
    for (const at of rows) {
      const store = book({ ...NET, F7: 'SUM(F1:F5)' }, { A1: 'SUM(Bank!F1:F5)' });
      const value = { type: 'number', value: NEW } as const;
      const net = { type: 'formula', text: `C${at}-D${at}` } as const;
      const edits = [
        insert(at),
        { op: 'setCellValue', sheet: 'Bank', ref: `C${at}`, value } as const,
        { op: 'setCellValue', sheet: 'Bank', ref: `F${at}`, value: net } as const,
      ];
      expect(store.transact(edits).ok).toBe(true);
      expect(valueOf(store.package, 'Report', 'A1')).toBe(135 + NEW);
      expect(valueOf(store.package, 'Bank', 'F8')).toBe(135 + NEW);
    }
  });

  test('a cumulative column of the net amount, its closing link, and its opening balance', () => {
    const sums = each('G', (r) => `SUM(F$1:F${r})`);
    expect(codes({ ...NET, ...sums, I2: 'G5', I4: 'G5' }, { A1: 'Bank!G5' })).toEqual(ok);
    const newest = each('G', (r) => `SUM(F${r}:F$5)`);
    expect(codes({ ...NET, ...newest })).toEqual(ok);
    const opening = { I3: 'G2', I4: 'G3', I5: 'G4' };
    expect(codes({ ...NET, ...sums, ...opening }).slice(1)).toEqual(
      all('filter-record-chain').slice(1)
    );
  });

  test('a row between the list and what continues it', () => {
    const below = (cells: Cells) => {
      const r = book({ ...NET, ...cells }).transact([insert(6)]);
      return r.ok ? 'ok' : `${r.rejection.code} ${r.rejection.about?.name}`;
    };
    expect(below({ F6: 'SUM(F2:F5)' })).toBe(ends('Bank!F6'));
    const sums = each('G', (r) => `SUM(F$1:F${r})`);
    expect(below({ ...sums, C6: 1, F6: 'C6-D6', G6: 'G5+F6' })).toBe(chain('Bank!G6'));
    expect(below({ F7: 'SUM(F2:F6)' })).toBe('ok');
  });

  test('one record, a rate, a typed amount and a side list keep the general rule', () => {
    for (const f of ['Bank!F3', 'Bank!$F$3*2', 'SUM(Bank!F:F)', 'SUM(Bank!F3:G3)'])
      expect([f, codes(NET, { A1: f })]).toEqual([f, ok]);
    const rates = { ...NET, H2: 2, H3: 3 };
    expect(codes(rates, { A2: 'A9*Bank!$H$2', A3: 'A9*Bank!$H$3' })).toEqual(ok);
    const typed = { ...AMOUNTS, F2: 1, F3: 2, F4: 4, F5: 8 };
    expect(codes(typed, { B1: 0, ...each('B', (r) => `B${r - 1}+Bank!F${r}`) })).toEqual(ok);
  });

  test('a delete of a record whose net amount a balance reads is refused', () => {
    const remove = (bank: Cells, report: Cells, at = 3) => {
      const store = book(bank, report);
      const before = store.package;
      const r = store.transact([op('deleteRows', 'Bank', at)]);
      if (!r.ok) expect([store.package === before, store.canUndo]).toEqual([true, false]);
      return r.ok ? 'ok' : `${r.rejection.code} ${r.rejection.about?.name}`;
    };
    const used = (name: string) => `filter-record-used ${name}`;
    const report = { B1: 0, ...each('B', (r) => `B${r - 1}+Bank!F${r}`) };
    expect(rows.map((at) => remove(NET, report, at))).toEqual(
      rows.map((at) => used(`Report!B${at}`))
    );
    expect(remove({ ...NET, G11: 0, ...each('G', (r) => `G${r + 9}+F${r}`, 10) }, {})).toBe(
      used('Bank!G13')
    );
    expect(remove({ ...NET, G2: 0, G3: 'G2+F2', G4: 'G3+F3', G5: 'G4+F4' }, {})).toBe(
      used('Bank!G4')
    );
    // The net amount as a shared formula, whose text is in another record.
    const shared = {
      ...AMOUNTS,
      ...OUT,
      F2: '<f t="shared" si="0" ref="F2:F5">C2-D2</f>',
      ...Object.fromEntries([3, 4, 5].map((r) => [`F${r}`, '<f t="shared" si="0"/>'])),
    };
    expect(remove(shared, report)).toBe(used('Report!B3'));
    // A total loses only the record, and a rate goes with its row as the general rule says.
    expect(remove(NET, { A1: 'SUM(Bank!F2:F5)' })).toBe('ok');
    expect(remove({ ...NET, H3: 2 }, { A1: 'A9*Bank!$H$3' })).toBe('ok');
    expect(remove({ ...NET, H3: 'SUM(C$1:C$5)' }, { A1: 'Bank!H3' })).toBe('ok');
  });
});

describe('a delete of a record whose cumulative balance another cell reads', () => {
  const rows = [2, 3, 4, 5];
  const DATA: Cells = { ...AMOUNTS, D2: 1, D3: 2, D4: 4, D5: 8 };
  const each = (col: string, f: (r: number) => string): Cells =>
    Object.fromEntries(rows.map((r) => [`${col}${r}`, f(r)]));
  const remove = (bank: Cells, at: number, report: Cells = {}, names?: string) => {
    const store = book({ ...DATA, ...bank }, report, { names });
    const before = store.package;
    const r = store.transact([op('deleteRows', 'Bank', at)]);
    if (!r.ok) expect([store.package === before, store.canUndo]).toEqual([true, false]);
    return r.ok ? 'ok' : `${r.rejection.code} ${r.rejection.about?.name}`;
  };
  const used = (name: string) => `filter-record-used ${name}`;
  /** The delete of row `at` with each kind of link to the cell of column `col` in that row. */
  const links = (bank: Cells, at: number, col = 'F') => [
    remove(bank, at, { A1: `Bank!${col}${at}` }),
    remove({ ...bank, J7: `${col}${at}` }, at),
    remove(bank, at, {}, `<definedName name="Closing">Bank!$${col}$${at}</definedName>`),
  ];
  const refused = [used('Report!A1'), used('Bank!J7'), used('Closing')];
  const accepted = ['ok', 'ok', 'ok'];

  test('the last payment, with an empty column before a sum from the header row', () => {
    const balance = each('F', (r) => `SUM(C$1:C${r})-SUM(D$1:D${r})`);
    expect(links(balance, 5)).toEqual(refused);
    // A link to another record moves with its cell.
    expect(remove(balance, 4, { A1: 'Bank!F5' })).toBe('ok');
    expect(remove(balance, 5)).toBe('ok');
  });

  test('each way to write the range, in both directions', () => {
    for (const range of [
      (r: number) => `C$1:C${r}`,
      (r: number) => `C$2:C${r}`,
      (r: number) => `$C$1:$C$${r}`,
      (r: number) => `C1:C${r}`,
      (r: number) => `C${r}:C$1`,
      (r: number) => `C${r}:C$5`,
      (r: number) => `$C$${r}:$C$5`,
      (r: number) => `C${r}:C5`,
      (r: number) => `C$1:D${r}`,
    ])
      for (const at of rows)
        expect([
          range(at),
          at,
          links(
            each('F', (r) => `SUM(${range(r)})`),
            at
          ),
        ]).toEqual([range(at), at, refused]);
  });

  test('through another column, and as a shared formula', () => {
    const balance = each('F', (r) => `SUM(C$1:C${r})`);
    expect(links({ ...balance, ...each('G', (r) => `F${r}*2`) }, 5, 'G')).toEqual(refused);
    const net = each('F', (r) => `C${r}-D${r}`);
    expect(links({ ...net, ...each('G', (r) => `SUM(F$1:F${r})`) }, 5, 'G')).toEqual(refused);
    const shared = {
      F2: '<f t="shared" si="0" ref="F2:F5">SUM(C$1:C2)</f>',
      ...Object.fromEntries([3, 4, 5].map((r) => [`F${r}`, '<f t="shared" si="0"/>'])),
    };
    expect(links(shared, 5)).toEqual(refused);
  });

  test('a total beside the list goes with its row, in any row of the records', () => {
    for (const total of ['SUM(C$1:C$5)', 'SUM($C$2:$C$5)', 'SUM(C2:C5)'])
      for (const at of rows) {
        expect([total, at, links({ [`H${at}`]: total }, at, 'H')]).toEqual([total, at, accepted]);
        // The total of another column in the next row does not make it cumulative.
        const next = at === 5 ? 4 : at + 1;
        const box = { [`H${at}`]: total, [`H${next}`]: total.replaceAll('C', 'D') };
        expect([box, links(box, at, 'H')]).toEqual([box, accepted]);
      }
    expect(links({ H2: 'SUM(C$2:C5)', H5: 'SUM(C2:C$5)' }, 2, 'H')).toEqual(accepted);
    expect(links({ H2: 'SUM(C$2:C5)', H5: 'SUM(C2:C$5)' }, 5, 'H')).toEqual(accepted);
  });
});

describe('long and linked lists', () => {
  // One step for each month of each total would be more than the limit of 1,000,000.
  const RECORDS = 11_000;
  /** Months in C to N, with eight row totals after them. Column 0 is A. */
  const list = (at: number): ListScope => ({
    left: 0,
    right: 21,
    top: 1,
    bottom: RECORDS,
    filterLeft: 0,
    filterRight: 21,
    records: RECORDS,
    before: at - 1,
    after: at,
    second: at + 1,
    edges: new Map(Array.from({ length: 22 }, (_, col) => [col, { above: at - 1, below: at }])),
    data: new Map(),
  });
  const cellsOf = (row: number, left: number, right = left): RecordRead => ({
    top: row,
    bottom: row,
    left,
    right,
    relative: true,
  });
  const fill = (
    cells: RecordCells,
    formulas: (row: number) => readonly [number, RecordRead[]][]
  ) => {
    for (let row = 1; row <= RECORDS; row += 1)
      for (const [col, reads] of formulas(row))
        cells.add({ row, col }, reads, cells.fixedValues(reads, { row, col }));
  };

  const totals = (row: number) =>
    [14, 15, 16, 17, 18, 19, 20, 21].map((col): [number, RecordRead[]] => [
      col,
      [cellsOf(row, 2, 13)],
    ]);

  test('row totals of typed months cost no steps from record to record', () => {
    const cells = new RecordCells(1000, list(1000));
    fill(cells, totals);
    expect([cells.bothSides(), cells.full]).toEqual([undefined, false]);
  });

  test('row totals of computed months do not either', () => {
    const cells = new RecordCells(1000, list(1000));
    const months = Array.from({ length: 12 }, (_, k) => k + 2);
    fill(cells, (row) => [
      ...months.map((col): [number, RecordRead[]] => [col, [cellsOf(row, 0)]]),
      ...totals(row),
    ]);
    expect([cells.bothSides(), cells.full]).toEqual([undefined, false]);
  });

  test('a balance among the row totals of a long list is found', () => {
    const cells = new RecordCells(1000, list(1000));
    fill(cells, (row) => [
      [14, [cellsOf(row, 2, 13)]],
      [15, row === 1 ? [cellsOf(row, 14)] : [cellsOf(row - 1, 15), cellsOf(row, 14)]],
    ]);
    const found = cells.bothSides();
    expect([found?.col, found?.row, cells.full]).toEqual([15, 1000, false]);
  });

  test('more links than the store follows are refused for that reason, and name the filter', () => {
    // Each cell reads its own span of the row above it, and each span holds formulas.
    const wide = 160;
    const col = (k: number) => columnLetters(k + 27);
    const text = (r: number) =>
      row(
        r,
        Array.from({ length: wide }, (_, k) =>
          c(`${col(k)}${r}`, 0, { f: `SUM(${col(0)}${r - 1}:${col(k)}${r - 1})` })
        )
      );
    const last = 90;
    const rows = Array.from({ length: last - 1 }, (_, k) => text(k + 2)).join('');
    const store = storeOf({
      sheets: [{ name: 'Bank', rows, beforeMerges: `<autoFilter ref="A1:D${last}"/>` }],
    });
    const before = store.package;
    const r = store.transact([insert(40)]);
    expect(r.ok ? 'ok' : [r.rejection.code, r.rejection.about]).toEqual([
      'structure-blocked',
      { kind: 'filter', name: 'Bank' },
    ]);
    expect(store.package).toBe(before);
  });

  test('a check that another sheet starts names the sheet of the filter', () => {
    // Each record has a net amount in F, and each later column reads the column before it.
    const wide = 150;
    const last = 100;
    const rows = Array.from({ length: last - 1 }, (_, k) => {
      const r = k + 2;
      const linked = Array.from({ length: wide }, (_, i) =>
        c(`${columnLetters(i + 6)}${r}`, 0, {
          f: i === 0 ? `C${r}-D${r}` : `${columnLetters(i + 5)}${r}*2`,
        })
      );
      return row(r, [c(`C${r}`, 10), c(`D${r}`, 1), ...linked]);
    }).join('');
    const store = storeOf({
      sheets: [
        { name: 'Bank', rows, beforeMerges: `<autoFilter ref="A1:D${last}"/>` },
        { name: 'Report', rows: row(1, [c('A1', 0, { f: `SUM(Bank!F1:F${last})` })]) },
      ],
    });
    const before = store.package;
    const r = store.transact([insert(40)]);
    expect(r.ok ? 'ok' : r.rejection).toMatchObject({
      code: 'structure-blocked',
      subject: 'Bank',
      detail: expect.stringMatching(/^Bank: /),
      causeUnreadable: true,
      about: { kind: 'filter', name: 'Bank' },
    });
    expect(store.package).toBe(before);
  });
});
