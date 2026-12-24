// A record beside whose amounts one is still missing: column F holds the net amount of each record,
// and the cell of one record is empty or holds a typed value. A total that names this cell takes the
// record. So a new record next to it must reach the total, or the store must refuse the insert
// (`structure/amount-places.ts`). `x:autoFilter` is in ECMA-376 Part 1, 18.3.1.2, `x:f`
// (`CT_CellFormula`) in 18.3.1.40, and the A1 cell references in 18.17.2.3.1. The standard gives no
// rule for this insert.

import { describe, expect, test } from 'bun:test';
import { saveXlsx } from '../package-write/save.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { placesOf } from '../structure/amount-places.ts';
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
  starts,
  valueOf,
  type Cells,
} from './structure-filter-helpers.ts';

const ROWS = [2, 3, 4, 5];
const each = (col: string, f: (r: number) => string, rows = ROWS): Cells =>
  Object.fromEntries(rows.map((r) => [`${col}${r}`, f(r)]));

/** How the cell of a record in F can miss its formula. */
type Missing = 'no amount' | 'no net amount' | 'a typed net amount';
const MISSING: readonly Missing[] = ['no amount', 'no net amount', 'a typed net amount'];

/** The amounts in C, the balance in D and the net amounts in F, without the ones of `rows`. */
function net(rows: readonly number[], missing: Missing = 'no amount'): Cells {
  const cells: Record<string, number | string> = { ...each('D', (r) => `SUM(C$1:C${r})`) };
  for (const r of ROWS) {
    const off = rows.includes(r);
    if (!off || missing !== 'no amount') cells[`C${r}`] = AMOUNTS[`C${r}`]!;
    if (!off) cells[`F${r}`] = `C${r}-B${r}`;
    else if (missing === 'a typed net amount') cells[`F${r}`] = 7;
  }
  return cells;
}

const LONG = { filter: '<autoFilter ref="A1:D8"/>' };
type Options = Parameters<typeof book>[2];
/** The outcome of an insert at `at`. A refusal writes nothing (`insertAt`). */
function at(row: number, bank: Cells, report: Cells = {}, o: Options = {}): string {
  const { refused } = insertAt(() => book(bank, report, o), row);
  return refused ? `${refused.code} ${refused.about?.name}` : 'ok';
}

describe('a total that names the cell of a missing first amount', () => {
  test('refuses the new record, keeps the workbook, and gives the right total after the steps', () => {
    for (const total of ['F2+SUM(F3:F5)', 'F2+F3+F4+F5']) {
      const store = book({ ...net([2]), H3: total });
      const before = store.package;
      const bytes = saveXlsx(before);
      expect(valueOf(before, 'Bank', 'H3')).toBe(140);
      const refused = store.transact([insert(2)]);
      expect(refused.ok ? 'ok' : refused.rejection.about?.name).toBe('Bank!H3');
      expect([store.package === before, store.canUndo]).toEqual([true, false]);
      expect(saveXlsx(store.package)).toEqual(bytes);
      expect(clearNamed(store, 2)).toEqual(['Bank!H3']);
      const set = (ref: string, value: WorkbookOp & { op: 'setCellValue' }) => ({ ...value, ref });
      const cell = { op: 'setCellValue', sheet: 'Bank', ref: 'C2' } as const;
      const ops = [
        set('C2', { ...cell, value: { type: 'number', value: NEW } }),
        set('F2', { ...cell, value: { type: 'formula', text: 'C2-B2' } }),
        set('H4', { ...cell, value: { type: 'formula', text: 'F2+SUM(F3:F6)' } }),
      ];
      expect(store.transact(ops).ok).toBe(true);
      expect(valueOf(store.package, 'Bank', 'H4')).toBe(140 + NEW);
    }
  });

  test('refuses each way to write it, in each place', () => {
    const forms = [
      'F2+SUM(F3:F5)',
      'SUM(F2,F3:F5)',
      'F2+F3+F4+F5',
      '$F$2+SUM($F$3:$F$5)',
      '$F$2+$F$3+$F$4+$F$5',
      'F2*2+F3*2+F4*2+F5*2',
      '$F$2*2+$F$3*2+$F$4*2+$F$5*2',
    ];
    for (const missing of MISSING)
      for (const f of forms) {
        const cells = net([2], missing);
        for (const host of ['H2', 'H3', 'J5', 'H9'])
          expect([missing, f, at(2, { ...cells, [host]: f })]).toEqual([
            missing,
            f,
            chain(`Bank!${host}`),
          ]);
        const linked = f.replace(/\$?F\$?\d/g, (ref) => `Bank!${ref}`).replace(/:Bank!/g, ':');
        expect([missing, linked, at(2, cells, { B2: linked })]).toEqual([
          missing,
          linked,
          chain('Report!B2'),
        ]);
        const names = `<definedName name="Net">${linked}</definedName>`;
        expect([missing, linked, at(2, cells, {}, { names })]).toEqual([
          missing,
          linked,
          chain('Net'),
        ]);
      }
  });

  test('refuses a range that holds only missing amounts', () => {
    for (const missing of MISSING) {
      const cells = net([2, 3], missing);
      expect(at(2, { ...cells, H3: 'SUM(F2:F3)+F4+F5' })).toBe(starts('Bank!H3'));
      expect(at(2, { ...cells, H9: 'SUM(F2:F3)+SUM(F4:F5)' })).toBe(starts('Bank!H9'));
    }
  });

  test('refuses when each amount uses a table of rates beside the list', () => {
    const rates = { N2: 1, N3: 2, N4: 3, N5: 4 };
    for (const missing of MISSING) {
      const taxed = each('F', (r) => `C${r}*SUM($N$2:$N$5)`, [3, 4, 5]);
      const cells = { ...net([2], missing), ...taxed, ...rates };
      expect(at(2, { ...cells, H3: 'F2+SUM(F3:F5)' })).toBe(chain('Bank!H3'));
    }
  });

  test('refuses above each of two missing amounts', () => {
    for (const missing of MISSING)
      for (const row of [2, 3])
        expect([missing, row, at(row, { ...net([2, 3], missing), H3: 'F2+F3+F4+F5' })]).toEqual([
          missing,
          row,
          chain('Bank!H3'),
        ]);
  });
});

describe('a missing amount inside the list or at its end', () => {
  test('refuses a total next to a missing inner amount', () => {
    for (const missing of MISSING)
      for (const inner of [3, 4])
        for (const row of ROWS) {
          const cells = net([inner], missing);
          const what = [missing, inner, row];
          expect([...what, at(row, { ...cells, H3: 'F2+F3+F4+F5' })]).toEqual([
            ...what,
            chain('Bank!H3'),
          ]);
          const report = { B2: 'Bank!F2+Bank!F3+Bank!F4+Bank!F5' };
          expect([...what, at(row, cells, report)]).toEqual([...what, chain('Report!B2')]);
        }
  });

  test('refuses a row below a missing last amount', () => {
    for (const missing of MISSING) {
      const cells = net([5], missing);
      expect(at(6, { ...cells, H9: 'SUM(F2:F4)+F5' })).toBe(chain('Bank!H9'));
      // The filter can have empty rows. The new row goes directly below the named one.
      expect(at(7, { ...net([]), H3: 'SUM(F2:F5)+F6' }, {}, LONG)).toBe(chain('Bank!H3'));
      // A total in the rows of the records stays at its place, as with all amounts.
      expect(at(6, { ...cells, H3: 'SUM(F2:F4)+F5' })).toBe('ok');
      expect(at(6, { ...cells, H3: 'SUM(F2:F4)+F5', H9: 'H3*2' })).toBe('ok');
    }
  });

  test('refuses a running balance across a missing amount', () => {
    for (const missing of MISSING)
      for (const inner of ROWS) {
        const cells = net([inner], missing);
        const beside = { G2: 'F2', ...each('G', (r) => `G${r - 1}+F${r}`, [3, 4, 5]) };
        const report = { B2: 'Bank!F2', ...each('B', (r) => `B${r - 1}+Bank!F${r}`, [3, 4, 5]) };
        for (const row of ROWS) {
          const what = [missing, inner, row];
          const own = at(row, { ...cells, ...beside });
          expect([...what, own]).toEqual([...what, chain(`Bank!G${Math.max(row, 3)}`)]);
          expect([...what, at(row, cells, report)[0]]).toEqual([...what, 'f']);
        }
      }
  });

  test('a lower total keeps its refusal for a row below the list', () => {
    expect(at(6, { ...net([3]), H2: 'F2+F3+F4+F5', J9: 'H2*2' })).toBe(chain('Bank!J9'));
  });
});

describe('a total in several cells', () => {
  test('refuses when one part names the missing amount and another one takes the others', () => {
    for (const missing of MISSING)
      for (const rest of ['SUM(F3:F5)', 'F3+F4+F5'])
        for (const first of ['F2', '$F$2', 'F2*2']) {
          const cells = net([2], missing);
          const what = [missing, rest, first];
          expect([...what, at(2, { ...cells, H2: first, H4: rest, H3: 'H2+H4' })]).toEqual([
            ...what,
            chain('Bank!H3'),
          ]);
          expect([...what, at(2, { ...cells, H8: first, J8: rest, H9: 'H8+J8' })]).toEqual([
            ...what,
            chain('Bank!H9'),
          ]);
          const parts = { ...cells, H2: first, H4: rest };
          expect([...what, at(2, parts, { B2: 'Bank!H2+Bank!H4' })]).toEqual([
            ...what,
            chain('Report!B2'),
          ]);
        }
  });

  test('refuses the same parts of an amount in the list', () => {
    const cells = { ...net([2]), H2: 'C2', H4: 'SUM(C3:C5)', H3: 'H2+H4' };
    expect(at(2, cells)).toBe(chain('Bank!H3'));
  });

  test('refuses copies of the amounts, beside the list and on another sheet', () => {
    for (const missing of MISSING) {
      const cells = { ...net([2], missing), ...each('H', (r) => `F${r}`) };
      for (const f of ['H2+SUM(H3:H5)', 'H2+H3+H4+H5'])
        expect([missing, f, at(2, { ...cells, J3: f })]).toEqual([missing, f, chain('Bank!J3')]);
      const report = { ...each('A', (r) => `Bank!F${r}`), A7: 'SUM(A2:A5)' };
      expect([missing, at(2, net([2], missing), report)]).toEqual([missing, chain('Report!A3')]);
      expect([missing, at(3, net([3], missing), report)]).toEqual([missing, chain('Report!A3')]);
    }
  });

  test('does not join parts of different columns', () => {
    // H2 names an empty cell in F, and H4 takes no amount of F.
    const cells = { ...net([2]), K3: 'C3', K4: 'C4', K5: 'C5' };
    expect(at(2, { ...cells, H2: 'F2', H4: 'SUM(K3:K5)', H3: 'H2+H4' })).toBe('ok');
  });
});

describe('a column with few amounts', () => {
  test('refuses a total that names most records, also with one amount', () => {
    for (const row of [2, 3])
      for (const f of ['F2+F3+F4+F5', 'F2+F3+SUM(F4:F5)'])
        expect([row, f, at(row, { ...net([2, 3, 5]), H3: f })]).toEqual([row, f, chain('Bank!H3')]);
    expect(at(2, { ...net([2, 3, 5]), H2: 'F2', H4: 'F3+F4+F5', H3: 'H2+H4' })).toBe(
      chain('Bank!H3')
    );
  });

  test('takes a record next to a summary with one link to an amount', () => {
    const summaries: Cells[] = [
      { H2: 5, H4: 'F4', J3: 'H2+H4' },
      { H2: 5, H3: 7, H4: 'F4', J3: 'H2+H3+H4' },
      { H2: 5, H3: 7, H4: 'F4', H5: 9, J9: 'H2+H3+H4+H5' },
      // The names of two records of four are no total of the list.
      { H4: 'F4', J3: 'H2+H4' },
      // The other cells of the summary hold totals.
      { H2: 5, H3: 'SUM(C$1:C$5)', H4: 'F4', J3: 'H2+H3+H4' },
      { H3: 'SUM(F$1:F$5)', H4: 'F4', J3: 'H2+H3+H4' },
    ];
    for (const more of summaries)
      for (const missing of [[], [2]])
        expect([more, at(2, { ...net(missing), ...more })]).toEqual([more, 'ok']);
  });
});

describe('forms that take a new first record above a missing amount', () => {
  const forms: Record<string, Cells> = {
    'a range from the header row': { H3: 'SUM(F$1:F5)', H4: 'H3*2' },
    'a total that does not name the cell': { H3: 'SUM(F3:F5)' },
    'one amount': { H3: 'F2*2' },
    'the first and the last amount': { H3: 'F2+F5' },
    'two records of four': { H2: 'F2', H3: 'F3', H4: 'H2+H3' },
    'a sum of neighbor records': each('H', (r) => `F${r - 1}+F${r}`, [3, 4, 5]),
    'a comparison of neighbor records': each('H', (r) => `F${r}-F${r - 1}`, [3, 4, 5]),
    'a share of the first amount': each('H', (r) => `F${r}/F$2`),
    'a balance with the newest record first': each('H', (r) => `F${r}+SUM(F${r + 1}:F$6)`),
    'a rate and a fee': { N2: 2, N3: 5, ...each('H', (r) => `F${r}*$N$2+$N$3`) },
  };
  for (const [name, more] of Object.entries(forms))
    test(name, () => {
      for (const missing of MISSING)
        expect([missing, at(2, { ...net([2], missing), ...more })]).toEqual([missing, 'ok']);
      expect(at(2, { ...net([]), ...more })).toBe('ok');
    });

  test('the range from the header row takes the new amount', () => {
    const { pkg } = insertAt(() => book({ ...net([2]), H3: 'SUM(C$1:C5)' }), 2);
    expect(valueOf(pkg!, 'Bank', `H${after(2, 3)}`)).toBe(140 + NEW);
  });

  test('a typed rate in the first record of the column', () => {
    expect(at(2, { ...net([2], 'a typed net amount'), H3: 'F3*F$2' })).toBe('ok');
    expect(at(2, net([2], 'a typed net amount'), { B2: 'Bank!F3*Bank!$F$2' })).toBe('ok');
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
  /** `records` records with an amount in column 2, and a net amount in column 5 from `from` on. */
  const list = (records: number, from: number) => {
    const cells = new RecordCells(AT, {
      left: 0,
      right: 3,
      filterLeft: 0,
      filterRight: 3,
      top: 1,
      bottom: records,
      edges: new Map([[2, { below: 1 }]]),
      data: new Map([
        [2, { below: 1 }],
        [5, { below: from }],
      ]),
      records,
      filled: (row, col) => col === 2 || (col === 5 && row >= from),
    });
    for (let row = from; row <= records; row += 1)
      cells.add({ row, col: 5 }, [cell(row, 2)], new Set());
    return cells;
  };

  test('a total of a long list with half of the amounts missing is found', () => {
    const cells = list(2000, 1001);
    const all = Array.from({ length: 2000 }, (_, k) => cell(k + 1, 5));
    cells.add({ row: 900, col: 7 }, all, new Set());
    const found = sumAtEnd(cells, AT);
    expect([found?.row, found?.col, cells.full]).toEqual([900, 7, false]);
    expect(placesOf(cells).supported(all).size).toBe(1000);
  });

  test('many formulas that name one missing amount stay below the limit of the steps', () => {
    const cells = list(2000, 2);
    for (let row = 1; row <= 2000; row += 1)
      cells.add({ row, col: 7 }, [cell(1, 5), cell(row, 2)], new Set());
    expect([sumAtEnd(cells, AT), cells.full]).toEqual([undefined, false]);
  });

  test('a column of running balances is no column of amounts', () => {
    const cells = list(2000, 2);
    for (let row = 2; row <= 2000; row += 1)
      cells.add({ row, col: 7 }, [cell(row - 1, 7), cell(row, 5)], new Set());
    const places = placesOf(cells);
    expect([places.placeOf(cell(1, 5)), places.placeOf(cell(1, 7))]).toEqual([
      'repeated',
      undefined,
    ]);
    expect(cells.full).toBe(false);
  });
});
