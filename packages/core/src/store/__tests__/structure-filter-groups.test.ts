// A total beside a list with a sheet filter (`x:autoFilter`, ECMA-376 Part 1, 18.3.1.2) that adds
// other sums of the records: `H4=H2+H3` with `H2=F2` and `H3=F3+F4+F5`. No formula (`x:f`,
// `CT_CellFormula`, 18.3.1.40) reads two amounts next to the new row, so only the total as a whole
// shows that it would leave out the new record (`RecordTotals` in `structure/record-sums.ts`).

import { describe, expect, test } from 'bun:test';
import { readXlsx } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { RecordCells, type RecordRead } from '../structure/record-cells.ts';
import { totalsOf } from '../structure/record-sums.ts';
import {
  AMOUNTS,
  NEW,
  book,
  chain,
  clearNamed,
  insert,
  insertAt,
  valueOf,
  type Cells,
} from './structure-filter-helpers.ts';

const ROWS = [2, 3, 4, 5];
const each = (col: string, f: (r: number) => string, rows = ROWS): Cells =>
  Object.fromEntries(rows.map((r) => [`${col}${r}`, f(r)]));
const sum = (col: string, from: number, to: number) =>
  Array.from({ length: to - from + 1 }, (_, k) => `${col}${from + k}`).join('+');
const set = (ref: string, value: number | string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Bank',
  ref,
  value: typeof value === 'number' ? { type: 'number', value } : { type: 'formula', text: value },
});

/** The amounts in C, the amounts out in B, and the net amounts in F. D and E are empty. */
const NET: Cells = { ...AMOUNTS, ...each('F', (r) => `C${r}-B${r}`) };
const ONE: Cells = { C2: 10, F2: 'C2-B2' };
const TWO: Cells = { ...ONE, C3: 20, F3: 'C3-B3' };
/** The first amount and the rest in two cells. */
const parts = (x: string): Cells => ({ H2: `${x}2`, H3: sum(x, 3, 5) });

/** The refusal of an insert at the row `at` as `code cell`, or `ok`. The filter ends at `last`. */
function result(cells: Cells, at: number, last = 5, report: Cells = {}): string {
  const filter = `<autoFilter ref="A1:D${last}"/>`;
  const { refused } = insertAt(() => book(cells, report, { filter }), at);
  return refused ? `${refused.code} ${refused.about?.name}` : 'ok';
}

describe('a total that adds other sums of the records', () => {
  test('refuses a new first record for each place of the total', () => {
    for (const x of ['C', 'F']) {
      const range = { H2: `${x}2`, H3: `SUM(${x}3:${x}5)`, H4: 'H2+H3' };
      const row = { H2: `${x}2`, I2: sum(x, 3, 5), J2: 'H2+I2' };
      expect(result({ ...NET, ...parts(x), H4: 'H2+H3' }, 2)).toBe(chain('Bank!H4'));
      expect(result({ ...NET, ...range }, 2)).toBe(chain('Bank!H4'));
      expect(result({ ...NET, ...row }, 2)).toBe(chain('Bank!J2'));
    }
  });

  test('refuses each record for links with a `$` row, in any order', () => {
    for (const x of ['C', 'F']) {
      const links = { H2: `$${x}$5`, H3: `$${x}$4+$${x}$3`, H4: `$${x}$2` };
      for (const at of ROWS)
        for (const host of ['H5', 'K3', 'K9']) {
          const [code] = result({ ...NET, ...links, [host]: 'H2+H3+H4' }, at).split(' ');
          expect([x, at, host, code]).toEqual([x, at, host, 'filter-record-chain']);
        }
    }
  });

  test('refuses a range over the parts, which takes no amount in the new row', () => {
    for (const host of ['H4', 'H9'])
      expect(result({ ...NET, ...parts('F'), [host]: 'SUM(H2:H3)' }, 3)).toBe(
        chain(`Bank!${host}`)
      );
    // Most records have their own cell in this column, so the range takes the one of a new record.
    const copies = each('H', (r) => `F${r}`);
    expect(result({ ...NET, ...copies, H9: 'SUM(H1:H5)' }, 3)).toBe('ok');
  });

  test('refuses before it changes the workbook, and the step of the message is right', () => {
    const store = book({ ...NET, ...parts('F'), H4: 'H2+H3' });
    const before = store.package;
    expect(store.transact([insert(2), set('C2', NEW)]).ok).toBe(false);
    expect([store.package === before, store.canUndo]).toEqual([true, false]);
    expect(clearNamed(store, 2)).toEqual(['Bank!H4']);
    const ops = [set('C2', NEW), set('F2', 'C2-B2'), set('H5', 'F2+H3+H4')];
    expect(store.transact(ops).ok).toBe(true);
    const read = readXlsx(saveXlsx(store.package));
    if (!read.ok) throw new Error(JSON.stringify(read.error));
    expect(valueOf(read.pkg, 'Bank', 'H5')).toBe(150 + NEW);
  });

  test('refuses the first empty row of the filter, and a row below the list', () => {
    for (const x of ['C', 'F']) {
      const last = { ...NET, H2: sum(x, 2, 4), H3: `${x}5`, H4: 'H2+H3' };
      expect([x, result(last, 6, 8)]).toEqual([x, chain('Bank!H4')]);
      // The rows further down are not next to the records, as for a total of the list.
      expect([x, result(last, 7, 8)]).toEqual([x, 'ok']);
      // Below the filter, a total in the records keeps its place. A total lower down does not.
      expect([x, result(last, 6)]).toEqual([x, 'ok']);
      expect([x, result({ ...NET, ...parts(x), H8: 'H2+H3' }, 6)]).toEqual([x, chain('Bank!H8')]);
    }
    const late = { C3: 10, C4: 20, C5: 40, ...each('F', (r) => `C${r}`, [3, 4, 5]) };
    expect(result({ ...late, H3: 'F3', H4: 'F4+F5', H5: 'H3+H4' }, 3, 8)).toBe(chain('Bank!H5'));
  });

  test('refuses a scaled total of `$` cells in a list with one or two records', () => {
    for (const host of ['H2', 'H3', 'H4']) {
      const total = { [host]: '$F$2*2+$F$3*2' };
      const refused = [host, chain(`Bank!${host}`)];
      for (const at of [2, 3, 4]) expect([host, result({ ...TWO, ...total }, at)]).toEqual(refused);
      // The total can name the row of the next record before that row has an amount.
      for (const at of [2, 3]) expect([host, result({ ...ONE, ...total }, at)]).toEqual(refused);
    }
    expect(result({ ...ONE, H2: '$F$2*2' }, 2)).toBe(chain('Bank!H2'));
    for (const x of ['C', 'F'])
      expect(result({ ...TWO, H3: `${x}$2*2+${x}3*2` }, 2, 3)).toBe(chain('Bank!H3'));
  });

  test('refuses a total whose parts are below the list, in cells that do not touch', () => {
    for (const x of ['C', 'F']) {
      const rest = { J9: sum(x, 3, 5) };
      const total = chain('Bank!H12');
      expect(result({ ...NET, ...rest, H8: `${x}2`, H12: 'H8+J9' }, 2)).toBe(total);
      expect(result({ ...NET, ...rest, H3: `${x}2`, H12: 'H3+J9' }, 2)).toBe(total);
      expect(result({ ...NET, ...rest, H8: `${x}2`, H10: 'H8*1', H12: 'H10+J9' }, 2)).toBe(total);
      expect(result({ ...NET, J9: sum(x, 3, 5), J11: `${x}2`, H12: 'SUM(J9:J11)' }, 2)).toBe(total);
      // The first amount and the next one, compared below the list.
      const latest = { H8: `${x}2`, H10: `${x}3`, H12: 'H8-H10' };
      expect(result({ ...TWO, ...latest }, 2, 3)).toBe('ok');
    }
  });

  test('refuses a total on another sheet, and a defined name', () => {
    const cells = { ...NET, H2: '$F$2*2', H3: '$F$3*2+$F$4*2+$F$5*2' };
    expect(result(cells, 3, 5, { B2: 'SUM(Bank!H2:H3)' })).toBe(chain('Report!B2'));
    const names = '<definedName name="Paid">SUM(Bank!$H$2:$H$3)</definedName>';
    const { refused } = insertAt(() => book({ ...NET, ...parts('F') }, {}, { names }), 3);
    expect([refused?.code, refused?.about?.name]).toEqual(['filter-record-chain', 'Paid']);
  });
});

describe('forms that are no total of other sums', () => {
  test('a balance, a rate, a fee, and a comparison take a record at each end', () => {
    for (const x of ['C', 'F']) {
      const forms: Record<string, Cells> = {
        'newest first': each('H', (r) => (r === 5 ? `${x}5` : `H${r + 1}+${x}${r}`)),
        fee: { N2: 2, N3: 5, ...each('H', (r) => `${x}${r}*$N$2+$N$3`) },
        'computed fee': { M2: 2, N2: 'M2*2', ...each('H', (r) => `${x}${r}-$N$2`) },
        'rate of the first record': { N2: `${x}2/B2`, ...each('H', (r) => `B${r}*$N$2`) },
        'fee on the first amount': each('H', (r) => `${x}${r}+${x}$2*2`),
        'latest less previous': { K2: `${x}2`, K3: `${x}3`, K4: 'K2-K3' },
        'previous amount': { G5: `${x}4`, H5: `${x}5-G5` },
        share: { J2: `SUM(${x}$1:${x}$8)`, ...each('H', (r) => `${x}${r}/J$2`) },
      };
      for (const [name, cells] of Object.entries(forms))
        expect([x, name, ...[2, 6].map((at) => result({ ...NET, ...cells }, at, 8))]).toEqual([
          x,
          name,
          'ok',
          'ok',
        ]);
    }
  });

  test('a balance and a fee of two records', () => {
    for (const x of ['C', 'F']) {
      const newest = { ...TWO, H2: `H3+${x}2`, H3: `${x}3` };
      expect([2, 4].map((at) => result(newest, at, 6))).toEqual(['ok', 'ok']);
      expect(result({ ...TWO, H2: `${x}2`, H3: `H2+${x}3` }, 4, 6)).toBe('ok');
      const fees = { N2: 2, N3: 5, ...each('H', (r) => `${x}${r}-$N$2-$N$3`, [2, 3]) };
      expect([2, 3, 4].map((at) => result({ ...TWO, ...fees }, at, 6))).toEqual(['ok', 'ok', 'ok']);
    }
    // The amount of the only record can be a rate for an amount of another sheet.
    expect(result(ONE, 2, 5, { A1: 5, B1: 'A1*Bank!$F$2' })).toBe('ok');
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

  test('formulas that read only their own record cost no steps', () => {
    const cells = list(200_000, (row) => [[7, [cell(row, 5)]]]);
    expect([totalsOf(cells, AT).inRecords(), cells.full]).toEqual([undefined, false]);
  });

  test('a large calculation below the list ends its part of the check and refuses nothing', () => {
    const cells = list(4, () => []);
    const range = (bottom: number): RecordRead => ({ top: 10, bottom, left: 7, right: 7 });
    for (let row = 10; row < 2010; row += 1) cells.addOutside({ row, col: 7 }, [range(row - 1)]);
    expect([totalsOf(cells, AT).outsideRecords(), cells.full]).toEqual([undefined, false]);
  });

  test('a total that adds one group after another in a long list is found', () => {
    // Column 7 holds the sum of each 10 records, and column 8 adds it to the total so far.
    const cells = list(50_000, (row) => {
      if (row % 10 !== 1) return [];
      const group = Array.from({ length: 10 }, (_, k) => cell(row + k, 5));
      const before = row === 1 ? [] : [cell(row - 10, 8)];
      return [
        [7, group],
        [8, [cell(row, 7), ...before]],
      ];
    });
    const found = totalsOf(cells, AT).inRecords();
    expect([found?.col, cells.full]).toEqual([8, false]);
  });
});
