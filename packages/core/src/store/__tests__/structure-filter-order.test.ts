// Two records added one after the other, and a link to the latest balance of a sheet filter
// (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2). An insert must keep each balance and
// each link right, or the store must refuse it and write nothing (`structure/record-watch.ts`).

import { describe, expect, test } from 'bun:test';
import { readXlsx } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { op } from './structure-helpers.ts';
import {
  AMOUNTS,
  NEW,
  book,
  chain,
  clearNamed,
  ends,
  insert,
  insertAt,
  outcomes,
  starts,
  type Cells,
  valueOf,
  label,
} from './structure-filter-helpers.ts';

const ROWS = [2, 3, 4, 5];
const OK = ['ok', 'ok', 'ok', 'ok'];
const OUT: Cells = { D2: 1, D3: 2, D4: 4, D5: 8 };
const each = (col: string, f: (r: number) => string, rows = ROWS): Cells =>
  Object.fromEntries(rows.map((r) => [`${col}${r}`, f(r)]));
const amount = (at: number, value = NEW): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Bank',
  ref: `C${at}`,
  value: { type: 'number', value },
});
const formula = (sheet: string, ref: string, text: string): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value: { type: 'formula', text },
});
type Store = ReturnType<typeof book>;
/** One edit: `ok`, or the refusal, which must write nothing and add no undo step. */
const edit = (store: Store, ...ops: WorkbookOp[]) => {
  const before = store.package;
  const could = store.canUndo;
  const r = store.transact(ops);
  if (!r.ok) expect([store.package === before, store.canUndo]).toEqual([true, could]);
  return r.ok ? 'ok' : `${r.rejection.code} ${r.rejection.about?.name}`;
};
const reopened = (store: Store) => {
  const read = readXlsx(saveXlsx(store.package));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
};

describe('two records added at one row', () => {
  const sum = (r: number) => `SUM(C$1:C${r})`;
  const newest = (r: number) => `SUM(C${r}:C$5)`;

  test('the second one is accepted while the first balance is empty, in the list or beside it', () => {
    for (const col of ['D', 'E', 'F'])
      for (const typed of [false, true])
        for (const at of [2, 3, 4, 5]) {
          const store = book({ ...AMOUNTS, ...each(col, sum) }, { A1: `Bank!${col}5` });
          expect(edit(store, insert(at), ...(typed ? [amount(at)] : []))).toBe('ok');
          expect([col, typed, at, edit(store, insert(at), amount(at, 1))]).toEqual([
            col,
            typed,
            at,
            'ok',
          ]);
          const pkg = reopened(store);
          const total = 150 + 1 + (typed ? NEW : 0);
          expect(valueOf(pkg, 'Report', 'A1')).toBe(total);
          expect(valueOf(pkg, 'Bank', `${col}7`)).toBe(total);
          // The balance above the new rows is still the balance of its own record.
          if (at > 2)
            expect(valueOf(pkg, 'Bank', `${col}${at - 1}`)).toBe(
              ROWS.filter((r) => r < at).reduce((n, r) => n + Number(AMOUNTS[`C${r}`]), 0)
            );
        }
  });

  test('two inserts in one transaction, a third record, and undo', () => {
    const store = book({ ...AMOUNTS, ...each('D', sum) });
    const before = store.package;
    expect(edit(store, insert(4), insert(4), insert(4), amount(4), amount(5), amount(6))).toBe(
      'ok'
    );
    expect(valueOf(reopened(store), 'Bank', 'D8')).toBe(150 + 3 * NEW);
    store.undo();
    expect(valueOf(store.package, 'Bank', 'D5')).toBe(150);
    expect(reopened(store).parts.size).toBe(before.parts.size);
  });

  test('money in and money out in one balance', () => {
    const net = (r: number) => `SUM(C$1:C${r})-SUM(D$1:D${r})`;
    const store = book({ ...AMOUNTS, ...OUT, ...each('F', net) });
    expect(edit(store, insert(4), amount(4), insert(4), amount(4))).toBe('ok');
    expect(valueOf(store.package, 'Bank', 'F7')).toBe(135 + 2 * NEW);
  });

  test('a list of two records takes two more', () => {
    const store = book(
      { C2: 10, C3: 20, D2: sum(2), D3: sum(3) },
      {},
      { filter: '<autoFilter ref="A1:D3"/>' }
    );
    expect(edit(store, insert(3), amount(3), insert(3), amount(3))).toBe('ok');
    expect(valueOf(store.package, 'Bank', 'D5')).toBe(30 + 2 * NEW);
  });

  test('with the newest record first, above and below the empty row', () => {
    for (const [first, second] of [
      [2, 2],
      [3, 2],
      [4, 4],
      [4, 5],
      [5, 6],
    ] as const) {
      const store = book({ ...AMOUNTS, ...each('D', newest) });
      expect(edit(store, insert(first), amount(first))).toBe('ok');
      expect([first, second, edit(store, insert(second), amount(second))]).toEqual([
        first,
        second,
        'ok',
      ]);
      // Fill the balance of each record: every one is the sum from its own row.
      const fill = [2, 3, 4, 5, 6, 7].map((r) => formula('Bank', `D${r}`, `SUM(C${r}:C$7)`));
      const got = [2, 3, 4, 5, 6, 7].map((r) => valueOf(store.package, 'Bank', `D${r}`));
      expect(edit(store, ...fill)).toBe('ok');
      const filled = [2, 3, 4, 5, 6, 7].map((r) => valueOf(store.package, 'Bank', `D${r}`));
      for (const [k, value] of got.entries())
        if (value !== 0)
          expect([first, second, k + 2, value]).toEqual([first, second, k + 2, filled[k]!]);
    }
  });

  test('the totals of groups are refused next to an empty row, also with a `$`', () => {
    for (const $ of ['', '$']) {
      const groups = { F3: `SUM(C${$}2:C3)`, F5: `SUM(C${$}2:C5)` };
      expect(outcomes(() => book({ ...AMOUNTS, ...groups }))[2]).toBe(ends('Bank!F3'));
      // An empty record between the groups does not make them a balance.
      const store = book({ ...AMOUNTS, ...groups });
      expect(edit(store, insert(5))).toBe('ok');
      expect(edit(store, insert(4))).toBe(ends('Bank!F3'));
    }
    const separate = { F3: 'SUM(C2:C3)', F5: 'SUM(C4:C5)' };
    expect(outcomes(() => book({ ...AMOUNTS, ...separate }))[2]).toBe(ends('Bank!F3'));
  });

  test('a relative group total is refused, also when most records have a total', () => {
    const cells = { C2: 10, C3: 20, C5: 80, F3: 'SUM(C2:C3)', F5: 'SUM(C2:C5)' };
    expect(outcomes(() => book(cells))[2]).toBe(ends('Bank!F3'));
  });

  test('a typed value or another formula in the next cell ends the balance', () => {
    const cells = { ...AMOUNTS, ...each('D', sum, [2, 3]) };
    for (const D5 of [500, 'SUM(C$2:C5)', 'C5'])
      expect([D5, outcomes(() => book({ ...cells, D5 }))[2]]).toEqual([D5, ends('Bank!D3')]);
    expect(outcomes(() => book(cells))[2]).toBe(ends('Bank!D3'));
  });

  test('a balance on another sheet refuses a record next to it, and takes one inside its step', () => {
    const report = { A1: label('Balance'), ...each('A', (r) => `SUM(Bank!C$1:C${r})`) };
    const store = book(AMOUNTS, report);
    expect(clearNamed(store, 4)).toEqual(['Report!A3']);
    expect(edit(store, amount(4), formula('Report', 'A3', 'SUM(Bank!C$1:C3)'))).toBe('ok');
    expect(edit(store, insert(4))).toBe(ends('Report!A3'));
    // The row below the first new one is inside the next range.
    expect(edit(store, insert(5), amount(5))).toBe('ok');
    expect(valueOf(store.package, 'Report', 'A5')).toBe(150 + 2 * NEW);
  });
});

describe('a link to the latest balance, with the newest record first', () => {
  const RANGE = each('E', (r) => `SUM(C${r}:C$5)-SUM(D${r}:D$5)`);
  const RELATIVE = each('E', (r) => `SUM(C${r}:C5)`);
  const CHAIN: Cells = { E2: 'E3+C2-D2', E3: 'E4+C3-D3', E4: 'E5+C4-D4', E5: 'C5-D5' };
  const NET: Cells = {
    ...each('G', (r) => `C${r}-D${r}`),
    E2: 'E3+G2',
    E3: 'E4+G3',
    E4: 'E5+G4',
    E5: 'G5',
  };
  /** The balance before the record in F, and the balance with it in E. */
  const TWO: Cells = {
    F2: 'E3',
    F3: 'E4',
    F4: 'E5',
    F5: 0,
    ...each('E', (r) => `F${r}+C${r}-D${r}`),
  };
  const LISTS = { RANGE, RELATIVE, CHAIN, NET, TWO };
  const filters = ['A1:D5', 'A1:G5'].map((ref) => `<autoFilter ref="${ref}"/>`);
  const first = (cells: Cells, report: Cells = {}, names?: string, filter = filters[0]!) =>
    edit(
      book({ ...AMOUNTS, ...OUT, ...cells }, report, { filter, ...(names ? { names } : {}) }),
      insert(2)
    );

  test('from another sheet or a defined name is refused at the first record', () => {
    for (const [what, list] of Object.entries(LISTS))
      for (const filter of filters) {
        for (const f of [
          'Bank!E2',
          'Bank!$E$2',
          'Bank!E2-Bank!E5',
          'ROUND(Bank!E2,2)',
          'SUM(Bank!E2:G2)',
        ])
          expect([what, f, first(list, { A1: f }, undefined, filter)]).toEqual([
            what,
            f,
            chain('Report!A1'),
          ]);
        const name = '<definedName name="Latest">Bank!$E$2</definedName>';
        expect([what, first(list, {}, name, filter)]).toEqual([what, chain('Latest')]);
        // With no link, the older balances stay right.
        expect([what, first(list, {}, undefined, filter)]).toEqual([what, 'ok']);
      }
  });

  test('from the same sheet is refused, also in the row of the record', () => {
    for (const [what, list] of Object.entries(LISTS))
      for (const ref of ['J1', 'J2', 'J4', 'J9'])
        expect([what, ref, first({ ...list, [ref]: 'E2' })]).toEqual([
          what,
          ref,
          chain(`Bank!${ref}`),
        ]);
    expect(first({ ...RANGE, ...each('J', (r) => `C${r}/E$2`) })).toBe(chain('Bank!J2'));
  });

  test('a balance in a column that does not touch the list', () => {
    const far = each('H', (r) => `SUM(C${r}:C$5)`);
    expect(first(far, { A1: 'Bank!H2' })).toBe(chain('Report!A1'));
    expect(first({ ...far, ...each('J', (r) => `ROUND(H${r},2)`) }, { A1: 'Bank!J2' })).toBe(
      chain('Report!A1')
    );
  });

  test('a link in the middle or at the end of the list keeps its record', () => {
    for (const list of [RANGE, RELATIVE, CHAIN, NET, TWO])
      for (const r of [3, 4, 5]) expect(first(list, { A1: `Bank!E${r}` })).toBe('ok');
    const ranged = () => book({ ...AMOUNTS, ...OUT, ...RANGE }, { A1: 'Bank!E2' });
    expect(outcomes(ranged)).toEqual([chain('Report!A1'), 'ok', 'ok', 'ok']);
    for (const at of [3, 4, 5])
      expect(valueOf(insertAt(ranged, at).pkg!, 'Report', 'A1')).toBe(135 + NEW);
  });

  test('a new row above an empty first record is refused too', () => {
    const cells = { C3: 20, C4: 40, C5: 80, ...each('E', (r) => `SUM(C${r}:C$5)`, [3, 4, 5]) };
    const make = () => book(cells, { A1: 'Bank!E3' });
    expect(outcomes(make).slice(0, 2)).toEqual([chain('Report!A1'), starts('Bank!E3')]);
  });

  test('a formula that each record repeats is no link', () => {
    const helper = each('J', (r) => `ROUND(E${r},2)`);
    for (const list of Object.values(LISTS)) {
      expect(first({ ...list, ...helper })).toBe('ok');
      // The change since the balance before it.
      expect(first({ ...list, ...each('J', (r) => `E${r - 1}-E${r}`, [3, 4, 5]) })).toBe('ok');
    }
  });

  test('an amount, a balance with the oldest record first, and a total are no latest balance', () => {
    const oldest = each('E', (r) => `SUM(C$1:C${r})`);
    const numbers = { A2: 'A3+1', A3: 'A4+1', A4: 'A5+1', A5: 1 };
    for (const [cells, f] of [
      [RANGE, 'Bank!C2'],
      [{ ...RANGE, ...each('G', (r) => `C${r}-D${r}`) }, 'Bank!G2'],
      [oldest, 'Bank!E2'],
      [oldest, 'Bank!E5'],
      [{ ...RANGE, H2: 'SUM(C$1:C$5)' }, 'Bank!H2'],
      [{ ...RANGE, H2: 'H3-H4', H3: 'SUM(C$1:C$5)', H4: 'SUM(D$1:D$5)' }, 'Bank!H2'],
      [{ ...RANGE, H2: 3 }, 'Bank!H2'],
      [{ ...RANGE, ...numbers }, 'Bank!A2'],
      [RANGE, 'SUM(Bank!C1:C5)'],
    ] as const)
      expect([f, first(cells, { A1: f })]).toEqual([f, 'ok']);
  });

  test('the next step of the message gives the right balance', () => {
    const store = book({ ...AMOUNTS, ...OUT, ...RANGE }, { A1: 'Bank!E2' });
    expect(edit(store, insert(2), amount(2))).toBe(chain('Report!A1'));
    const steps: WorkbookOp[] = [
      { op: 'clearValues', sheet: 'Report', ref: 'A1' },
      insert(2),
      amount(2),
      formula('Bank', 'E2', 'SUM(C2:C$6)-SUM(D2:D$6)'),
      formula('Report', 'A1', 'Bank!E2'),
    ];
    expect(edit(store, ...steps)).toBe('ok');
    expect(valueOf(reopened(store), 'Report', 'A1')).toBe(135 + NEW);
  });

  test('a link from a row below the list is refused, and a row below the list is not', () => {
    const store = book({ ...AMOUNTS, ...OUT, ...RANGE, C9: 'E2' });
    expect(edit(store, insert(2))).toBe(chain('Bank!C9'));
    expect(edit(store, insert(6))).toBe('ok');
  });
});

describe('a delete of a record that takes its value from another sheet', () => {
  const remove = (bank: Cells, report: Cells, at = 5) =>
    edit(book({ ...AMOUNTS, ...bank }, report), op('deleteRows', 'Bank', at));
  const used = (name: string) => `filter-record-used ${name}`;
  const LINKS = each('F', (r) => `Report!C${r}`);

  test('is refused while another cell reads that value', () => {
    for (const at of ROWS)
      expect(remove(LINKS, { C2: 1, C5: 8, A1: `Bank!F${at}` }, at)).toBe(used('Report!A1'));
    expect(remove({ ...LINKS, J9: 'F5' }, {})).toBe(used('Bank!J9'));
    expect(
      remove(
        each('F', (r) => `Report!$C$${r + 7}*2`),
        { A1: 'Bank!F5' }
      )
    ).toBe(used('Report!A1'));
    const more = { ...LINKS, ...each('G', (r) => `F${r}*2`) };
    expect(remove(more, { A1: 'Bank!G5' })).toBe(used('Report!A1'));
    const shared = {
      F2: '<f t="shared" si="0" ref="F2:F5">Report!C2</f>',
      ...Object.fromEntries([3, 4, 5].map((r) => [`F${r}`, '<f t="shared" si="0"/>'])),
    };
    expect(remove(shared, { A1: 'Bank!F5' })).toBe(used('Report!A1'));
  });

  test('is accepted with no link, for a link to another record, and for a rate beside the list', () => {
    expect(remove(LINKS, { C5: 8 })).toBe('ok');
    expect(remove(LINKS, { A1: 'Bank!F4' })).toBe('ok');
    expect(remove({ H5: 'Report!C1' }, { A1: 'A9*Bank!H5' })).toBe('ok');
    const fixed = each('H', () => 'Report!$C$1');
    expect(remove(fixed, { A1: 'Bank!H5' })).toBe('ok');
    expect(remove({ H4: 'Report!C4', H5: 'Report!D5' }, { A1: 'Bank!H5' })).toBe('ok');
  });
});

test('the outcomes of a list with no link do not change', () => {
  expect(outcomes(() => book({ ...AMOUNTS, ...each('D', (r) => `SUM(C$1:C${r})`) }))).toEqual(OK);
});
