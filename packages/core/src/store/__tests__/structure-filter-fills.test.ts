// Filled balances outside the records of a sheet filter (`x:autoFilter`, `CT_AutoFilter`, ECMA-376
// Part 1, 18.3.1.2), and links to a latest balance that subtracts the newer records. No other cell
// shows which record a filled balance is for, so the store must refuse an insert next to one and
// write nothing (`structure/record-ends.ts`, `structure/record-cells.ts`).

import { describe, expect, test } from 'bun:test';
import { readXlsx } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { formulaOf } from './structure-helpers.ts';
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
type Form = (r: number) => string;
type Store = ReturnType<typeof book>;
const each = (col: string, f: Form, rows = ROWS): Cells =>
  Object.fromEntries(rows.map((r) => [`${col}${r}`, f(r)]));
const set = (sheet: string, ref: string, text: string): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value: { type: 'formula', text },
});
const pay = (at: number, value = NEW): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Bank',
  ref: `C${at}`,
  value: { type: 'number', value },
});
const clear = (sheet: string, ref: string): WorkbookOp => ({ op: 'clearValues', sheet, ref });
/** One edit: `ok`, or the refusal, which must write nothing and add no undo step. */
const edit = (store: Store, ...ops: WorkbookOp[]) => {
  const before = store.package;
  const could = store.canUndo;
  const r = store.transact(ops);
  if (!r.ok) expect([store.package === before, store.canUndo]).toEqual([true, could]);
  return r.ok ? 'ok' : `${r.rejection.code} ${r.rejection.about?.name}`;
};
const values = (store: Store, sheet: string, refs: readonly string[]) => {
  const read = readXlsx(saveXlsx(store.package));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return refs.map((ref) => valueOf(read.pkg, sheet, ref));
};
const refs = (col: string, rows: readonly number[]) => rows.map((r) => `${col}${r}`);
const report = (cells: Cells, bank: Cells = {}, names = '') =>
  outcomes(() => book({ ...AMOUNTS, ...bank }, cells, names ? { names } : {}));
const allEnd = ROWS.map((r) => ends(`Report!A${r}`));
/** For closing balances in A2:A5. At the first record, each range from the header takes the row. */
const closingEnd = ['ok', ...allEnd.slice(0, 3)];

const T = 'SUM(Bank!C$1:C$5)';
const opening: Form = (r) => `SUM(Bank!C$1:C${r - 1})`;
const newer: Form = (r) => `J$1-SUM(Bank!C$1:C${r - 1})`;
const OUT: Cells = { D2: 1, D3: 2, D4: 4, D5: 8 };

describe('another cell in the column of a filled balance', () => {
  // Each cell holds the whole list, but none of them is a step of the balance.
  const statistics: readonly string[] = [
    `${T}/COUNT(Bank!C$1:C$5)`,
    'MAX(Bank!C$1:C$5)-MIN(Bank!C$1:C$5)',
    `${T}-J$1`,
    `${T}-SUM(Bank!D$1:D$5)`,
    'SUM(Bank!C1:C5)-SUM(Bank!D1:D5)',
    'SUM(Bank!C1:C5)',
    T,
  ];

  test('does not make an opening or a newest-first balance safe, near it or far from it', () => {
    for (const f of [opening, newer])
      for (const text of statistics)
        for (const row of [7, 9, 20])
          expect([
            text,
            row,
            ...report({ J1: T, ...each('A', f), [`A${row}`]: text }, OUT),
          ]).toEqual([text, row, ...allEnd]);
  });

  test('does not make it safe directly below', () => {
    for (const text of statistics.filter((s) => s !== 'SUM(Bank!C1:C5)'))
      expect([text, ...report({ J1: T, ...each('A', opening), A6: text }, OUT)]).toEqual([
        text,
        ...allEnd,
      ]);
    // Without `$`, two totals of one column are no step of a total less a range.
    const relative: Form = (r) => `SUM(Bank!C1:C5)-SUM(Bank!C1:C${r - 1})`;
    for (const A6 of ['MAX(Bank!C1:C5)-MIN(Bank!C1:C5)', 'SUM(Bank!C1:C5)/COUNT(Bank!C1:C5)'])
      expect([A6, ...report({ ...each('A', relative), A6 })]).toEqual([A6, ...allEnd]);
  });

  test('does not make a balance below the list safe', () => {
    const lower = Object.fromEntries(ROWS.map((r) => [`H${r + 10}`, `SUM(C$1:C${r - 1})`]));
    for (const H19 of ['SUM(C$1:C$5)/COUNT(C$1:C$5)', 'SUM(C$1:C$5)-SUM(D$1:D$5)'])
      expect(outcomes(() => book({ ...AMOUNTS, ...OUT, ...lower, H19 }))).toEqual(
        ROWS.map((r) => ends(`Bank!H${r + 10}`))
      );
  });

  test('a row of cells follows the same rule', () => {
    const cells = (last: string): Cells =>
      Object.fromEntries(
        ['B', 'C', 'D', 'E']
          .map((col, k) => [`${col}2`, `SUM(Bank!$C$1:$C$${k + 1})`])
          .concat([['H2', last]])
      );
    expect(report(cells('SUM(Bank!$C$1:$C$5)/COUNT(Bank!$C$1:$C$5)'))).toEqual(
      ['B', 'C', 'D', 'E'].map((col) => ends(`Report!${col}2`))
    );
  });
});

describe('net amounts: money in less money out', () => {
  const net = (a: string, b: string, sign = '') =>
    sign === '-'
      ? `-SUM(Bank!C${a}:C${b})+SUM(Bank!D${a}:D${b})`
      : `SUM(Bank!C${a}:C${b})-SUM(Bank!D${a}:D${b})`;

  test('an opening or a newest-first balance is refused, with its first cell as a plain total', () => {
    const total = net('$1', '$5');
    expect(
      report(
        each('A', (r) => net('$1', `${r - 1}`)),
        OUT
      )
    ).toEqual(allEnd);
    expect(
      report(
        each('A', (r) => total + net('$1', `${r - 1}`, '-')),
        OUT
      )
    ).toEqual(allEnd);
    const plain: Form = (r) => (r === 2 ? total : total + net('$2', `${r - 1}`, '-'));
    expect(report(each('A', plain), OUT)).toEqual([starts('Report!A3'), ...allEnd.slice(1)]);
  });

  test('a balance that ends with the whole list takes a new first record only', () => {
    const cells = { A1: label('Net'), ...each('A', (r) => net('$1', `${r}`)) };
    expect(report(cells, OUT)).toEqual(closingEnd);
    const { pkg } = insertAt(() => book({ ...AMOUNTS, ...OUT }, cells), 2);
    expect(refs('A', ROWS).map((ref) => valueOf(pkg!, 'Report', ref))).toEqual(
      [9, 27, 63, 135].map((n) => n + NEW)
    );
  });

  test('a column of net amounts that does not touch the list follows the same rule', () => {
    const bank = { ...OUT, ...each('F', (r) => `C${r}-D${r}`) };
    const f =
      (by: number): Form =>
      (r) =>
        `SUM(Bank!F$1:F${r - by})`;
    expect(
      report({ ...each('A', f(1)), A9: 'SUM(Bank!F$1:F$5)/COUNT(Bank!F$1:F$5)' }, bank)
    ).toEqual(allEnd);
    expect(report({ A1: label('Net'), ...each('A', f(0)) }, bank)).toEqual(closingEnd);
  });
});

describe('a total from any place', () => {
  const plain =
    (total: string): Form =>
    (r) =>
      r === 2 ? total : `${total}-SUM(Bank!C$2:C${r - 1})`;

  test('a defined name, a sum of totals, and a total on the edited sheet', () => {
    const names = '<definedName name="Total">SUM(Bank!$C$1:$C$5)</definedName>';
    const first = chain('Report!A3');
    expect(report(each('A', plain('Total')), {}, names)).toEqual([first, ...allEnd.slice(1)]);
    const sums = { J1: 'J2+J3', J2: T, J3: 5, ...each('A', plain('J$1')) };
    expect(report(sums)).toEqual([first, ...allEnd.slice(1)]);
    expect(report(each('A', plain('Bank!J$1')), { J1: 'SUM(C$1:C$5)' })).toEqual([
      first,
      ...allEnd.slice(1),
    ]);
  });

  test('a named total with a balance below the list', () => {
    const names = '<definedName name="Total">SUM(Bank!$C$1:$C$5)</definedName>';
    const lower = Object.fromEntries(
      [3, 4, 5].map((r) => [`H${r + 12}`, `Total-SUM(C$2:C${r - 1})`])
    );
    expect(
      outcomes(() => book({ ...AMOUNTS, H14: 'Total', ...lower }, {}, { names })).slice(1)
    ).toEqual([3, 4, 5].map((r) => ends(`Bank!H${r + 12}`)));
  });

  test('empty rows between the cells of the balance', () => {
    const cells = {
      A2: T,
      A4: `${T}-SUM(Bank!C$2:C2)`,
      A6: `${T}-SUM(Bank!C$2:C3)`,
      A8: `${T}-SUM(Bank!C$2:C4)`,
    };
    expect(report(cells)).toEqual([
      starts('Report!A4'),
      ends('Report!A4'),
      ends('Report!A6'),
      ends('Report!A8'),
    ]);
    // With `$` before both rows, or before none, one cell is a total less a group.
    for (const range of ['C$1:C$3', 'C1:C3'])
      expect(report({ A1: `${T}-SUM(Bank!${range})` })).toEqual(OK);
  });
});

describe('a filled column that can hold opening balances', () => {
  const ambiguous = (base: string, rows: readonly number[], a = 'C$2'): Cells =>
    each('A', (r) => `${base}SUM(Bank!${a}:${a.startsWith('$') ? '$C$' : 'C'}${r - 1})`, [...rows]);

  test('is refused at each record, also with an opening amount, `$`, or no `$`', () => {
    for (const [A2, cells] of [
      [0, ambiguous('', [3, 4, 5])],
      [500, ambiguous('A$2+', [3, 4, 5])],
      [0, ambiguous('', [3, 4, 5], '$C$2')],
      [0, ambiguous('', [3, 4, 5], 'C2')],
    ] as const)
      expect(report({ A2, ...cells })).toEqual([
        chain('Report!A3'),
        ends('Report!A3'),
        ends('Report!A4'),
        ends('Report!A5'),
      ]);
  });

  test('is refused also when it goes on to the whole list, below a typed amount', () => {
    for (const [A2, base] of [
      [0, ''],
      [500, 'A$2+'],
    ] as const) {
      const cells = { A2, ...ambiguous(base, [3, 4, 5, 6]) };
      expect(report(cells).slice(1)).toEqual([3, 4, 5].map((r) => ends(`Report!A${r}`)));
    }
  });

  test('is refused with an empty cell before its end, or a total that has its own `$`', () => {
    const cells = { A2: 0, ...ambiguous('', [3, 4, 5]) };
    for (const more of [{ A7: 'SUM(Bank!C$2:C5)' }, { A6: 'SUM(Bank!C$2:C$5)' }] as Cells[])
      expect(report({ ...cells, ...more }).slice(1)).toEqual(
        [3, 4, 5].map((r) => ends(`Report!A${r}`))
      );
  });

  test('the next step: enter the refused cell again, also in a longer column', () => {
    const make = () => book(AMOUNTS, { A2: 0, ...ambiguous('', [3, 4, 5]) });
    const store = make();
    expect(edit(store, insert(4), pay(4))).toBe(ends('Report!A4'));
    const again = set('Report', 'A4', 'SUM(Bank!C$2:C4)');
    expect(edit(store, clear('Report', 'A4'), insert(4), pay(4), again)).toBe('ok');
    expect(values(store, 'Report', refs('A', [3, 4, 5]))).toEqual([10, 1030, 1070]);
    // A second record at that row goes into the balance that now holds it.
    expect(edit(store, insert(4), pay(4, 1))).toBe('ok');
    expect(values(store, 'Report', refs('A', [3, 4, 5]))).toEqual([10, 1031, 1071]);
    const filled = make();
    // Below a typed amount, the longer column can still hold opening balances.
    const more = set('Report', 'A6', 'SUM(Bank!C$2:C5)');
    expect(edit(filled, more, insert(4), pay(4))).toBe(ends('Report!A4'));
    // An empty cell or a header in the place of the amount does not show which balances these are.
    expect(edit(filled, clear('Report', 'A2'), more, insert(4), pay(4))).toBe(ends('Report!A4'));
    const header: WorkbookOp = {
      op: 'setCellValue',
      sheet: 'Report',
      ref: 'A2',
      value: { type: 'string', value: 'Balance' },
    };
    expect(edit(filled, header, more, insert(4), pay(4))).toBe(ends('Report!A4'));
    // As a closing balance, the cell gets its formula back without the new row.
    const same = set('Report', 'A4', 'SUM(Bank!C$2:C3)');
    expect(edit(filled, more, clear('Report', 'A4'), insert(4), pay(4), same)).toBe('ok');
    expect(values(filled, 'Report', refs('A', [3, 4, 5, 6]))).toEqual([10, 30, 1070, 1150]);
  });
});

describe('repeated inserts', () => {
  test('closing balances on another sheet stay right through many records', () => {
    for (const f of [
      (r: number) => `SUM(Bank!C$1:C${r})`,
      (r: number) => `SUM(Bank!$C$1:$C$${r})`,
      (r: number) => `SUM(Bank!C$1:C$30)-SUM(Bank!C$1:C${r})`,
    ]) {
      const store = book(AMOUNTS, { A1: label('Balance'), ...each('A', f) });
      /** The amounts from the first record, each with the cell of its balance. */
      const list: [number, string | undefined][] = ROWS.map((r) => [
        Number(AMOUNTS[`C${r}`]),
        `A${r}`,
      ]);
      const check = () => {
        const all = list.reduce((n, [value]) => n + value, 0);
        let sum = 0;
        for (const [value, ref] of list) {
          sum += value;
          if (ref)
            expect([f(4), ref, ...values(store, 'Report', [ref])]).toEqual([
              f(4),
              ref,
              f(4).includes('-') ? all - sum : sum,
            ]);
        }
      };
      check();
      for (const [k, at] of [3, 5, 5, 7, 2, 8].entries()) {
        const amount = 1000 * (k + 1);
        // Each named closing balance gets the same formula back, as the message says.
        const before = store.package;
        const again = clearNamed(store, at).map((name) => {
          const ref = name.replace('Report!', '');
          return set('Report', ref, formulaOf(before, 'Report', ref)!);
        });
        expect(again.length).toBeLessThan(2);
        expect(edit(store, pay(at, amount), ...again)).toBe('ok');
        list.splice(at - 2, 0, [amount, undefined]);
        check();
      }
      expect(list.length).toBe(10);
    }
  });

  test('an opening balance is refused each time, and right after each next step', () => {
    const extra = { A20: `${T}/COUNT(Bank!C$1:C$5)` };
    const store = book(AMOUNTS, { ...each('A', opening), ...extra });
    let last = 5;
    for (const at of [4, 4, 4]) {
      const done = edit(store, insert(at), pay(at));
      if (done !== 'ok') {
        expect(done).toBe(ends('Report!A4'));
        const again = set('Report', 'A4', `SUM(Bank!C$1:C${at})`);
        expect(edit(store, clear('Report', 'A4'), insert(at), pay(at), again)).toBe('ok');
      }
      last += 1;
      const added = (last - 5) * NEW;
      expect(values(store, 'Report', refs('A', ROWS))).toEqual([0, 10, 30 + added, 70 + added]);
    }
  });
});

describe('a link to a latest balance that subtracts the newer records', () => {
  const TOTALS: Record<string, [total: string, bank: Cells, names?: string]> = {
    range: ['SUM(C$1:C$5)', {}],
    columns: ['SUM(C:C)', {}],
    cell: ['J$1', { J1: 'SUM(C$1:C$5)' }],
    'cell beside the list': ['$J$4', { J4: 'SUM(C$1:C$5)' }],
    'cell below the list': ['J$9', { J9: 'SUM(C$1:C$5)' }],
    'sum of totals': ['J$1', { J1: 'J9+0', J9: 'SUM(C$1:C$5)' }],
    name: ['Total', {}, '<definedName name="Total">SUM(Bank!$C$1:$C$5)</definedName>'],
    'other sheet': ['Report!$J$1', {}],
  };
  const FORMS: Record<string, (total: string) => Form> = {
    'with its own amount': (t) => (r) => `${t}-SUM(C$1:C${r})+C${r}`,
    'with its own amount first': (t) => (r) => `C${r}+${t}-SUM($C$1:$C${r})`,
    'before its own amount': (t) => (r) => `${t}-SUM(C$1:C${r})`,
  };

  for (const [what, [total, bank, names = '']] of Object.entries(TOTALS))
    test(`refuses a new first record from a cell or a defined name: ${what}`, () => {
      for (const [form, f] of Object.entries(FORMS))
        for (const col of ['D', 'G']) {
          const cells = { ...AMOUNTS, ...bank, ...each(col, f(total)) };
          const at = (A1: string | number, more = '') =>
            outcomes(() => book(cells, { J1: T, A1 }, { names: names + more }));
          const label = [what, form, col];
          for (const link of [`Bank!${col}2`, `Bank!$${col}$2`, `Bank!${col}2*1`])
            expect([...label, link, ...at(link)]).toEqual([
              ...label,
              link,
              chain('Report!A1'),
              'ok',
              'ok',
              'ok',
            ]);
          const latest = `<definedName name="Latest">Bank!$${col}$2</definedName>`;
          expect([...label, at(0, latest)[0]]).toEqual([...label, chain('Latest')]);
          // With no link, the older balances stay right.
          expect([...label, ...at(0)]).toEqual([...label, ...OK]);
        }
    });

  test('refuses for net amounts, for a sum in another column, and for a rounded balance', () => {
    const link = (bank: Cells, A1: string) =>
      outcomes(() => book({ ...AMOUNTS, ...OUT, ...bank }, { A1 }))[0];
    const net = each(
      'G',
      (r) => `SUM(C$1:C$5)-SUM(D$1:D$5)-SUM(C$1:C${r})+SUM(D$1:D${r})+C${r}-D${r}`
    );
    expect(link(net, 'Bank!G2')).toBe(chain('Report!A1'));
    const far = {
      ...each('F', (r) => `C${r}-D${r}`),
      ...each('H', (r) => `SUM(F$1:F$5)-SUM(F$1:F${r})+F${r}`),
    };
    expect(link(far, 'Bank!H2')).toBe(chain('Report!A1'));
    const parts = {
      J1: 'SUM(C$1:C$5)',
      ...each('F', (r) => `SUM(C$1:C${r})`),
      ...each('G', (r) => `J$1-F${r}+C${r}`),
    };
    expect(link(parts, 'Bank!G2')).toBe(chain('Report!A1'));
    // The running sum of the first record is no latest balance.
    expect(link(parts, 'Bank!F2')).toBe('ok');
    const rounded = {
      ...each('G', (r) => `SUM(C$1:C$5)-SUM(C$1:C${r})+C${r}`),
      ...each('J', (r) => `ROUND(G${r},2)`),
    };
    expect(link(rounded, 'Bank!J2')).toBe(chain('Report!A1'));
  });

  test('refuses for the balance before the record, and for a computed next cell', () => {
    const at = (f: Form) =>
      outcomes(() => book({ ...AMOUNTS, ...each('D', f) }, { A1: 'Bank!D2' }));
    expect(at((r) => `SUM(C${r + 1}:C$6)`)[0]).toBe(chain('Report!A1'));
    expect(at((r) => `C${r}+N(INDEX(D${r + 1}:D$6,1))`)[0]).toBe(chain('Report!A1'));
  });

  test('a budget, a share, and a balance with the oldest record first keep their link', () => {
    for (const [f, bank] of [
      [(r: number) => `J$1-SUM(C$1:C${r})`, { J1: 500 }],
      [(r: number) => `SUM(C$1:C${r})/SUM(C$1:C$5)`, {}],
      [(r: number) => `J$1+SUM(C$1:C${r})`, { J1: 'J2+1', J2: 5 }],
      [(r: number) => `SUM(C$1:C$5)-SUM(C${r + 1}:C$6)`, {}],
      [(r: number) => `C${r}/SUM(C$1:C$5)`, {}],
    ] as const) {
      const make = () => book({ ...AMOUNTS, ...bank, ...each('G', f) }, { A1: 'Bank!G2' });
      expect([f(4), outcomes(make)[0]]).toEqual([f(4), 'ok']);
    }
  });

  test('the next step gives the right latest balance, one record after another', () => {
    const f =
      (last: number): Form =>
      (r) =>
        `SUM(C$1:C$${last})-SUM(C$1:C${r})+C${r}`;
    const store = book({ ...AMOUNTS, ...each('D', f(5)) }, { A1: 'Bank!D2' });
    let total = 150;
    for (const last of [6, 7, 8]) {
      expect(edit(store, insert(2), pay(2))).toBe(chain('Report!A1'));
      const steps = [
        clear('Report', 'A1'),
        insert(2),
        pay(2),
        set('Bank', 'D2', f(last)(2)),
        set('Report', 'A1', 'Bank!D2'),
      ];
      expect(edit(store, ...steps)).toBe('ok');
      total += NEW;
      expect(values(store, 'Report', ['A1'])).toEqual([total]);
      expect(values(store, 'Bank', [`D${last - 3}`, `D${last}`])).toEqual([150, 80]);
    }
    for (let k = 0; k < 3; k += 1) store.undo();
    expect(formulaOf(store.package, 'Report', 'A1')).toBe('Bank!D2');
    expect(values(store, 'Report', ['A1'])).toEqual([150]);
  });
});

describe('absolute single cells beside the filter', () => {
  const E: Cells = { E2: 10, E3: 20, E4: 40, E5: 80 };
  const outcome = (cells: Cells) => outcomes(() => book({ ...AMOUNTS, ...E }, cells));

  test('a balance that adds one in each step is refused, in each direction', () => {
    const down = { A2: 'Bank!$E$2', ...each('A', (r) => `A${r - 1}+Bank!$E$${r}`, [3, 4, 5]) };
    expect(outcome(down)).toEqual([3, 3, 4, 5].map((r) => chain(`Report!A${r}`)));
    const up = { A5: 'Bank!$E$5', ...each('A', (r) => `A${r + 1}+Bank!$E$${r}`, [2, 3, 4]) };
    expect(outcome(up)).toEqual([3, 3, 4, 5].map((r) => chain(`Report!A${r}`)));
  });

  test('a rate, a fee, and links to them stay allowed', () => {
    expect(outcome({ A1: 'A9*Bank!$E$2+Bank!$E$3' })).toEqual(OK);
    expect(outcome({ A1: 'Bank!$E$2', A2: 'Bank!$E$3' })).toEqual(OK);
    expect(outcome(each('A', (r) => `B${r}*Bank!$E$2`))).toEqual(OK);
  });
});
