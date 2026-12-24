// A balance that takes the records on the other side of it from a total, in a list with a sheet
// filter (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2). A new record must not change
// the balance of an older record, or the store must refuse the insert (`structure/record-ends.ts`).

import { describe, expect, test } from 'bun:test';
import { readXlsx } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import type { WorkbookOp } from '../store/ops.ts';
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
  label,
} from './structure-filter-helpers.ts';

const ROWS = [2, 3, 4, 5];
const OK = ['ok', 'ok', 'ok', 'ok'];
type Form = (r: number) => string;
const each = (col: string, f: Form, rows = ROWS): Cells =>
  Object.fromEntries(rows.map((r) => [`${col}${r}`, f(r)]));
const set = (ref: string, text: string, sheet = 'Bank'): WorkbookOp => ({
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
const clear = (ref: string, sheet = 'Bank'): WorkbookOp => ({ op: 'clearValues', sheet, ref });
type Store = ReturnType<typeof book>;
const reopened = (store: Store) => {
  const read = readXlsx(saveXlsx(store.package));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
};
const column = (store: Store, col: string, rows: readonly number[]) => {
  const pkg = reopened(store);
  return rows.map((r) => valueOf(pkg, 'Bank', `${col}${r}`));
};
const refusal = (store: Store, ops: readonly WorkbookOp[]) => {
  const r = store.transact(ops);
  return r.ok ? 'ok' : `${r.rejection.code} ${r.rejection.about?.name}`;
};

/** The newest record first: D4 is the total without the records above row 4. */
const newer: Form = (r) => `SUM(C$1:C$5)-SUM(C$1:C${r - 1})`;
/** The oldest record first: D3 is the total without the records below row 3. */
const later: Form = (r) => `SUM(C$1:C$5)-SUM(C${r + 1}:C$6)`;
const TOTAL: Cells = { J1: 'SUM(C$1:C$5)' };

describe('with the newest record first, a total without the newer records', () => {
  test('refuses each record, in the list and beside it', () => {
    for (const col of ['D', 'E', 'F', 'G'])
      expect(outcomes(() => book({ ...AMOUNTS, ...each(col, newer) }))).toEqual(
        ROWS.map((r) => ends(`Bank!${col}${r}`))
      );
  });

  test('refuses in each way to write the ranges', () => {
    const forms: readonly Form[] = [
      (r) => `SUM(C1:C5)-SUM(C1:C${r - 1})`,
      (r) => `SUM($C$1:$C$5)-SUM($C$1:$C$${r - 1})`,
      (r) => `SUM(Bank!C$1:C$30)-SUM(Bank!C$1:C${r - 1})`,
      (r) => `SUM(C$1:C$5)-SUM(C$1:C${r - 1})-C${r}`,
      (r) => `-SUM(C$1:C${r - 1})+SUM(C$1:C$5)`,
    ];
    for (const f of forms)
      expect([f(4), ...outcomes(() => book({ ...AMOUNTS, ...each('D', f) }))]).toEqual([
        f(4),
        ...ROWS.map((r) => ends(`Bank!D${r}`)),
      ]);
    const shared: Cells = {
      D2: `<f t="shared" si="0" ref="D2:D5">${newer(2)}</f>`,
      ...Object.fromEntries([3, 4, 5].map((r) => [`D${r}`, '<f t="shared" si="0"/>'])),
    };
    expect(outcomes(() => book({ ...AMOUNTS, ...shared }))).toEqual(
      ROWS.map((r) => ends(`Bank!D${r}`))
    );
  });

  test('refuses for net amounts in a column that does not touch the list', () => {
    const net = { D2: 1, D3: 2, D4: 4, D5: 8, ...each('F', (r) => `C${r}-D${r}`) };
    const cells = each('H', (r) => `SUM(F$1:F$5)-SUM(F$1:F${r - 1})`);
    expect(outcomes(() => book({ ...AMOUNTS, ...net, ...cells }))).toEqual(
      ROWS.map((r) => ends(`Bank!H${r}`))
    );
  });

  test('refuses at the first record too when the total is in another cell', () => {
    for (const J1 of ['SUM(C$1:C$5)', 150]) {
      const cells = { ...AMOUNTS, J1, ...each('D', (r) => `J$1-SUM(C$1:C${r - 1})`) };
      expect(outcomes(() => book(cells))).toEqual(ROWS.map((r) => ends(`Bank!D${r}`)));
    }
  });

  test('a refusal writes nothing, alone or in a batch, and the file keeps each balance', () => {
    const store = book({ ...AMOUNTS, ...each('D', newer) });
    const before = store.package;
    for (const ops of [[insert(4)], [insert(4), pay(4)], [pay(2, 7), insert(4)]]) {
      expect(refusal(store, ops)).toBe(ends('Bank!D4'));
      expect([store.package === before, store.canUndo, store.canRedo]).toEqual([
        true,
        false,
        false,
      ]);
    }
    expect(column(store, 'D', ROWS)).toEqual([150, 140, 120, 80]);
    // The refused edit leaves the store ready for the next one.
    expect(refusal(store, [pay(5, 90)])).toBe('ok');
    expect(column(store, 'D', ROWS)).toEqual([160, 150, 130, 90]);
  });

  test('the next step of the message keeps each older balance, also for a second record', () => {
    for (const at of ROWS) {
      const store = book({ ...AMOUNTS, ...each('D', newer) });
      const entered = (r: number, last: number) => `SUM(C$1:C$${last})-SUM(C$1:C${r - 1})`;
      expect(
        refusal(store, [
          clear(`D${at}`),
          insert(at),
          pay(at),
          set(`D${at + 1}`, entered(at + 1, 6)),
        ])
      ).toBe('ok');
      const old = [150, 140, 120, 80].map((n, k) => (k + 2 < at ? n + NEW : n));
      expect([
        at,
        ...column(
          store,
          'D',
          ROWS.map((r) => after(at, r))
        ),
      ]).toEqual([at, ...old]);
      // The balance of the new record is still empty. A second one at the same row changes no
      // older balance.
      expect(refusal(store, [insert(at), pay(at, 1)])).toBe('ok');
      expect([
        at,
        ...column(
          store,
          'D',
          ROWS.map((r) => (r < at ? r : r + 2))
        ),
      ]).toEqual([at, ...old.map((n, k) => (k + 2 < at ? n + 1 : n))]);
      store.undo();
      store.undo();
      expect(column(store, 'D', ROWS)).toEqual([150, 140, 120, 80]);
    }
  });

  test('an empty row next to the new one changes nothing', () => {
    const cells: Cells = { C2: 10, C3: 20, C5: 80, B4: 1 };
    const f = { D2: newer(2), D3: newer(3), D5: 'SUM(C$1:C$5)-SUM(C$1:C3)' };
    expect(outcomes(() => book({ ...cells, ...f })).slice(2)).toEqual([
      ends('Bank!D5'),
      ends('Bank!D5'),
    ]);
  });
});

test('with the oldest record first, a total without the later records refuses each one', () => {
  for (const col of ['D', 'F'])
    for (const f of [later, (r: number) => `SUM(C1:C5)-SUM(C${r + 1}:C6)`]) {
      const make = () => book({ ...AMOUNTS, ...each(col, f) });
      expect(outcomes(make)).toEqual(['ok', ...[2, 3, 4].map((r) => starts(`Bank!${col}${r}`))]);
      // At the first record, each later balance takes the new amount.
      const { pkg } = insertAt(make, 2);
      expect([3, 4, 5, 6].map((r) => valueOf(pkg!, 'Bank', `${col}${r}`))).toEqual([
        1010, 1030, 1070, 1150,
      ]);
    }
});

test('an opening balance from the header row refuses a new first record', () => {
  for (const f of [(r: number) => `SUM(C$1:C${r - 1})`, (r: number) => `J$2+SUM(C$1:C${r - 1})`])
    expect(outcomes(() => book({ ...AMOUNTS, J2: 5, ...each('F', f) }))).toEqual(
      ROWS.map((r) => ends(`Bank!F${r}`))
    );
});

describe('forms that stay right', () => {
  /** The records that the balance of the record `r` holds. */
  type Holds = (k: number, r: number) => boolean;
  const right = (f: Form, holds: Holds, extra: Cells = {}) => {
    for (const col of ['D', 'G']) {
      const make = () => book({ ...AMOUNTS, ...extra, ...each(col, f) });
      expect([f(4), col, ...outcomes(make)]).toEqual([f(4), col, ...OK]);
      for (const at of ROWS) {
        const { pkg } = insertAt(make, at);
        for (const old of ROWS) {
          const r = after(at, old);
          const sum = [2, 3, 4, 5, 6]
            .filter((k) => holds(k, r))
            .reduce((n, k) => n + valueOf(pkg!, 'Bank', `C${k}`), 0);
          expect([f(4), at, r, valueOf(pkg!, 'Bank', `${col}${r}`)]).toEqual([f(4), at, r, sum]);
        }
      }
    }
  };

  test('a range that ends in its own row', () => {
    right(
      (r) => `SUM(C$1:C$5)-SUM(C$1:C${r})+C${r}`,
      (k, r) => k >= r
    );
    right(
      (r) => `J$1-SUM(C$1:C${r})+C${r}`,
      (k, r) => k >= r,
      TOTAL
    );
    right(
      (r) => `SUM(C$1:C$5)-SUM(C$1:C${r})`,
      (k, r) => k > r
    );
    right(
      (r) => `SUM(C$1:C$5)-SUM(C${r}:C$5)`,
      (k, r) => k < r
    );
  });

  test('two records at row 4 with a balance that adds its own record again', () => {
    const f: Form = (r) => `SUM(C$1:C$5)-SUM(C$1:C${r})+C${r}`;
    const store = book({ ...AMOUNTS, ...each('D', f) });
    expect(refusal(store, [insert(4), pay(4)])).toBe('ok');
    expect(refusal(store, [insert(4), pay(4, 1)])).toBe('ok');
    expect(column(store, 'D', [2, 3, 4, 5, 6, 7])).toEqual([1151, 1141, 0, 0, 120, 80]);
  });

  test('a share, and a total less one group beside the list', () => {
    const forms: readonly Form[] = [
      (r) => `SUM(C$1:C${r})/SUM(C$1:C$5)`,
      (r) => `SUM(C${r}:C$5)/SUM(C$1:C$5)`,
      (r) => `C${r}/SUM(C$1:C$5)`,
    ];
    for (const f of forms)
      expect([f(4), ...outcomes(() => book({ ...AMOUNTS, ...each('F', f) }))]).toEqual([
        f(4),
        ...OK,
      ]);
    for (const H4 of ['SUM(C$1:C$5)-SUM(C$2:C$3)', 'SUM(C1:C5)-SUM(C2:C3)']) {
      const make = () => book({ ...AMOUNTS, H4 });
      expect(outcomes(make).slice(1)).toEqual(['ok', 'ok', 'ok']);
      expect(valueOf(insertAt(make, 4).pkg!, 'Bank', 'H5')).toBe(120 + NEW);
    }
  });

  test('a column with no link to the list', () => {
    const N: Cells = { N2: 1, N3: 2, N4: 3, N5: 4 };
    const cells = each('P', (r) => `SUM(N$1:N$5)-SUM(N$1:N${r - 1})`);
    expect(outcomes(() => book({ ...AMOUNTS, ...N, ...cells }))).toEqual(OK);
  });

  test('a balance with the newest record first and its link keep their outcome', () => {
    const newest = each('E', (r) => `SUM(C${r}:C$5)`);
    expect(outcomes(() => book({ ...AMOUNTS, ...newest }))).toEqual(OK);
    expect(outcomes(() => book({ ...AMOUNTS, ...newest }, { A1: 'Bank!E2' }))).toEqual([
      chain('Report!A1'),
      'ok',
      'ok',
      'ok',
    ]);
  });
});

describe('on another sheet', () => {
  const on = (f: Form, by = 0): Cells =>
    Object.fromEntries(ROWS.map((r) => [`A${r + by}`, f(r).replace(/C\$1|C\d|J\$/g, 'Bank!$&')]));

  test('a filled balance without the newer or the later records refuses', () => {
    for (const by of [0, 3]) {
      const at = (f: Form, extra: Cells = {}) =>
        outcomes(() => book({ ...AMOUNTS, ...extra }, on(f, by)));
      const each4 = ROWS.map((r) => ends(`Report!A${r + by}`));
      expect(at(newer)).toEqual(each4);
      expect(at((r) => `J$1-SUM(C$1:C${r - 1})`, TOTAL)).toEqual(each4);
      expect(at(later)).toEqual(['ok', ...[2, 3, 4].map((r) => starts(`Report!A${r + by}`))]);
    }
  });

  test('a row of cells refuses too', () => {
    const cells: Cells = Object.fromEntries(
      ['B', 'C', 'D', 'E'].map((col, k) => [
        `${col}2`,
        `SUM(Bank!$C$1:$C$5)-SUM(Bank!$C$1:$C$${k + 1})`,
      ])
    );
    expect(outcomes(() => book(AMOUNTS, cells))).toEqual(
      ['B', 'C', 'D', 'E'].map((col) => ends(`Report!${col}2`))
    );
  });

  test('a share and the rest of a budget refuse, and separate totals stay allowed', () => {
    for (const f of [
      (r: number) => `SUM(C$1:C${r})/SUM(C$1:C$5)`,
      (r: number) => `SUM(C$1:C$5)-SUM(C$1:C${r})`,
      (r: number) => `J$1-SUM(C$1:C${r})`,
    ])
      expect([
        f(4),
        ...outcomes(() => book({ ...AMOUNTS, J1: 500 }, { A1: label('Rest'), ...on(f) })),
      ]).toEqual([f(4), 'ok', ...[2, 3, 4].map((r) => ends(`Report!A${r}`))]);
    // One total less the first group, next to a total of the list.
    const two = { A1: 'SUM(Bank!C$1:C$5)', A2: 'SUM(Bank!C$1:C$5)-SUM(Bank!C$1:C$3)' };
    expect(outcomes(() => book(AMOUNTS, two))).toEqual(OK);
  });
});
