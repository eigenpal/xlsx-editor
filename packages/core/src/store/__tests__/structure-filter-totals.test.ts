// A record inserted into a sheet filter (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1,
// 18.3.1.2) must reach each running balance and total, or the store must refuse the insert
// (`structure/record-watch.ts`).

import { describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { attr, child } from '../package/query.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { columnLetters } from '../cell-ref.ts';
import { definedNames, op, sheetRoot, storeOf } from './structure-helpers.ts';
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

interface Layout {
  readonly what: string;
  readonly make: () => WorkbookDocumentStore;
  /** The outcome of an insert at rows 2, 3, 4, and 5. */
  readonly outcomes: readonly string[];
  /** The cell that must hold the sum of all records after an accepted insert. */
  readonly total: readonly [sheet: 'Bank' | 'Report', col: string, row: number];
}

const balance = (f: (r: number) => string, col = 'D'): Cells => ({
  ...AMOUNTS,
  [`${col}2`]: 'C2',
  ...Object.fromEntries([3, 4, 5].map((r) => [`${col}${r}`, f(r)])),
});
const sharedBalance: Cells = {
  ...AMOUNTS,
  D2: 'C2',
  D3: '<f t="shared" si="0" ref="D3:D5">D2+C3</f>',
  D4: '<f t="shared" si="0"/>',
  D5: '<f t="shared" si="0"/>',
};

const LAYOUTS: readonly Layout[] = [
  {
    what: 'a running balance',
    make: () => book(balance((r) => `D${r - 1}+C${r}`)),
    outcomes: [chain('Bank!D3'), chain('Bank!D3'), chain('Bank!D4'), chain('Bank!D5')],
    total: ['Bank', 'D', 5],
  },
  {
    what: 'a running balance as a shared formula',
    make: () => book(sharedBalance),
    outcomes: [chain('Bank!D3'), chain('Bank!D3'), chain('Bank!D4'), chain('Bank!D5')],
    total: ['Bank', 'D', 5],
  },
  {
    what: 'a running balance with absolute references and sheet names',
    make: () => book(balance((r) => `Bank!$D$${r - 1}+Bank!$C$${r}`)),
    outcomes: [chain('Bank!D3'), chain('Bank!D3'), chain('Bank!D4'), chain('Bank!D5')],
    total: ['Bank', 'D', 5],
  },
  {
    what: 'a running balance in a column outside the filter',
    make: () => book(balance((r) => `F${r - 1}+C${r}`, 'F')),
    outcomes: [chain('Bank!F3'), chain('Bank!F3'), chain('Bank!F4'), chain('Bank!F5')],
    total: ['Bank', 'F', 5],
  },
  {
    what: 'a running balance on another sheet',
    make: () =>
      book(AMOUNTS, { B2: 'Bank!C2', B3: 'B2+Bank!C3', B4: 'B3+Bank!C4', B5: 'B4+Bank!C5' }),
    outcomes: [chain('Report!B3'), chain('Report!B3'), chain('Report!B3'), chain('Report!B4')],
    total: ['Report', 'B', 5],
  },
  {
    what: 'a balance that adds the range above it',
    make: () => book(balance((r) => `SUM(C$2:C${r - 1})+C${r}`)),
    outcomes: [chain('Bank!D3'), chain('Bank!D3'), ends('Bank!D4'), ends('Bank!D5')],
    total: ['Bank', 'D', 5],
  },
  {
    what: 'a cumulative total',
    make: () => book({ ...balance((r) => `SUM($C$2:C${r})`), D2: 'SUM($C$2:C2)' }),
    outcomes: [starts('Bank!D3'), 'ok', 'ok', 'ok'],
    total: ['Bank', 'D', 5],
  },
  {
    what: 'a cumulative total from the header row',
    make: () => book({ ...balance((r) => `SUM(C$1:C${r})`), D2: 'SUM(C$1:C2)' }),
    outcomes: ['ok', 'ok', 'ok', 'ok'],
    total: ['Bank', 'D', 5],
  },
  {
    what: 'a cumulative total on another sheet',
    make: () =>
      book(AMOUNTS, {
        A1: label('Balance'),
        A2: 'SUM(Bank!C$1:C2)',
        A3: 'SUM(Bank!C$1:C3)',
        A4: 'SUM(Bank!C$1:C4)',
        A5: 'SUM(Bank!C$1:C5)',
      }),
    // Each cell can be the opening balance of the next record (`structure-filter-unclear.test.ts`).
    outcomes: ['ok', ends('Report!A2'), ends('Report!A3'), ends('Report!A4')],
    total: ['Report', 'A', 5],
  },
  {
    what: 'a total row inside the filter',
    make: () => book({ C2: 10, C3: 20, C4: 40, C5: 'SUM(C2:C4)' }),
    outcomes: [starts('Bank!C5'), 'ok', 'ok', ends('Bank!C5')],
    total: ['Bank', 'C', 5],
  },
  {
    what: 'a total on another sheet that ends above the total row',
    make: () => book({ C2: 10, C3: 20, C4: 40 }, { A1: 'SUM(Bank!$C$2:$C$4)' }),
    outcomes: [starts('Report!A1'), 'ok', 'ok', ends('Report!A1')],
    total: ['Report', 'A', 1],
  },
  {
    what: 'a total on another sheet from two joined cells',
    make: () => book({ C2: 10, C3: 20, C4: 40 }, { A1: 'SUM(Bank!C2:Bank!C4)' }),
    outcomes: [starts('Report!A1'), 'ok', 'ok', ends('Report!A1')],
    total: ['Report', 'A', 1],
  },
  {
    what: 'a total below the filter',
    make: () => book({ ...AMOUNTS, C6: 'SUM(C2:C5)' }),
    outcomes: [starts('Bank!C6'), 'ok', 'ok', 'ok'],
    total: ['Bank', 'C', 6],
  },
  {
    what: 'a cumulative total with the newest record first, in the new row too',
    make: () => book({ ...balance((r) => `SUM(C${r}:C$5)`), D2: 'SUM(C2:C$5)', F1: 'SUM(C1:C5)' }),
    outcomes: ['ok', 'ok', 'ok', 'ok'],
    total: ['Bank', 'F', 1],
  },
  {
    what: 'a total beside the first record',
    make: () => book({ ...AMOUNTS, F2: 'SUM(C2:C5)' }),
    outcomes: [starts('Bank!F2'), 'ok', 'ok', 'ok'],
    total: ['Bank', 'F', 2],
  },
  {
    what: 'a total of single cells',
    make: () => book(AMOUNTS, { A1: 'Bank!C2+Bank!C3+Bank!C4+Bank!C5' }),
    outcomes: Array<string>(4).fill(chain('Report!A1')),
    total: ['Report', 'A', 1],
  },
  {
    what: 'a total of a range and the single cell after it',
    make: () => book({ C2: 10, C3: 20, C4: 40 }, { A1: 'SUM(Bank!C2:C3)+Bank!C4' }),
    outcomes: [starts('Report!A1'), 'ok', ends('Report!A1'), chain('Report!A1')],
    total: ['Report', 'A', 1],
  },
  {
    what: 'a total of the first single cell and the range after it',
    make: () => book(AMOUNTS, { A1: 'Bank!C2+SUM(Bank!C3:C5)' }),
    outcomes: [chain('Report!A1'), starts('Report!A1'), 'ok', 'ok'],
    total: ['Report', 'A', 1],
  },
  {
    what: 'a total of two groups in one formula',
    make: () => book(AMOUNTS, { A1: 'SUM(Bank!C2:C3,Bank!C4:C5)' }),
    outcomes: [starts('Report!A1'), 'ok', ends('Report!A1'), 'ok'],
    total: ['Report', 'A', 1],
  },
  {
    what: 'a total with a range that covers single reads',
    make: () => book(AMOUNTS, { A1: 'SUM(Bank!C1:C5)-Bank!C3-Bank!C4+Bank!C3+Bank!C4' }),
    outcomes: ['ok', 'ok', 'ok', 'ok'],
    total: ['Report', 'A', 1],
  },
];

describe('a new record reaches each balance and total, or the insert is refused', () => {
  for (const { what, make, outcomes: expected, total } of LAYOUTS)
    test(what, () => {
      expect(outcomes(make)).toEqual([...expected]);
      const [sheet, col, r] = total;
      const old = valueOf(make().package, sheet, `${col}${r}`);
      for (const at of [2, 3, 4, 5]) {
        const { pkg } = insertAt(make, at);
        if (!pkg) continue;
        const moved = `${col}${sheet === 'Bank' ? after(at, r) : r}`;
        expect([at, valueOf(pkg, sheet, moved)]).toEqual([at, old + NEW]);
      }
    });

  test('the evaluator finds the omission when no filter is on the sheet', () => {
    // The general edge rule of design D4 still applies there, so the evaluator must see less.
    const make = () => book(sharedBalance, {}, { filter: '' });
    const { pkg } = insertAt(make, 4);
    expect(valueOf(pkg!, 'Bank', 'D6')).toBe(150);
  });
});

describe('forms next to these', () => {
  test('a balance with the newest record first', () => {
    const newest: Cells = { ...AMOUNTS, D2: 'D3+C2', D3: 'D4+C3', D4: 'D5+C4', D5: 'C5' };
    const make = () => book(newest);
    expect(outcomes(make)).toEqual(['ok', chain('Bank!D2'), chain('Bank!D3'), chain('Bank!D4')]);
    // Above the first record, each earlier balance keeps its value. The new balance is empty.
    const { pkg } = insertAt(make, 2);
    expect([2, 3, 4, 5, 6].map((r) => valueOf(pkg!, 'Bank', `D${r}`))).toEqual([
      0, 150, 140, 120, 80,
    ]);
  });

  test('a balance that skips an empty row', () => {
    const make = () => book({ C2: 10, C3: 20, C5: 80, D2: 'C2', D3: 'D2+C3', D5: 'D3+C5' });
    expect(outcomes(make).slice(2)).toEqual([chain('Bank!D5'), chain('Bank!D5')]);
  });

  test('two group totals refuse a record between them, and take one inside a group', () => {
    const make = () => book(AMOUNTS, { A1: 'SUM(Bank!C2:C3)', A3: 'SUM(Bank!C4:C5)' });
    expect(outcomes(make)).toEqual([starts('Report!A1'), 'ok', ends('Report!A1'), 'ok']);
  });

  test('a range beside a larger one that is not cumulative is still refused', () => {
    const make = () => book(AMOUNTS, { A1: 'SUM(Bank!C2:C3)', A2: 'SUM(Bank!C2:C5)' });
    expect(outcomes(make)[2]).toBe(ends('Report!A1'));
  });

  test('a neighbor explains a range only when it adds the next record to the same range', () => {
    // A moving window, and a total from the header beside a total from the first record.
    const windows = { A1: 'SUM(Bank!C2:C3)', A2: 'SUM(Bank!C3:C4)', A3: 'SUM(Bank!C4:C5)' };
    expect(outcomes(() => book(AMOUNTS, windows))[2]).toBe(ends('Report!A1'));
    const both = { A1: 'SUM(Bank!C2:C5)', A2: 'SUM(Bank!C1:C5)' };
    expect(outcomes(() => book(AMOUNTS, both))[0]).toBe(starts('Report!A1'));
  });

  test('one formula with a balance and the next amount in different columns', () => {
    const make = (f: string) => () =>
      book(
        balance((r) => `SUM(C$1:C${r})`),
        { A1: f }
      );
    expect(outcomes(make('Bank!D3+Bank!C4'))).toEqual(['ok', 'ok', chain('Report!A1'), 'ok']);
    // A neighbor explains the first range, but not the sum of the range and the next amount.
    const report = { A1: 'SUM(Bank!C$2:C3)+Bank!C4', A2: 'SUM(Bank!C$2:C4)' };
    expect(outcomes(() => book(AMOUNTS, report))[2]).toBe(ends('Report!A1'));
  });

  test('the total of the records before each record refuses, also with its neighbors', () => {
    const make = () => book(balance((r) => `SUM(C$2:C${r - 1})`));
    expect(outcomes(make).slice(1)).toEqual([chain('Bank!D3'), ends('Bank!D4'), ends('Bank!D5')]);
  });

  test('a computed end of a range', () => {
    const f = (text: string) => outcomes(() => book(AMOUNTS, { A1: text }));
    expect(f('SUM(Bank!C2:INDEX(Bank!C:C,5))')).toEqual([starts('Report!A1'), 'ok', 'ok', 'ok']);
    expect(f('SUM(INDEX(Bank!C:C,2):Bank!C4)')).toEqual(['ok', 'ok', 'ok', ends('Report!A1')]);
  });

  test('defined names follow the same rules, with the name in the refusal', () => {
    const make = (ref: string) => () =>
      book(AMOUNTS, {}, { names: `<definedName name="Paid">${ref}</definedName>` });
    expect(outcomes(make('Bank!$C$2:$C$4'))).toEqual([starts('Paid'), 'ok', 'ok', ends('Paid')]);
    expect(outcomes(make('Bank!$C$1:$C$5'))).toEqual(['ok', 'ok', 'ok', 'ok']);
    const store = make('Bank!$C$1:$C$5')();
    expect(store.transact([insert(2)]).ok).toBe(true);
    expect(definedNames(store.package)['Paid']).toBe('Bank!$C$1:$C$6');
  });

  test('a formula in markup compatibility content is refused for the same reason', () => {
    const wrapped = (f: string) =>
      `<c r="A1"><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:z="urn:example:z" Requires="z"><f>${f}</f></mc:Choice><mc:Fallback><f>${f}</f></mc:Fallback></mc:AlternateContent><v>1</v></c>`;
    const make = (f: string) => () =>
      storeOf({
        sheets: [
          {
            name: 'Bank',
            rows: [1, 2, 3, 4, 5].map((r) => row(r, [c(`C${r}`, r)])).join(''),
            beforeMerges: '<autoFilter ref="A1:D5"/>',
          },
          { name: 'Report', rows: row(1, [wrapped(f)]) },
        ],
      });
    // The text of this range does not change, so no other check sees the omission.
    expect(outcomes(make('SUM(Bank!C1:C4)'))[3]).toBe(ends('Report!A1'));
    expect(insertAt(make('SUM(Bank!C1:C5)'), 3).refused?.code).toBe('structure-blocked');
  });
});

describe('safe references', () => {
  const kept = (cells: Cells, report: Cells = {}) => outcomes(() => book(cells, report));

  test('one record, whole columns, and the header stay allowed', () => {
    for (const f of ['Bank!C3', 'Bank!$C$3*2', 'SUM(Bank!A3:D3)', 'SUM(Bank!C:C)', 'Bank!C1'])
      expect([f, ...kept(AMOUNTS, { A1: f })]).toEqual([f, 'ok', 'ok', 'ok', 'ok']);
    expect(kept(AMOUNTS, { A1: 'COUNTA(Bank!A1:D1)', A2: 'Bank!C2', A3: 'Bank!C5' })).toEqual([
      'ok',
      'ok',
      'ok',
      'ok',
    ]);
  });

  test('a formula of each record on its own row stays allowed', () => {
    const own = Object.fromEntries([2, 3, 4, 5].map((r) => [`D${r}`, `C${r}/SUM(C$1:C$5)`]));
    expect(kept({ ...AMOUNTS, ...own })).toEqual(['ok', 'ok', 'ok', 'ok']);
  });

  test('a record that reverses an earlier one is refused only next to it', () => {
    expect(kept({ ...AMOUNTS, C5: '-C3' })).toEqual(['ok', 'ok', chain('Bank!C5'), 'ok']);
  });

  test('a second list with an empty column before it keeps the general rule', () => {
    const side = { G2: 1, G3: 'G2+1', G4: 'G3+1', G5: 'G4+1', H1: 'SUM(G2:G4)' };
    expect(kept({ ...AMOUNTS, ...side })).toEqual(['ok', 'ok', 'ok', 'ok']);
  });

  test('an insert at the header or below the list reads no balance', () => {
    for (const at of [1, 6]) {
      const store = book(balance((r) => `D${r - 1}+C${r}`));
      expect(store.transact([insert(at)]).ok).toBe(true);
    }
  });
});

test('a refused insert in a batch writes nothing, and the rest of the batch stays out', () => {
  const store = book(balance((r) => `D${r - 1}+C${r}`));
  const before = store.package;
  const value = { type: 'number', value: 5 } as const;
  const ops: WorkbookOp[] = [
    { op: 'setCellValue', sheet: 'Bank', ref: 'C2', value },
    insert(4),
    insert(7),
  ];
  const r = store.transact(ops);
  expect(r.ok ? 'ok' : r.rejection.code).toBe('filter-record-chain');
  expect(store.package).toBe(before);
});

describe('a balance with the newest record first', () => {
  const newest = (last: number): Cells =>
    Object.fromEntries(
      Array.from({ length: last - 1 }, (_, i) => [`D${i + 2}`, `SUM(C${i + 2}:C$${last})`])
    );

  test('a new first record keeps each older balance, and the filled formula has the new sum', () => {
    const store = book({ ...AMOUNTS, ...newest(5) });
    const edits: WorkbookOp[] = [
      insert(2),
      { op: 'setCellValue', sheet: 'Bank', ref: 'C2', value: { type: 'number', value: NEW } },
      {
        op: 'setCellValue',
        sheet: 'Bank',
        ref: 'D2',
        value: { type: 'formula', text: 'SUM(C2:C$6)' },
      },
    ];
    expect(store.transact(edits).ok).toBe(true);
    expect([2, 3, 4, 5, 6].map((r) => valueOf(store.package, 'Bank', `D${r}`))).toEqual([
      1150, 150, 140, 120, 80,
    ]);
  });

  test('two records are enough, and one record or a total beside the list is not', () => {
    const list = (last: number, cells: Cells) => () =>
      book(cells, {}, { filter: `<autoFilter ref="A1:D${last}"/>` });
    expect(insertAt(list(3, { C2: 10, C3: 20, ...newest(3) }), 2).refused).toBeUndefined();
    expect(insertAt(list(2, { C2: 10, ...newest(2) }), 2).refused?.code).toBe(
      'filter-record-chain'
    );
    // The cell below holds no balance, or the balance is beside it and not below it.
    expect(outcomes(() => book({ ...AMOUNTS, D2: 'SUM(C2:C5)' }))[0]).toBe(starts('Bank!D2'));
    const beside = { ...AMOUNTS, D2: 'SUM(C2:C5)', E2: 'SUM(C3:C5)' };
    expect(outcomes(() => book(beside))[0]).toBe(starts('Bank!D2'));
  });
});

describe('a range of one record', () => {
  const one =
    (cells: Cells, report: Cells = {}, names?: string) =>
    () =>
      book({ C2: 10, ...cells }, report, {
        filter: '<autoFilter ref="A1:D2"/>',
        ...(names ? { names } : {}),
      });

  test('refuses a record above the only record, whatever holds it', () => {
    for (const f of [
      'SUM(Bank!C2:C2)',
      'SUM(Bank!$C$2:$C$2)',
      'SUM(Bank!C2:Bank!C2)',
      'SUM(Bank!C$2:C2)',
    ])
      expect([f, insertAt(one({}, { A1: f }), 2).refused?.code]).toEqual([
        f,
        'filter-record-chain',
      ]);
    expect(insertAt(one({ F2: 'SUM(C2:C2)' }), 2).refused?.about?.name).toBe('Bank!F2');
    const name = '<definedName name="Paid">Bank!$C$2:$C$2</definedName>';
    expect(insertAt(one({}, {}, name), 2).refused?.about?.name).toBe('Paid');
  });

  test('of a group in a longer list refuses a record on each side', () => {
    const make = () => book(AMOUNTS, { A1: 'SUM(Bank!C4:C4)' });
    expect(outcomes(make)).toEqual(['ok', 'ok', chain('Report!A1'), chain('Report!A1')]);
  });

  test('from the header row takes the record, and so does the first row of a cumulative total', () => {
    const { pkg } = insertAt(one({}, { A1: 'SUM(Bank!C1:C2)' }), 2);
    expect(valueOf(pkg!, 'Report', 'A1')).toBe(1010);
    const own = balance((r) => `SUM(C$2:C${r})`);
    expect(outcomes(() => book({ ...own, D2: 'SUM(C$2:C2)' })).slice(1)).toEqual([
      'ok',
      'ok',
      'ok',
    ]);
  });

  test('on the row of its own record is no list', () => {
    const own = Object.fromEntries([2, 3, 4, 5].map((r) => [`D${r}`, `SUM(C${r}:C${r})`]));
    expect(outcomes(() => book({ ...AMOUNTS, ...own }))).toEqual(['ok', 'ok', 'ok', 'ok']);
    const net = Object.fromEntries([2, 3, 4, 5].map((r) => [`D${r}`, `SUM(B${r}:C${r})`]));
    expect(outcomes(() => book({ ...AMOUNTS, ...net }))).toEqual(['ok', 'ok', 'ok', 'ok']);
  });
});

describe('formulas that lose no record', () => {
  const ok = ['ok', 'ok', 'ok', 'ok'];
  const each = (f: (r: number) => string, from = 2): Cells =>
    Object.fromEntries([2, 3, 4, 5].filter((r) => r >= from).map((r) => [`D${r}`, f(r)]));

  test('a fixed rate on any row beside the list, in a column that touches it or not', () => {
    for (const col of ['E', 'H'])
      for (const at of [1, 2, 3, 4, 5]) {
        const make = () =>
          book({ ...AMOUNTS, ...each((r) => `C${r}*$${col}$${at}`), [`${col}${at}`]: 2 });
        expect([col, at, ...outcomes(make)]).toEqual([col, at, ...ok]);
        for (const row of [2, 3, 4, 5]) {
          const { pkg } = insertAt(make, row);
          expect(valueOf(pkg!, 'Bank', `D${after(row, 5)}`)).toBe(160);
        }
      }
  });

  test('a rate and a fee in one column, and a total below them', () => {
    const cells = { ...AMOUNTS, ...each((r) => `C${r}*$H$2+$H$3`), H2: 2, H3: 1 };
    expect(outcomes(() => book(cells))).toEqual(ok);
    // The total in column H reads the records, but the rate above it does not.
    expect(outcomes(() => book({ ...cells, H5: 'SUM(D1:D5)' }))).toEqual(ok);
    expect(outcomes(() => book({ ...cells, H2: '1+1' }))).toEqual(ok);
    expect(outcomes(() => book(AMOUNTS, { A1: 'A9*Bank!$H$2+Bank!$H$3' }))).toEqual(ok);
  });

  test('a $ cell that is added to its column is a part of a total, not a fixed value', () => {
    const E = { E2: 1, E3: 2, E4: 4, E5: 8 };
    const at = (cells: Cells) => outcomes(() => book({ ...AMOUNTS, ...E, ...cells }));
    expect(at({ G3: '$C$2+SUM(C3:C5)' })[0]).toBe(chain('Bank!G3'));
    expect(at({ G4: '$C$2+C3+C4+C5' })[0]).toBe(chain('Bank!G4'));
    expect(at({ G2: '$C$2+$C$3+$C$4+$C$5' })).toEqual(Array<string>(4).fill(chain('Bank!G2')));
    expect(at({ C7: 'E2+$E$3+$E$4+$E$5' })).toEqual(Array<string>(4).fill(chain('Bank!C7')));
    expect(at({ C7: '$E$2+SUM(E3:E5)' }).slice(0, 2)).toEqual([
      chain('Bank!C7'),
      starts('Bank!C7'),
    ]);
    // A rate and a fee in the column that touches the filter are fixed.
    expect(at(each((r) => `C${r}*$E$2+$E$3`))).toEqual(ok);
  });

  test('a share of the first record', () => {
    expect(outcomes(() => book({ ...AMOUNTS, ...each((r) => `C${r}/C$2`) }))).toEqual(ok);
    const amounts = Object.fromEntries([2, 3, 4, 5].map((r) => [`C${r}`, `A${r}*B${r}`]));
    expect(outcomes(() => book({ ...amounts, ...each((r) => `C${r}/C$2`) }))).toEqual(ok);
  });

  test('a comparison with the record above, at the first record only', () => {
    // Between two records, the old formula would still compare the two old ones.
    for (const f of [
      (r: number) => `C${r}-C${r - 1}`,
      (r: number) => `C${r}/C${r - 1}-1`,
      (r: number) => `IF(B${r}=B${r - 1},1,0)`,
    ])
      expect([f(3), ...outcomes(() => book({ ...AMOUNTS, ...each(f, 3) }))]).toEqual([
        f(3),
        'ok',
        chain('Bank!D3'),
        chain('Bank!D4'),
        chain('Bank!D5'),
      ]);
    const { pkg } = insertAt(() => book({ ...AMOUNTS, ...each((r) => `C${r}-C${r - 1}`, 3) }), 2);
    expect([3, 4, 5, 6].map((r) => valueOf(pkg!, 'Bank', `D${r}`))).toEqual([0, 10, 20, 40]);
    // A sum of the same two cells is the total of a group.
    expect(outcomes(() => book({ ...AMOUNTS, F3: 'C2+C3' })).slice(0, 3)).toEqual(
      Array<string>(3).fill(chain('Bank!F3'))
    );
  });
});

describe('a balance in two columns', () => {
  // The opening balance is the closing balance of the record above.
  const two = (open: string, close: string, f: (r: number) => string): Cells => ({
    ...AMOUNTS,
    [`${open}2`]: 0,
    ...Object.fromEntries([3, 4, 5].map((r) => [`${open}${r}`, f(r)])),
    ...Object.fromEntries([2, 3, 4, 5].map((r) => [`${close}${r}`, `${open}${r}+C${r}`])),
  });

  test('is refused at each record, with a $ and in columns that do not touch the filter', () => {
    for (const [open, close] of [
      ['E', 'F'],
      ['G', 'H'],
    ] as const)
      for (const f of [
        (r: number) => `${close}${r - 1}`,
        (r: number) => `$${close}$${r - 1}`,
        (r: number) => `Bank!$${close}$${r - 1}`,
      ])
        expect(outcomes(() => book(two(open, close, f)))).toEqual(
          [3, 3, 4, 5].map((r) => chain(`Bank!${open}${r}`))
        );
  });

  test('through a third column is refused too', () => {
    const cells = {
      ...two('G', 'H', (r) => `$H$${r - 1}`),
      ...Object.fromEntries([2, 3, 4, 5].map((r) => [`H${r}`, `I${r}`])),
      ...Object.fromEntries([2, 3, 4, 5].map((r) => [`I${r}`, `G${r}+C${r}`])),
    };
    expect(outcomes(() => book(cells))[2]).toBe(chain('Bank!G4'));
  });
});

describe('an amount beside the filter', () => {
  // The filter covers A1:C5. The tax in column D was added later, and touches it.
  const filter = '<autoFilter ref="A1:C5"/>';
  const TAX: Cells = { D2: 1, D3: 2, D4: 4, D5: 8 };
  const beside = (cells: Cells, report: Cells = {}) =>
    outcomes(() => book({ ...AMOUNTS, ...cells }, report, { filter }));

  test('follows the rules of a total and a balance in the filter', () => {
    expect(beside({ ...TAX, D7: 'SUM(D2:D5)' })).toEqual([starts('Bank!D7'), 'ok', 'ok', 'ok']);
    expect(beside(TAX, { A1: 'SUM(Bank!D2:D4)' })).toEqual([
      starts('Report!A1'),
      'ok',
      'ok',
      ends('Report!A1'),
    ]);
    expect(beside(TAX, { A1: 'Bank!D2+Bank!D3+Bank!D4+Bank!D5' })).toEqual(
      Array<string>(4).fill(chain('Report!A1'))
    );
    const store = book({ ...AMOUNTS, ...TAX, D7: 'SUM(D1:D5)' }, {}, { filter });
    const value = { type: 'number', value: 100 } as const;
    expect(
      store.transact([insert(2), { op: 'setCellValue', sheet: 'Bank', ref: 'D2', value }]).ok
    ).toBe(true);
    expect(valueOf(store.package, 'Bank', 'D8')).toBe(115);
  });

  test('can be more than one column from the filter, and on its left side', () => {
    const gross = Object.fromEntries([2, 3, 4, 5].map((r) => [`E${r}`, `C${r}+D${r}`]));
    expect(beside({ ...TAX, ...gross, E7: 'SUM(E2:E5)' })[0]).toBe(starts('Bank!E7'));
    const left = () =>
      book({ ...AMOUNTS, B2: 1, B7: 'SUM(B2:B5)' }, {}, { filter: '<autoFilter ref="C1:D5"/>' });
    expect(outcomes(left)[0]).toBe(starts('Bank!B7'));
  });

  test('ends at the first column with no data in the records', () => {
    const far = { E2: 1, E3: 2, E4: 4, E5: 8, E7: 'SUM(E2:E5)' };
    expect(beside(far)).toEqual(['ok', 'ok', 'ok', 'ok']);
    expect(beside({ ...far, D1: 1, D6: 1 })).toEqual(['ok', 'ok', 'ok', 'ok']);
    expect(beside({ ...far, D4: 1 })[0]).toBe(starts('Bank!E7'));
  });

  test('keeps a direct reference from losing its record', () => {
    const store = book({ ...AMOUNTS, ...TAX }, { A1: 'Bank!D3*2' }, { filter });
    const r = store.transact([op('deleteRows', 'Bank', 3)]);
    expect(r.ok ? 'ok' : r.rejection.code).toBe('filter-record-used');
  });
});

describe('a summary beside the list, in the rows of the records', () => {
  const ok = ['ok', 'ok', 'ok', 'ok'];
  const OUT: Cells = { D2: 1, D3: 2, D4: 4, D5: 8 };
  const BALANCE: Cells = Object.fromEntries(
    [2, 3, 4, 5].map((r) => [`E${r}`, `SUM(C$1:C${r})-SUM(D$1:D${r})`])
  );
  const filter = '<autoFilter ref="A1:E5"/>';
  const ledger =
    (cells: Cells, report: Cells = {}) =>
    () =>
      book({ ...AMOUNTS, ...OUT, ...BALANCE, ...cells }, report, { filter });
  /** Each insert is accepted, and the cell then has the sum of all records. */
  const complete = (make: () => WorkbookDocumentStore, ref: string, by = NEW) => {
    expect(outcomes(make)).toEqual(ok);
    const r = Number(ref.slice(1));
    const old = valueOf(make().package, 'Bank', ref);
    for (const at of [2, 3, 4, 5]) {
      const { pkg } = insertAt(make, at);
      const moved = `${ref[0]}${after(at, r)}`;
      expect([ref, at, valueOf(pkg!, 'Bank', moved)]).toEqual([ref, at, old + by]);
    }
  };

  test('totals and their net take the record, in a column that touches the filter or not', () => {
    for (const h of ['F', 'H']) {
      const box = (net: string, more: Cells = {}): Cells => ({
        [`${h}2`]: 'SUM(C$1:C$5)',
        [`${h}3`]: 'SUM(D$1:D$5)',
        [`${h}4`]: net,
        ...more,
      });
      complete(ledger(box(`${h}2-${h}3`)), `${h}4`);
      complete(ledger(box(`$${h}$2-$${h}$3`)), `${h}4`);
      complete(ledger(box(`${h}2-${h}3`, { [`${h}5`]: `${h}4*2` })), `${h}5`, 2 * NEW);
      // The total, the tax of 2, and the gross amount.
      complete(ledger(box(`${h}2+${h}3`, { [`${h}3`]: `${h}2*2` })), `${h}4`, 3 * NEW);
      // The opening balance, the movement, and the closing balance.
      const movement = { [`${h}2`]: 500, [`${h}3`]: 'SUM(C$1:C$5)-SUM(D$1:D$5)' };
      complete(ledger(box(`${h}2+${h}3`, movement)), `${h}4`);
      expect(outcomes(ledger(box(`${h}2/${h}3`, { [`${h}2`]: 'SUM(C:C)' })))).toEqual(ok);
    }
  });

  test('the closing balance takes the record at each row, and the last row has a total below', () => {
    for (const f of ['E5', '$E$5', 'E5-H1', 'E5*1']) complete(ledger({ H2: f, H1: 3 }), 'H2');
    complete(ledger({ F3: 'E5' }), 'F3');
    // The rows 4 and 5 are the two neighbors of a record at row 5.
    complete(ledger({ H4: 'E5' }), 'H4');
    expect(outcomes(ledger({ H2: 'ROUND(E5,2)' }))).toEqual(ok);
    expect(outcomes(ledger({ H2: 'E5-E2', H3: 'E5' }))).toEqual(ok);
    // A link from another row to the balance above the new record can be an opening balance.
    expect(outcomes(ledger({ H5: 'E2' }))).toEqual(['ok', chain('Bank!H5'), 'ok', 'ok']);
    const store = ledger({ C6: 'SUM(C2:C5)', H2: 'E5' });
    expect(insertAt(store, 6).refused?.code).toBe('filter-range-end');
    const { pkg } = insertAt(store, 5);
    expect([valueOf(pkg!, 'Bank', 'H2'), valueOf(pkg!, 'Bank', 'C7')]).toEqual([1135, 1150]);
  });

  test('the check of a total against a balance, and of a balance against the total', () => {
    for (const f of ['H2-E5', 'E5-H2'])
      expect(outcomes(ledger({ H2: 'SUM(C$1:C$5)-SUM(D$1:D$5)', H5: f }))).toEqual(ok);
  });

  test('a link does not make an incomplete balance acceptable', () => {
    const chained = balance((r) => `D${r - 1}+C${r}`);
    const make = () => book({ ...chained, H2: 'D5', H3: 'SUM(C$1:C$5)', H4: 'H3-H2' });
    expect(outcomes(make)).toEqual([3, 3, 4, 5].map((r) => chain(`Bank!D${r}`)));
  });

  test('fees that touch the filter are fixed, and an amount for each record is a total', () => {
    const fees = Object.fromEntries([2, 3, 4, 5].map((r) => [`D${r}`, `C${r}-$E$2-$E$3`]));
    expect(outcomes(() => book({ ...AMOUNTS, ...fees, E2: 1, E3: 2 }))).toEqual(ok);
    const all = { ...AMOUNTS, G2: 'C2+$E$2+$E$3+$E$4+$E$5', E2: 1, E3: 2, E4: 4, E5: 8 };
    expect(outcomes(() => book(all))[1]).toBe(chain('Bank!G2'));
  });
});

describe('a balance beside the list that looks like a summary', () => {
  const NOTE = { C2: 10, B3: 1, C4: 40, C5: 80 };
  const refusedAt = (cells: Cells, rows: readonly number[]) => {
    const got = outcomes(() => book(cells));
    for (const at of rows) expect([cells, at, got[at - 2]]).not.toEqual([cells, at, 'ok']);
  };

  test('an opening balance beside a cumulative one leaves out the record', () => {
    // The closing balance in F grows, but the opening balance of the next record does not.
    const closing = Object.fromEntries([2, 3, 4, 5].map((r) => [`F${r}`, `SUM(C$1:C${r})`]));
    for (const col of ['E', 'H'])
      for (const f of [(r: number) => `F${r}`, (r: number) => `$F$${r}`]) {
        const opening = Object.fromEntries([3, 4, 5].map((r) => [`${col}${r}`, f(r - 1)]));
        const got = outcomes(() => book({ ...AMOUNTS, ...closing, ...opening }));
        expect(got).toEqual(['ok', ...[3, 4, 5].map((r) => chain(`Bank!${col}${r}`))]);
      }
    // A row of text is between the two records.
    const gap = { F2: 'SUM(C$1:C2)', F4: 'SUM(C$1:C4)', F5: 'SUM(C$1:C5)', H4: 'F2', H5: 'F4' };
    refusedAt({ ...NOTE, ...gap }, [3, 4, 5]);
  });

  test('a balance with an amount of the record beside it, or with a skipped row', () => {
    refusedAt({ ...AMOUNTS, H2: 7, H3: 'H2+C2', H4: 'H3+C3', H5: 'H4+C4' }, [2, 3, 4, 5]);
    refusedAt({ ...NOTE, D2: 'C2', D4: 'D2+C4', D5: 'D4+C5' }, [2, 3, 4, 5]);
    refusedAt({ ...NOTE, H2: 'C2', G4: 'H2', H4: 'G4+C4', G5: 'H4', H5: 'G5+C5' }, [2, 3, 4, 5]);
    refusedAt({ ...AMOUNTS, D2: 7, D3: 'D2-50', D4: 'D3-30', D5: 'D4-10' }, [2, 3, 4, 5]);
  });

  test('a balance that starts at the total and goes down', () => {
    const down = { H2: 'SUM(C$1:C$5)', H3: 'H2-C3', H4: 'H3-C4', H5: 'H4-C5' };
    refusedAt({ ...AMOUNTS, ...down }, [2, 3, 4, 5]);
    const share = (r: number) => `C${r}/SUM(C$1:C$5)`;
    const shares = { H2: share(2), H3: `H2+${share(3)}`, H4: `H3+${share(4)}` };
    refusedAt({ ...AMOUNTS, ...shares }, [2, 3, 4]);
  });

  test('a cumulative range that ends above the record, with its own amount', () => {
    const f = (r: number, last: number) => `SUM(C$1:C${last})+C${r}`;
    refusedAt({ ...AMOUNTS, H2: f(2, 1), H3: f(3, 2), H4: f(4, 3), H5: f(5, 4) }, [2, 3, 4, 5]);
    refusedAt({ ...NOTE, H2: f(2, 1), H4: f(4, 2), H5: f(5, 4) }, [2, 3, 4, 5]);
  });
});

describe('an insert below the last record', () => {
  const below = (cells: Cells, report: Cells = {}, at = 6, count = 1) => {
    const store = book({ ...AMOUNTS, ...cells }, report);
    const before = store.package;
    const r = store.transact([op('insertRows', 'Bank', at, count)]);
    if (!r.ok) expect([store.package === before, store.canUndo]).toEqual([true, false]);
    else expect(attr(child(sheetRoot(store.package, 'Bank'), 'x:autoFilter'), 'ref')).toBe('A1:D5');
    return r.ok ? 'ok' : `${r.rejection.code} ${r.rejection.about?.name}`;
  };

  test('is refused for a total lower on the sheet that ends at the last record', () => {
    for (const f of ['SUM(C2:C5)', 'SUM(C1:C5)', 'SUM(C$2:C$5)*2', 'SUM(C2:C4)+C5'])
      expect([f, below({ C6: f }).startsWith('filter-')]).toEqual([f, true]);
    expect(below({ C6: 'SUM(C2:C5)' })).toBe(ends('Bank!C6'));
    expect(below({ C6: 'SUM(C2:C5)' }, {}, 6, 3)).toBe(ends('Bank!C6'));
    // An empty row or another subtotal can be between them, and the total can be in any column.
    expect(below({ C7: 'SUM(C2:C5)' })).toBe(ends('Bank!C7'));
    expect(below({ C6: 'SUM(C2:C3)', C7: 'SUM(C4:C5)' })).toBe(ends('Bank!C7'));
    expect(below({ A6: 'SUM(C2:C5)' })).toBe(ends('Bank!A6'));
    expect(below({ C6: 'C2+C3+C4+C5' })).toBe(chain('Bank!C6'));
    expect(below({ C6: 'SUM(C5:C5)' })).toBe(chain('Bank!C6'));
  });

  test('is refused for the closing balance, and for a balance that goes on below the filter', () => {
    const own = balance((r) => `SUM(C$1:C${r})`);
    expect(below({ ...own, D6: 'D5' })).toBe(chain('Bank!D6'));
    expect(below({ ...own, C6: 5, D6: 'D5+C6' })).toBe(chain('Bank!D6'));
  });

  test('is refused for records that go on below the filter', () => {
    const more: Cells = { C6: 1, C7: 2, C8: 4 };
    const total = { ...more, C10: 'SUM(C2:C8)' };
    expect([7, 8, 9].map((at) => below(total, {}, at))).toEqual(['ok', 'ok', ends('Bank!C10')]);
    // The balance goes on, row by row, from the last record.
    const own = balance((r) => `D${r - 1}+C${r}`);
    const chained = { ...own, ...more, D6: 'D5+C6', D7: 'D6+C7', D8: 'D7+C8' };
    expect([6, 7, 8, 9].map((at) => below(chained, {}, at))).toEqual([
      chain('Bank!D6'),
      chain('Bank!D7'),
      chain('Bank!D8'),
      'ok',
    ]);
    // Another list lower on the sheet, and a total with its tax, are not this list.
    const other = { C8: 1, C9: 2, C10: 4, D8: 'C8', D9: 'D8+C9', D10: 'D9+C10' };
    expect(below({ ...own, ...other }, {}, 10)).toBe('ok');
    const gross = { C6: 'SUM(C2:C5)', C7: 'C6*2', C8: 'C6+C7' };
    expect([7, 8].map((at) => below(gross, {}, at))).toEqual(['ok', 'ok']);
  });

  test('stays a plain insert when the total takes the row, or no formula lower ends there', () => {
    for (const cells of [
      {},
      { C6: 'SUM(C2:C6)', D6: 1 },
      { C6: 'SUM(C2:C4)' },
      { C6: 'SUM(C:C)' },
      { C7: 'C5' },
      { C6: 'D5*2' },
      { F2: 'SUM(C2:C5)' },
      { G6: 'SUM(G2:G5)', G2: 1 },
    ] as Cells[])
      expect([cells, below(cells)]).toEqual([cells, 'ok']);
    expect(below({}, { A6: 'SUM(Bank!C2:C5)' })).toBe('ok');
    expect(below({ C6: 'SUM(C2:C5)' }, {}, 7)).toBe('ok');
  });

  test('above the last record, the total and the filter take the new amount', () => {
    const { pkg } = insertAt(() => book({ ...AMOUNTS, C6: 'SUM(C2:C5)' }), 5);
    expect(valueOf(pkg!, 'Bank', 'C7')).toBe(1150);
    expect(attr(child(sheetRoot(pkg!, 'Bank'), 'x:autoFilter'), 'ref')).toBe('A1:D6');
  });
});

describe('the next step of each refusal gives the right sum', () => {
  const formula = (sheet: string, ref: string, text: string): WorkbookOp => ({
    op: 'setCellValue',
    sheet,
    ref,
    value: { type: 'formula', text: text },
  });
  const amount = (at: number, value = NEW): WorkbookOp => ({
    op: 'setCellValue',
    sheet: 'Bank',
    ref: `C${at}`,
    value: { type: 'number', value },
  });
  const clear = (sheet: string, ref: string): WorkbookOp => ({ op: 'clearValues', sheet, ref });

  test('a range starts below the new row: insert below its first record', () => {
    // The total of the second group keeps the records of the first group out.
    const group = () => book(AMOUNTS, { A1: 'SUM(Bank!C2:C3)', A3: 'SUM(Bank!C4:C5)' });
    const { pkg } = insertAt(group, 5);
    expect(['A1', 'A3'].map((ref) => valueOf(pkg!, 'Report', ref))).toEqual([30, 1120]);
    const list = insertAt(() => book(AMOUNTS, { A1: 'SUM(Bank!C2:C5)' }), 3);
    expect(valueOf(list.pkg!, 'Report', 'A1')).toBe(1150);
  });

  test('a formula reads single records: remove it, insert, then enter it again', () => {
    const only = book(
      { C2: 10 },
      { A1: 'SUM(Bank!C2:C2)' },
      { filter: '<autoFilter ref="A1:D2"/>' }
    );
    const again = formula('Report', 'A1', 'SUM(Bank!C2:C3)');
    expect(only.transact([clear('Report', 'A1'), insert(2), amount(2), again]).ok).toBe(true);
    expect(valueOf(only.package, 'Report', 'A1')).toBe(1010);

    // A meter: the usage of the new record and of the record below it.
    const usage = (r: number) => `C${r}-C${r - 1}`;
    for (const at of [3, 4, 5]) {
      const cells = Object.fromEntries([3, 4, 5].map((r) => [`D${r}`, usage(r)]));
      const store = book({ ...AMOUNTS, ...cells });
      const edits = [
        clear('Bank', `D${at}`),
        insert(at),
        amount(at, 30),
        formula('Bank', `D${at}`, usage(at)),
        formula('Bank', `D${at + 1}`, usage(at + 1)),
      ];
      expect([at, store.transact(edits).ok]).toEqual([at, true]);
      const sum = [3, 4, 5, 6].reduce((n, r) => n + valueOf(store.package, 'Bank', `D${r}`), 0);
      expect([at, sum]).toEqual([at, 70]);
    }
  });

  test('a running balance: use a range from the header row', () => {
    const store = book(balance((r) => `D${r - 1}+C${r}`));
    const ranges = [2, 3, 4, 5].map((r) => formula('Bank', `D${r}`, `SUM(C$1:C${r})`));
    expect(store.transact([...ranges, insert(4), amount(4)]).ok).toBe(true);
    expect(valueOf(store.package, 'Bank', 'D6')).toBe(1150);
  });
});

test('a balance through many columns is found', () => {
  // Each cell of row 3 reads a fixed span of row 2, and each cell of row 2 reads its own record.
  // So each column depends on each other one.
  const wide = (r: number, f: string) =>
    row(
      r,
      Array.from({ length: 200 }, (_, i) => c(`${columnLetters(i + 27)}${r}`, 0, { f }))
    );
  const store = storeOf({
    sheets: [
      {
        name: 'Bank',
        rows: wide(2, 'SUM($AA$2:$GR$2)+C2') + wide(3, 'SUM($AB$2:$GR$2)*C3'),
        beforeMerges: '<autoFilter ref="A1:D3"/>',
      },
    ],
  });
  const r = store.transact([insert(3)]);
  expect(r.ok ? 'ok' : `${r.rejection.code} ${r.rejection.about?.name}`).toBe(chain('Bank!AB3'));
});
