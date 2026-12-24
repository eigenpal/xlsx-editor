// A total below a worksheet filter is no payment (`filter-row-totals.ts`). When the user enters each
// noticed row in the list (`x:autoFilter/@ref`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2), a
// subtotal such as `=SUM(C6:C8)` (`x:f`, 18.3.1.40) would count the payments twice.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { workbookIndex, xmlPartOf } from '../../store/index.ts';
import { filterSheet } from '../filter-row-amounts.ts';
import { MAX_FOLLOWED, readTotal } from '../filter-row-totals.ts';
import {
  BANK,
  REPORT,
  closeEditors,
  open,
  packageOf,
  reopen,
  said,
  saved,
  type Cells,
  type Editor,
} from './filter-row-editor.ts';

afterEach(closeEditors);

const [B, C, D] = [1, 2, 3];
const TOTALS = { B1: 'Bank!D5', B2: 'SUM(Bank!C$1:C$5)' };
const PAYMENTS = ['500', '25', '30'] as const;
const SUM = '=SUM(C6:C8)';
type Entry = readonly [row: number, col: number, text: string];

/** The first and the last noticed row, and the rows that can be a total. */
const rows = ({ v }: Editor) => {
  v.setActiveSheet(BANK);
  const b = v.snapshot().rowsBelowFilter;
  return b && [b.first, b.last, ...(b.unclear ?? [])];
};
const type = (e: Editor, cells: readonly Entry[]) => {
  for (const [r, col, text] of cells) e.enter(BANK, r, col, text);
};
const payments: readonly Entry[] = PAYMENTS.map((text, k) => [6 + k, C, text]);
const label: Entry = [9, B, 'Total of late payments'];

/** The three payments, saved and opened again before `cells`. */
async function reopened(cells: readonly Entry[], report: Cells = TOTALS) {
  const first = await open(report);
  type(first, cells);
  const e = await reopen(first.v);
  expect(rows(e)).toBeNull();
  return e;
}

describe('a subtotal below the late payments', () => {
  test('is not in the notice, in each order of the entries, and after a save', async () => {
    const orders: Readonly<Record<string, readonly Entry[]>> = {
      'subtotal last': [...payments, label, [9, C, SUM]],
      'gap last': [payments[0]!, payments[2]!, label, [9, C, SUM], payments[1]!],
      'subtotal first': [label, [9, C, SUM], ...payments],
      'gap last, with a name in it': [
        payments[0]!,
        [7, B, 'Rent'],
        payments[2]!,
        label,
        [9, C, SUM],
        payments[1]!,
      ],
    };
    for (const [name, cells] of Object.entries(orders)) {
      const e = await open(TOTALS);
      type(e, cells);
      expect([name, rows(e)]).toEqual([name, [6, 8]]);
      expect(said(e.v, 'rowsBelowFilter')).toStartWith('Rows 6 to 8 are outside the filter A1:D5.');
      expect(said(e.v, 'rowsBelowFilter')).toEndWith('then clear it in rows 6 to 8.');
      // The last entry comes after a save.
      const again = await reopened(cells.slice(0, -1));
      type(again, cells.slice(-1));
      expect([name, rows(again)]).toEqual([name, [6, 8]]);
      again.v.undo();
      expect([name, rows(again)]).toEqual([name, null]);
      again.v.redo();
      expect([name, rows(again)]).toEqual([name, [6, 8]]);
    }
  });

  test('leaves the totals right when the user follows the notice', async () => {
    for (const saves of [false, true])
      for (const total of [SUM, '=Report!B2', '=Report!B4']) {
        const cells: readonly Entry[] = [payments[0]!, payments[2]!, label, [9, C, total]];
        const report = { ...TOTALS, B4: 'SUM(Bank!C6:C8)' };
        const e = saves ? await reopened(cells, report) : await open(report);
        if (!saves) type(e, cells);
        type(e, [payments[1]!]);
        const [first, last] = rows(e)!;
        expect([total, first, last]).toEqual([total, 6, 8]);
        // Move each named row, as the notice says.
        for (let k = 0; k <= last! - first!; k += 1) {
          expect(e.insert(5).ok).toBe(true);
          e.enter(BANK, 5, C, PAYMENTS[k]!);
        }
        expect(rows(e)).toEqual([9, 11]);
        for (const r of [9, 10, 11]) e.clear(BANK, r, C);
        expect(rows(e)).toBeNull();
        expect(['B1', 'B2'].map((ref) => saved(e.v, 'Report', ref))).toEqual([705, 705]);
      }
  });

  test('is out of a paste, and out of a notice that named its row before', async () => {
    const pasted = await open(TOTALS);
    pasted.go(BANK, 6, C);
    expect(pasted.v.paste({ text: `500\n25\n30\n${SUM}` }).ok).toBe(true);
    expect(rows(pasted)).toEqual([6, 8]);

    // The row is empty when the notice names it, or holds a number such as a date.
    const inserted = await open(TOTALS);
    type(inserted, payments);
    expect(inserted.insert(9).ok).toBe(true);
    expect(rows(inserted)).toEqual([6, 9]);
    type(inserted, [[9, C, SUM]]);
    expect(rows(inserted)).toEqual([6, 8]);
    inserted.v.undo();
    expect(rows(inserted)).toEqual([6, 9]);

    const dated = await open(TOTALS);
    type(dated, [...payments, [9, 0, '46000']]);
    expect(rows(dated)).toEqual([6, 9]);
    type(dated, [[9, C, SUM]]);
    expect(rows(dated)).toEqual([6, 8]);
    type(dated, [[9, 0, '46001']]);
    expect(rows(dated)).toEqual([6, 8]);

    const only = await open(TOTALS);
    expect(only.insert(6).ok).toBe(true);
    type(only, [[6, C, '=Report!B2']]);
    expect(rows(only)).toBeNull();
  });

  test('makes room for a payment that replaces it', async () => {
    const e = await open(TOTALS);
    type(e, [...payments, [9, C, SUM]]);
    type(e, [[9, C, '40']]);
    expect(rows(e)).toEqual([6, 9]);
    type(e, [[10, C, '=SUM(C6:C9)']]);
    expect(rows(e)).toEqual([6, 9]);
  });

  test('is found in each form that only adds', async () => {
    const report = {
      ...TOTALS,
      B3: 'B2',
      B4: 'ROUND(SUM(Bank!C6:C8),2)',
      B5: 'Bank!D3',
      B6: 'Bank!C4',
      B7: 'B5+B6',
    };
    for (const total of [
      '=C6+C7+C8',
      '=SUM(C6,C7,C8)',
      '=SUBTOTAL(9,C6:C8)',
      '=ROUND(SUM(C$6:C8),2)',
      '=SUM(C6:C6)',
      '=C5+C6',
      '=SUM(Late)',
      '=Report!B2',
      '=Report!B3',
      '=Report!B4',
      '=Report!B7',
      '=H1',
    ]) {
      const e = await open(report, '<definedName name="Late">Bank!$C$6:$C$8</definedName>');
      type(e, [[1, 7, SUM], ...payments, [9, C, total]]);
      expect([total, rows(e)]).toEqual([total, [6, 8]]);
    }
    // In the column of the balances.
    const e = await reopened([payments[0]!, payments[2]!, label, [9, D, SUM]]);
    type(e, [payments[1]!]);
    expect(rows(e)).toEqual([6, 8]);
  });
});

describe('a calculated amount below the late payments', () => {
  test('stays a payment', async () => {
    const report = { ...TOTALS, B4: 40, B5: '20*2', B6: 'B4+B5' };
    for (const text of [
      '=C6*0.2',
      '=C6+5',
      '=C5',
      '=250+250',
      '=B9*2',
      '=Report!B4',
      '=Report!B5',
      '=Report!B6',
      '=SUM(Report!B4:B6)',
      '=Report!B99',
    ]) {
      const e = await open(report);
      type(e, [...payments, [9, C, text]]);
      expect([text, rows(e)]).toEqual([text, [6, 9]]);
    }
  });

  test('stays one beside an opening and a closing balance', async () => {
    for (const cells of [
      [
        [6, D, '=SUM(C$1:C6)'],
        [7, D, '=D6+C7'],
        [8, D, '=D7+C8'],
      ],
      [
        [7, D, '=SUM(C$6:C6)'],
        [8, D, '=D7+C7'],
      ],
    ] as readonly (readonly Entry[])[]) {
      // The balances come first, last, and in a saved workbook.
      const before = await open(TOTALS);
      type(before, [...cells, ...payments]);
      expect(rows(before)).toEqual([6, 8]);
      const after = await open(TOTALS);
      type(after, [...payments, ...cells]);
      expect(rows(after)).toEqual([6, 8]);
      const e = await reopened([...cells, payments[0]!, payments[2]!]);
      type(e, [payments[1]!]);
      expect(rows(e)).toEqual([6, 8]);
    }
    // The opening balance goes into an inserted row before its amount.
    const e = await open(TOTALS);
    expect(e.insert(6).ok).toBe(true);
    type(e, [[6, D, '=D5']]);
    expect(rows(e)).toEqual([6, 6, 6]);
    type(e, [[6, C, '500']]);
    expect(rows(e)).toEqual([6, 6]);
  });
});

describe('a formula that can be a total', () => {
  const ASK = 'Row 9 can be a total of other rows. If it is, do not enter it in the list.';

  test('stays in the notice, which says to check it', async () => {
    for (const text of [
      '=SUM(C6:C8)*0.1',
      '=C6+C7+C8-5',
      '=MAX(C6:C8)',
      '=SUM(C6:C8)+100',
      '=C8',
      '=SUM(C8)',
      '=INDIRECT("C6")',
      '=SUM(Missing)',
      '=Report!B2*0.1',
      '=Report!B3',
    ]) {
      const e = await open({ ...TOTALS, B3: 'B3' });
      type(e, [...payments, [9, C, text]]);
      expect([text, rows(e)]).toEqual([text, [6, 9, 9]]);
      expect(said(e.v, 'rowsBelowFilter')).toEndWith(` ${ASK}`);
      // Undo and redo, and a payment in its place.
      e.v.undo();
      expect(rows(e)).toEqual([6, 8]);
      e.v.redo();
      expect(rows(e)).toEqual([6, 9, 9]);
      type(e, [[9, C, '40']]);
      expect([text, rows(e)]).toEqual([text, [6, 9]]);
    }
  });

  test('is named again after a save, moves with its row, and has a short list', async () => {
    const e = await reopened([payments[0]!, payments[2]!, [9, C, '=C8'], [10, C, '40']]);
    type(e, [payments[1]!]);
    expect(rows(e)).toEqual([6, 10, 9]);
    expect(e.insert(5).ok).toBe(true);
    expect(rows(e)).toEqual([7, 11, 10]);
    e.go(BANK, 10, 0);
    expect(e.v.deleteRows().ok).toBe(true);
    expect(rows(e)).toEqual([7, 10]);

    const many = await open(TOTALS);
    type(many, [...payments, [9, C, '=C8'], [10, C, '=C8']]);
    expect(said(many.v, 'rowsBelowFilter')).toEndWith(
      ' Rows 9, 10 can be totals of other rows. If they are, do not enter them in the list.'
    );
    type(many, [
      [11, C, '=C8'],
      [12, C, '=C8'],
      [13, C, '=C8'],
    ]);
    expect(said(many.v, 'rowsBelowFilter')).toContain(' Rows 9, 10, 11 and 2 more can be totals ');
  });

  test('names a subtotal between two payments, and keeps the payment after it', async () => {
    const e = await open(TOTALS);
    type(e, payments);
    type(e, [[7, C, '=SUM(C6:C6)']]);
    expect(rows(e)).toEqual([6, 8, 7]);
    e.clear(BANK, 7, C);
    expect(rows(e)).toEqual([6, 8]);
  });
});

describe('the search for a total', () => {
  /** `Bank` with the filter A1:D5, and `Report` with `count` rows of the formula `f` in A. */
  const sheetOf = (count: number, f: (r: number) => string) => {
    const pkg = packageOf(
      buildXlsx({
        sheets: [
          {
            name: 'Bank',
            rows: row(1, [c('C1', 'Amount')]) + row(2, [c('C2', 10)]),
            beforeMerges: '<autoFilter ref="A1:D5"/>',
          },
          {
            name: 'Report',
            rows: Array.from({ length: count }, (_, k) =>
              row(k + 1, [c(`A${k + 1}`, 0, { f: f(k + 1) })])
            ).join(''),
          },
        ],
      })
    );
    const part = xmlPartOf(pkg, workbookIndex(pkg)!.sheets[0]!.partName!)!;
    return filterSheet(pkg, part, 'Bank', [0, 0, 4, 3]);
  };
  const kind = (sheet: ReturnType<typeof sheetOf>, text: string) =>
    readTotal(sheet, text, [], 8).kind;

  test('ends at a limit, in a loop and in a long chain, with no certain answer', () => {
    // One more cell than the limit, then the same change has nothing left.
    const wide = sheetOf(MAX_FOLLOWED + 10, () => '1+1');
    expect(kind(wide, 'SUM(Report!A:A)')).toBe('repeat');
    expect(wide.followed).toBe(MAX_FOLLOWED + 1);
    expect(kind(wide, 'Report!A1')).toBe('repeat');
    expect(kind(wide, '1+1')).toBe('amount');

    const loop = sheetOf(2, (r) => `A${3 - r}+A${3 - r}`);
    expect(kind(loop, 'Report!A1')).toBe('repeat');
    expect(loop.followed).toBeLessThan(100);

    const chain = sheetOf(40, (r) => (r === 40 ? 'SUM(Bank!C6:C8)' : `A${r + 1}`));
    expect(kind(chain, 'Report!A30')).toBe('subtotal');
    expect(kind(chain, 'Report!A1')).toBe('repeat');
  });

  test('follows nothing when the text itself is a total, or reads a range of a whole column', () => {
    const sheet = sheetOf(5, () => '1+1');
    for (const text of ['SUM(C6:C8)', 'SUM(C:C)', 'C6+C7', 'SUM(6:8)'])
      expect([text, kind(sheet, text)]).toEqual([text, 'subtotal']);
    // `SUM(6:8)` reads the four columns of the filter: three more than one.
    expect(sheet.followed).toBe(3);
    expect(kind(sheet, 'SUM(Report!A1:XFD1048576)')).toBe('amount');
    expect(sheet.followed).toBe(8);
  });
});

test('the notice of another sheet stays away from a total there', async () => {
  const e = await open(TOTALS);
  type(e, payments);
  e.enter(REPORT, 9, C, '=SUM(Bank!C6:C8)');
  expect(rows(e)).toEqual([6, 8]);
});
