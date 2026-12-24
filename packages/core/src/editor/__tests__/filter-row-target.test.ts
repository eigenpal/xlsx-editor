// A new record of a filtered list (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2) that
// needs a value in a cell that the user cannot fill (`filter-row-target.ts`): a cell of a hidden
// column (`x:col/@hidden`, `CT_Col`, 18.3.1.13), or a cell that merged cells would cover
// (`x:mergeCell`, `CT_MergeCell`, 18.3.1.54). The refusal then gives the reason and no step, so the
// user clears no formula. The same goes for a formula in a cell that merged cells cover.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { columnsNextTo } from '../filter-row-target.ts';
import {
  BANK,
  REPORT,
  closeEditors,
  mount,
  reopen,
  said,
  saved,
  strip,
  type Cells,
  type Editor,
} from './filter-row-editor.ts';

afterEach(closeEditors);

interface Given {
  readonly report: Cells;
  /** The last column of the filter. Column D can be beside it. */
  readonly last?: 'C' | 'D';
  /** The hidden columns of Bank, 1-based. */
  readonly hidden?: readonly [number, number];
  readonly bankMerges?: readonly string[];
  readonly reportMerges?: readonly string[];
  readonly reportProtected?: boolean;
  /** The formula of the balance in row `r` of Bank. */
  readonly balance?: (r: number) => string;
}
const STATEMENT: Cells = { B2: 'Bank!D3', B3: 'Bank!C4', B4: 'B2+B3' };
const HIDDEN = [4, 4] as const;

/** Bank with four amounts in C and a balance in D, and Report. Cell A2 of Report holds 77. */
const book = ({ report, last = 'D', hidden, balance, ...o }: Given) =>
  buildXlsx({
    styles: {
      cellXfs: [
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>',
      ],
    },
    sheets: [
      {
        name: 'Bank',
        rows:
          row(1, [c('A1', 'Date'), c('B1', 'Payment'), c('C1', 'Amount'), c('D1', 'Balance')]) +
          [10, 20, 40, 80]
            .map((v, k) => {
              const r = k + 2;
              return row(r, [
                c(`C${r}`, v),
                ...(o.bankMerges && r === 4
                  ? []
                  : [c(`D${r}`, 0, { f: balance?.(r) ?? `SUM(C$1:C${r})` })]),
              ]);
            })
            .join(''),
        beforeMerges: `<autoFilter ref="A1:${last}5"/>`,
        ...(hidden && {
          cols: `<cols><col min="${hidden[0]}" max="${hidden[1]}" width="9" hidden="1" customWidth="1"/></cols>`,
        }),
        ...(o.bankMerges && { merges: [...o.bankMerges] }),
      },
      {
        name: 'Report',
        rows: Object.entries(report)
          .map(([ref, v]) =>
            row(Number(ref.slice(1)), [
              ...(ref === 'B2' ? [c('A2', 77, { s: 1 })] : []),
              typeof v === 'string' ? c(ref, 0, { f: v }) : c(ref, v),
            ])
          )
          .join(''),
        ...(o.reportMerges && { merges: [...o.reportMerges] }),
        ...(o.reportProtected && { beforeMerges: '<sheetProtection sheet="1"/>' }),
      },
    ],
  });

const BALANCE_IN = (cell: string) =>
  `No row was inserted: the opening or closing balance in ${cell} can leave out the new row.`;
const FORMULA_IN = (cell: string) =>
  `No row was inserted: the formula in ${cell} can leave out the new row.`;
const NO_COLUMN = (cell: string) =>
  `The new row also needs a value in ${cell}, which is in a hidden column. Show that column in another application, then try again.`;
const NO_CELL = (cell: string) =>
  `The new row also needs a value in ${cell}, which merged cells would cover. Unmerge them, then try again.`;
const COVERED = 'Merged cells cover that cell. Unmerge them, then try again.';
const restore = (reason?: string) =>
  `Finish before saving. A blank cell can count as 0. ${reason ? reason + ' ' : ''}The row cannot go in yet, so put back the formula in Report!B2. Undo the clear, or enter the formula again. A saved file does not keep these steps.`;
const steps = (e: Editor) => e.v.snapshot().insertSteps;

/** The refusal of a row above row `r`, which changes nothing. */
function refuses(e: Editor, r: number, text: string) {
  const { revision } = e.v.snapshot();
  expect(e.insert(r).ok).toBe(false);
  expect(strip(e.v).refusal).toBe(text);
  expect(e.v.snapshot().revision).toBe(revision);
}

describe('a value of the new row in a hidden column', () => {
  test('stops the row before the user clears the link', async () => {
    const e = await mount(book({ report: STATEMENT, hidden: HIDDEN }));
    const text = `${BALANCE_IN('Report!B2')} ${NO_COLUMN('Bank!D4')}`;
    refuses(e, 4, text);
    expect(e.v.snapshot().refusal).toMatchObject({
      unchangeable: 'hidden-target',
      causeCell: 'Bank!D4',
      about: { name: 'Report!B2' },
    });
    // The notice after the refusal says the same, and names no cell to clear.
    e.go(REPORT, 9, 0);
    expect(said(e.v)).toBe(text);
    expect(steps(e)).toMatchObject({ step: 'change', refusal: { causeCell: 'Bank!D4' } });
    // The reason is right: the user cannot enter the balance.
    e.go(BANK, 4, 3);
    expect(e.v.beginEdit().ok).toBe(false);
    expect(e.v.snapshot().refusal?.code).toBe('hidden-entry');
    expect([saved(e.v, 'Report', 'B2'), saved(e.v, 'Report', 'B4')]).toEqual([30, 70]);
    refuses(await reopen(e.v), 4, text);
  });

  test('stops the row also after a clear, until the formula is back', async () => {
    const e = await mount(book({ report: STATEMENT, hidden: HIDDEN }));
    const text = `${BALANCE_IN('Report!B2')} ${NO_COLUMN('Bank!D4')}`;
    refuses(e, 4, text);
    e.clear(REPORT, 2, 1);
    expect(said(e.v)).toBe(restore(text));
    refuses(e, 4, text);
    expect(said(e.v)).toBe(restore());
    // Another row needs the same column.
    refuses(e, 5, text.replace('Bank!D4', 'Bank!D5'));
    e.v.dismissRowNotice('insertSteps');
    expect(said(e.v)).toBeNull();
    refuses(e, 4, text);
    expect(said(e.v)).toBe(restore());
    // A payment does not go either, because its link is gone.
    e.go(BANK, 3, 0);
    expect(e.v.deleteRows().ok).toBe(false);
    expect(e.v.snapshot().refusal?.code).toBe('filter-formula-missing');
    expect(e.v.undo().ok).toBe(true);
    expect(said(e.v)).toBeNull();
    expect(saved(e.v, 'Report', 'B4')).toBe(70);
    expect(e.v.redo().ok).toBe(true);
    refuses(e, 4, text);
    e.enter(REPORT, 2, 1, '=Bank!D3');
    expect(saved(e.v, 'Report', 'B4')).toBe(70);
  });

  test('stops it for a range, for the first column, and for a balance beside the filter', async () => {
    const range = await mount(book({ report: { B2: 'SUM(Bank!C2:C5)' }, hidden: [3, 3] }));
    refuses(range, 2, `${FORMULA_IN('Report!B2')} ${NO_COLUMN('Bank!C2')}`);
    const beside = await mount(book({ report: STATEMENT, last: 'C', hidden: HIDDEN }));
    expect(beside.insert(4).ok).toBe(false);
    expect(beside.v.snapshot().refusal).toMatchObject({
      unchangeable: 'hidden-target',
      causeCell: 'Bank!D4',
    });
  });

  test('stops nothing when the formula needs another column', async () => {
    const e = await mount(book({ report: { B2: 'SUM(Bank!C2:C5)' }, hidden: HIDDEN }));
    expect(e.insert(2).ok).toBe(false);
    expect(e.v.snapshot().refusal).not.toHaveProperty('unchangeable');
    e.clear(REPORT, 2, 1);
    expect(e.insert(2).ok).toBe(true);
    e.enter(BANK, 2, 2, '1000');
    e.enter(REPORT, 2, 1, steps(e)!.formulas!.opening);
    expect(saved(e.v, 'Report', 'B2')).toBe(1150);
  });

  test('names the first cell that the user cannot change', async () => {
    const locked = await mount(book({ report: STATEMENT, hidden: HIDDEN, reportProtected: true }));
    expect(locked.insert(4).ok).toBe(false);
    expect(locked.v.snapshot().refusal?.unchangeable).toBe('locked');
    expect(locked.v.snapshot().refusal).not.toHaveProperty('causeCell');
  });
});

describe('a value of the new row in merged cells', () => {
  // The balance of rows 3 and 4 is one merged cell beside the filter.
  const given = { report: STATEMENT, last: 'C', bankMerges: ['D3:D4'] } as const;
  const text = `${BALANCE_IN('Report!B2')} ${NO_CELL('Bank!D4')}`;

  test('stops the row, and an unmerge lets it in', async () => {
    const e = await mount(book(given));
    refuses(e, 4, text);
    e.clear(REPORT, 2, 1);
    refuses(e, 4, text);
    expect(said(e.v)).toBe(restore());
    e.v.undo();
    e.go(BANK, 3, 3);
    expect(e.v.unmergeCells().ok).toBe(true);
    expect(e.insert(4).ok).toBe(false);
    expect(e.v.snapshot().refusal).not.toHaveProperty('unchangeable');
    e.clear(REPORT, 2, 1);
    expect(e.insert(4).ok).toBe(true);
    e.enter(BANK, 4, 2, '1000');
    e.enter(BANK, 4, 3, '=SUM(C$1:C4)');
    e.enter(REPORT, 2, 1, '=Bank!D4');
    expect(saved(e.v, 'Report', 'B2')).toBe(1030);
  });

  test('an unmerge after the clear lets the row in too', async () => {
    const e = await mount(book(given));
    refuses(e, 4, text);
    e.clear(REPORT, 2, 1);
    e.go(BANK, 3, 3);
    expect(e.v.unmergeCells().ok).toBe(true);
    expect(steps(e)?.step).toBe('insert');
    expect(e.insert(4).ok).toBe(true);
    expect(steps(e)?.step).toBe('fill');
  });
});

describe('a formula that merged cells cover', () => {
  // A selection of B2 takes A2:B2, so a clear there would also empty A2.
  const given = { report: STATEMENT, reportMerges: ['A2:B2'] } as const;
  const text = `${BALANCE_IN('Report!B2')} ${COVERED}`;

  test('is no step for the user, and the value in the first cell stays', async () => {
    const e = await mount(book(given));
    refuses(e, 4, text);
    e.go(REPORT, 9, 0);
    expect(said(e.v)).toBe(text);
    expect([saved(e.v, 'Report', 'A2'), saved(e.v, 'Report', 'B2')]).toEqual([77, 30]);
    e.go(REPORT, 2, 0);
    expect(e.v.unmergeCells().ok).toBe(true);
    expect(e.insert(4).ok).toBe(false);
    expect(e.v.snapshot().refusal).not.toHaveProperty('unchangeable');
    e.clear(REPORT, 2, 1);
    expect(e.insert(4).ok).toBe(true);
    e.enter(BANK, 4, 2, '1000');
    e.enter(BANK, 4, 3, '=SUM(C$1:C4)');
    e.enter(REPORT, 2, 1, '=Bank!D4');
    expect([saved(e.v, 'Report', 'A2'), saved(e.v, 'Report', 'B2')]).toEqual([77, 1030]);
  });

  test('stops the row also when the user clears the merged cells', async () => {
    const e = await mount(book(given));
    refuses(e, 4, text);
    e.clear(REPORT, 2, 0);
    refuses(e, 4, text);
    expect(said(e.v)).toBe(restore());
    expect(e.v.undo().ok).toBe(true);
    expect([saved(e.v, 'Report', 'A2'), saved(e.v, 'Report', 'B2')]).toEqual([77, 30]);
  });

  test('is locked on a protected sheet, which keeps its merged cells', async () => {
    const e = await mount(book({ ...given, reportProtected: true }));
    expect(e.insert(4).ok).toBe(false);
    expect(e.v.snapshot().refusal?.unchangeable).toBe('locked');
  });

  test('in the first cell keeps its steps', async () => {
    const e = await mount(book({ report: STATEMENT, reportMerges: ['B2:C2'] }));
    expect(e.insert(4).ok).toBe(false);
    expect(e.v.snapshot().refusal).not.toHaveProperty('unchangeable');
    e.clear(REPORT, 2, 1);
    expect(e.insert(4).ok).toBe(true);
  });
});

describe('a deleted record with the total of other records', () => {
  /** A subtotal of two amounts in rows 3 and 5, and a grand total of the subtotals. */
  const given: Given = {
    report: { B2: 'SUM(Bank!D2:D5)' },
    balance: (r) => (r % 2 ? `SUM(C${r - 1}:C${r})` : 'C1*0'),
  };
  const lost =
    'Nothing was deleted: Bank!D3 in this record also counts other records, and the formula in Report!B2 needs it.';
  const remove = (e: Editor) => {
    e.go(BANK, 3, 0);
    return e.v.deleteRows().ok;
  };

  test('stays, and the message says how to move the total', async () => {
    const e = await mount(book(given));
    expect(saved(e.v, 'Report', 'B2')).toBe(150);
    expect(remove(e)).toBe(false);
    expect(strip(e.v).refusal).toBe(
      `${lost} Enter its formula in a record that stays, clear Bank!D3, then try again.`
    );
    expect(saved(e.v, 'Report', 'B2')).toBe(150);
    // The steps of the message keep the other payment.
    e.enter(BANK, 2, 3, '=SUM(C2:C3)');
    e.clear(BANK, 3, 3);
    expect(remove(e)).toBe(true);
    expect(saved(e.v, 'Report', 'B2')).toBe(130);
    expect(saved((await reopen(e.v)).v, 'Report', 'B2')).toBe(130);
    e.v.undo();
    expect(saved(e.v, 'Report', 'B2')).toBe(150);
  });

  test('gives the reason when the user cannot reach that total', async () => {
    const e = await mount(book({ ...given, hidden: HIDDEN }));
    expect(remove(e)).toBe(false);
    expect(e.v.snapshot().refusal).toMatchObject({
      code: 'filter-record-used',
      causeCell: 'Bank!D3',
      unchangeable: 'hidden-cell',
    });
    expect(strip(e.v).refusal).toBe(
      `${lost} That cell is in a hidden row or column. Show it in another application, then try again.`
    );
  });
});

test('the columns that a formula needs next to the new row', () => {
  const list = { name: 'Bank', range: [0, 0, 4, 3] } as const;
  const needs = (text: string, isBalance = false, host = 'Report') =>
    columnsNextTo({ text, host }, list, 3, isBalance);
  expect(needs('SUM(Bank!C1:C3)')).toEqual([[2, 2]]);
  expect(needs('SUM(Bank!B4:D9)')).toEqual([[1, 3]]);
  expect(needs('SUM(Bank!D9:B4)')).toEqual([[1, 3]]);
  // A range over the new row grows with it. Rows elsewhere say nothing about it.
  expect(needs('SUM(Bank!C1:C9)+Bank!C2+Bank!C5')).toEqual([]);
  expect(needs('Bank!D3+bank!C4')).toEqual([
    [3, 3],
    [2, 2],
  ]);
  expect(needs('Card!D3+D3')).toEqual([]);
  expect(needs('D3', false, 'Bank')).toEqual([[3, 3]]);
  // A cell beside the filter with a `$` row is a rate, but not when the formula is a balance.
  expect(needs('Bank!F$3')).toEqual([]);
  expect(needs('Bank!F$3', true)).toEqual([[5, 5]]);
  expect(needs('Bank!F3')).toEqual([[5, 5]]);
  // Whole columns and other workbooks name no row of the list.
  expect(needs('SUM(Bank!C:C)+[1]Bank!C3+SUM(Bank:Report!C1:C3)')).toEqual([]);
  expect(needs('SUM(')).toEqual([]);
});
