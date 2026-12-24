// Editors with a filtered list for the tests of its row notices (`filter-row-notices.ts`): a sheet
// `Bank` with the filter A1:D5 (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2) and a
// sheet `Report` with the formulas that read it.

import { expect } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import type { XlsxEditorInstance } from '../index.ts';
import { statusSlice, statusView } from '../chrome-status.ts';
import { englishText } from '../english.ts';
import { readXlsx } from '../../store/index.ts';
import { valueOf } from '../../store/__tests__/structure-filter-helpers.ts';
import { mountConnected } from './connected-mount.ts';

const viewers: XlsxEditorInstance[] = [];
/** Closes each editor that a test opened. */
export const closeEditors = () => {
  for (const v of viewers.splice(0)) v.destroy();
};

export const BANK = 0;
export const REPORT = 1;
export type Cells = Readonly<Record<string, string | number>>;
/** Bank with the filter A1:D5 and a balance in D, and Report. A string is a formula. */
export const book = (report: Cells, definedNames?: string) =>
  buildXlsx({
    ...(definedNames && { definedNames }),
    sheets: [
      {
        name: 'Bank',
        rows:
          row(
            1,
            ['Date', 'Payment', 'Amount', 'Balance'].map((v, k) => c(`${'ABCD'[k]}1`, v))
          ) +
          [10, 20, 40, 80]
            .map(
              (v, k) =>
                k + 2 &&
                row(k + 2, [c(`C${k + 2}`, v), c(`D${k + 2}`, 0, { f: `SUM(C$1:C${k + 2})` })])
            )
            .join(''),
        beforeMerges: '<autoFilter ref="A1:D5"/>',
      },
      {
        name: 'Report',
        rows: Object.entries(report)
          .map(([ref, v]) =>
            row(Number(ref.slice(1)), [typeof v === 'string' ? c(ref, 0, { f: v }) : c(ref, v)])
          )
          .join(''),
      },
    ],
  });
/** Two worksheets, each with a filter over A1:A3. */
export const twoLists = () =>
  buildXlsx({
    sheets: ['Cash', 'Card'].map((name) => ({
      name,
      rows: row(1, [c('A1', 'Amount')]) + row(2, [c('A2', 10)]) + row(3, [c('A3', 20)]),
      beforeMerges: '<autoFilter ref="A1:A3"/>',
    })),
  });
export const STATEMENT = { B2: 'Bank!D3', B3: 'Bank!C4', B4: 'B2+B3' };

export const open = (report: Cells = STATEMENT, definedNames?: string) =>
  mount(book(report, definedNames));
/** Another editor with the saved workbook of `v`, which has no notice yet. */
export const reopen = (v: XlsxEditorInstance) => mount(v.save()!);

export async function mount(bytes: Uint8Array) {
  const { viewer: v } = await mountConnected(viewers, bytes);
  const go = (sheet: number, r: number, col: number) => {
    v.setActiveSheet(sheet);
    v.select({ row: r - 1, col });
  };
  return {
    v,
    go,
    /** Insert a row above row `r` of Bank. */
    insert: (r: number) => {
      go(BANK, r, 0);
      return v.insertRows();
    },
    clear: (sheet: number, r: number, col: number) => {
      go(sheet, r, col);
      expect(v.clearValues().ok).toBe(true);
    },
    enter: (sheet: number, r: number, col: number, text: string) => {
      go(sheet, r, col);
      expect(v.enterValue(text).ok).toBe(true);
    },
  };
}

export type Editor = Awaited<ReturnType<typeof mount>>;

export function strip(v: XlsxEditorInstance) {
  const view = statusView(statusSlice(v.snapshot()), false, englishText);
  if (view.kind !== 'strip') throw new Error(view.kind);
  return { refusal: view.refusal, on: view.notices.filter((n) => n.on) };
}
/** The text of the steps or of the rows below, or null when that notice is off. */
export const said = (
  v: XlsxEditorInstance,
  id: 'insertSteps' | 'rowsBelowFilter' = 'insertSteps'
) => strip(v).on.find((n) => n.id === id)?.text ?? null;

export const packageOf = (bytes: Uint8Array) => {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('not read');
  return read.pkg;
};
/** The value of a cell in the saved workbook. */
export const saved = (v: XlsxEditorInstance, sheet: string, ref: string) =>
  valueOf(packageOf(v.save()!), sheet, ref);
