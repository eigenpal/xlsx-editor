// The reads behind the count of a new row, by the functions of the source that make them
// (`count-sites.ts`), as the cases expect them (`count-cases.ts`). They follow the calls in the
// source, and none comes from a run.

import type { CountSite } from './count-sites.ts';
import { readsOf } from './expected-reads.ts';
import type { Read } from './trace.ts';

const { w, at, over } = readsOf<CountSite>();
const kept = (...sites: CountSite[]): Read => ({ ...w(...sites), kept: true });
const walk = (walked: number, ...sites: CountSite[]): Read => ({ ...w(...sites), walked });

/** The rows that a walk of one column visits, or `kept` when that revision has them already. */
export type Rows = string | 'kept';
const column = (rows: Rows, ...sites: CountSite[]) =>
  rows === 'kept' ? kept('formulasIn.s1', ...sites) : over(rows, 'formulasIn.s1', ...sites);

// ------------------------------------------------------------------ filter-row-added.ts

export const LIST = w('countedList.w1');
export const NEXT = w('nextCells.w1');
export const NOTED = w('notedBlocker.w1');
/** The present formula of a cleared cell, against the noted text. */
export const oldText = (ref: string): readonly Read[] => [
  w('placedFormula.w1', 'oldTextCells.w1'),
  at(ref, 'placedFormula.s1', 'oldTextCells.s1'),
];
export const answer = (ref: string): readonly Read[] => [
  w('placedFormula.w1', 'withAnswers.w1'),
  at(ref, 'placedFormula.s1', 'withAnswers.s1'),
];
/** The present formula of a cell that took the row in a column with no totals. */
export const asked = (ref: string): readonly Read[] => [
  w('placedFormula.w1', 'checkOf.w1', 'shownCheck.w1'),
  at(ref, 'placedFormula.s1', 'checkOf.s1', 'shownCheck.s1'),
];
/** The sheet of a total at the place of an answer that leaves the row out. */
export const LEFT = w('partOf.w1', 'checkOf.w2', 'shownCheck.w1');
/** The sheet of a new value in the number of a noted row. */
export const SETTLED = w('partOf.w1', 'withoutSettled.w1');

// ------------------------------------------------------------------ filter-row-counts.ts

/** `totalColumn`: the formulas of the column, and the key of each total. */
export const totals = (rows: Rows, ...keys: string[]): readonly Read[] => [
  column(rows, 'totalColumn.s1'),
  ...keys.map((ref) => at(ref, 'cellIn.s1', 'totalColumn.s2')),
];
/** A record formula that has only a name: whether the name holds a range. */
export const NAMED_TOTAL = w(
  'namesRange.w1',
  'recordText.w1',
  'recordFormula.w1',
  'totalColumn.w1'
);
export const NAMED_COLUMN = w(
  'namesRange.w1',
  'recordText.w1',
  'recordFormula.w1',
  'groupColumns.w1'
);
export const NAMED_TEXT = w(
  'namesRange.w1',
  'recordText.w1',
  'uncheckedTotal.w2',
  'totalBlocker.w1'
);
export const filled = (...refs: string[]) => refs.map((ref) => at(ref, 'cellIn.s1', 'isFilled.s1'));
export const near = (rows: string) => over(rows, 'groupColumns.s1');

/** The formulas of each sheet: `Bank` and then `Report`. A number is the cells of a first walk. */
type Walks = readonly [bank: number | 'kept', report: number | 'kept'];
const readers = (walks: Walks, w1: CountSite[], s1: CountSite[]): readonly Read[] => [
  w('readersOf.w1', ...w1),
  ...walks.map((n) =>
    n === 'kept'
      ? kept('formulasOf.s1', 'readersOf.s1', ...s1)
      : walk(n, 'formulasOf.s1', 'readersOf.s1', ...s1)
  ),
];
/** Whether a formula reads the column of a cleared total. */
export const isRead = (...walks: Walks) =>
  readers(
    walks,
    ['isRead.w1', 'uncheckedTotal.w1', 'totalBlocker.w1'],
    ['isRead.s1', 'uncheckedTotal.s1', 'totalBlocker.s1']
  );
/** The totals of the workbook over a column. */
export const readTotals = (...walks: Walks): readonly Read[] => [
  kept('formulasIn.s1', 'totalsOver.s1'),
  ...readers(walks, ['totalsOver.w1'], ['totalsOver.s2']),
];

/** One total of the list: its cell, the column of the amounts, and the two keys to compare. */
interface Total {
  readonly cell: string;
  /** Absent for a formula that the search does not follow. */
  readonly amounts?: Rows;
  readonly keys?: readonly [own: string, row: string];
}
const sameKeys = (refs: readonly string[] = []) =>
  refs.map((ref) => at(ref, 'cellIn.s1', 'RowCounter.sameKeys.s1'));
const inBox = (rows: Rows) => column(rows, 'RowCounter.inBox.s1');
/** What a formula of another sheet adds: its column of totals is known, and then its own sheet. */
export const REPORT_TEXT: readonly Read[] = [inBox('kept'), w('RowCounter.partOf.w1')];
/** What a conditional sum in the new row would add. */
export const keyText = (key: string): readonly Read[] => [inBox('kept'), ...sameKeys([key, key])];
/** `countRow`: each total of the column, the typed total of the new row `own`, and the texts. */
export const count = (
  list: readonly Total[],
  own: string,
  texts: readonly Read[]
): readonly Read[] => [
  kept('formulasIn.s1', 'countRow.s1'),
  ...list.flatMap(({ cell, amounts, keys }) => [
    at(cell, 'cellIn.s1', 'RowCounter.cell.s1'),
    ...(amounts === undefined ? [] : [inBox(amounts)]),
    ...sameKeys(keys),
  ]),
  at(own, 'cellIn.s1', 'holdsNumber.s1', 'countRow.s2'),
  ...texts,
];

/** The formula of the nearest record: for a value of each record, and for a total with a key. */
export const RECORD_TEXT = kept('formulasIn.s1', 'nearestText.s1', 'ownTotal.s1');
export const KEY_TEXT = kept('formulasIn.s1', 'nearestText.s1', 'ownTotal.s2');
export const text = (ref: string) => at(ref, 'cellIn.s1', 'textAt.s1');
/** The keys of the deleted record and of a record next to it. */
export const moves = (own: string, next: string): readonly Read[] => [
  at(own, 'cellIn.s1', 'movedTotal.s1'),
  at(next, 'cellIn.s1', 'movedTotal.s2'),
];

// ------------------------------------------------------------------ filter-row-progress.ts

/** Whether the new row holds an amount: outside the column of an answer, and in a column of amounts. */
export const otherAmount = (rows: string) => over(rows, 'holdsAmount.s1', 'checkStep.s1');
export const amountIn = (rows: string) => over(rows, 'holdsAmount.s1', 'checkStep.s2');
