// The reads of the sheet index and of the workbook index behind the count of a new row of a filtered
// list (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2): how often each total of the
// workbook (`x:f`, `CT_CellFormula`, 18.3.1.40) has its amount. A changed identity needs review.
//
// The names follow `sites.ts`. A method of a class has the name of its class first.

import { siteGroup } from './sites.ts';

const ADDED = {
  'checkOf.s1': 'placedFormula',
  'checkOf.w1': 'placedFormula',
  'checkOf.w2': 'partOf',
  'countedList.w1': null,
  'nextCells.w1': null,
  'notedBlocker.w1': null,
  'oldTextCells.s1': 'placedFormula',
  'oldTextCells.w1': 'placedFormula',
  'partOf.w1': null,
  'placedFormula.s1': null,
  'placedFormula.w1': null,
  'shownCheck.s1': 'checkOf',
  'shownCheck.w1': 'checkOf',
  'withAnswers.s1': 'placedFormula',
  'withAnswers.w1': 'placedFormula',
  'withoutSettled.w1': 'partOf',
} as const;

const COUNTS = {
  'RowCounter.cell.s1': 'cellIn',
  'RowCounter.inBox.s1': 'formulasIn',
  'RowCounter.partOf.w1': null,
  'RowCounter.sameKeys.s1': 'cellIn',
  'cellIn.s1': null,
  'countRow.s1': 'formulasIn',
  'countRow.s2': 'holdsNumber',
  'formulasIn.s1': null,
  'formulasOf.s1': null,
  'groupColumns.s1': null,
  'groupColumns.w1': 'recordFormula',
  'holdsNumber.s1': 'cellIn',
  'isFilled.s1': 'cellIn',
  'isRead.s1': 'readersOf',
  'isRead.w1': 'readersOf',
  'movedTotal.s1': 'cellIn',
  'movedTotal.s2': 'cellIn',
  'namesRange.w1': null,
  'nearestText.s1': 'formulasIn',
  'ownTotal.s1': 'nearestText',
  'ownTotal.s2': 'nearestText',
  'readersOf.s1': 'formulasOf',
  'readersOf.w1': null,
  'recordFormula.w1': 'recordText',
  'recordText.w1': 'namesRange',
  'textAt.s1': 'cellIn',
  'totalBlocker.s1': 'uncheckedTotal',
  'totalBlocker.w1': 'uncheckedTotal',
  'totalColumn.s1': 'formulasIn',
  'totalColumn.s2': 'cellIn',
  'totalColumn.w1': 'recordFormula',
  'totalsOver.s1': 'formulasIn',
  'totalsOver.s2': 'readersOf',
  'totalsOver.w1': 'readersOf',
  'uncheckedTotal.s1': 'isRead',
  'uncheckedTotal.w1': 'isRead',
  'uncheckedTotal.w2': 'recordText',
} as const;

const PROGRESS = {
  'checkStep.s1': 'holdsAmount',
  'checkStep.s2': 'holdsAmount',
  'holdsAmount.s1': null,
} as const;

export type CountSite = keyof typeof ADDED | keyof typeof COUNTS | keyof typeof PROGRESS;

const DIR = 'packages/core/src/editor';
export const ADDED_FILE = `${DIR}/filter-row-added.ts`;
export const COUNTS_FILE = `${DIR}/filter-row-counts.ts`;
export const PROGRESS_FILE = `${DIR}/filter-row-progress.ts`;

export const COUNT_SITES = siteGroup<CountSite>(
  [
    [ADDED_FILE, ADDED],
    [COUNTS_FILE, COUNTS],
    [PROGRESS_FILE, PROGRESS],
  ],
  ['formulasIn', 'formulasOf']
);

/**
 * The sites whose helper always has its answer. Each caller asks `totalColumn` for the same column of
 * the same sheet revision first, and that call keeps the rows (`formulasIn`). So these sites run, and
 * no command makes one of them read the index. The checks require that.
 */
export const KEPT_SITES: ReadonlySet<string> = new Set<CountSite>([
  'countRow.s1',
  'nearestText.s1',
  'ownTotal.s1',
  'ownTotal.s2',
  'totalsOver.s1',
]);
