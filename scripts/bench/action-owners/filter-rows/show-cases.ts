// The cases of the check before a row edit (`filter-row-guard.ts`) and of the snapshot
// (`filterRowNotices`). `cases.ts` lists them with the other cases, and says how they run.

import {
  amount,
  BALANCE,
  byName,
  clear,
  FORMULAS,
  insert,
  remove,
  steps,
  TWO,
  UP_TO_THREE,
  type Case,
} from './case-parts.ts';
import {
  built,
  CHANGEABLE,
  changeable,
  EDITED,
  SHEETS,
  shownBalance,
  shownDone,
  shownEmpty,
  shownNamed,
  waited,
} from './expected-reads.ts';

/** The indexed cells of `Bank`. */
const bankCells = (last: number) => 4 * last;

/** The editor makes this check first. */
export const WAIT_CASES: readonly Case[] = [
  {
    // The named cell still holds its formula, so the edited sheet is not read.
    name: 'wait-none',
    kind: 'wait',
    plan: () => ({
      book: { report: BALANCE },
      steps: [[insert(4)], [insert(4)]],
      told: steps('change', 4, 'Report!B2'),
      reads: [waited('Report!B2')],
    }),
  },
  {
    // The steps ask for this row.
    name: 'wait-first',
    kind: 'wait',
    plan: () => ({
      book: { report: BALANCE },
      steps: [[insert(4)], [clear('Report', 'B2')], [insert(4)]],
      told: steps('fill', 4, 'Report!B2', { formulas: `${FORMULAS} Bank!D4` }),
      reads: [waited('Report!B2'), EDITED],
    }),
  },
  {
    name: 'wait-second',
    kind: 'wait',
    plan: () => ({
      book: { report: BALANCE },
      steps: [[insert(4)], [clear('Report', 'B2')], [insert(4)], [insert(5)]],
      told: {
        ...steps('fill', 4, 'Report!B2', { formulas: `${FORMULAS} Bank!D4` }),
        waits: 'filter-formula-missing',
      },
      reads: [waited('Report!B2'), EDITED],
    }),
  },
  {
    // The deleted record waits before the new one is in, and each empty cell is read.
    name: 'wait-delete',
    kind: 'wait',
    plan: () => ({
      book: { report: TWO },
      steps: [
        [insert(4)],
        [clear('Report', 'B2')],
        [insert(5)],
        [clear('Report', 'B3')],
        [remove(3)],
      ],
      told: {
        ...steps('insert', 5, 'Report!B2 Report!B3', { refusal: 'filter-range-end' }),
        waits: 'filter-formula-missing',
      },
      reads: [waited('Report!B2'), waited('Report!B3'), EDITED],
    }),
  },
];

export const SHOW_CASES: readonly Case[] = [
  {
    // The refusal looked at the cell of its own package. After an edit, the snapshot looks again.
    name: 'shown-change',
    kind: 'show',
    plan: () => ({
      book: { report: BALANCE },
      steps: [[insert(4)], [clear('Report', 'H22')], 'show'],
      told: steps('change', 4, 'Report!B2'),
      reads: [SHEETS, shownNamed('Report!B2'), ...changeable('Report!B2')],
    }),
  },
  {
    // The reason of the same package is known, so the next snapshot does not look for it.
    name: 'shown-change-again',
    kind: 'show',
    plan: () => ({
      book: { report: BALANCE },
      steps: [[insert(4)], [clear('Report', 'H22')], 'known', 'show'],
      told: steps('change', 4, 'Report!B2'),
      reads: [SHEETS, shownNamed('Report!B2')],
    }),
  },
  {
    // The user cannot select a cell in a hidden row (`x:row/@hidden`, 18.3.1.73).
    name: 'shown-change-hidden',
    kind: 'show',
    plan: () => ({
      book: { report: BALANCE, reportHidden: true },
      steps: [[insert(4)], [clear('Report', 'H22')], 'show'],
      told: steps('change', 4, 'Report!B2', { unchangeable: 'hidden-cell' }),
      reads: [SHEETS, shownNamed('Report!B2'), ...CHANGEABLE, shownEmpty('Report!B2')],
    }),
  },
  {
    // A locked cell (`x:sheetProtection`, 18.3.1.85) ends the search before the hidden lines.
    name: 'shown-change-locked',
    kind: 'show',
    plan: () => ({
      book: { report: BALANCE, reportLocked: true },
      steps: [[insert(4)], [amount('A2')], 'show'],
      told: steps('change', 4, 'Report!B2', { unchangeable: 'locked' }),
      reads: [SHEETS, shownNamed('Report!B2'), CHANGEABLE[0], shownEmpty('Report!B2')],
    }),
  },
  {
    // The defined name needs no look at a cell. The cell that was cleared for the row is empty.
    name: 'shown-change-name',
    kind: 'show',
    plan: () => ({
      book: { report: BALANCE, amounts: UP_TO_THREE },
      steps: [[insert(4)], [clear('Report', 'B2')], [insert(4)], 'show'],
      told: byName('Report!B2'),
      reads: [SHEETS, shownEmpty('Report!B2')],
    }),
  },
  {
    name: 'shown-insert',
    kind: 'show',
    plan: () => ({
      book: { report: BALANCE },
      steps: [[insert(4)], [clear('Report', 'B2')], 'show'],
      told: steps('insert', 4, 'Report!B2'),
      reads: [SHEETS, shownNamed('Report!B2'), shownEmpty('Report!B2')],
    }),
  },
  {
    // The first cell still held its formula at the refusal at another place, so no step needs it.
    name: 'shown-insert-elsewhere',
    kind: 'show',
    plan: () => ({
      book: { report: TWO },
      steps: [[insert(4)], [insert(5)], [clear('Report', 'B3')], 'show'],
      told: steps('insert', 5, 'Report!B3', { refusal: 'filter-range-end' }),
      reads: [SHEETS, shownNamed('Report!B3'), shownEmpty('Report!B3')],
    }),
  },
  {
    // The new row has no balance yet, so the steps name that cell too. Nothing read the sheet
    // since its rows moved, so this read builds its index. The records have no cell format, so the
    // new row takes no cell from them (`structure/filter-records.ts`).
    name: 'shown-fill',
    kind: 'show',
    plan: (last) => ({
      book: { report: BALANCE },
      steps: [[insert(4)], [clear('Report', 'B2')], [insert(4)], 'show'],
      told: steps('fill', 4, 'Report!B2', { formulas: `${FORMULAS} Bank!D4` }),
      reads: [
        SHEETS,
        shownDone('Report!B2'),
        shownEmpty('Report!B2'),
        built(shownBalance('Bank!D4'), bankCells(last)),
      ],
    }),
  },
  {
    // The balance is in, and that write read the sheet, so the index exists.
    name: 'shown-fill-with-balance',
    kind: 'show',
    plan: () => ({
      book: { report: BALANCE },
      steps: [[insert(4)], [clear('Report', 'B2')], [insert(4)], [amount('D4')], 'show'],
      told: steps('fill', 4, 'Report!B2', { formulas: FORMULAS }),
      reads: [SHEETS, shownDone('Report!B2'), shownEmpty('Report!B2'), shownBalance('Bank!D4')],
    }),
  },
];
