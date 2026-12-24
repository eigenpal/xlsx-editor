// The cases of the row notices. Each one opens a generated workbook in a real store, and calls
// the exported functions as the two hosts do: `followFilterRows` for each change of the store
// (`xlsx-editor.ts`), `missingFormulaRefusal` before each row edit and `noteInsert` after each
// insert (`cell-editing.ts`), and `filterRowNotices` for the snapshot (`editor-snapshot.ts`). Then it measures one of these calls.
//
// The expected reads come from the source of the files in `sites.ts`, in the order of its calls. They
// are written out here, in `case-parts.ts` and in `expected-reads.ts`, never taken from a run. Each
// case runs with 4 records and with 500, so a read that costs the rows of the sheet cannot give both answers. Only
// two costs grow with the list: an index build, and the search for a first amount in a column that
// has none.
//
// A cell write derives the next index from the last one, so the reads after it build nothing. A
// row insert moves the rows and derives none, so the first read of that sheet builds its index,
// and each later read shares it. So the first read of a cell that a row edit moved builds the index
// that the sheet needs next.

import { book } from './book.ts';
import {
  amount,
  amountPlan,
  BALANCE,
  below,
  byName,
  clear,
  coldly,
  formula,
  insert,
  insertPlan,
  linkPlan,
  partial,
  put,
  QUIET,
  refusedPlan,
  steps,
  TWO,
  UP_TO_THREE,
  type Case,
} from './case-parts.ts';
import {
  AFTER,
  at,
  BELOW,
  between,
  beyond,
  BEYOND_NOTED,
  BEYOND_SUBTOTAL,
  beyondColumn,
  beyondFormula,
  built,
  changed,
  checked,
  COLUMN,
  emptied,
  entered,
  FILTER,
  followed,
  further,
  held,
  HELD,
  heldBefore,
  HOST,
  HOST_BELOW,
  JOINED,
  joined,
  joinedColumn,
  joinedLink,
  kept,
  LINKED,
  linked,
  linkedBelow,
  marks,
  marksBelow,
  movedAgain,
  movedBack,
  NAME,
  named,
  NAMES,
  needs,
  NOTED,
  other,
  over,
  pending,
  plain,
  settles,
  TYPED,
} from './expected-reads.ts';
import { run, type Step, type Told } from './run.ts';
import { SHOW_CASES, WAIT_CASES } from './show-cases.ts';
import type { Read } from './trace.ts';

/** The last record row of the small and of the large workbook. */
export const SIZES = [5, 501] as const;

/** The indexed cells of each sheet of `book`. */
const bankCells = (last: number) => 4 * last;
const reportCells = (last: number, report: number) => last - 1 + report;

// ------------------------------------------------------------------ the cases

export const CASES: readonly Case[] = [
  // An amount below the filter.
  { name: 'amount', kind: 'follow', plan: amountPlan },
  {
    name: 'amount-cold',
    kind: 'follow',
    cold: true,
    plan: coldly(amountPlan, (last) => ({ 0: 0, 1: bankCells(last) })),
  },
  {
    // The balance of the row came first, and it takes the row, so it is no total.
    name: 'amount-after-balance',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`D${last + 1}`]: `SUM(C$1:C${last + 1})` } },
      steps: [[amount(`C${last + 1}`)]],
      told: below(last, last + 1),
      reads: [FILTER, entered(`${last + 1}`), COLUMN, HELD, ...beyond(), held(`${last + 1}`)],
    }),
  },
  {
    // The row repeats the last balance, so it is a total.
    name: 'amount-in-total',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`D${last + 1}`]: `D${last}` } },
      steps: [[amount(`C${last + 1}`)]],
      told: QUIET,
      reads: [
        FILTER,
        entered(`${last + 1}`),
        COLUMN,
        HELD,
        at(`Bank!D${last}`, 'formulaKind.s1', 'rowKind.s1', 'entersAmount.s4'),
      ],
    }),
  },
  {
    // The row repeats a typed amount, so it is a record.
    name: 'amount-with-link',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`D${last + 1}`]: `C${last}` } },
      steps: [[amount(`C${last + 1}`)]],
      told: below(last, last + 1),
      reads: [
        FILTER,
        entered(`${last + 1}`),
        COLUMN,
        HELD,
        at(`Bank!C${last}`, 'formulaKind.s1', 'rowKind.s1', 'entersAmount.s4'),
        ...beyond(),
        held(`${last + 1}`),
      ],
    }),
  },
  { name: 'link', kind: 'follow', plan: linkPlan },
  {
    name: 'link-cold',
    kind: 'follow',
    cold: true,
    plan: coldly(linkPlan, (last) => ({ 0: 0, 1: bankCells(last) })),
  },
  {
    // The linked cell holds a formula, so the link repeats a balance.
    name: 'link-to-balance',
    kind: 'follow',
    plan: (last) => ({
      book: {},
      steps: [[formula(`C${last + 1}`, `D${last}`)]],
      told: QUIET,
      reads: [
        FILTER,
        entered(),
        COLUMN,
        TYPED,
        at(`Bank!D${last}`, 'formulaKind.s1', 'entersAmount.s3'),
      ],
    }),
  },
  {
    name: 'name-of-records',
    kind: 'follow',
    plan: (last) => ({
      book: { amounts: `Bank!$C$2:$C$${last}` },
      steps: [[formula(`C${last + 1}`, 'SUM(Amounts)')]],
      told: QUIET,
      reads: [FILTER, entered(), COLUMN, TYPED, NAME],
    }),
  },
  {
    // The name reads another sheet, so the formula is no total of the list. The cells there hold
    // numbers, so the search ends with them. Nothing read that sheet yet, so the search builds its
    // index.
    name: 'name-of-report',
    kind: 'follow',
    plan: (last) => ({
      book: { amounts: 'Report!$H$22:$H$23' },
      steps: [[formula(`C${last + 1}`, 'SUM(Amounts)')]],
      told: below(last, last + 1),
      reads: [
        FILTER,
        entered(),
        COLUMN,
        TYPED,
        NAME,
        LINKED,
        built(followed('22-23'), reportCells(last, 0)),
        ...beyond(),
        held(`${last + 1}`),
      ],
    }),
  },
  {
    // No record of the column holds an amount, so the search reads each one. The second entry of
    // the change takes that answer, and searches no more.
    name: 'text-column',
    kind: 'follow',
    plan: (last) => ({
      book: {},
      steps: [[formula(`B${last + 1}`, '7+7'), formula(`B${last + 1}`, '8+8')]],
      told: QUIET,
      reads: [
        FILTER,
        entered(),
        over(`2-${last}`, 'holdsAmounts.s1', 'entersAmount.s2'),
        entered(),
      ],
    }),
  },
  {
    // The rows below are two now. The first one holds data, so the second one is not read.
    name: 'next-amount',
    kind: 'follow',
    plan: (last) => ({
      book: {},
      steps: [[amount(`C${last + 1}`)], [amount(`C${last + 2}`)]],
      told: below(last, last + 1, last + 2),
      reads: [FILTER, entered(), ...beyond(), held(`${last + 1}`)],
    }),
  },
  // An amount below entries that the workbook already holds.
  {
    name: 'amount-after-saved',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`C${last + 1}`]: 500 } },
      steps: [[amount(`C${last + 2}`)]],
      told: below(last, last + 1, last + 2),
      reads: [
        FILTER,
        entered(),
        between(`${last + 1}`),
        joinedColumn('2'),
        ...beyond(),
        held(`${last + 1}`),
      ],
    }),
  },
  {
    // The saved row repeats a typed amount, so it is an entry.
    name: 'amount-after-link',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`D${last + 1}`]: `C${last}` } },
      steps: [[amount(`C${last + 2}`)]],
      told: below(last, last + 1, last + 2),
      reads: [
        FILTER,
        entered(),
        between(`${last + 1}`),
        JOINED,
        joinedLink(`Bank!C${last}`),
        joinedColumn('2'),
        ...beyond(),
        held(`${last + 1}`),
      ],
    }),
  },
  {
    // The saved row repeats the last balance, so it is a total.
    name: 'amount-after-total',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`D${last + 1}`]: `D${last}` } },
      steps: [[amount(`C${last + 2}`)]],
      told: QUIET,
      reads: [FILTER, entered(), between(`${last + 1}`), JOINED, joinedLink(`Bank!D${last}`)],
    }),
  },
  {
    // The number of the saved row is in a column of names. The next amount of the change reads that
    // row no more.
    name: 'amounts-after-note',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`B${last + 1}`]: 7 } },
      steps: [[amount(`C${last + 2}`), amount(`C${last + 3}`)]],
      told: QUIET,
      reads: [FILTER, entered(), between(`${last + 1}`), joinedColumn(`2-${last}`), entered()],
    }),
  },
  {
    // An empty row above the amount ends the search at once.
    name: 'amount-after-gap',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`C${last + 1}`]: 500 } },
      steps: [[amount(`C${last + 3}`)]],
      told: QUIET,
      reads: [FILTER, entered(), between('')],
    }),
  },
  // An amount above entries that the workbook already holds.
  {
    // Both rows below are entries. The row itself comes after the first of them, and the reader of
    // the column is then the newest one, so it gets the visits of those two rows.
    name: 'amount-above-saved',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`C${last + 2}`]: 500, [`C${last + 3}`]: 500 } },
      steps: [[amount(`C${last + 1}`)]],
      told: below(last, last + 1, last + 3),
      reads: [
        FILTER,
        entered(),
        ...beyond(`${last + 2}`),
        beyondColumn('next', `2 ${last + 1} ${last + 3}`),
        held(`${last + 1}`),
      ],
    }),
  },
  {
    // The new row and the saved row each repeat a typed amount.
    name: 'link-above-link',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`C${last + 2}`]: `C${last}` } },
      steps: [[formula(`D${last + 1}`, `C${last}`)]],
      told: below(last, last + 1, last + 2),
      reads: [
        FILTER,
        entered(),
        COLUMN,
        TYPED,
        at(`Bank!C${last}`, 'formulaKind.s1', 'entersAmount.s3'),
        ...beyond(`${last + 2}`),
        ...beyondFormula('next', `Bank!C${last}`),
        beyondColumn('next', `2 ${last + 1}`),
        ...beyondFormula('last', `Bank!C${last}`),
        beyondColumn('last', '2'),
        held(`${last + 1}`),
      ],
    }),
  },
  {
    // The saved row repeats the last balance, so it is a total and ends the entries.
    name: 'amount-above-total',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`D${last + 2}`]: `D${last}` } },
      steps: [[amount(`C${last + 1}`)]],
      told: below(last, last + 1),
      reads: [
        FILTER,
        entered(),
        ...beyond(`${last + 2}`),
        ...beyondFormula('next', `Bank!D${last}`),
        held(`${last + 1}`),
      ],
    }),
  },
  {
    // The change also makes its own row a total, so the saved row is no part of the notice. The
    // balance goes into the noticed row, so the row is read again. The linked balance adds the
    // column of the new amount, so the link can be its opening balance, and the row stays.
    name: 'total-above-saved',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`C${last + 2}`]: 500 } },
      steps: [[amount(`C${last + 1}`), formula(`D${last + 1}`, `D${last}`)]],
      told: below(last, last + 1),
      reads: [
        FILTER,
        entered(),
        AFTER,
        ...checked(`${last + 1}`, `Bank!D${last}`),
        followed(`${last}`),
        further(`${last + 2}`),
        beyondColumn('next', `2 ${last + 1}`),
        ...beyondFormula('last', `Bank!D${last}`),
        held(`${last + 1}`),
      ],
    }),
  },
  {
    // A subtotal of the saved row is no entry, so the notice ends above it.
    name: 'subtotal-after-saved',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`C${last + 1}`]: 500 } },
      steps: [[formula(`C${last + 2}`, `SUM(C${last + 1}:C${last + 1})`)]],
      told: below(last, last + 1),
      reads: [
        FILTER,
        entered(),
        COLUMN,
        TYPED,
        between(`${last + 1}`),
        ...beyond(`${last + 2}`),
        BEYOND_SUBTOTAL,
        held(`${last + 1}`),
      ],
    }),
  },
  {
    // The linked cell adds the records, so the link is a total too. The entry and the row below
    // the last entry each follow it. The first of them builds the index of that sheet.
    name: 'link-to-total',
    kind: 'follow',
    plan: (last) => ({
      book: { report: { B2: `SUM(Bank!C$1:C$${last})` }, below: { [`C${last + 1}`]: 500 } },
      steps: [[formula(`C${last + 2}`, 'Report!B2')]],
      told: below(last, last + 1),
      reads: [
        FILTER,
        entered(),
        COLUMN,
        TYPED,
        LINKED,
        built(followed('2'), reportCells(last, 1)),
        between(`${last + 1}`),
        ...beyond(`${last + 2}`),
        BEYOND_SUBTOTAL,
        LINKED,
        followed('2'),
        held(`${last + 1}`),
      ],
    }),
  },
  {
    // A link to the last balance takes the place of a noticed amount, so the row can be a total.
    name: 'balance-in-noticed-row',
    kind: 'follow',
    plan: (last) => ({
      book: { below: { [`C${last + 3}`]: 500 } },
      steps: [
        [amount(`C${last + 1}`), amount(`C${last + 2}`)],
        [formula(`C${last + 2}`, `D${last}`)],
      ],
      told: { steps: null, below: `${last + 1}-${last + 3} A1:D${last} check ${last + 2}` },
      reads: [
        FILTER,
        AFTER,
        ...checked(`${last + 2}`, `Bank!D${last}`),
        followed(`${last}`),
        further(),
        held(`${last + 1}`),
      ],
    }),
  },
  {
    // A new number over the amount of the last row reads only the row below it.
    name: 'amount-corrected',
    kind: 'follow',
    plan: (last) => ({
      book: {},
      steps: [
        [amount(`C${last + 1}`)],
        [put('Bank', `C${last + 1}`, { type: 'number', value: 600 })],
      ],
      told: below(last, last + 1),
      reads: [FILTER, ...beyond(), held(`${last + 1}`)],
    }),
  },
  {
    // A clear that leaves a row bare drops it (`isBareRow`, `store/cells.ts`): no row to visit.
    name: 'amount-cleared',
    kind: 'follow',
    plan: (last) => ({
      book: {},
      steps: [[amount(`C${last + 1}`)], [clear('Bank', `C${last + 1}`)]],
      told: QUIET,
      reads: [held('')],
    }),
  },
  // The steps of a refused insert.
  { name: 'refused', kind: 'note', plan: refusedPlan },
  {
    name: 'refused-cold',
    kind: 'note',
    cold: true,
    plan: coldly(refusedPlan, (last) => ({ 0: 0, 2: reportCells(last, 1) })),
  },
  {
    // Another place names another cell. The first cell is still empty, so it stays.
    name: 'refused-again',
    kind: 'note',
    plan: () => ({
      book: { report: TWO },
      steps: [[insert(4)], [clear('Report', 'B2')], [insert(5)]],
      told: steps('change', 5, 'Report!B3', { refusal: 'filter-range-end' }),
      reads: [
        ...NOTED,
        named('Report!B3'),
        other('Report!B2'),
        plain('Report!B3'),
        ...needs('Report!B3'),
      ],
    }),
  },
  {
    // Two cells are empty from the first place, so the new refusal reads both.
    name: 'refused-third',
    kind: 'note',
    plan: () => ({
      book: { report: { ...TWO, B4: 'Bank!D3*2' } },
      steps: [
        [insert(4)],
        [clear('Report', 'B2')],
        [insert(4)],
        [clear('Report', 'B4')],
        [insert(5)],
      ],
      told: steps('change', 5, 'Report!B3', { refusal: 'filter-range-end' }),
      reads: [
        ...NOTED,
        named('Report!B3'),
        other('Report!B2'),
        other('Report!B4'),
        plain('Report!B3'),
        ...needs('Report!B3'),
      ],
    }),
  },
  {
    // The defined name refuses the row after the cell. The steps go on with the cell that is empty.
    name: 'refused-name',
    kind: 'note',
    plan: () => ({
      book: { report: BALANCE, amounts: UP_TO_THREE },
      steps: [[insert(4)], [clear('Report', 'B2')], [insert(4)]],
      told: byName('Report!B2'),
      reads: [NOTED[0], NAMES],
    }),
  },
  {
    name: 'refused-name-two',
    kind: 'note',
    plan: () => ({
      book: { report: { B2: 'Bank!D3', B3: 'Bank!D3*2' }, amounts: UP_TO_THREE },
      steps: [
        [insert(4)],
        [clear('Report', 'B2')],
        [insert(4)],
        [clear('Report', 'B3')],
        [insert(4)],
      ],
      told: byName('Report!B2 Report!B3'),
      reads: [NOTED[0], NAMES],
    }),
  },
  {
    name: 'cleared',
    kind: 'follow',
    plan: () => ({
      book: { report: BALANCE },
      steps: [[insert(4)], [clear('Report', 'B2')]],
      told: steps('insert', 4, 'Report!B2'),
      reads: [changed('Report!B2')],
    }),
  },
  {
    // A change of another cell leaves the first step.
    name: 'not-cleared',
    kind: 'follow',
    plan: () => ({
      book: { report: BALANCE },
      steps: [[insert(4)], [clear('Report', 'H22')]],
      told: steps('change', 4, 'Report!B2'),
      reads: [changed('Report!B2')],
    }),
  },
  { name: 'inserted', kind: 'follow', plan: insertPlan },
  {
    name: 'inserted-cold',
    kind: 'follow',
    cold: true,
    plan: coldly(insertPlan, (last) => ({ 0: reportCells(last, 0), 1: 0, 3: bankCells(last) })),
  },
  {
    // Each cell of the steps moves on its own, and only the first one links to a balance.
    name: 'inserted-two',
    kind: 'follow',
    plan: () => ({
      book: { report: TWO },
      steps: [
        [insert(4)],
        [clear('Report', 'B2')],
        [insert(5)],
        [clear('Report', 'B3')],
        [insert(4)],
      ],
      told: steps('fill', 4, 'Report!B2 Report!B3', { refusal: 'filter-range-end' }),
      reads: [
        marks('Report!B2'),
        marks('Report!B3'),
        FILTER,
        HOST,
        linked('Bank!D3'),
        HOST,
        emptied('Report!B2'),
        emptied('Report!B3'),
      ],
    }),
  },
  // The steps beside the undo history.
  {
    // The undone edit is older than the refusal, and it changes no cell of the steps.
    name: 'undo-older',
    kind: 'follow',
    plan: () => ({
      book: { report: BALANCE },
      steps: [[clear('Report', 'H22')], [insert(4)], 'undo'],
      told: steps('change', 4, 'Report!B2'),
      reads: [
        kept('Report!B2'),
        changed('Report!B2'),
        pending('Report!B2'),
        heldBefore('Report!B2'),
      ],
    }),
  },
  {
    // The undo of the amount ends its notice, and keeps the steps.
    name: 'undo-older-amount',
    kind: 'follow',
    plan: (last) => ({
      book: { report: BALANCE },
      steps: [[amount(`C${last + 1}`)], [insert(4)], 'undo'],
      told: steps('change', 4, 'Report!B2'),
      reads: [
        kept('Report!B2'),
        changed('Report!B2'),
        pending('Report!B2'),
        heldBefore('Report!B2'),
      ],
    }),
  },
  {
    // The undone entry typed the formula that refuses the row, so nothing needs a formula again.
    name: 'undo-typed-formula',
    kind: 'follow',
    plan: () => ({
      book: {},
      steps: [[put('Report', 'B2', { type: 'formula', text: 'Bank!D3' })], [insert(4)], 'undo'],
      told: steps('insert', 4, ''),
      reads: [kept('Report!B2')],
    }),
  },
  {
    name: 'undo-clear',
    kind: 'follow',
    plan: () => ({
      book: { report: BALANCE },
      steps: [[insert(4)], [clear('Report', 'B2')], 'undo'],
      told: QUIET,
      reads: [changed('Report!B2'), pending('Report!B2'), heldBefore('Report!B2')],
    }),
  },
  {
    // The entry has the steps of an earlier refusal, whose cell still holds its formula.
    name: 'undo-between-refusals',
    kind: 'follow',
    plan: () => ({
      book: { report: TWO },
      steps: [[insert(4)], [clear('Report', 'H22')], [insert(5)], 'undo'],
      told: steps('change', 5, 'Report!B3', { refusal: 'filter-range-end' }),
      reads: [
        joined('Report!B2'),
        kept('Report!B3'),
        changed('Report!B3'),
        pending('Report!B3'),
        heldBefore('Report!B3'),
      ],
    }),
  },
  {
    // The undo empties the cell of the first record, so it joins the newer steps.
    name: 'undo-last-formula',
    kind: 'follow',
    plan: () => ({
      book: { report: TWO },
      steps: [
        [insert(4)],
        [clear('Report', 'B2')],
        [insert(4)],
        [put('Report', 'B2', { type: 'formula', text: 'Bank!D4' })],
        [insert(6)],
        'undo',
      ],
      told: steps('change', 6, 'Report!B3', { refusal: 'filter-range-end' }),
      reads: [
        joined('Report!B2'),
        kept('Report!B3'),
        changed('Report!B3'),
        pending('Report!B2'),
        pending('Report!B3'),
      ],
    }),
  },
  {
    name: 'moved',
    kind: 'follow',
    plan: (last) => ({
      book: { report: BALANCE },
      steps: [[insert(4)], [insert(1, 'Report')]],
      told: steps('change', 4, 'Report!B3'),
      reads: [
        marks('Report!B2'),
        FILTER,
        HOST,
        built(settles('Report!B3'), reportCells(last, 1)),
        changed('Report!B3'),
      ],
    }),
  },
  {
    // The undone row was above the named cell.
    name: 'undo-moved',
    kind: 'follow',
    plan: () => ({
      book: { report: BALANCE },
      steps: [[insert(1, 'Report')], [insert(4)], 'undo'],
      told: steps('change', 4, 'Report!B2'),
      reads: [
        ...movedBack('Report!B3', 'Report!B2'),
        kept('Report!B2'),
        changed('Report!B2'),
        pending('Report!B2'),
      ],
    }),
  },
  {
    // The undone row was above the list, so the place of the record moves.
    name: 'undo-moved-list',
    kind: 'follow',
    plan: () => ({
      book: { report: { B3: TWO.B3 } },
      steps: [[insert(1)], [insert(6)], 'undo'],
      told: steps('change', 5, 'Report!B3', { refusal: 'filter-range-end' }),
      reads: [
        ...movedBack('Report!B3', 'Report!B3'),
        kept('Report!B3'),
        changed('Report!B3'),
        pending('Report!B3'),
      ],
    }),
  },
  {
    // The refusal came while the row was undone.
    name: 'redo-moved',
    kind: 'follow',
    plan: (last) => ({
      book: { report: BALANCE },
      steps: [[insert(1, 'Report')], 'undo', [insert(4)], 'redo'],
      told: steps('change', 4, 'Report!B3'),
      reads: [...movedAgain('Report!B2', 'Report!B3', reportCells(last, 1)), changed('Report!B3')],
    }),
  },
  {
    name: 'redo-moved-list',
    kind: 'follow',
    plan: (last) => ({
      book: { report: { B3: TWO.B3 } },
      steps: [[insert(1)], 'undo', [insert(5)], 'redo'],
      told: steps('change', 6, 'Report!B3', { refusal: 'filter-range-end' }),
      reads: [...movedAgain('Report!B3', 'Report!B3', reportCells(last, 1)), changed('Report!B3')],
    }),
  },
  {
    // The way back gives the steps of before, and moves nothing.
    name: 'redo-same',
    kind: 'follow',
    plan: () => ({
      book: { report: BALANCE },
      steps: [[insert(1, 'Report')], [insert(4)], 'undo', 'redo'],
      told: steps('change', 4, 'Report!B3'),
      reads: [changed('Report!B3')],
    }),
  },
  // An insert below the filter with nothing under it changes no part of the workbook.
  {
    name: 'inserted-below',
    kind: 'note',
    plan: (last) => ({
      book: { report: { B2: partial(last) } },
      steps: [[insert(last)], [clear('Report', 'B2')], [insert(last + 1)]],
      told: {
        ...below(last, last + 1),
        steps: steps('fill', last + 1, 'Report!B2', { refusal: 'filter-range-end' }).steps,
      },
      reads: [
        marksBelow('Report!B2'),
        BELOW,
        HOST_BELOW,
        linkedBelow(`Bank!D${last}`),
        ...BEYOND_NOTED,
      ],
    }),
  },
  {
    name: 'inserted-below-two',
    kind: 'note',
    plan: (last) => ({
      book: { report: { B2: partial(last), B3: partial(last, 3) } },
      steps: [
        [insert(last)],
        [clear('Report', 'B2')],
        [insert(last)],
        [clear('Report', 'B3')],
        [insert(last + 1)],
      ],
      told: {
        ...below(last, last + 1),
        steps: steps('fill', last + 1, 'Report!B2 Report!B3', { refusal: 'filter-range-end' })
          .steps,
      },
      reads: [
        marksBelow('Report!B2'),
        marksBelow('Report!B3'),
        BELOW,
        HOST_BELOW,
        linkedBelow(`Bank!D${last}`),
        HOST_BELOW,
        linkedBelow(`Bank!D${last}`),
        ...BEYOND_NOTED,
      ],
    }),
  },
  ...WAIT_CASES,
  ...SHOW_CASES,
];

/** The outcome of a case at one size. */
export interface Outcome<T extends object = Told> {
  readonly told: T;
  readonly reads: readonly Read[];
}

export interface Result<T extends object = Told> {
  readonly name: string;
  /** The bytes and the steps of each size. */
  readonly inputs: readonly { readonly bytes: Uint8Array; readonly steps: readonly Step[] }[];
  readonly expected: readonly Outcome<T>[];
  readonly actual: readonly Outcome<T>[];
}

export function runCase({ name, kind, cold = false, plan }: Case): Result {
  const plans = SIZES.map((last) => {
    const p = plan(last);
    return { ...p, bytes: book({ ...p.book, last }) };
  });
  return {
    name,
    inputs: plans.map(({ bytes, steps }) => ({ bytes, steps })),
    expected: plans.map((p) => ({ told: p.told, reads: p.reads })),
    actual: plans.map((p) => run(p.bytes, p.steps, kind, cold)),
  };
}
