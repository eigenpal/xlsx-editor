// The ops, the workbooks, the notices and the plans that the cases of the row notices share
// (`cases.ts`).

import type { CellInput, WorkbookOp } from '../../../../packages/core/src/store/index.ts';
import type { Book, Cells } from './book.ts';
import {
  at,
  beyond,
  built,
  COLUMN,
  emptied,
  entered,
  FILTER,
  held,
  HOST,
  linked,
  marks,
  named,
  needs,
  NOTED,
  plain,
  TYPED,
} from './expected-reads.ts';
import type { Kind, Step, Told } from './run.ts';
import type { Read } from './trace.ts';

export const put = (sheet: string, ref: string, value: CellInput): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value,
});
export const amount = (ref: string) => put('Bank', ref, { type: 'number', value: 500 });
export const formula = (ref: string, text: string) => put('Bank', ref, { type: 'formula', text });
export const clear = (sheet: string, ref: string) => put(sheet, ref, { type: 'empty' });
export const insert = (start: number, sheet = 'Bank'): WorkbookOp => ({
  op: 'insertRows',
  sheet,
  start,
  count: 1,
});

export const remove = (start: number): WorkbookOp => ({
  op: 'deleteRows',
  sheet: 'Bank',
  start,
  count: 1,
});

export const QUIET: Told = { steps: null, below: null };
export const below = (last: number, first: number, end = first): Told => ({
  steps: null,
  below: `${first}-${end} A1:D${last}`,
});
export const steps = (
  step: 'change' | 'insert' | 'fill',
  at: number,
  cells: string,
  more: Partial<Pick<NonNullable<Told['steps']>, 'refusal' | 'formulas' | 'unchangeable'>> = {}
): Told => ({
  steps: { step, row: at, cells, refusal: 'filter-record-chain', ...more },
  below: null,
});

/** The range of the defined name `Amounts` that ends directly above row 4. */
export const UP_TO_THREE = 'Bank!$C$2:$C$3';
/** The step when that name refuses the row after the cells `restore`, which are empty. */
export const byName = (restore: string): Told => ({
  steps: {
    step: 'change',
    row: 4,
    cells: '',
    refusal: 'filter-range-end',
    unchangeable: 'defined-name',
    restore,
  },
  below: null,
});

export interface Case {
  readonly name: string;
  readonly kind: Kind;
  readonly cold?: boolean;
  /** The input and the expected outcome, for the last record row. */
  readonly plan: (last: number) => {
    readonly book: Omit<Book, 'last'>;
    readonly steps: readonly Step[];
    readonly told: Told;
    readonly reads: readonly Read[];
  };
}

/** `Bank!D3` is directly above the new row 4, so it can be a closing or an opening balance. */
export const BALANCE: Cells = { B2: 'Bank!D3' };
/** Also a range that ends directly above row 5. */
export const TWO = { B2: 'Bank!D3', B3: 'SUM(Bank!C$2:C4)' } as const;
export const FORMULAS = '=Bank!D3 =Bank!D4';
/** A range that ends above the last record, with a link to the balance of that record. */
export const partial = (last: number, top = 2) => `SUM(Bank!C$${top}:C${last - 1})+Bank!D${last}`;

export const amountPlan: Case['plan'] = (last) => ({
  book: {},
  steps: [[amount(`C${last + 1}`)]],
  told: below(last, last + 1),
  // The empty row takes a number with no look at the column.
  reads: [FILTER, entered(), ...beyond(), held(`${last + 1}`)],
});
export const linkPlan: Case['plan'] = (last) => ({
  book: {},
  steps: [[formula(`C${last + 1}`, `C${last}`)]],
  told: below(last, last + 1),
  reads: [
    FILTER,
    entered(),
    COLUMN,
    TYPED,
    at(`Bank!C${last}`, 'formulaKind.s1', 'entersAmount.s3'),
    ...beyond(),
    held(`${last + 1}`),
  ],
});
export const refusedPlan: Case['plan'] = () => ({
  book: { report: BALANCE },
  steps: [[insert(4)]],
  told: steps('change', 4, 'Report!B2'),
  reads: [...NOTED, named('Report!B2'), plain('Report!B2'), ...needs('Report!B2')],
});
export const insertPlan: Case['plan'] = () => ({
  book: { report: BALANCE },
  steps: [[insert(4)], [clear('Report', 'B2')], [insert(4)]],
  told: steps('fill', 4, 'Report!B2', { formulas: `${FORMULAS} Bank!D4` }),
  reads: [marks('Report!B2'), FILTER, HOST, linked('Bank!D3'), emptied('Report!B2')],
});
/** `plan` with an index build in some of its reads: the cells that each one indexes. */
export const coldly =
  (plan: Case['plan'], builds: (last: number) => Readonly<Record<number, number>>): Case['plan'] =>
  (last) => {
    const p = plan(last);
    const cells = builds(last);
    return { ...p, reads: p.reads.map((r, k) => (k in cells ? built(r, cells[k]) : r)) };
  };
