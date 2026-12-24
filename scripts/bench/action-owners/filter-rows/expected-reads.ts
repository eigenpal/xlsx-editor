// The reads that each source path of the row notices makes, by its sites from the reader outwards
// (`sites.ts`), as the cases expect them (`cases.ts`). They follow the calls in the source, and
// none comes from a run.

import type { Site } from './sites.ts';
import type { Read } from './trace.ts';

/** The reads of one site group, by their sites from the reader outwards. */
export function readsOf<S extends string>() {
  /** A read of the workbook index. */
  const w = (...sites: S[]): Read => ({ sites, builds: 0, cells: 0, at: '', rows: '' });
  return {
    w,
    /** A read of a sheet index that looks up one cell. */
    at: (ref: string, ...sites: S[]): Read => ({ ...w(...sites), at: ref }),
    /** A read of a sheet index that visits rows. */
    over: (rows: string, ...sites: S[]): Read => ({ ...w(...sites), rows }),
  };
}
const { w, at, over } = readsOf<Site>();
export { at, over };
/** The same read with no index for its package or sheet yet. */
export const built = (read: Read, cells = 0): Read => ({ ...read, builds: 1, cells });

export const FILTER = w('partOf.w1', 'stateAfter.w1', 'followFilterRows.w1');
/** The row of the new amount. It visits no row when the sheet has no such row. */
export const entered = (rows = '') => over(rows, 'entersAmount.s1');
export const COLUMN = over('2', 'holdsAmounts.s1', 'entersAmount.s2');
export const held = (rows: string) =>
  over(rows, 'rowHolds.s1', 'current.s3', 'followFilterRows.s3');
/** The kind of the typed formula, and of a formula that the row holds. */
export const TYPED = w('formulaKind.w1', 'entersAmount.w1');
export const HELD = w('formulaKind.w1', 'rowKind.w1', 'entersAmount.w2');
/** The rows between the list and the new amount, from the lowest one up. */
export const between = (rows: string) => over(rows, 'joinsEntries.s1');
export const JOINED = w('formulaKind.w1', 'rowKind.w1', 'isEntry.w1', 'joinsEntries.w1');
export const joinedLink = (ref: string) =>
  at(ref, 'formulaKind.s1', 'rowKind.s1', 'isEntry.s1', 'joinsEntries.s2');
export const joinedColumn = (rows: string) =>
  over(rows, 'holdsAmounts.s1', 'isEntry.s2', 'joinsEntries.s2');
/** The rows of the notice after the change, and the rows below the last one. */
export const AFTER = w('withEntriesBelow.w1', 'stateAfter.w3', 'followFilterRows.w1');
export const further = (rows = '') => over(rows, 'entriesBelow.s1');
export const beyond = (rows = ''): readonly Read[] => [AFTER, further(rows)];
/** A saved row with a formula that is a subtotal by its text alone. */
export const BEYOND_SUBTOTAL = w('formulaKind.w1', 'rowKind.w1', 'isEntry.w1', 'entriesBelow.w1');
/** A formula in a noticed row that links to the cell `ref`: the row is read again. */
export const checked = (row: string, ref: string): readonly Read[] => [
  over(row, 'checkRows.s1'),
  w('formulaKind.w1', 'rowKind.w1', 'checkRows.w1'),
  at(ref, 'formulaKind.s1', 'rowKind.s1', 'checkRows.s2'),
];
/** A followed reference to another sheet, and the rows that a followed reference reads. */
export const LINKED = w('readTotal.w1');
export const followed = (rows: string) => over(rows, 'readTotal.s1');
/** The same for an insert that made no store change. */
export const BEYOND_NOTED: readonly Read[] = [
  w('withEntriesBelow.w1', 'stateAfter.w3', 'noteInsert.w2'),
  over('', 'entriesBelow.s1'),
];
/** `next` for a row below, and `last` for the last new row itself. */
const FROM = {
  next: ['entriesBelow.s2', 'entriesBelow.w1'],
  last: ['entriesBelow.s3', 'entriesBelow.w2'],
} as const;
export const beyondColumn = (from: keyof typeof FROM, rows: string) =>
  over(rows, 'holdsAmounts.s1', 'isEntry.s2', FROM[from][0]);
export const beyondFormula = (from: keyof typeof FROM, ref: string): readonly Read[] => [
  w('formulaKind.w1', 'rowKind.w1', 'isEntry.w1', FROM[from][1]),
  at(ref, 'formulaKind.s1', 'rowKind.s1', 'isEntry.s1', FROM[from][0]),
];
export const NAME = w('definedText.w1', 'formulaKind.w2', 'entersAmount.w1');

export const NOTED = [
  w('partOf.w1', 'noteRefusedInsert.w1', 'noteInsert.w1'),
  w('partOf.w1', 'noteRefusedInsert.w2', 'noteInsert.w1'),
] as const;
export const named = (ref: string) =>
  at(ref, 'cellAt.s1', 'contentOf.s1', 'noteRefusedInsert.s1', 'noteInsert.s1');
export const other = (ref: string) =>
  at(ref, 'cellAt.s1', 'contentOf.s1', 'noteRefusedInsert.s2', 'noteInsert.s1');
export const plain = (ref: string) => at(ref, 'cellAt.s1', 'noteRefusedInsert.s3', 'noteInsert.s1');

export const changed = (ref: string) =>
  at(ref, 'cellAt.s1', 'contentOf.s1', 'stepOf.s2', 'current.s1', 'followFilterRows.s3');
export const emptied = (ref: string) =>
  at(
    ref,
    'cellAt.s1',
    'contentOf.s1',
    'emptied.s1',
    'stepOf.s1',
    'current.s1',
    'followFilterRows.s3'
  );
/** The cells that a row edit moves: read before it, and again after it when they hold a formula. */
export const marks = (ref: string) =>
  at(ref, 'cellAt.s1', 'contentOf.s1', 'marked.s1', 'stateAfter.s1', 'followFilterRows.s1');
export const settles = (ref: string) =>
  at(ref, 'cellAt.s1', 'settled.s1', 'stateAfter.s3', 'followFilterRows.s1');
export const HOST = w('movedForms.w1', 'movedSteps.w1', 'stateAfter.w2', 'followFilterRows.w1');
export const linked = (ref: string) =>
  at(ref, 'cellAt.s1', 'movedForms.s1', 'movedSteps.s1', 'stateAfter.s2', 'followFilterRows.s1');

export const marksBelow = (ref: string) =>
  at(ref, 'cellAt.s1', 'contentOf.s1', 'marked.s1', 'stateAfter.s1', 'noteInsert.s2');
export const BELOW = w('partOf.w1', 'stateAfter.w1', 'noteInsert.w2');
export const HOST_BELOW = w('movedForms.w1', 'movedSteps.w1', 'stateAfter.w2', 'noteInsert.w2');
export const linkedBelow = (ref: string) =>
  at(ref, 'cellAt.s1', 'movedForms.s1', 'movedSteps.s1', 'stateAfter.s2', 'noteInsert.s2');

// An undo looks whether a cell of the steps is empty, and what it held before.
export const pending = (ref: string) =>
  at(
    ref,
    'cellAt.s1',
    'contentOf.s1',
    'emptied.s1',
    'leavesWork.s1',
    'current.s2',
    'followFilterRows.s3'
  );
export const heldBefore = (ref: string) =>
  at(ref, 'cellAt.s1', 'contentOf.s1', 'leavesWork.s2', 'current.s2', 'followFilterRows.s3');
/** The cells of the steps that the entry had, after an undo of it. */
export const joined = (ref: string) =>
  at(ref, 'cellAt.s1', 'contentOf.s1', 'emptied.s1', 'newerSteps.s3', 'followFilterRows.s2');
/** The cells of the newer steps after that undo. */
export const kept = (ref: string) =>
  at(ref, 'cellAt.s1', 'contentOf.s1', 'emptied.s1', 'newerSteps.s4', 'followFilterRows.s2');
/** An undo of a row edit from before the refusal. */
export const movedBack = (from: string, to: string): readonly Read[] => [
  at(
    from,
    'cellAt.s1',
    'contentOf.s1',
    'marked.s1',
    'movedBack.s1',
    'newerSteps.s1',
    'followFilterRows.s2'
  ),
  w('partOf.w1', 'movedBack.w1', 'newerSteps.w1', 'followFilterRows.w2'),
  at(to, 'cellAt.s1', 'settled.s1', 'movedBack.s2', 'newerSteps.s1', 'followFilterRows.s2'),
];
/** A redo of a row edit from before the refusal. */
export const movedAgain = (from: string, to: string, cells: number): readonly Read[] => [
  at(
    from,
    'cellAt.s1',
    'contentOf.s1',
    'marked.s1',
    'stateAfter.s1',
    'newerSteps.s2',
    'followFilterRows.s2'
  ),
  w('partOf.w1', 'stateAfter.w1', 'newerSteps.w2', 'followFilterRows.w2'),
  w('movedForms.w1', 'movedSteps.w1', 'stateAfter.w2', 'newerSteps.w2', 'followFilterRows.w2'),
  built(
    at(to, 'cellAt.s1', 'settled.s1', 'stateAfter.s3', 'newerSteps.s2', 'followFilterRows.s2'),
    cells
  ),
];

/** The defined names of the workbook, after one of them refused the row. */
export const NAMES = w('definedNamesOf.w1');
/**
 * Why the user cannot change the named cell: its sheet, then its row and its column, and then the
 * cell. The check of its formula reads the index in the store. No cell of the list is read.
 */
export const CHANGEABLE = [
  w('findSubject.w1', 'subjectOf.w1', 'unchangeableOf.w1'),
  w('findSubject.s1', 'subjectOf.s1', 'unchangeableOf.s1'),
] as const;
export const changeable = (ref: string): readonly Read[] => [
  CHANGEABLE[0],
  { ...CHANGEABLE[1], at: ref },
];
/** The same look at the named cell at the refusal, for the columns that its formula needs. */
export const needs = (ref: string): readonly Read[] => [
  w('findSubject.w1', 'subjectOf.w1', 'neededColumns.w1'),
  at(ref, 'findSubject.s1', 'subjectOf.s1', 'neededColumns.s1'),
];

/** The cells of the steps that are empty before the next row edit, and the sheet that it names. */
export const waited = (ref: string) =>
  at(ref, 'cellAt.s1', 'contentOf.s1', 'emptied.s1', 'waitingSteps.s1');
export const EDITED = w('waitingSteps.w1');

export const SHEETS = w('shownSteps.w1', 'filterRowNotices.w1');
export const shownNamed = (ref: string) =>
  at(ref, 'cellAt.s1', 'contentOf.s1', 'stepOf.s2', 'shownSteps.s1', 'filterRowNotices.s1');
export const shownDone = (ref: string) =>
  at(
    ref,
    'cellAt.s1',
    'contentOf.s1',
    'emptied.s1',
    'stepOf.s1',
    'shownSteps.s1',
    'filterRowNotices.s1'
  );
export const shownEmpty = (ref: string) =>
  at(ref, 'cellAt.s1', 'contentOf.s1', 'emptied.s1', 'shownSteps.s2', 'filterRowNotices.s1');
export const shownBalance = (ref: string) =>
  at(ref, 'cellAt.s1', 'contentOf.s1', 'shownSteps.s3', 'filterRowNotices.s1');
