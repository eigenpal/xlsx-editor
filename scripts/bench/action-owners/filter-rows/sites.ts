// The reads of the sheet index and of the workbook index that the notices about new rows of a
// filtered list make (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2). A changed
// identity needs review.
//
// A site is one call in the source: the call of the reader, or the call of a helper of the same
// file that reaches the reader. `s1` is the first call of a unit that reaches `sheetIndex`, and
// `w1` is the first one that reaches `workbookIndex`. The value is the helper that the site calls,
// or null for a call of the reader itself.

const TOTALS = {
  'readTotal.s1': null,
  'readTotal.w1': null,
} as const;

const AMOUNTS = {
  'checkRows.s1': null,
  'checkRows.s2': 'rowKind',
  'checkRows.w1': 'rowKind',
  'definedText.w1': null,
  'entersAmount.s1': null,
  'entersAmount.s2': 'holdsAmounts',
  'entersAmount.s3': 'formulaKind',
  'entersAmount.s4': 'rowKind',
  'entersAmount.w1': 'formulaKind',
  'entersAmount.w2': 'rowKind',
  'entriesBelow.s1': null,
  'entriesBelow.s2': 'isEntry',
  'entriesBelow.s3': 'isEntry',
  'entriesBelow.w1': 'isEntry',
  'entriesBelow.w2': 'isEntry',
  'formulaKind.s1': null,
  'formulaKind.w1': null,
  'formulaKind.w2': 'definedText',
  'holdsAmounts.s1': null,
  'isEntry.s1': 'rowKind',
  'isEntry.s2': 'holdsAmounts',
  'isEntry.w1': 'rowKind',
  'joinsEntries.s1': null,
  'joinsEntries.s2': 'isEntry',
  'joinsEntries.w1': 'isEntry',
  'rowKind.s1': 'formulaKind',
  'rowKind.w1': 'formulaKind',
} as const;

const NOTICES = {
  'cellAt.s1': null,
  'contentOf.s1': 'cellAt',
  'current.s1': 'stepOf',
  'current.s2': 'leavesWork',
  'current.s3': 'rowHolds',
  'emptied.s1': 'contentOf',
  'filterRowNotices.s1': 'shownSteps',
  'filterRowNotices.w1': 'shownSteps',
  'followFilterRows.s1': 'stateAfter',
  'followFilterRows.s2': 'newerSteps',
  'followFilterRows.s3': 'current',
  'followFilterRows.w1': 'stateAfter',
  'followFilterRows.w2': 'newerSteps',
  'leavesWork.s1': 'emptied',
  'leavesWork.s2': 'contentOf',
  'marked.s1': 'contentOf',
  'movedBack.s1': 'marked',
  'movedBack.s2': 'settled',
  'movedBack.w1': 'partOf',
  'movedForms.s1': 'cellAt',
  'movedForms.w1': null,
  'movedSteps.s1': 'movedForms',
  'movedSteps.w1': 'movedForms',
  'newerSteps.s1': 'movedBack',
  'newerSteps.s2': 'stateAfter',
  'newerSteps.s3': 'emptied',
  'newerSteps.s4': 'emptied',
  'newerSteps.w1': 'movedBack',
  'newerSteps.w2': 'stateAfter',
  'noteInsert.s1': 'noteRefusedInsert',
  'noteInsert.s2': 'stateAfter',
  'noteInsert.w1': 'noteRefusedInsert',
  'noteInsert.w2': 'stateAfter',
  'noteRefusedInsert.s1': 'contentOf',
  'noteRefusedInsert.s2': 'contentOf',
  'noteRefusedInsert.s3': 'cellAt',
  'noteRefusedInsert.w1': 'partOf',
  'noteRefusedInsert.w2': 'partOf',
  'partOf.w1': null,
  'rowHolds.s1': null,
  'settled.s1': 'cellAt',
  'shownSteps.s1': 'stepOf',
  'shownSteps.s2': 'emptied',
  'shownSteps.s3': 'contentOf',
  'shownSteps.w1': null,
  'stateAfter.s1': 'marked',
  'stateAfter.s2': 'movedSteps',
  'stateAfter.s3': 'settled',
  'stateAfter.w1': 'partOf',
  'stateAfter.w2': 'movedSteps',
  'stateAfter.w3': 'withEntriesBelow',
  'stepOf.s1': 'emptied',
  'stepOf.s2': 'contentOf',
  'waitingSteps.s1': 'emptied',
  'waitingSteps.w1': null,
  'withEntriesBelow.w1': null,
} as const;

const GUIDE = {
  'definedNamesOf.w1': null,
  'findSubject.s1': null,
  'findSubject.w1': null,
  'neededColumns.s1': 'subjectOf',
  'neededColumns.w1': 'subjectOf',
  'subjectOf.s1': 'findSubject',
  'subjectOf.w1': 'findSubject',
  'unchangeableOf.s1': 'subjectOf',
  'unchangeableOf.w1': 'subjectOf',
} as const;

export type Site =
  keyof typeof TOTALS | keyof typeof AMOUNTS | keyof typeof NOTICES | keyof typeof GUIDE;

const DIR = 'packages/core/src/editor';
export const TOTALS_FILE = `${DIR}/filter-row-totals.ts`;
export const AMOUNTS_FILE = `${DIR}/filter-row-amounts.ts`;
export const NOTICES_FILE = `${DIR}/filter-row-notices.ts`;
export const GUIDE_FILE = `${DIR}/filter-row-guide.ts`;

/** One reader call of the source. */
export interface SiteSpec<S extends string = string> {
  readonly site: S;
  readonly file: string;
  readonly unit: string;
  readonly reader: 'sheetIndex' | 'workbookIndex';
  /** The position among the calls of the unit that reach the reader, from 1. */
  readonly ordinal: number;
  /** The helper of the same file that the site calls, or null for the reader. */
  readonly helper: string | null;
  /** The inventory subject. */
  readonly id: string;
}

/** The sites of some source files. One trace names the sites of one group. */
export interface SiteGroup<S extends string = string> {
  readonly files: readonly string[];
  readonly sites: readonly SiteSpec<S>[];
  /** The helpers that keep an answer for each sheet revision, in a `WeakMap` by the part. */
  readonly keeps: readonly string[];
}

const specs = <S extends string>(
  file: string,
  list: Readonly<Partial<Record<S, string | null>>>
): SiteSpec<S>[] =>
  (Object.entries(list) as [S, string | null][]).map(([site, helper]) => {
    const cut = site.lastIndexOf('.');
    const [unit, call] = [site.slice(0, cut), site.slice(cut + 1)];
    const reader = call.startsWith('s') ? 'sheetIndex' : 'workbookIndex';
    const ordinal = Number(call.slice(1));
    const id = `consumer:${file}#${unit}:store.${reader}:${ordinal}`;
    return { site, file, unit, reader, ordinal, helper, id };
  });

export const siteGroup = <S extends string>(
  files: readonly (readonly [file: string, list: Readonly<Partial<Record<S, string | null>>>])[],
  keeps: readonly string[] = []
): SiteGroup<S> => ({
  keeps,
  files: files.map(([file]) => file),
  sites: files.flatMap(([file, list]) => specs(file, list)),
});

export const NOTICE_SITES = siteGroup<Site>([
  [TOTALS_FILE, TOTALS],
  [AMOUNTS_FILE, AMOUNTS],
  [NOTICES_FILE, NOTICES],
  [GUIDE_FILE, GUIDE],
]);
export const SITES = NOTICE_SITES.sites;
