// The reads of the sheet index and of the workbook index that look for the records which a changed
// key takes out of their total (`filter-row-changed.ts`), in a list with a worksheet filter
// (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2). A changed identity needs review.
//
// The names follow `sites.ts`. The count of such a record has the sites of `count-sites.ts`.

import { siteGroup } from './sites.ts';

const CHANGES = {
  'changedList.w1': null,
  'keyAt.s1': null,
  'keyColumns.s1': 'readKeyColumns',
  'leftOut.w1': null,
  'noteRange.s1': 'keyColumns',
  'noteRange.s2': 'keyAt',
  'noteRange.s3': 'keyAt',
  'noteRange.s4': null,
  'readKeyColumns.s1': null,
  'sameDay.s1': 'keyAt',
  'sameDay.s2': null,
  'withChangedRows.s1': 'noteRange',
  'withChangedRows.s2': 'wrongRows',
  'withChangedRows.w1': 'changedList',
  'withChangedRows.w2': 'wrongRows',
  'wrongRows.s1': 'sameDay',
  'wrongRows.w1': 'leftOut',
} as const;

export type ChangeSite = keyof typeof CHANGES;
export const CHANGED_FILE = 'packages/core/src/editor/filter-row-changed.ts';
export const CHANGE_SITES = siteGroup<ChangeSite>([[CHANGED_FILE, CHANGES]]);
