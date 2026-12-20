// Pivot table reports as save fixtures (change `workbook-pivot-tables`, tasks 1.2 to 1.4). Each
// one is the worked case of `pivot-report-cases.ts`: the source rows on sheet `Data`, and the
// reports `Sales` and `Filtered` on sheet `Report`, which share one cache, with their stored
// output. The cases are stored-only: no external target, no connection, no refresh on open, and
// no stale cache. They are not rendered, so they have no reference PDF, and they live in
// `fixtures/pivot/`, outside `FIXTURES`, as the generated workbooks live in `fixtures/files/`.
//
// The parts follow ECMA-376 Part 1: Pivot Table Part (12.3.11), Pivot Table Cache Definition
// Part (12.3.12), and Pivot Table Cache Records Part (12.3.13). Each report states its items in
// `x:rowItems` (`CT_rowItems`, 18.10.1.84) and `x:colItems` (`CT_colItems`, 18.10.1.17), as its
// stored output shows them and as the example of 12.3.11 does.
//
// The edit of each fixture writes a number in `Data!A8`. The cell is visible and empty, and no
// cache source, report location, or page field holds it, so a save of the editor flags no cache
// (`WorkbookDocumentStore.saveCopy`) and the edited copy that the save check opens is the copy
// that the editor writes.

import { join } from 'node:path';
import type { Fixture } from './catalog.ts';
import { FILTERED, pivotWorkbook, SALES, type PivotReportSpec } from './pivot-report-cases.ts';

/** The folder of the pivot fixtures, relative to the repository root. */
export const PIVOT_FIXTURE_DIR = join('fixtures', 'pivot');

/** The edit of every pivot fixture. */
export const PIVOT_EDIT = { sheet: 'Data', ref: 'A8', value: 42 } as const;

/** Two items in shared item order, then the grand total, on the row and the column axis. */
const AXIS_ITEMS = '<i><x/></i><i><x v="1"/></i><i t="grand"><x/></i>';

/** Report `Sales` at `A3:D7`, with the items of its region rows and product columns. */
export const PIVOT_SALES: PivotReportSpec = {
  ...SALES,
  rowItems: AXIS_ITEMS,
  colItems: AXIS_ITEMS,
};

/** Report `Filtered` at `F3:F4`: one data item on each axis. */
export const PIVOT_FILTERED: PivotReportSpec = {
  ...FILTERED,
  rowItems: '<i t="data"/>',
  colItems: '<i t="data"/>',
};

export const PIVOT_FIXTURES: readonly Fixture[] = [
  {
    name: 'pivot-shared-cache',
    purpose:
      'Two pivot table reports share one cache with records, and keep their stored output through a numeric edit outside the source.',
    workbook: () => pivotWorkbook({ reports: [PIVOT_SALES, PIVOT_FILTERED] }),
    edits: [PIVOT_EDIT],
  },
  {
    name: 'pivot-missing-records',
    purpose:
      'Two reports share a cache with no records part (`saveData="0"`), so the stored output is the only result.',
    workbook: () =>
      pivotWorkbook({
        cache: { saveData: false, records: 'absent' },
        reports: [PIVOT_SALES, PIVOT_FILTERED],
      }),
    edits: [PIVOT_EDIT],
  },
  {
    name: 'pivot-unknown-extensions',
    purpose:
      'A report and its shared cache keep unknown extensions byte for byte through a save and a numeric edit.',
    workbook: () =>
      pivotWorkbook({
        cache: { extension: true },
        reports: [{ ...PIVOT_SALES, extension: true }, PIVOT_FILTERED],
      }),
    edits: [PIVOT_EDIT],
  },
];
