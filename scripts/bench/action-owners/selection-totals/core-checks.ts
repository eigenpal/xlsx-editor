// The core checks of the selection totals: `readSelectionTotals` over a newly opened workbook, in
// this process. The counters of the sheet index and of the store work probe hold the work of the
// observed read alone: each body resets them just before it.

import { EN_US } from '../../../../packages/core/src/cascade/index.ts';
import type { GridSelection } from '../../../../packages/core/src/contracts/index.ts';
import { readSqref } from '../../../../packages/core/src/editor/selection-ranges.ts';
import { readSelectionTotals } from '../../../../packages/core/src/editor/selection-totals.ts';
import {
  readXlsx,
  workbookIndex,
  WorkbookDocumentStore,
} from '../../../../packages/core/src/store/index.ts';
import type { XlsxPackage } from '../../../../packages/core/src/store/index.ts';
import { workProbeTestRecorder } from '../../../../packages/core/src/store/work-probe.ts';
import { sheetIndexTestRecorder } from '../../../../packages/core/src/store/workbook/sheet-index.ts';
import { CORE_CHECKS, FAULTS, totalsBook, type Fault, type Run } from './cases.ts';

function open(fault: Fault | null): XlsxPackage {
  const opened = readXlsx(totalsBook({ shown: fault === 'shown' }));
  if (!opened.ok) throw new Error('the workbook did not open');
  return opened.pkg;
}

function totalsOf(pkg: XlsxPackage, sqref: string) {
  const index = workbookIndex(pkg);
  const range = readSqref(sqref)[0];
  if (!index || !range) throw new Error('the workbook has no sheet, or the range is not valid');
  const active = range.start;
  const selection: GridSelection = { sheetIndex: 0, active, anchor: active, range };
  return readSelectionTotals(pkg, index, index.sheets[0]?.partName, selection, EN_US);
}

/** The range that each body observes, and one row lower for the `elsewhere` fault. */
const RANGES: Readonly<Record<string, readonly [string, string]>> = {
  first: ['A1:C3', 'A2:C4'],
  'after-hide': ['A1:C3', 'A2:C4'],
  'whole-grid': ['A1:XFD1048576', 'A2:XFD1048576'],
  'same-revision': ['A4:C5', 'A5:C6'],
};

/** Run `body` once. An unknown body observes nothing. */
export function runCoreBody(body: string, fault: Fault | null): object | undefined {
  const ranges = RANGES[body];
  if (!ranges) return undefined;
  const sqref = ranges[fault === 'elsewhere' ? 1 : 0];
  let pkg = open(fault);
  if (body === 'after-hide' || body === 'same-revision') totalsOf(pkg, 'A1:C3');
  if (body === 'after-hide') {
    const store = new WorkbookDocumentStore(pkg);
    const hid = store.transact([{ op: 'setRowHeight', sheet: 'S', first: 3, last: 3, height: 0 }]);
    if (!hid.ok) return undefined;
    pkg = store.package;
  }
  const index = sheetIndexTestRecorder();
  const work = workProbeTestRecorder();
  const second = fault === 'rebuild' ? open(null) : undefined;
  index.reset();
  work.reset();
  if (second) totalsOf(second, sqref);
  const totals = totalsOf(pkg, sqref);
  const { hiddenLinesBuilds, selectionTotalSteps } = work.snapshot();
  if (totals?.kind !== 'totals') return undefined;
  return {
    kind: totals.kind,
    sum: totals.sum,
    count: totals.count,
    indexBuilds: index.builds,
    hiddenBuilds: hiddenLinesBuilds,
    steps: selectionTotalSteps,
  };
}

/** The observation of each core check, then of each fault run of it, by check ID. */
export function runCoreChecks(): Run {
  const observed: Record<string, unknown> = {};
  const faults: Partial<Record<Fault, Record<string, unknown>>> = {};
  for (const k of CORE_CHECKS) {
    observed[k.check] = runCoreBody(k.body, null);
    for (const fault of FAULTS)
      if (k.controls[fault]) (faults[fault] ??= {})[k.check] = runCoreBody(k.body, fault);
  }
  return { observed, faults, errors: [] };
}
