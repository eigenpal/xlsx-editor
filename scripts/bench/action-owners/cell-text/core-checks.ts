// The core checks of the cell text changes: `cellValue` and `cellStringItem`
// (`packages/core/src/cascade/values.ts`) over one cell of a newly opened generated workbook, in
// this process. Each check opens its own package, so the shared string item list is built once,
// by the read of the check (`sharedStringListTestRecorder`). A fault of `FAULT_BODIES` runs the
// same body with one defect of the harness: the workbook without the item (`absent`), or the cell
// of the next row (`elsewhere`).

import { readXlsx, xmlPartOf } from '../../../../packages/core/src/store/package/package.ts';
import { sharedStringListTestRecorder } from '../../../../packages/core/src/store/workbook/shared-string-list.ts';
import { EN_US } from '../../../../packages/core/src/cascade/index.ts';
import { cellContent } from '../../../../packages/core/src/editor/cell-content.ts';
import {
  cellKey,
  sheetIndex,
  sheetIndexTestRecorder,
} from '../../../../packages/core/src/store/workbook/sheet-index.ts';
import {
  sharedStringItems,
  sheetByName,
  workbookIndex,
} from '../../../../packages/core/src/store/workbook/workbook-index.ts';
import {
  cellStringItem,
  cellValue,
  sheetStale,
  stringItem,
} from '../../../../packages/core/src/cascade/values.ts';
import {
  ROW,
  TARGET,
  coreChecks,
  formulaBook,
  FAULT_BODIES,
  textBook,
  type Observation,
  type ProbeFault,
} from './cases.ts';

// Compare the actual formula text and the full index work of two reads.
// The walk fault forces a second build by supplying an independent package.
function readContent(row: number, fault: ProbeFault | null): Observation | undefined {
  const bytes = formulaBook();
  const read = readXlsx(bytes);
  const other = fault === 'walk' ? readXlsx(bytes) : read;
  if (!read.ok || !other.ok) return undefined;
  const index = workbookIndex(read.pkg);
  const next = workbookIndex(other.pkg);
  if (!index || !next) return undefined;
  const at = { row: row + Number(fault === 'elsewhere'), col: TARGET.col };
  const recorder = sheetIndexTestRecorder();
  const { builds, cells } = recorder;
  const text = cellContent(read.pkg, index, index.sheets[0]?.partName, at, EN_US);
  const again = cellContent(other.pkg, next, next.sheets[0]?.partName, at, EN_US);
  return {
    text,
    same: text === again,
    builds: recorder.builds - builds,
    cells: recorder.cells - cells,
  };
}

/** Run `body` once. A missing body or a failed open observes nothing. */
export function runCoreBody(body: string, fault: ProbeFault | null): Observation | undefined {
  const [area, , name] = body.split('.');
  const row = ROW[name ?? ''];
  if (area === 'content' && row !== undefined) return readContent(row, fault);
  if (row === undefined || (area !== 'value' && area !== 'item')) return undefined;
  const read = readXlsx(textBook(fault === 'absent'));
  if (!read.ok) return undefined;
  const pkg = read.pkg;
  const index = workbookIndex(pkg);
  const part = index && xmlPartOf(pkg, sheetByName(index, 'S')?.partName ?? '');
  if (!index || !part) return undefined;
  const cell = sheetIndex(part).cells.get(
    cellKey(row + (fault === 'elsewhere' ? 1 : 0), TARGET.col)
  );
  if (!cell) return undefined;
  const table = index.sharedStringsPart && xmlPartOf(pkg, index.sharedStringsPart);
  if (!table) return undefined;
  let visits = 0;
  // The list can reuse the children of x:sst. Count index reads, including a second
  // walk over an already built list, on this check's newly opened package only.
  const traced = new Proxy(table.root.children, {
    get(target, key, receiver) {
      if (typeof key === 'string' && /^\d+$/.test(key)) visits++;
      return Reflect.get(target, key, receiver);
    },
  });
  Object.defineProperty(table.root, 'children', { value: traced });
  const recorder = sharedStringListTestRecorder();
  recorder.reset();
  if (fault === 'walk') for (const entry of sharedStringItems(pkg, index)) stringItem(entry);
  if (area === 'item') {
    const item = cellStringItem(pkg, index, cell.el);
    return { item: item ? stringItem(item).text : null, builds: recorder.builds, visits };
  }
  const resolved = cellValue(pkg, index, cell.el, sheetStale(index, part.root));
  return {
    value: resolved.value as unknown as Readonly<Record<string, unknown>>,
    formula: resolved.formula,
    problem: resolved.problem?.code ?? null,
    builds: recorder.builds,
    visits,
  };
}

/** The observation of each core check, then of each fault run of it, by check ID. */
export function runCoreChecks(): {
  observed: Record<string, unknown>;
  faults: Record<ProbeFault, Record<string, unknown>>;
} {
  const observed: Record<string, unknown> = {};
  const faults: Record<ProbeFault, Record<string, unknown>> = {
    absent: {},
    elsewhere: {},
    walk: {},
    inactive: {},
    keep: {},
  };
  for (const k of coreChecks()) {
    observed[k.check] = runCoreBody(k.body, null);
    for (const fault of Object.keys(FAULT_BODIES) as ProbeFault[])
      if (FAULT_BODIES[fault].includes(k.body)) faults[fault][k.check] = runCoreBody(k.body, fault);
  }
  return { observed, faults };
}
