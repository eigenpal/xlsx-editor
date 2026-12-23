// The fault controls of the cell index read checks (`site-cases.ts`), by the work check rule of
// `openspec/changes/workbook-pro-modules/work-checks.md`: each fault goes through a controlled
// synthetic case or a bounded test double. A control runs one refusal check with its expected
// outcome unchanged and one defect, and the check must observe another outcome:
//
// - absence: the content that the site must find is not in the workbook, or the edit does not
//   change it;
// - wrong destination: the content is on another worksheet, or in a cell of the header row outside
//   the table range; or a test double sends the read to another worksheet part.
//
// A control that its check does not detect fails the run (`index.ts`): the check could pass
// without its site reading the right destination.

import type { XlsxPackage } from '../../../../packages/core/src/store/package/package.ts';
import type { WorkbookOp } from '../../../../packages/core/src/store/store/ops.ts';
import {
  tableChecks,
  tableChecksTestHook,
} from '../../../../packages/core/src/store/table-edit/checks.ts';
import {
  sheetByName,
  workbookIndex,
} from '../../../../packages/core/src/store/workbook/workbook-index.ts';
import { SOURCE_CASES, type OwnerCase } from './cases.ts';
import { runCases } from './checks.ts';
import {
  EDITS,
  siteBook,
  siteGuard,
  siteTransact,
  type EditKind,
  type Layout,
} from './site-cases.ts';
import { OWNER } from './sites.ts';
import { FORMAT_FAULTS } from './format-cases.ts';
import { SORT_FAULTS } from './sort-cases.ts';
import { FILTER_FAULTS } from './filter-cases.ts';
import { LIST_FILTER_FAULTS } from './worksheet-filter-cases.ts';
import { LIST_SORT_FAULTS } from './worksheet-sort-cases.ts';

export interface FaultResult {
  /** The constant name of the control. */
  readonly control: string;
  /** True when every record of the check observed another outcome, not an error, than it expects. */
  readonly detected: boolean;
}

const caseOf = (name: string): OwnerCase => {
  const found = SOURCE_CASES.filter((k) => k.check === `${OWNER}.${name}`);
  if (found.length !== 1) throw new Error('a fault control names no single check');
  return found[0]!;
};

const partOf = (pkg: XlsxPackage, sheet: string) =>
  sheetByName(workbookIndex(pkg)!, sheet)!.partName!;

/** The check `name` on the workbook `siteBook(layout, problem)`. */
const onBook = (name: string, layout: Layout, problem: 'none' | 'S' | 'T'): OwnerCase => ({
  ...caseOf(name),
  books: [siteBook(layout, problem)],
});

/** The check `name` with the edit `edit` in place of its own, through the store. */
const withEdit = (name: string, edit: EditKind, layout?: Layout): OwnerCase => ({
  ...caseOf(name),
  ...(layout ? { books: [siteBook(layout)] } : {}),
  run: ([pkg], call) => siteTransact(pkg!, call, [EDITS[edit]]),
});

/** The check `name`, with the table op resolved on its own table but with the part of `T`. */
const resolvedElsewhere = (name: string): OwnerCase => {
  const base = caseOf(name);
  return {
    ...base,
    run: (pkgs, call, mark) => {
      const real = tableChecks();
      tableChecksTestHook({
        ...real,
        resolveTable: (pkg, sheet, table) => {
          const t = real.resolveTable(pkg, sheet, table);
          return 'code' in t ? t : { ...t, sheetPart: partOf(pkg, 'T') };
        },
      });
      return base.run(pkgs, call, mark);
    },
  };
};

/** The direct guard check `name`, told that only `changed` changed. */
const guardTold = (name: string, edit: WorkbookOp, changed: readonly string[]): OwnerCase => ({
  ...caseOf(name),
  run: ([pkg], call, mark) => siteGuard(pkg!, call, mark, [edit], changed),
});

/** The controls: a constant name and the defective variant of one check. */
export const FAULTS: readonly (readonly [string, () => OwnerCase])[] = [
  ['list-problem-absent', () => onBook('list.rename-problem', 'plain', 'none')],
  ['list-problem-other-sheet', () => onBook('list.rename-problem', 'plain', 'T')],
  ['list-read-other-part', () => resolvedElsewhere('list.rename-problem')],
  ['create-problem-absent', () => onBook('list.create-problem', 'plain', 'none')],
  ['create-problem-other-sheet', () => onBook('list.create-problem', 'plain', 'T')],
  ['columns-header-absent', () => withEdit('guard.columns-header', 'record')],
  ['columns-header-outside', () => withEdit('guard.columns-header', 'outside')],
  ['columns-ambiguity-absent', () => withEdit('guard.columns-header', 'header', 'plain')],
  ['wrapped-header-absent', () => withEdit('guard.wrapped-header', 'record')],
  ['wrapped-header-outside', () => withEdit('guard.wrapped-header', 'outside')],
  ['wrapped-list-absent', () => withEdit('guard.wrapped-header', 'header', 'plain')],
  ['wrapped-guard-other-part', () => guardTold('guard.wrapped-direct', EDITS.header, ['T'])],
  ['plain-header-absent', () => withEdit('guard.plain-header', 'record')],
  // The style, guard and sheet list reads (`format-cases.ts`).
  ...FORMAT_FAULTS,
  ...SORT_FAULTS,
  ...FILTER_FAULTS,
  ...LIST_FILTER_FAULTS,
  ...LIST_SORT_FAULTS,
];

/** Runs every control. */
export function faultControls(): FaultResult[] {
  return FAULTS.map(([control, make]) => {
    const records = runCases([make()]);
    return {
      control,
      // A thrown case gives `error`, which proves nothing about the site: it is not a detection.
      detected:
        records.length > 0 && records.every((r) => r.actual !== r.expected && r.actual !== 'error'),
    };
  });
}
