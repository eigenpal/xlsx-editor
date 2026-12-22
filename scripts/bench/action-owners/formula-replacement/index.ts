// The executed checks of the notice for a value that replaced a formula in a calculated column
// (`packages/core/src/editor/formula-replacement.ts`), for the action coverage
// (`scripts/bench/action-runner/coverage.ts`). Each case edits the table preview workbook through a
// store, follows the change as the editor does, and observes the answer and every cell lookup of
// both revisions. The answers come from the workbook: `Total` (D2:D5) is its one calculated column
// (`x:calculatedColumnFormula`, `CT_TableFormula`, ECMA-376 Part 1, 18.5.1.1), and `Qty` (column B)
// holds constants. A lookup list longer than the written cells is a scan, which fails the case.
//
// The sites are listed by hand. A site that the inventory lists in another way, and a new site of
// the module, is an error. An error names a check ID or a reader, never a path or a value.

import { createHash } from 'node:crypto';
import { isDeepStrictEqual } from 'node:util';
import { buildXlsx } from '../../../fixtures/builder.ts';
import { tablePreviewWorkbook } from '../../../fixtures/table-cases.ts';
import { FormulaReplacements } from '../../../../packages/core/src/editor/formula-replacement.ts';
import {
  parseCellRef,
  cellKey,
  readXlsx,
  sheetIndex,
  workbookIndex,
  WorkbookDocumentStore,
  xmlPartOf,
  type WorkbookOp,
  type XlsxPackage,
} from '../../../../packages/core/src/store/index.ts';
import {
  parseEvidence,
  subjectsOf,
  type Inventory,
  type OutcomeEvidence,
} from '../../action-inventory/index.ts';
import { countLookups } from '../connection-reads/case.ts';

const MODULE = 'consumer:packages/core/src/editor/formula-replacement.ts#';

/** The sites that every edit reaches, and the site that only a redo reaches. */
const SHARED = [
  'FormulaReplacements.follow:store.sheetIndex:1',
  'FormulaReplacements.follow:store.sheetIndex:2',
  'replacedIn:store.sheetIndex:1',
  'replacedIn:store.sheetIndex:2',
];
const EDIT = [
  ...SHARED,
  'FormulaReplacements.follow:store.workbookIndex:1',
  'replacedBy:store.workbookIndex:1',
  'replacedBy:store.sheetIndex:1',
];
const REDO = [...SHARED, 'replacedAgain:store.sheetIndex:1'];
export const SITES: readonly string[] = [...new Set([...EDIT, ...REDO])].map((s) => MODULE + s);

export interface Outcome {
  /** The count, the first cell and the column of the notice, or null. */
  readonly notice: readonly [count: number, ref: string, column: string] | null;
  /** The cells that the module read in the package before and after the change. */
  readonly before: readonly number[];
  readonly after: readonly number[];
}

export interface ReplacementCase {
  readonly check: string;
  readonly sites: readonly string[];
  readonly cells: readonly string[];
  /** Undo and redo the edit, and observe the redo. */
  readonly redo: boolean;
  readonly want: Outcome;
}

const keys = (...refs: string[]) =>
  refs.map((ref) => {
    const at = parseCellRef(ref)!;
    return cellKey(at.row, at.col);
  });

export const CASES: readonly ReplacementCase[] = [
  {
    check: 'formula-replacement.edit.one',
    sites: EDIT,
    cells: ['D3'],
    redo: false,
    want: { notice: [1, 'D3', 'Total'], before: keys('D3'), after: keys('D3') },
  },
  {
    // The mixed block of a paste: a constant is not read again after the change.
    check: 'formula-replacement.edit.block',
    sites: EDIT,
    cells: ['B2', 'D2', 'B3', 'D3', 'D3'],
    redo: false,
    want: {
      notice: [2, 'D2', 'Total'],
      before: keys('B2', 'D2', 'B3', 'D3'),
      after: keys('D2', 'D3'),
    },
  },
  {
    // The formula of a totals row is not in the calculated column.
    check: 'formula-replacement.edit.total',
    sites: EDIT,
    cells: ['D6'],
    redo: false,
    want: { notice: null, before: keys('D6'), after: keys('D6') },
  },
  {
    check: 'formula-replacement.redo.one',
    sites: REDO,
    cells: ['D3'],
    redo: true,
    want: { notice: [1, 'D3', 'Total'], before: keys('D3'), after: keys('D3') },
  },
  {
    // A redo reads only the replaced cells, not every written cell.
    check: 'formula-replacement.redo.block',
    sites: REDO,
    cells: ['B2', 'D2', 'D5'],
    redo: true,
    want: { notice: [2, 'D2', 'Total'], before: keys('D2', 'D5'), after: keys('D2', 'D5') },
  },
];

/** The followed module, or a fault of a test in its place. */
export type Follow = FormulaReplacements['follow'];

const bytes = buildXlsx(tablePreviewWorkbook());

/** Run one case. A throw is an incomplete run. */
export function observe(k: ReplacementCase, fault?: Follow): Outcome | null {
  try {
    const read = readXlsx(bytes);
    if (!read.ok) return null;
    const entry = workbookIndex(read.pkg)!.sheets[0]!;
    const store = new WorkbookDocumentStore(read.pkg);
    const tracker = new FormulaReplacements();
    const follow = fault ?? tracker.follow.bind(tracker);
    const lookups = (pkg: XlsxPackage, list: number[]) =>
      countLookups(sheetIndex(xmlPartOf(pkg, entry.partName)!).cells, list);
    let last: XlsxPackage = store.package;
    let before: number[] = [];
    let after: number[] = [];
    store.subscribe((change) => {
      [before, after] = [[], []];
      const restore = [lookups(last, before), lookups(store.package, after)];
      try {
        follow(last, store, change);
      } finally {
        for (const undo of restore) undo();
      }
      last = store.package;
    });
    const ops = k.cells.map((ref): WorkbookOp => ({
      op: 'setCellValue',
      sheet: entry.name,
      ref,
      value: { type: 'number', value: 9 },
    }));
    if (!store.transact(ops).ok) return null;
    if (k.redo && !(store.undo().ok && store.redo().ok)) return null;
    const notice = tracker.notice(entry.partName, true);
    return { notice: notice && [notice.count, notice.ref, notice.column], before, after };
  } catch {
    return null;
  }
}

const sha256 = (data: Uint8Array | string) => createHash('sha256').update(data).digest('hex');
const code = (o: Outcome | null) => `v-${sha256(JSON.stringify(o)).slice(0, 40)}`;

/** The checks of the module, bound to `head`. Every site is in core: `browser` adds nothing. */
export function runChecks(
  head: Inventory,
  browser: boolean,
  fault?: Follow
): { records: OutcomeEvidence[]; errors: string[] } {
  void browser;
  const errors: string[] = [];
  const subjects = subjectsOf(head);
  for (const id of SITES) {
    const s = subjects.get(id);
    if (s?.kind !== 'consumer' || s.adapters.join() !== 'core' || s.states.join() !== 'active')
      errors.push(`formula-replacement: ${id.slice(MODULE.length)} is not listed as expected`);
  }
  if (head.consumers.some((c) => c.id.startsWith(MODULE) && !SITES.includes(c.id)))
    errors.push('formula-replacement: a site has no check');
  if (errors.length > 0) return { records: [], errors };
  const records: OutcomeEvidence[] = [];
  for (const k of CASES) {
    const seen = observe(k, fault);
    if (!isDeepStrictEqual(seen, k.want)) errors.push(`${k.check}: another outcome`);
    for (const site of k.sites)
      records.push({
        subject: { kind: 'consumer', id: MODULE + site },
        fingerprint: subjects.get(MODULE + site)!.fingerprint,
        check: k.check,
        adapter: 'core',
        state: 'active',
        inputDigest: sha256(`${sha256(bytes)}\0${JSON.stringify([k.check, k.cells, k.redo])}`),
        expected: code(k.want),
        actual: code(seen),
      });
  }
  const parsed = parseEvidence({ schema: 1, records });
  if (!parsed.ok) return { records: [], errors: errors.concat(parsed.errors) };
  return { records: parsed.records, errors };
}
