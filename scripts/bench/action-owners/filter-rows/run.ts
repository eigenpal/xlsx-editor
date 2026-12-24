// Runs the steps of a case (`cases.ts`) in a real store, and measures the last one.

import {
  readXlsx,
  workbookIndex,
  writeXlsx,
  type WorkbookOp,
  type XlsxPackage,
} from '../../../../packages/core/src/store/index.ts';
import { WorkbookDocumentStore } from '../../../../packages/core/src/store/store/document-store.ts';
import {
  filterRowNotices,
  followFilterRows,
  noteInsert,
} from '../../../../packages/core/src/editor/filter-row-notices.ts';
import { missingFormulaRefusal } from '../../../../packages/core/src/editor/filter-row-guard.ts';
import { guideRefusal } from '../../../../packages/core/src/editor/filter-row-guide.ts';
import { refusalOf, type EditRefusal } from '../../../../packages/core/src/editor/cell-input.ts';
import { NOTICE_SITES, type SiteGroup } from './sites.ts';
import { traced, type Read } from './trace.ts';

const BANK = '/xl/worksheets/sheet1.xml';
export const sheetName = (partName: string) => (partName === BANK ? 'Bank' : 'Report');

const packageOf = (bytes: Uint8Array): XlsxPackage => {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error('filter-rows.open');
  return read.pkg;
};

/** What the snapshot says, without the text of a refusal. */
export function told({
  insertSteps: s,
  rowsBelowFilter: below,
}: ReturnType<typeof filterRowNotices>) {
  const steps = s && {
    step: s.step,
    row: s.row,
    cells: s.cells.join(' '),
    ...(s.refusal && { refusal: s.refusal.code }),
    ...(s.refusal?.unchangeable && { unchangeable: s.refusal.unchangeable }),
    ...(s.restore && { restore: s.restore.join(' ') }),
    ...(s.formulas && { formulas: Object.values(s.formulas).join(' ') }),
  };
  const check = below?.unclear ? ` check ${below.unclear.join(' ')}` : '';
  return { steps, below: below && `${below.first}-${below.last} ${below.range}${check}` };
}
/** `waits` is the code of a row edit that the editor refused before the store saw it. */
export type Told = ReturnType<typeof told> & { readonly waits?: string };

/** The same with the count of the new row, as `RowTotals` and the formulas of each cell say it. */
export function toldCount(shown: ReturnType<typeof filterRowNotices>) {
  const s = shown.insertSteps;
  const { steps, below } = told(shown);
  const list = (cells: readonly string[] | undefined) => cells && { cells: cells.join(' ') };
  return {
    steps: steps && {
      ...steps,
      ...(s?.later && { later: list(s.later)!.cells }),
      ...(s?.old && { old: list(s.old)!.cells }),
      ...(s?.totals && {
        totals: [s.totals.state, s.totals.own, ...s.totals.cells, s.totals.formula ?? '']
          .join(' ')
          .trim(),
      }),
      ...(s?.cellFormulas && {
        enter: s.cellFormulas.map(({ cell, ...texts }) =>
          [cell, ...Object.entries(texts).map(([k, v]) => `${k} ${v}`)].join(' ')
        ),
      }),
    },
    below,
  };
}
/** `guide` is what the refusal of the last row edit says about the step for it. */
export type ToldCount = ReturnType<typeof toldCount> & {
  readonly waits?: string;
  readonly guide?: Pick<EditRefusal, 'unchangeable' | 'causeCell' | 'moveTotal'>;
};

/** The sites that a run measures, and the words for its answer. */
export interface Lens<T extends object> {
  readonly sites: SiteGroup;
  readonly told: (shown: ReturnType<typeof filterRowNotices>) => T;
  /** Also give each refusal its guide, as `cell-editing.ts` does after the note. */
  readonly guides: boolean;
}
const NOTICE_LENS: Lens<Told> = { sites: NOTICE_SITES, told, guides: false };

/**
 * A change of the workbook, a step of its history, or the snapshot of the sheet with the filter.
 * `known` is a snapshot from before the measured one.
 */
export type Step = readonly WorkbookOp[] | 'undo' | 'redo' | 'known' | 'show';
export type Kind = 'follow' | 'note' | 'show' | 'wait' | 'guide';

/** Runs `steps`, and measures the last one. `cold` gives that call a package with no index. */
export function run<T extends object = Told>(
  bytes: Uint8Array,
  steps: readonly Step[],
  kind: Kind,
  cold: boolean,
  lens: Lens<T> = NOTICE_LENS as unknown as Lens<T>
) {
  let store = new WorkbookDocumentStore(packageOf(bytes));
  let before = store.package;
  let measuring = false;
  let reads: Read[] | undefined;
  const measure = <T>(own: Kind, fn: () => T): T => {
    if (!measuring || own !== kind) return fn();
    if (reads) throw new Error('filter-rows.measured-twice');
    const t = traced(fn, sheetName, lens.sites);
    reads = t.reads;
    return t.answer;
  };
  store.subscribe((change) => {
    const from = measuring && cold ? packageOf(writeXlsx(before)) : before;
    measure('follow', () => followFilterRows(from, store, change));
    before = store.package;
  });
  const show = () => measure('show', () => filterRowNotices(store, BANK));
  let shown: ReturnType<typeof show> | undefined;
  let waits: string | undefined;
  let guide: ToldCount['guide'];
  for (const [k, step] of steps.entries()) {
    measuring = k === steps.length - 1;
    if (step === 'show' || step === 'known') {
      shown = show();
      continue;
    }
    if (step === 'undo' || step === 'redo') {
      if (!store[step]().ok) throw new Error('filter-rows.no-step');
      continue;
    }
    // As `cell-editing.ts` does, which gives an edit that must wait to no store.
    const missing = measure('wait', () => missingFormulaRefusal(store, step));
    if (missing) {
      if (kind !== 'wait' || !measuring) throw new Error('filter-rows.waits');
      waits = missing.code;
      continue;
    }
    const from = store.revision;
    const result = store.transact(step);
    const [op] = step;
    const isRowEdit = op?.op === 'insertRows' || (lens.guides && op?.op === 'deleteRows');
    if (!isRowEdit) {
      if (!result.ok) throw new Error('filter-rows.refused');
      continue;
    }
    // A refused insert needs no earlier state, so its cold run has a store that read nothing.
    if (measuring && cold && kind === 'note') store = new WorkbookDocumentStore(packageOf(bytes));
    measure('note', () => noteInsert(store, from, step, result));
    if (result.ok || !lens.guides) continue;
    const pkg = store.package;
    const entry = workbookIndex(pkg)!.sheets.find((s) => s.name === op.sheet)!;
    const cell = { row: op.start - 1, col: 0 };
    const range = { start: cell, end: cell };
    const selection = { sheetIndex: 0, active: cell, anchor: cell, range };
    const refusal = refusalOf(result.rejection);
    const said = measure('guide', () => guideRefusal(refusal, { pkg, entry, selection }));
    if (measuring && kind === 'guide') {
      const { unchangeable, causeCell, moveTotal } = said;
      guide = {
        ...(unchangeable && { unchangeable }),
        ...(causeCell !== undefined && { causeCell }),
        ...(moveTotal && { moveTotal }),
      };
    }
  }
  measuring = false;
  if (!reads) throw new Error('filter-rows.not-measured');
  const says = {
    ...lens.told(shown ?? show()),
    ...(waits !== undefined && { waits }),
    ...(guide && { guide }),
  };
  return { told: says, reads };
}
