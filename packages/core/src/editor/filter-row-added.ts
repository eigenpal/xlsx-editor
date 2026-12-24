// The new rows of a filtered list whose amounts the totals of the workbook must count one time
// (`filter-row-progress.ts`), while the workbook changes. This module keeps no text of a formula.
//
// - Each record that goes in stays noted, also after an insert that nothing refused. The newest
//   `MAX_ADDED` rows of one list stay, so a wrong total of an earlier row comes back when the next one
//   is right.
// - A row whose totals are right goes with the next change of another cell. A change in the row itself
//   keeps it, because a second total there would count its amount twice.
// - A row or column edit moves the noted places. A delete of the row or of its sheet ends them.
// - A row that a change of its key took out of its total stays noted in the same way
//   (`filter-row-changed.ts`).
//
// Work: the check runs for the snapshot, once for each revision of the workbook. With right totals, it
// runs again only when the sheet of the list changes.

import {
  cellKey,
  formatCellRef,
  parseCellRef,
  sheetByName,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
  type Element,
  type StoreChange,
  type XlsxPackage,
} from '../store/index.ts';
import { movePosition, type AxisEdit } from '../store/structure/axis.ts';
import type { TableRange } from '../store/workbook/table-types.ts';
import type { EditRefusal } from './cell-input.ts';
import {
  headerTotal,
  totalBlocker,
  type CountedList,
  type HeaderTotal,
  type PlacedText,
} from './filter-row-counts.ts';
import { listRange } from './filter-row-guide.ts';
import type { InsertSteps, RowTotals } from './filter-row-model.ts';
import {
  answerOf,
  cellOf,
  checkStep,
  fillStep,
  type AddedRow,
  type CellPlace,
  type CheckStep,
  type FillStep,
  type TotalsStep,
} from './filter-row-progress.ts';
import type { NamedCell, Notice, Steps } from './filter-row-steps.ts';
import type { TargetBlocker } from './filter-row-target.ts';
import { plainFormula } from './insert-formulas.ts';

/** The most new rows of one list that stay noted. */
export const MAX_ADDED = 8;

const partOf = (pkg: XlsxPackage, sheet: string): string | undefined => {
  const index = workbookIndex(pkg);
  return index ? sheetByName(index, sheet)?.partName : undefined;
};

/** The new rows of one list, whose amounts the totals of the workbook must count one time. */
export interface Added {
  readonly notice: Notice;
  readonly partName: string;
  /** The newest one is the last. */
  readonly rows: readonly AddedRow[];
}

/** The rows whose totals were right at the last look. */
const settledRows = new WeakSet<AddedRow>();

/** `added` without the rows that are right, unless the ops change a cell of the row itself. */
export function withoutSettled(
  added: Added | null,
  ops: StoreChange['ops'],
  pkg: XlsxPackage
): Added | null {
  if (!added?.rows.some((r) => settledRows.has(r))) return added;
  const rows = added.rows.filter(
    (own) =>
      !settledRows.has(own) ||
      ops.some(
        (op) =>
          op.op !== 'setCellValue' ||
          (parseCellRef(op.ref)?.row === own.row && partOf(pkg, op.sheet) === added.partName)
      )
  );
  if (rows.length === added.rows.length) return added;
  return rows.length > 0 ? { ...added, rows } : null;
}

/** The new rows after a row or column edit of the sheet `partName`, with the row of a new record. */
export function movedAdded(
  added: Added | null,
  partName: string,
  edit: AxisEdit,
  range: TableRange | undefined
): Added | null {
  const axis = edit.axis === 'rows' ? 'row' : 'col';
  const place = <T extends CellPlace>(c: T): T[] => {
    const to = c.partName === partName ? movePosition(edit, c[axis]) : c[axis];
    return to === null ? [] : [{ ...c, [axis]: to }];
  };
  const isOwn = added?.partName === partName;
  const rows = (added?.rows ?? []).flatMap((own): AddedRow[] => {
    const row = isOwn && axis === 'row' ? movePosition(edit, own.row) : own.row;
    if (row === null) return [];
    const { left, asked, review } = own;
    return [
      {
        ...own,
        row,
        left: left.flatMap(place),
        asked: asked.flatMap(place),
        review: review.flatMap(place),
      },
    ];
  });
  const isRecord =
    axis === 'row' && edit.kind === 'insert' && range && edit.at > range[0] && edit.at <= range[2];
  const kept = rows.length > 0 ? { ...added!, rows } : null;
  if (!isRecord || edit.count !== 1) return kept;
  const old = kept && isOwn && !kept.notice.closed ? kept : null;
  const next = { row: edit.at, left: [], asked: [], review: [] };
  return {
    notice: old?.notice ?? { closed: false },
    partName,
    rows: [...(old?.rows ?? []), next].slice(-MAX_ADDED),
  };
}

/** The list of the sheet `partName` for the count of its new rows, or undefined with no filter. */
export function countedList(pkg: XlsxPackage, partName: string): CountedList | undefined {
  const part = xmlPartOf(pkg, partName);
  const range = part && listRange(part);
  const name = workbookIndex(pkg)?.sheets.find((s) => s.partName === partName)?.name;
  return part && range && name !== undefined ? { pkg, part, name, range } : undefined;
}

/** `added` with the answers of the steps, when each cleared cell has its formula. */
export function withAnswers(
  added: Added | null,
  listPart: string,
  newRow: number,
  cells: readonly NamedCell[],
  pkg: XlsxPackage
): Added | null {
  const own = added?.partName === listPart && added.rows.find((r) => r.row === newRow);
  const list = own && countedList(pkg, listPart);
  if (!own || !list) return added;
  const left: CellPlace[] = [];
  const asked: AddedRow['asked'][number][] = [];
  const review: CellPlace[] = [];
  for (const { again, late, unsure, partName, row, col } of cells) {
    if (unsure && !late) review.push({ partName, row, col });
    const at = again && !late && placedFormula(pkg, { partName, row, col });
    if (!at) continue;
    const answer = answerOf(list, newRow, at, again);
    if (answer === 'left') left.push({ partName, row, col });
    else if (answer !== undefined) asked.push({ partName, row, col, takes: answer });
  }
  if (left.length + asked.length + review.length === 0) return added;
  const next = {
    ...own,
    left: [...own.left, ...left],
    asked: [...own.asked, ...asked],
    review: [...own.review, ...review],
  };
  return { ...added!, rows: added!.rows.map((r) => (r === own ? next : r)) };
}

/** The present formula of a cell, with the name of its sheet. */
function placedFormula(
  pkg: XlsxPackage,
  { partName, row, col }: CellPlace
): PlacedText | undefined {
  const host = workbookIndex(pkg)?.sheets.find((s) => s.partName === partName)?.name;
  const part = xmlPartOf(pkg, partName);
  const text = plainFormula(part && sheetIndex(part).cells.get(cellKey(row, col))?.el);
  return host === undefined || text === undefined ? undefined : { text, host, row, col };
}

/** The cells of the steps with the text that the user noted before the insert. Its rows are wrong. */
export function oldTextCells(cells: readonly NamedCell[], pkg: XlsxPackage): readonly NamedCell[] {
  const holds = (c: NamedCell, old: string) => placedFormula(pkg, c)?.text === old;
  return cells.filter((c) => !c.late && c.again?.old !== undefined && holds(c, c.again.old));
}

/** Why the noted formula of `cell` must stay for a new row at `at` of the list (`totalBlocker`). */
export function notedBlocker(
  { partName, row, col, noted: text }: NamedCell,
  listPart: string,
  at: number,
  pkg: XlsxPackage
): TargetBlocker | undefined {
  const host = workbookIndex(pkg)?.sheets.find((s) => s.partName === partName)?.name;
  const list = text === undefined || host === undefined ? undefined : countedList(pkg, listPart);
  return list && totalBlocker(list, { text: text!, host: host!, row, col }, at);
}

/** `EditRefusal.headerTotal` for the last named cell, on the sheet `host`, at its present place. */
export function notedHeaderTotal(
  { cells, partName, at }: Steps,
  { code, about }: EditRefusal,
  host: string,
  pkg: XlsxPackage
): HeaderTotal | undefined {
  const { noted: text, row, col } = cells.at(-1)!;
  if (code !== 'filter-record-chain' || about?.kind !== 'cell' || text === undefined)
    return undefined;
  const list = countedList(pkg, partName);
  return list && headerTotal(list, { text, host, row, col }, at);
}

/** The next ones of the cells `open`, which need their formula after the insert (`fillStep`). */
export function nextCells(
  open: readonly NamedCell[],
  listPart: string,
  newRow: number,
  pkg: XlsxPackage
): FillStep<NamedCell> {
  const list = countedList(pkg, listPart);
  if (!list) return { cells: open, later: [] };
  const sheets = workbookIndex(pkg)?.sheets ?? [];
  const cells = open.map((c) => ({
    text: '',
    host: sheets.find((s) => s.partName === c.partName)?.name ?? '',
    row: c.row,
    col: c.col,
    ...(!c.late && c.again && { again: c.again }),
    inList: c.partName === listPart && c.row > list.range[0] && c.row <= list.range[2],
    cell: c,
  }));
  const next = fillStep(list, newRow, cells);
  const own = (of: readonly (typeof cells)[number][]) => of.map((c) => c.cell);
  const { groups = [], ...rest } = next;
  return { ...rest, cells: own(next.cells), later: own(next.later), groups: own(groups) };
}

export function shownTotals(list: CountedList, row: number, totals: TotalsStep): RowTotals {
  const { state, col, inputs = [], inputRow = row, rows = [], formula } = totals;
  return {
    state,
    own: cellOf(list, row, col),
    cells: [
      ...inputs.map((c) => cellOf(list, inputRow, c)),
      ...rows.map((r) => cellOf(list, r, col)),
    ],
    ...(formula !== undefined && { formula: `=${formula}` }),
  };
}

/** The last answer for each new row. It stays while its totals are right and its sheet is the same. */
const checks = new WeakMap<
  AddedRow,
  { pkg: XlsxPackage; root: Element; check: CheckStep | null }
>();

function checkOf(list: CountedList, own: AddedRow): CheckStep | null {
  const { pkg, part } = list;
  const known = checks.get(own);
  if (known?.pkg === pkg || (known?.root === part.root && settledRows.has(own))) return known.check;
  const check = checkStep(list, own, {
    formulaOf: (cell) => placedFormula(pkg, cell),
    partOf: (sheet) => partOf(pkg, sheet),
  });
  if (check === null) settledRows.add(own);
  else settledRows.delete(own);
  const next = check === 'wait' ? null : check;
  checks.set(own, { pkg, root: part.root, check: next });
  return next;
}

/**
 * Keep the last answer for the changed rows of `added` in `after`, for ops that cannot change it in
 * `before`: `isOther` tells whether they leave the row `row` and each key and formula as they were.
 */
export function keepChecks(
  added: Added | null,
  [before, after]: readonly [XlsxPackage, XlsxPackage],
  isOther: (row: number) => boolean
): void {
  const part = added && xmlPartOf(after, added.partName);
  if (!part) return;
  for (const own of added.rows) {
    const known = own.changed && checks.get(own);
    if (known && known.pkg === before && isOther(own.row))
      checks.set(own, { ...known, pkg: after, root: part.root });
  }
}

/** The notice for a new row that a total of the workbook counts never or more than once. */
export function shownCheck(added: Added | null, pkg: XlsxPackage): InsertSteps | null {
  const list = added && !added.notice.closed ? countedList(pkg, added.partName) : undefined;
  if (!added || !list) return null;
  for (const own of added.rows) {
    const check = checkOf(list, own);
    if (!check) continue;
    const { cells, totals, opening, without = [] } = check;
    const names = cells.map((c) => `${c.host}!${formatCellRef(c)}`);
    return {
      step: 'check',
      sheet: list.name,
      row: own.row + 1,
      cells: names,
      ...(own.changed && { changed: true }),
      ...(totals && { totals: shownTotals(list, own.row, totals) }),
      ...(opening !== undefined && {
        cellFormulas: [{ cell: names[0]!, opening: `=${opening}` }],
      }),
      ...(without.length > 0 && {
        cellFormulas: without.map((c) => ({
          cell: `${c.host}!${formatCellRef(c)}`,
          closing: `=${c.text}`,
        })),
      }),
    };
  }
  return null;
}
