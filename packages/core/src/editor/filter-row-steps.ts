// The cells of the steps for a refused insert, while the workbook changes (`filter-row-notices.ts`).
// This module reads the ops and the texts that the steps keep. It reads no cell of the workbook.
//
// - A row or a column edit moves the cell, and a delete of its row or its sheet removes it. A new
//   sheet can take the part name of a deleted one (`xl/worksheets/sheet2.xml`), so the cell goes with
//   its sheet and never waits on the new one.
// - A cut and a paste move the formula to another cell. The formula is not missing then, and the
//   steps follow it (`followCut`).
// - A rename changes the sheet prefixes of the noted texts, as the store changes the formulas of the
//   workbook (`rewriteSheetPrefixes`). A text that names a deleted sheet is of no more use.

import {
  formatCellRef,
  parseCellRef,
  qualifyFormula,
  sheetNameKey,
  sheetPrefixText,
  type StoreChange,
} from '../store/index.ts';
import { movePosition, type AxisEdit } from '../store/structure/axis.ts';
import { rewriteSheetPrefixes, type PrefixEdit } from '../store/structure/sheet-refs.ts';
import type { EditRefusal } from './cell-input.ts';
import type { DefinedNames } from './filter-row-guide.ts';
import type { CellFormulas, InsertSteps } from './filter-row-model.ts';
import type { Columns } from './filter-row-target.ts';
import { changedForms, type AgainForms } from './insert-formulas.ts';

/** A cell that a refusal named, 0-based. A part name stays when its sheet gets another name. */
export interface NamedCell {
  readonly partName: string;
  readonly row: number;
  readonly col: number;
  /** Its formula at the refusal. Null only while an edit moves it (`marked`, `settled`). */
  readonly formula: string | null;
  /** Until the row is in: the text of that formula, moved with each other row or column edit. */
  readonly noted?: string;
  /** The formula reads single records (`againForms`). */
  readonly chain?: true;
  /** After the insert, the formulas that can go in. */
  readonly again?: AgainForms;
  /** No formula of `again` surely counts the new row, so the one that the user enters is checked. */
  readonly unsure?: true;
  /** The columns of the list where the formula needs a value of the new row. */
  readonly needs?: readonly Columns[];
  /** Its own row is in, and these steps are for a later one. */
  readonly late?: true;
}

/** One notice through all its states. Closed by the user, it stays closed in each of them. */
export interface Notice {
  closed: boolean;
}

export interface Steps {
  readonly notice: Notice;
  /** The number of the refusal that made these steps, to compare with `Entry.refusals`. */
  readonly order: number;
  /** The part of the sheet with the filter, and the 0-based row of the new record. */
  readonly partName: string;
  readonly at: number;
  readonly inserted: boolean;
  readonly cells: readonly NamedCell[];
  readonly refusal: EditRefusal;
  /** The defined names of the workbook, when one of them refused the row last. */
  readonly names?: DefinedNames;
}

type Op = StoreChange['ops'][number];

/** The cell `c` after a row or column edit of the sheet `partName`, or none when it is gone. */
export function movedCell(c: NamedCell, partName: string, edit: AxisEdit): NamedCell[] {
  if (c.partName !== partName) return [c];
  const axis = edit.axis === 'rows' ? 'row' : 'col';
  const to = movePosition(edit, c[axis]);
  return to === null ? [] : [{ ...c, [axis]: to }];
}

/** A cell without its formulas, when their text did not move with the workbook. */
export function withoutForms(c: NamedCell): NamedCell {
  if (c.formula === null) return c;
  const { noted: _noted, again: _again, ...rest } = c;
  return rest;
}

/**
 * The steps after a rename or a delete of the sheet with the part `partName`, or null when the list
 * itself is gone.
 */
export function afterSheetOp(steps: Steps, op: Op, partName: string | undefined): Steps | null {
  if (op.op !== 'renameSheet' && op.op !== 'deleteSheet') return steps;
  const sheet = sheetNameKey(op.sheet);
  const isDelete = op.op === 'deleteSheet';
  if (isDelete && partName === steps.partName) return null;
  const edit: PrefixEdit = isDelete
    ? { kind: 'delete', sheet }
    : { kind: 'rename', sheet, name: op.name };
  const change = (text: string) => {
    const read = rewriteSheetPrefixes(text, edit);
    return read.ok && !(isDelete && read.changed) ? read.text : undefined;
  };
  const cells = steps.cells.flatMap((c) => {
    if (isDelete && c.partName === partName) return [];
    const { noted: old, again: forms, ...rest } = c;
    const noted = old === undefined ? undefined : change(old);
    const again = forms && changedForms(forms, change);
    return [{ ...rest, ...(noted !== undefined && { noted }), ...(again && { again }) }];
  });
  return { ...steps, cells };
}

/** Whether ops clear cells and write formulas, as the paste of a cut does. */
export const movesFormula = (ops: readonly Op[]): boolean =>
  ops.some((op) => op.op === 'clearValues') &&
  ops.some((op) => op.op === 'setCellValue' && op.value.type === 'formula');

/** Whether a range such as `A1:C3` holds a cell. */
function inRange(ref: string, { row, col }: Pick<NamedCell, 'row' | 'col'>): boolean {
  const [from, to] = ref.split(':').map(parseCellRef);
  const end = to ?? from;
  return !!from && !!end && row >= from.row && row <= end.row && col >= from.col && col <= end.col;
}

/**
 * The steps after ops that move formulas (`movesFormula`). `marked` holds null for the formula of
 * each cell that held it before the ops, and `steps` is the same without the marks. A formula that
 * the ops clear and write elsewhere takes its cell along, and it keeps its mark, so that the new cell
 * is read. Each other cell stays as it was.
 */
export function followCut(
  steps: Steps,
  marked: Steps,
  ops: readonly Op[],
  partOf: (sheet: string) => string | undefined
): Steps {
  const used = new Set<Op>();
  const cells = marked.cells.map((c, k) => {
    const own = steps.cells[k]!;
    const { noted } = own;
    if (c.formula !== null || noted === undefined) return own;
    for (const from of ops) {
      if (from.op !== 'clearValues' || !inRange(from.ref, c)) continue;
      if (partOf(from.sheet) !== c.partName) continue;
      // On another sheet, a reference with no sheet gets the sheet of the cut.
      const qualified = qualifyFormula(noted, sheetPrefixText([from.sheet]));
      const text = (sheet: string) =>
        sheetNameKey(sheet) === sheetNameKey(from.sheet)
          ? noted
          : qualified.ok
            ? qualified.text
            : undefined;
      for (const to of ops) {
        if (to.op !== 'setCellValue' || to.value.type !== 'formula' || used.has(to)) continue;
        const at = parseCellRef(to.ref);
        const partName = partOf(to.sheet);
        if (!at || partName === undefined || to.value.text !== text(to.sheet)) continue;
        used.add(to);
        return { ...c, partName, row: at.row, col: at.col };
      }
    }
    return own;
  });
  return { ...marked, cells };
}

const entered = (text: string) => `=${text}`;

/** The formulas of the empty cells `named`, for the step that fills them. */
export function shownFormulas(
  named: readonly NamedCell[],
  nameOf: (c: NamedCell) => string,
  balanceOf: (col: number) => string | undefined
): Pick<InsertSteps, 'formulas' | 'cellFormulas'> {
  const list = named.flatMap((c): CellFormulas[] => {
    if (!c.again) return [];
    const { balance: col, ofTotals: _of, ...texts } = changedForms(c.again, entered) ?? {};
    if (!(texts.opening ?? texts.closing ?? texts.moved)) return [];
    const balance = col === undefined ? undefined : balanceOf(col);
    return [{ cell: nameOf(c), ...texts, ...(balance !== undefined && { balance }) }];
  });
  const [first] = list;
  if (!first) return {};
  const { closing, opening, balance } = first;
  const same =
    list.length === named.length &&
    list.every((f) => sameCell({ ...f, cell: '' }, { ...first, cell: '' }));
  // Each cell takes the same two answers, so one question is enough.
  return same &&
    !first.conditional &&
    !first.group &&
    closing !== undefined &&
    opening !== undefined
    ? { formulas: { closing, opening, ...(balance !== undefined && { balance }) } }
    : { cellFormulas: list };
}

const KEYS = ['cell', 'closing', 'opening', 'moved', 'balance', 'conditional', 'group'] as const;
const sameCell = (a: CellFormulas, b: CellFormulas) => KEYS.every((k) => a[k] === b[k]);

/** Whether two notices give the same formulas. */
const sameFormulas = (a: InsertSteps | null, b: InsertSteps | null): boolean =>
  a?.formulas?.closing === b?.formulas?.closing &&
  a?.formulas?.opening === b?.formulas?.opening &&
  a?.formulas?.balance === b?.formulas?.balance &&
  a?.cellFormulas?.length === b?.cellFormulas?.length &&
  (a?.cellFormulas ?? []).every((f, k) => sameCell(f, b!.cellFormulas![k]!));

export const sameList = <T>(a: readonly T[], b: readonly T[]) =>
  a.length === b.length && a.every((v, k) => v === b[k]);

/** One refusal has one `detail`, and its cell can move. */
const sameRefusal = (a: EditRefusal | undefined, b: EditRefusal | undefined) =>
  a?.detail === b?.detail &&
  a?.about?.name === b?.about?.name &&
  a?.unchangeable === b?.unchangeable &&
  a?.headerTotal?.formula === b?.headerTotal?.formula &&
  a?.headerTotal?.cell === b?.headerTotal?.cell &&
  a?.causeCell === b?.causeCell;

const sameTotals = (a: InsertSteps['totals'], b: InsertSteps['totals']) =>
  a?.state === b?.state &&
  a?.own === b?.own &&
  a?.formula === b?.formula &&
  sameList(a?.cells ?? [], b?.cells ?? []);

/** Whether two notices say the same. */
export const sameSteps = (a: InsertSteps | null, b: InsertSteps | null): boolean =>
  !!a &&
  !!b &&
  a.step === b.step &&
  a.sheet === b.sheet &&
  a.row === b.row &&
  a.changed === b.changed &&
  sameRefusal(a.refusal, b.refusal) &&
  sameFormulas(a, b) &&
  sameTotals(a.totals, b.totals) &&
  (['cells', 'restore', 'later', 'old'] as const).every((k) => sameList(a[k] ?? [], b[k] ?? []));

/** The cells of a list by the names of their sheets. */
export const refsOf = (
  list: readonly NamedCell[],
  nameOf: (partName: string) => string | undefined
): readonly string[] => list.map((c) => `${nameOf(c.partName)}!${formatCellRef(c)}`);
