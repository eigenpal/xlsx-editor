// The guide of the notice for rows below a worksheet filter (`filter-row-notices.ts`), and of a
// refused insert there: how a record gets into the list. `x:autoFilter/@ref` (`CT_AutoFilter`,
// ECMA-376 Part 1, 18.3.1.2) takes a new record only through a row insert between its records, so
// the notice names that command. It must not when the command cannot run, or when the user cannot
// select the row that it names.
//
// - No new record: view mode, a connected session, a protected sheet (`x:sheetProtection`,
//   18.3.1.85, which the store refuses with `filter-protected` also when it allows other rows),
//   content that the store does not move (`structureRefusalOf`), such as `x:conditionalFormatting`
//   (18.3.1.18), `x:dataValidations` (18.3.1.33) or `x:sortState` (18.3.1.92), also inside the
//   filter, and a sheet that hides each row with no record of its own (`x:sheetFormatPr`, 18.3.1.81).
// - Merged cells (`x:mergeCell/@ref`, `CT_MergeCell`, 18.3.1.54) join the last record to the one
//   above, so the store refuses the row between them. The notice names the nearest record above
//   that the grid shows and that no merged range joins to the one before it.
// - The last record is hidden (`x:row/@hidden`, `CT_Row`, 18.3.1.73, or a height of 0). The notice
//   then asks for the last record that the grid shows. It does not name its row: a search for it
//   would read each hidden record.
//
// A refusal of a record also names the formula or the defined name that would be wrong, and its
// message asks the user to change it. `unchangeableOf` finds when that step is refused too: the cell
// is locked (`x:protection/@locked`, 18.8.33), it does not show, merged cells cover it, its sheet is
// hidden (`x:sheet/@state`, `CT_Sheet`, 18.2.19), the store cannot clear its formula, or it is a defined
// name (`CT_DefinedName`, 18.2.5), which the editor does not edit. The message then gives the reason
// in place of the step. The steps of the refusal ask again for each revision of the workbook, so an
// undo, a redo, and a workbook that is opened again give the same answer. A selection of a covered
// cell takes the whole merged range, so a clear there would empty its top-left cell too. The step can
// also need a value of the new row that the user cannot enter (`filter-row-target.ts`). When a deleted
// record holds the total of other records, the step is about the cell of that total.
//
// Work: the children of the worksheet, and the structure check that the toolbar reads too, once
// for each package revision and sheet. The place in the list is found once for each revision of
// the sheet: the merged ranges, one row, and the rows above it only when a merged range joins the
// last record that the grid shows. No cell of the list is read. The named formula takes one cell and
// the formula masters of its sheet, once for each package revision.

import type { GridSelection } from '../contracts/index.ts';
import {
  attr,
  boolAttr,
  cellKey,
  cellLocked,
  child,
  children,
  clearRangeBlocker,
  formatCellRef,
  parseCellRef,
  readSheetProtection,
  sharedFormulaText,
  sheetByName,
  sheetIndex,
  workbookIndex,
  xmlPartOf,
  type Element,
  type RangeBox,
  type XlsxPackage,
  type XmlPart,
} from '../store/index.ts';
import { mergedBoxesMeeting } from '../store/store/merge-cells.ts';
import { sheetFilterRange } from '../store/structure/filter-records.ts';
import { readFilter } from '../store/workbook/table-definition.ts';
import type { TableRange } from '../store/workbook/table-types.ts';
import { HIDDEN_ROWS, type EditRefusal, type RecordGuide } from './cell-input.ts';
import { headerTotal, movedTotal, totalBlocker, type PlacedText } from './filter-row-counts.ts';
import type { RowsBelowFilter } from './filter-row-model.ts';
import { columnsNextTo, coversCell, targetBlocker, type Columns } from './filter-row-target.ts';
import { hiddenLinesOf } from './sheet-facts.ts';
import { cellShown } from './shown-cells.ts';
import { structureRefusalOf } from './structure-refusals.ts';

type Sheet = { readonly name: string; readonly partName: string | undefined };

/** The range of each filter with a sort range of its own, or null for a filter with none. */
const sortedRanges = new WeakMap<Element, TableRange | null>();

/**
 * The range of the sheet filter, also of one that the store does not move because it holds a sort
 * range (`x:autoFilter/x:sortState`, 18.3.1.92). The rows below that filter are outside it too.
 */
export function listRange(part: XmlPart): TableRange | undefined {
  const range = sheetFilterRange(part);
  if (range) return range;
  const [filter, second] = children(part.root, 'x:autoFilter');
  if (!filter || second) return undefined;
  let known = sortedRanges.get(filter);
  if (known === undefined) {
    const problems: Parameters<typeof readFilter>[2] = new Set();
    const read = readFilter(filter, { kind: 'sheet' }, problems);
    known = (read.sort && problems.size === 0 && read.range) || null;
    sortedRanges.set(filter, known);
  }
  return known ?? undefined;
}

/** Whether the store refuses each new record because the sheet hides the rows with no record. */
function hidesUnusedRows(root: Element): boolean {
  const format = child(root, 'x:sheetFormatPr');
  if (!format) return false;
  if (boolAttr(format, 'zeroHeight')) return true;
  return !!boolAttr(format, 'customHeight') && Number(attr(format, 'defaultRowHeight')) < 1;
}

/** Where the list takes a new record: above the last one when no field is set. */
interface Place {
  readonly lastHidden?: true;
  readonly insertAbove?: number;
  /** No record that the grid shows takes a row above it, because of this merged range. */
  readonly joined?: RangeBox;
}

const LAST: Place = {};
const HIDDEN: Place = { lastHidden: true };
/** The place of each worksheet root, so a selection move reads no row and no merged range. */
const places = new WeakMap<Element, Place>();

function findPlace(pkg: XlsxPackage, part: XmlPart): Place {
  const range = listRange(part);
  if (!range) return LAST;
  const [header, left, last, right] = range;
  const lines = hiddenLinesOf(pkg, part.partName);
  const ends = lines.row(last) ? HIDDEN : LAST;
  // The store reads the merged ranges in the columns of the filter, as here (`filterRecordEdit`).
  const joins = mergedBoxesMeeting(part.root, [header, left, last, right])
    .filter(([top, , bottom]) => top < bottom)
    .sort((a, b) => b[2] - a[2]);
  if (joins.length === 0) return ends;
  let at = last;
  let next = 0;
  /** Of the ranges that reach the row `at` or a lower one, the one that starts first. */
  let first: RangeBox | undefined;
  let joined: RangeBox | undefined;
  // Each step passes a merged range or a hidden row that the sheet holds.
  while (at > header) {
    for (; next < joins.length && joins[next]![2] >= at; next += 1)
      if (!first || joins[next]![0] < first[0]) first = joins[next];
    if (first && first[0] < at) {
      joined ??= first;
      at = first[0];
    } else if (!lines.row(at)) break;
    // No row before a frozen band shows.
    else at = at < (lines.firstRow ?? 0) ? header : at - 1;
  }
  if (!joined) return ends;
  return at > header ? { insertAbove: at + 1 } : { joined };
}

function placeOf(pkg: XlsxPackage, part: XmlPart): Place {
  let place = places.get(part.root);
  if (!place) places.set(part.root, (place = findPlace(pkg, part)));
  return place;
}

/** Why the list of a sheet takes no new record, whatever its row, or null. */
function recordRefusal(pkg: XlsxPackage, sheet: Sheet, root: Element | undefined) {
  if (root && readSheetProtection(root)) return { code: 'filter-protected' } as const;
  const refusal = structureRefusalOf(pkg, sheet.name);
  if (refusal || !root || !hidesUnusedRows(root)) return refusal;
  const about = { kind: 'filter', name: sheet.name } as const;
  return { code: 'structure-blocked', detail: HIDDEN_ROWS, about } as const;
}

/** How a new record gets into the list of a sheet. */
function recordGuide(pkg: XlsxPackage, sheet: Sheet): RecordGuide {
  const part = xmlPartOf(pkg, sheet.partName);
  const refusal = recordRefusal(pkg, sheet, part?.root);
  if (refusal) return { refusal };
  if (!part) return {};
  const { joined, ...place } = placeOf(pkg, part);
  if (!joined) return place;
  const [top, left, bottom, right] = joined;
  const [start, end] = [
    formatCellRef({ row: top, col: left }),
    formatCellRef({ row: bottom, col: right }),
  ];
  const about = { kind: 'merged-range', name: `${sheet.name}!${start}:${end}` } as const;
  return { refusal: { code: 'structure-blocked', about } };
}

/** The workbook part and its `x:definedNames`. */
export interface DefinedNames {
  readonly partName: string;
  readonly el: Element;
}

const namesIn = (pkg: XlsxPackage, partName: string) =>
  child(xmlPartOf(pkg, partName)?.root, 'x:definedNames');

export function definedNamesOf(pkg: XlsxPackage): DefinedNames | undefined {
  const partName = workbookIndex(pkg)?.mainPart;
  const el = partName === undefined ? undefined : namesIn(pkg, partName);
  return partName !== undefined && el ? { partName, el } : undefined;
}

/** Whether no edit changed a defined name since `names`: such an edit gives another element. */
export const sameNames = ({ partName, el }: DefinedNames, pkg: XlsxPackage): boolean =>
  namesIn(pkg, partName) === el;

type Unchangeable = EditRefusal['unchangeable'];

/** A cell that a refusal names: why the user cannot change it, or its formula. */
interface Subject {
  readonly why?: Unchangeable;
  readonly text?: string;
  /** The name of its sheet. */
  readonly host?: string;
}

/** Each subject of a refusal, for each package revision. */
const subjects = new WeakMap<XlsxPackage, Map<string, Subject>>();

function findSubject(pkg: XlsxPackage, name: string): Subject {
  const cut = name.lastIndexOf('!');
  const index = workbookIndex(pkg);
  const entry = index && sheetByName(index, name.slice(0, cut));
  const part = xmlPartOf(pkg, entry?.partName);
  const at = parseCellRef(name.slice(cut + 1));
  if (cut < 0 || !index || !entry || !part || !at) return {};
  const { row, col } = at;
  if (entry.state !== 'visible') return { why: 'hidden-sheet' };
  const covered = coversCell(part.root, row, col);
  // A protected sheet keeps its merged cells too.
  if (readSheetProtection(part.root) && (covered || cellLocked(pkg, index, part, row, col)))
    return { why: 'locked' };
  if (covered) return { why: 'merged-cell' };
  const sheet = sheetIndex(part);
  if (!cellShown(sheet, row, col)) return { why: 'hidden-cell' };
  const cell = sheet.cells.get(cellKey(row, col));
  if (clearRangeBlocker(part, entry.name, [row, col, row, col])) return { why: 'formula' };
  return { text: cell && sharedFormulaText(part, cell), host: entry.name };
}

function subjectOf(pkg: XlsxPackage, name: string): Subject {
  let known = subjects.get(pkg);
  if (!known) subjects.set(pkg, (known = new Map()));
  let subject = known.get(name);
  if (!subject) known.set(name, (subject = findSubject(pkg, name)));
  return subject;
}

/** Why the user cannot change the formula or the defined name of a refused record, or undefined. */
export function unchangeableOf(pkg: XlsxPackage, about: EditRefusal['about']): Unchangeable {
  if (about?.name === undefined) return undefined;
  return about.kind === 'defined-name' ? 'defined-name' : subjectOf(pkg, about.name).why;
}

/**
 * The text of the formula that refused a new record at the 0-based row `at` of the list `sheet`, and
 * the columns of the list where it needs a value of that record (`filter-row-target.ts`).
 */
export function neededColumns(
  pkg: XlsxPackage,
  about: NonNullable<EditRefusal['about']>,
  { name, partName }: Sheet,
  at: number
): { readonly text?: string; readonly columns: readonly Columns[] } {
  const part = xmlPartOf(pkg, partName);
  const range = part && listRange(part);
  if (!range || about.name === undefined || about.kind === 'defined-name') return { columns: [] };
  const { text, host } = subjectOf(pkg, about.name);
  if (text === undefined || host === undefined) return { columns: [] };
  const isBalance = about.kind === 'unclear-balance';
  return { text, columns: columnsNextTo({ text, host }, { name, range }, at, isBalance) };
}

/** Why the user cannot do the step of a refusal, as the fields of the refusal, or undefined. */
function stepRefusal(refusal: EditRefusal, { pkg, entry, selection }: Target) {
  const { about, causeCell } = refusal;
  // The step for a total in the deleted record is about the cell of that total.
  const named = causeCell === undefined ? about : ({ kind: 'cell', name: causeCell } as const);
  const unchangeable = unchangeableOf(pkg, named);
  if (unchangeable) return { unchangeable };
  if (causeCell !== undefined) return changedTotal(pkg, entry, causeCell);
  if (!about || !selection || refusal.belowFilter || refusal.code === 'filter-record-used')
    return undefined;
  const at = selection.range.start.row;
  const part = xmlPartOf(pkg, entry.partName);
  if (!part) return undefined;
  const { columns, text } = neededColumns(pkg, about, entry, at);
  const why = targetBlocker(part.root, at, columns);
  if (why) return why(entry.name);
  const total = text === undefined ? undefined : placedText(about.name!, text);
  const range = listRange(part);
  const list = range && { pkg, part, name: entry.name, range };
  if (!list || !total) return undefined;
  const blocked = totalBlocker(list, total, at)?.(entry.name);
  if (blocked || refusal.code !== 'filter-record-chain' || about.kind !== 'cell') return blocked;
  const sum = headerTotal(list, total, at);
  return sum && { headerTotal: sum };
}

/** `EditRefusal.moveTotal` for the total in the deleted record, the cell `name`, or undefined. */
function changedTotal(pkg: XlsxPackage, entry: Sheet, name: string) {
  const { text } = neededColumns(pkg, { kind: 'cell', name }, entry, 0);
  const at = text === undefined ? undefined : placedText(name, text);
  const part = xmlPartOf(pkg, entry.partName);
  const range = part && listRange(part);
  if (!at || !part || !range) return undefined;
  const lines = hiddenLinesOf(pkg, part.partName);
  const list = { pkg, part, name: entry.name, range };
  const moved = movedTotal(list, at, (row) => !lines.row(row));
  if (!moved) return undefined;
  const { to } = moved;
  const cell = to && `${entry.name}!${formatCellRef({ row: to.row, col: at.col })}`;
  const next = to && { cell: cell!, formula: `=${to.text}` };
  return { moveTotal: { row: moved.row + 1, ...next } };
}

/** The formula `text` of the cell `name`, such as `Report!B2`. */
function placedText(name: string, text: string): PlacedText | undefined {
  const cut = name.lastIndexOf('!');
  const at = parseCellRef(name.slice(cut + 1));
  return at ? { text, host: name.slice(0, cut), row: at.row, col: at.col } : undefined;
}

/** The workbook and the sheet of a refused command, with its selection. */
interface Target {
  readonly pkg: XlsxPackage;
  readonly entry: Sheet;
  readonly selection?: GridSelection;
}

/**
 * The refusal of a record with what its message needs: for a row below the list, the guide of the
 * list, and why the user cannot do the step for the formula that it names. Any other refusal stays.
 */
export function guideRefusal(refusal: EditRefusal, target: Target | undefined): EditRefusal {
  if (!target || !refusal.about || !refusal.code.startsWith('filter-')) return refusal;
  const record = refusal.belowFilter ? recordGuide(target.pkg, target.entry) : {};
  const why = stepRefusal(refusal, target);
  if (!why && Object.keys(record).length === 0) return refusal;
  return {
    ...refusal,
    ...(Object.keys(record).length > 0 && { record }),
    ...why,
  };
}

/** The last guided notice of each notice, so that an equal one keeps its object. */
const guided = new WeakMap<RowsBelowFilter, RowsBelowFilter>();

const sameRefusal = (a: EditRefusal | undefined, b: EditRefusal | undefined) =>
  a?.code === b?.code &&
  a?.detail === b?.detail &&
  a?.about?.kind === b?.about?.kind &&
  a?.about?.name === b?.about?.name;

const sameGuide = (a: RecordGuide, b: RecordGuide) =>
  a.lastHidden === b.lastHidden &&
  a.insertAbove === b.insertAbove &&
  sameRefusal(a.refusal, b.refusal);

/**
 * The notice `below` of `sheet` with its guide. A notice whose last record takes the insert stays.
 * In view mode and in a connected session, no row command runs, so nothing else is read.
 */
export function guideRowsBelow(
  below: RowsBelowFilter | null,
  pkg: XlsxPackage | undefined,
  sheet: Sheet | undefined,
  host: { readonly viewing: boolean; readonly connected: boolean }
): RowsBelowFilter | null {
  if (!below || !pkg || !sheet) return below;
  const guide: RecordGuide = host.viewing
    ? { refusal: { code: 'view-mode' } }
    : host.connected
      ? { refusal: { code: 'not-editable', detail: 'connected-unsupported' } }
      : recordGuide(pkg, sheet);
  if (sameGuide(guide, {})) return below;
  const old = guided.get(below);
  if (old && sameGuide(old, guide)) return old;
  const next = { ...below, ...guide };
  guided.set(below, next);
  return next;
}
