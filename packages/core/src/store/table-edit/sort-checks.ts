// The checks of a table sort (change `workbook-table-editing`, task 2.2), before any record
// moves. Each returns why the sort is refused, or undefined. They read only existing cells and
// elements, and never the grid that a reference names.
//
// A sort moves whole rows of the data rows (the block), so the sheet must prove that nothing
// else is tied to those rows or to positions in them (ECMA-376 Part 1):
// - Sheet protection (`x:sheetProtection/@sheet`, `CT_SheetProtection`, 18.3.1.85) refuses the
//   sort (`locked`), and so does a protected range (`x:protectedRange/@sqref`,
//   `CT_ProtectedRange`, 18.3.1.71) that meets the block: a move would change what it guards.
// - A row of the block (`x:row`, `CT_Row`, 18.3.1.73) with an outline level or a collapsed
//   group, or with a cell outside the table columns, does not move as a record of the table.
// - A merged range (`x:mergeCell`, 18.3.1.54), also a wrapped one, and an array or data table
//   formula range (`x:f/@t`, 18.3.1.40) that meets the rows of the block (`table-overlap`).
// - A range of a rule or of other sheet content that names some of the records, and not all
//   (conditional formatting, 18.3.1.18; data validation, 18.3.1.32; a hyperlink, 18.3.1.47; an
//   ignored error, 18.3.1.50; a cell watch, 18.3.1.8; and a range in an extension list).
// - A drawing, a legacy drawing (notes), embedded objects or controls, a child of the
//   worksheet in another namespace, and a relationship of the sheet other than a table, a
//   hyperlink, an image, printer settings or a pivot table: they can be anchored to a record.
//   Moving notes and anchors with their records is a later step of task 2.2.

import { MAX_COLS } from '../cell-ref.ts';
import { relationshipsOf, type XlsxPackage } from '../package/package.ts';
import { NS } from '../package/namespaces.ts';
import { attr, child, textOf } from '../package/query.ts';
import type { Element, XmlPart } from '../package/tree.ts';
import { PIVOT_RELS } from '../pivot/pivot-parts.ts';
import { arrayFormulaIn, arrayRangeCount } from '../store/cells.ts';
import type { OpRejection } from '../store/ops.ts';
import { rowsBetween, type SheetIndex } from '../workbook/sheet-index.ts';
import { readBoolean } from '../workbook/table-definition.ts';
import { tableRange } from '../workbook/table-index.ts';
import { TABLE_REL } from '../workbook/table-types.ts';
import { carriers } from './formula-carriers.ts';
import type { SortBlock } from './sort-references.ts';

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
/** The relationships of the sheet that tie nothing to a record. */
const KEPT_RELS: ReadonlySet<string> = new Set([
  TABLE_REL,
  `${R}hyperlink`,
  `${R}image`,
  `${R}printerSettings`,
  PIVOT_RELS.table,
]);
/** The children of the worksheet that can anchor content to a cell. */
const ANCHORS: ReadonlySet<string> = new Set([
  'drawing',
  'legacyDrawing',
  'oleObjects',
  'controls',
  'webPublishItems',
]);

const no = (code: OpRejection['code'], subject: string, detail: string): OpRejection => ({
  code,
  subject,
  detail,
});

/** The areas of a space-separated `ST_Sqref` (18.18.76), or undefined when one does not read. */
function areas(
  sqref: string | undefined
): (readonly [number, number, number, number])[] | undefined {
  if (sqref === undefined) return undefined;
  const out: (readonly [number, number, number, number])[] = [];
  for (const ref of sqref.split(' ')) {
    if (ref === '') continue;
    const box = tableRange(ref);
    if (!box) return undefined;
    out.push(box);
  }
  return out;
}

/** Whether an area names some rows of the block, and not all, in the columns of the block. */
const namesSome = (a: readonly [number, number, number, number], b: SortBlock): boolean =>
  a[0] <= b.bottom &&
  a[2] >= b.top &&
  a[1] <= b.right &&
  a[3] >= b.left &&
  !(a[0] <= b.top && a[2] >= b.bottom);

/** Sheet protection, and a protected range that meets the block. */
export function protectionRejection(root: Element, block: SortBlock, sheet: string) {
  const protection = readBoolean(attr(child(root, 'x:sheetProtection'), 'sheet'));
  if (protection === true || protection === null)
    return no('locked', sheet, `${sheet}: the sheet is protected, so its cells cannot move`);
  for (const { el } of carriers(
    child(root, 'x:protectedRanges'),
    (e) => e.local === 'protectedRange'
  )) {
    const list = areas(attr(el, 'sqref'));
    const meets = list?.some(
      (a) => a[0] <= block.bottom && a[2] >= block.top && a[1] <= block.right && a[3] >= block.left
    );
    if (list === undefined || meets)
      return no(
        'locked',
        `${sheet}!${attr(el, 'sqref') ?? '?'}`,
        'a protected range meets the records'
      );
  }
  return undefined;
}

/** A row of the block that does not move as a record: an outline, or a cell outside the table. */
export function rowsRejection(index: SheetIndex, block: SortBlock, sheet: string) {
  const rows = rowsBetween(index, block.top, block.bottom);
  if (!rows) return no('invalid-sheet', sheet, `${sheet}: the sheet index is not available`);
  for (const record of rows) {
    const level = attr(record.el, 'outlineLevel');
    const collapsed = readBoolean(attr(record.el, 'collapsed'));
    if ((level !== undefined && level.trim() !== '0') || collapsed === true || collapsed === null)
      return no(
        'table-unverified',
        `${sheet}!${record.row + 1}:${record.row + 1}`,
        'a record row is part of an outline group'
      );
    const cols = record.cols;
    if (cols.length > 0 && (cols[0]! < block.left || cols[cols.length - 1]! > block.right))
      return no(
        'table-unverified',
        `${sheet}!${record.row + 1}:${record.row + 1}`,
        'a record row holds a cell outside the table'
      );
  }
  return undefined;
}

/** A merged range or an array or data table formula range that meets the rows of the block. */
export function rangesRejection(part: XmlPart, block: SortBlock, sheet: string) {
  // A malformed x:mergeCell/@ref (CT_MergeCell, 18.3.1.54)
  // has no reliable position. Inspect each ref, including alternate branches.
  for (const { el } of carriers(
    part.root,
    (e) => e.local === 'mergeCell',
    undefined,
    (e) => e.local === 'sheetData'
  )) {
    const ref = attr(el, 'ref');
    const box = tableRange(ref);
    if (!box || (box[0] <= block.bottom && box[2] >= block.top))
      return no('table-overlap', sheet, 'a merged range meets the records or does not read');
  }
  if (arrayRangeCount(part).unreadable > 0)
    return no(
      'table-overlap',
      sheet,
      `${sheet}: an array or data table formula range does not read`
    );
  const array = arrayFormulaIn(part, block.top, 0, block.bottom, MAX_COLS - 1);
  if (array !== undefined)
    return no('table-overlap', `${sheet}!${array}`, `the formula range ${array} meets the records`);
  return undefined;
}

/** The SpreadsheetML elements of the sheet that name positions, by the attribute that does. */
const RANGED: Readonly<Record<string, string>> = {
  conditionalFormatting: 'sqref',
  dataValidation: 'sqref',
  hyperlink: 'ref',
  ignoredError: 'sqref',
  cellWatch: 'r',
};

/** Content of the sheet that names some of the records, or that can be anchored to one. */
export function contentRejection(
  pkg: XlsxPackage,
  sheetPart: string,
  root: Element,
  block: SortBlock,
  sheet: string
): OpRejection | undefined {
  for (const n of root.children) {
    if (n.type !== 'element') continue;
    if (n.ns !== NS.x)
      return no(
        'table-unverified',
        sheet,
        `${sheet}: a child of the worksheet in another namespace can refer to the records`
      );
    if (ANCHORS.has(n.local))
      return no(
        'table-unverified',
        sheet,
        `${sheet}: the ${n.local} of the sheet can be anchored to a record`
      );
  }
  const found = carriers(
    root,
    (e) => e.ns === NS.x && Object.hasOwn(RANGED, e.local),
    undefined,
    (e) => e.ns === NS.x && (e.local === 'sheetData' || e.local === 'sheetViews')
  );
  for (const { el } of found) {
    const raw = attr(el, RANGED[el.local]!);
    const list = areas(raw);
    if (!list || list.some((a) => namesSome(a, block)))
      return no(
        'table-unverified',
        `${sheet}!${raw ?? '?'}`,
        `the ${el.local} range ${raw ?? '?'} names some of the records`
      );
  }
  // A range in an extension list (`xm:sqref`) names positions too.
  for (const { el } of carriers(child(root, 'x:extLst'), (e) => e.local === 'sqref')) {
    const raw = textOf(el);
    const list = areas(raw);
    if (!list || list.some((a) => namesSome(a, block)))
      return no(
        'table-unverified',
        `${sheet}!${raw}`,
        `an extension range ${raw} names some of the records`
      );
  }
  for (const rel of relationshipsOf(pkg, sheetPart))
    if (!KEPT_RELS.has(rel.type))
      return no(
        'table-unverified',
        sheet,
        `${sheet}: the relationship ${rel.id} (${rel.type}) can be anchored to a record`
      );
  return undefined;
}
