// The header row of a table (change `workbook-table-editing`, task 2.1): the column names that a
// new table takes from its first row, and the guard that keeps a header cell and the name of
// its column equal after an edit. Both read and write nothing.
//
// The format, ECMA-376 Part 1:
// - `x:tableColumn/@name` (`CT_TableColumn`, 18.5.1.3, `ST_Xstring`) is the name of a column, and
//   the header cell of the column shows it. Within a table each name is unique; names compare
//   without case, as all names of a formula do (18.17.2.5).
// - A header cell holds its text as a shared string (`x:c/@t="s"`, an index into `x:sst`,
//   18.4.9, whose `x:si` holds `x:t` or rich runs `x:r/x:t`, 18.4.8 and 18.4.12), as an inline
//   string (`x:is`, `CT_Rst`, 18.3.1.53), as a number in `x:v` (18.3.1.96), or as a boolean
//   (`ST_CellType`, 18.18.11). Phonetic runs (`x:rPh`) are not part of the text.
//
// The text of a header is the text that the cell stores, never a formula result: a formula
// cell, an error, a date cell, a number with a format other than General (`numFmtId` 0), a
// number in another form than plain decimal digits, and a value inside a markup compatibility
// wrapper are refused, because the text that a consumer shows for them is not certain. The
// limit of 255 characters is the one of a table name (`validate-name.ts`).
//
// The caption is the text that the cell shows, so the cell format must show the stored text:
// - The format is the `x:xf` of `x:cellXfs` (18.8.10) at `@s`, and its `@numFmtId` names a
//   built-in format (18.8.30) or the `x:numFmt` (18.8.30, `CT_NumFmt`) of that id in `x:numFmts`
//   (18.8.31), which also replaces a built-in one. Both indexes read as the grid reads them:
//   decimal digits only. A style sheet whose `x:numFmts` or `x:cellXfs` is repeated, or whose
//   lists hold Markup Compatibility content (ECMA-376 Part 3, 7.3 and 7.5), has no single format
//   for a cell, and two `x:numFmt` of one id have no single code: both refuse.
// - A number shows its stored text only in General: `numFmtId` 0 with no custom code but
//   `General`. `-0` shows as `0`, so it refuses.
// - A text with one plain run (a shared string or an inline string with only `x:t`, or `str`)
//   is the value of the text section of the format, which can decorate or hide it. It shows as
//   stored with a built-in format and no custom code, or a custom code `@` or `General`. Rich
//   text (runs `x:r`) keeps its own text, so the format does not apply to it.
// - `x:v` (18.3.1.96) has the type `ST_Xstring` (22.9.2.19) in `CT_Cell` for every cell type,
//   but only the text of a `str` cell, and `x:t`, is text. For a number, a boolean and a shared
//   string index, `x:v` holds that value, and the grid does not decode `_xHHHH_` there, so
//   neither does the header: such a value with an escape refuses.
//
// Work: `headerNames` reads the cells of the first row, through the row of the sheet index, and
// stops at the first missing one, so it never walks more columns than the row holds plus one.
// `headerEditRejection` compares the header row element of each table of each touched sheet
// between the two revisions. An edit keeps the elements that it does not change, so a table
// whose header row is the same element costs one lookup, and only a changed row compares cells.

import { MAX_COLS } from '../cell-ref.ts';
import { xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { attr, child, children, intAttr } from '../package/query.ts';
import type { Element, Node } from '../package/tree.ts';
import { NS } from '../package/namespaces.ts';
import { holdsWrappedValue } from '../store/cells.ts';
import type { OpRejection } from '../store/ops.ts';
import { cellMayHoldFormula } from '../workbook/cell-formula.ts';
import { stringItemHidesText } from '../workbook/string-item-content.ts';
import { sharedStringOrder } from '../workbook/shared-string-order.ts';
import { stringItemList } from '../workbook/shared-string-list.ts';
import { cellKey, rowRecordOf, sheetIndex, type SheetIndex } from '../workbook/sheet-index.ts';
import { sheetTables, type TableRange } from '../workbook/table-index.ts';
import { styleLists, workbookIndex } from '../workbook/workbook-index.ts';
import { cellText, sheetLabel } from './validate-range.ts';
import { listAmbiguity } from './list-children.ts';
import { BUILTIN_FORMATS } from '../number-format/builtins.ts';
import { MAX_TABLE_NAME } from './validate-name.ts';
import { decodeXstring } from '../workbook/xstring.ts';
import { countValidationWork } from './validate-work.ts';

// Defined as `true` in the package build, so each work probe below is dead code there
// (`validate-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The text of a header cell, or why it has none that a column name can take. */
type HeaderText =
  | { readonly text: string; readonly rich?: boolean }
  | { readonly problem: 'blank' | 'formula' | 'error' | 'unreadable' };

const isX = (n: Node, local: string): n is Element =>
  n.type === 'element' && n.ns === NS.x && n.local === local;

/**
 * The text of an `x:t` (18.4.12), decoded: its type is `ST_Xstring` (`CT_Rst`, `CT_RElt`;
 * 22.9.2.19), as the type of a column name is, so a `_xHHHH_` escape is one character. The store
 * writes the text with `encodeXstring`, and the index decodes `@name`, so both compare decoded.
 */
function textOfT(t: Element): string {
  let out = '';
  for (const n of t.children) if (n.type === 'text') out += n.value;
  return decodeXstring(out);
}

// The root identifies the immutable revision of x:sst. Check its order at most once,
// even for a header that names thousands of shared strings. A wrapper can insert
// x:si items before the visible one (ECMA-376 Part 3, 7.3 and 9.2).
const orderedTables = new WeakMap<Element, boolean>();
function ordered(root: Element): boolean {
  const known = orderedTables.get(root);
  if (known !== undefined) return known;
  const valid = sharedStringOrder(root) !== undefined;
  orderedTables.set(root, valid);
  return valid;
}

/**
 * The text of a `CT_Rst` (`x:si` or `x:is`): its `x:t`, then each `x:r/x:t`, without `x:rPh`.
 * `rich` when it has a run.
 */
function richText(item: Element): HeaderText {
  if (stringItemHidesText(item)) return { problem: 'unreadable' };
  let out = '';
  let rich = false;
  for (const n of item.children) {
    if (n.type !== 'element' || n.ns !== NS.x) continue;
    if (n.local === 't') out += textOfT(n);
    else if (n.local === 'r') {
      rich = true;
      for (const t of n.children) if (isX(t, 't')) out += textOfT(t);
    }
  }
  return { text: out, rich };
}

/** A style index as the grid reads it: at most nine decimal digits, leading zeros allowed. */
function digits(raw: string): number | undefined {
  return /^[0-9]{1,9}$/.test(raw) ? Number(raw) : undefined;
}

/** Whether a style sheet has no single cell format list or custom code list. Kept per root. */
const ambiguousStyles = new WeakMap<Element, boolean>();
function stylesAmbiguous(root: Element): boolean {
  let known = ambiguousStyles.get(root);
  if (known === undefined) {
    known =
      root.kind !== 'styleSheet' ||
      listAmbiguity(root) !== undefined ||
      ['x:numFmts', 'x:cellXfs'].some((name) => {
        const lists = children(root, name);
        return lists.length > 1 || (lists[0] !== undefined && !!listAmbiguity(lists[0]));
      });
    ambiguousStyles.set(root, known);
  }
  return known;
}

/**
 * The custom number format ids that two `x:numFmt` of the style sheet share (18.8.30, 18.8.31):
 * such an id has no single code. The list is read once for each style sheet root, so the work of
 * a header row is in its cells plus the custom codes, never their product. Kept per root.
 */
const sharedFormatIds = new WeakMap<Element, ReadonlySet<number>>();
function sharedIds(root: Element): ReadonlySet<number> {
  let shared = sharedFormatIds.get(root);
  if (shared === undefined) {
    const seen = new Set<number>();
    const twice = new Set<number>();
    for (const el of children(child(root, 'x:numFmts'), 'x:numFmt')) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('formatCodesRead');
      const id = intAttr(el, 'numFmtId');
      if (id === undefined) continue;
      if (seen.has(id)) twice.add(id);
      else seen.add(id);
    }
    shared = twice;
    sharedFormatIds.set(root, shared);
  }
  return shared;
}

/** The number format of a cell: its id and custom code, or undefined when it is not certain. */
function numberFormat(
  pkg: XlsxPackage,
  cell: Element
): { readonly id: number; readonly code: string | undefined } | undefined {
  const xfIndex = digits(attr(cell, 's') ?? '0');
  if (xfIndex === undefined) return undefined;
  const index = workbookIndex(pkg);
  if (!index) return { id: 0, code: undefined };
  const styles = xmlPartOf(pkg, index.stylesPart);
  if (!styles) return xfIndex === 0 ? { id: 0, code: undefined } : undefined;
  if (stylesAmbiguous(styles.root)) return undefined;
  const lists = styleLists(pkg, index);
  const xf = lists.cellXfs[xfIndex];
  if (!xf && xfIndex > 0) return undefined;
  const id = xf ? digits(attr(xf, 'numFmtId') ?? '0') : 0;
  if (id === undefined) return undefined;
  if (sharedIds(styles.root).has(id)) return undefined;
  return { id, code: lists.numFmts.get(id) };
}

/**
 * Whether two revisions of a header cell show their value through the same number format: the
 * same id and the same custom code (18.8.30), both certain. The font, the fill and the other
 * parts of a cell format do not change the shown text, so a bold header keeps its caption. With
 * the same `@s` and the same styles part, the format is the same without a read.
 */
export function sameNumberFormat(
  before: XlsxPackage,
  a: Element,
  after: XlsxPackage,
  b: Element
): boolean {
  const stylesPart = workbookIndex(after)?.stylesPart;
  const sameStyles =
    stylesPart === workbookIndex(before)?.stylesPart &&
    (stylesPart === undefined || before.parts.get(stylesPart) === after.parts.get(stylesPart));
  if (sameStyles && attr(a, 's') === attr(b, 's')) return true;
  const was = numberFormat(before, a);
  const is = numberFormat(after, b);
  return !!was && !!is && was.id === is.id && was.code === is.code;
}

/**
 * Whether a custom code is the keyword General (18.8.30), in any letter case, as the number
 * format parser reads it (`number-format/parse.ts`). The code is compared as written: a space
 * before or after it is a literal character of the section (`$-+():space`: "Displays the
 * symbol", 18.8.31), so ` General` and `General ` add a space to the shown text.
 */
const isGeneral = (code: string) => /^general$/i.test(code);

/** Whether a cell with one plain run shows its text as stored (the text section of its format). */
function showsText(pkg: XlsxPackage, cell: Element): boolean {
  const format = numberFormat(pkg, cell);
  if (!format) return false;
  if (format.code === undefined) return BUILTIN_FORMATS[format.id] !== undefined;
  // Exactly `@`: ` @` or `@ ` shows the text with a space (18.8.31).
  return format.code === '@' || isGeneral(format.code);
}

/** Whether a number shows as its stored text: General with no other custom code. */
function showsNumber(pkg: XlsxPackage, cell: Element): boolean {
  const format = numberFormat(pkg, cell);
  return !!format && format.id === 0 && (format.code === undefined || isGeneral(format.code));
}

/** A text the cell shows as stored, else unreadable: rich text keeps its own text. */
function shown(pkg: XlsxPackage, cell: Element, read: HeaderText): HeaderText {
  if (!('text' in read) || read.rich || showsText(pkg, cell)) return read;
  return { problem: 'unreadable' };
}

/** A plain decimal number of at most 11 characters, sign and point included. */
const PLAIN_NUMBER = /^-?(?:0|[1-9][0-9]*)(?:\.[0-9]*[1-9])?$/;

/** The text that a header cell stores. */
function headerText(pkg: XlsxPackage, cell: Element | undefined): HeaderText {
  if (!cell) return { problem: 'blank' };
  if (holdsWrappedValue(cell)) return { problem: 'unreadable' };
  if (cellMayHoldFormula(cell)) return { problem: 'formula' };
  const t = attr(cell, 't') ?? 'n';
  if (t === 'inlineStr') {
    const is = child(cell, 'x:is');
    return is ? shown(pkg, cell, richText(is)) : { problem: 'blank' };
  }
  const v = child(cell, 'x:v');
  if (!v) return { problem: 'blank' };
  // `x:v` (ECMA-376 Part 1, 18.3.1.96) has the type `ST_Xstring` (22.9.2.19). An element in it,
  // such as an `mc:AlternateContent` or an `mc:ProcessContent` wrapper (Part 3, 7.3 and
  // 7.5), hides which text a consumer reads, so the caption cannot be read.
  if (v.children.some((n) => n.type === 'element')) return { problem: 'unreadable' };
  // The value as written. Only a `str` value is text, so only there is `_xHHHH_` decoded.
  let raw = '';
  for (const n of v.children) if (n.type === 'text') raw += n.value;
  switch (t) {
    case 's': {
      const index = workbookIndex(pkg);
      const sst = index ? xmlPartOf(pkg, index.sharedStringsPart) : undefined;
      const n = /^(?:0|[1-9][0-9]{0,8})$/.test(raw) ? Number(raw) : -1;
      const item = sst && n >= 0 && ordered(sst.root) ? stringItemList(sst)[n] : undefined;
      return item ? shown(pkg, cell, richText(item)) : { problem: 'unreadable' };
    }
    case 'str':
      return shown(pkg, cell, { text: decodeXstring(raw) });
    case 'b':
      return raw === '1'
        ? { text: 'TRUE' }
        : raw === '0'
          ? { text: 'FALSE' }
          : { problem: 'unreadable' };
    case 'e':
      return { problem: 'error' };
    case 'n': {
      if (raw.length > 11 || !PLAIN_NUMBER.test(raw) || raw === '-0')
        return { problem: 'unreadable' };
      // `x:c/@s` is an `xsd:unsignedInt` with a default of 0 (`CT_Cell`, 18.3.1.4), so a cell
      // with no `@s` uses the first `x:xf` of `x:cellXfs` (18.8.10, 18.8.45) too. A number
      // shows as its stored text only with number format 0 (General). A workbook with no
      // styles part, or with no first cell format, shows it with General.
      return showsNumber(pkg, cell) ? { text: raw } : { problem: 'unreadable' };
    }
    default:
      return { problem: 'unreadable' };
  }
}

const WHY: Readonly<Record<Exclude<HeaderText, { text: string }>['problem'], string>> = {
  blank: 'the header cell is blank',
  formula: 'the header cell holds a formula',
  error: 'the header cell holds an error',
  unreadable: 'the header cell holds no text that a column name can take',
};

/** The index of a worksheet part, or a rejection. */
function worksheetIndex(
  pkg: XlsxPackage,
  sheetPart: string,
  sheet: string
): SheetIndex | OpRejection {
  const part = xmlPartOf(pkg, sheetPart);
  if (!part || part.root.kind !== 'worksheet')
    return { code: 'unknown-sheet', detail: `${sheetPart} is not a worksheet`, subject: sheet };
  return sheetIndex(part);
}

/** The first index of the ascending `cols` whose column is at least `col`. */
function firstAtLeast(cols: Int32Array, col: number): number {
  let lo = 0;
  let hi = cols.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (cols[mid]! < col) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/**
 * The column names of a new table over `range`: the text of each cell of its first row, left to
 * right. Refuses `table-headers-invalid` for a blank, a repeat without case, a formula, an error,
 * a text that no name can take, and a text of more than 255 characters.
 */
export function headerNames(
  pkg: XlsxPackage,
  sheetPart: string,
  range: TableRange
): readonly string[] | OpRejection {
  const sheet = sheetLabel(pkg, sheetPart);
  const [row, left, , right] = range;
  if (
    ![row, left, right].every((n) => Number.isInteger(n) && n >= 0) ||
    left > right ||
    right >= MAX_COLS
  )
    return { code: 'table-range-invalid', detail: 'the range is outside the grid', subject: sheet };
  const index = worksheetIndex(pkg, sheetPart, sheet);
  if ('code' in index) return index;
  const record = rowRecordOf(index, row);
  const names: string[] = [];
  const seen = new Map<string, number>();
  let i = record ? firstAtLeast(record.cols, left) : 0;
  for (let col = left; col <= right; col += 1) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('headerCellsRead');
    const at = `${sheet}!${cellText(row, col)}`;
    const here =
      record && i < record.cols.length && record.cols[i] === col ? record.byCol[i++] : undefined;
    const read = headerText(pkg, here?.el);
    const text = 'text' in read ? read.text : undefined;
    if (text === undefined || text.trim().length === 0)
      return {
        code: 'table-headers-invalid',
        detail: 'problem' in read ? WHY[read.problem] : WHY.blank,
        subject: at,
      };
    if (text.length > MAX_TABLE_NAME)
      return {
        code: 'table-headers-invalid',
        detail: `a column name has at most ${MAX_TABLE_NAME} characters`,
        subject: at,
      };
    const key = text.toUpperCase();
    const first = seen.get(key);
    if (first !== undefined)
      return {
        code: 'table-headers-invalid',
        detail: `the header repeats ${cellText(row, first)} without case`,
        subject: at,
      };
    seen.set(key, col);
    names.push(text);
  }
  return names;
}

/**
 * Why an edit from `before` to `after` breaks a table header, or undefined. For each table of
 * each sheet of `sheetParts` in `after`, a header cell that is not the same element in both
 * revisions must store the text that the `@name` of its column has in `after`. A header that
 * differs from its column name in the file, and that the edit did not change, does not refuse.
 */
export function headerEditRejection(
  before: XlsxPackage,
  after: XlsxPackage,
  sheetParts: readonly string[]
): OpRejection | undefined {
  for (const sheetPart of sheetParts) {
    const part = xmlPartOf(after, sheetPart);
    if (!part || part.root.kind !== 'worksheet' || !child(part.root, 'x:tableParts')) continue;
    const tables = sheetTables(after, sheetPart).tables.filter(
      (t) => t.headerRows !== undefined && t.columns.length > 0
    );
    if (tables.length === 0) continue;
    const now = sheetIndex(part);
    const old = xmlPartOf(before, sheetPart);
    const was = old && old.root.kind === 'worksheet' ? sheetIndex(old) : undefined;
    for (const t of tables) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('headerTablesChecked');
      // The last header row holds the names (18.5.1.2 allows more than one header row).
      const row = t.headerRows![1];
      if (was && was.rows.get(row) === now.rows.get(row)) continue;
      for (const column of t.columns) {
        const key = cellKey(row, column.col);
        const cell = now.cells.get(key)?.el;
        if (was && was.cells.get(key)?.el === cell) continue;
        if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('headerCellsCompared');
        const read = headerText(after, cell);
        if (!('text' in read) || read.text !== column.name)
          return {
            code: 'table-header',
            detail: `${t.partName}: the header cell does not store the column name ${column.name}`,
            subject: `${sheetLabel(after, sheetPart)}!${cellText(row, column.col)}`,
          };
      }
    }
  }
  return undefined;
}
