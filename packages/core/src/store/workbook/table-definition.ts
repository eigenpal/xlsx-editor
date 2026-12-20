// One table part read into a compact definition, without its sheet context (change
// `workbook-table-editing`, task 1.1). The sheet index (`table-index.ts`) adds the relationship,
// the workbook table style, the differential format check, overlaps and filter buttons. The
// formula scope reads the table names here too (`formula/references.ts`), so each part object is
// decoded and parsed once. The header of `table-index.ts` cites the elements and schema types.
//
// Schema reads (ECMA-376 Part 1, 18.5.1.2 and 18.5.1.3): the root must be `x:table` in the
// SpreadsheetML namespace. A number attribute is an `xsd:unsignedInt` and a flag an
// `xsd:boolean`: their whitespace collapses, a number can have a `+` sign and leading zeros, and a
// value that does not hold the type records `bad-attribute` and takes the schema default.
// `@name`, `@displayName`, `@comment`, the column `@name` and `@totalsRowLabel`, the cell style
// names and the table style name are `ST_Xstring` (22.9.2.19), and the formula text is an
// `ST_Formula`, a restriction of `ST_Xstring`. The definition holds them decoded. Only the raw
// names for the formula scope keep the text as the file wrote it.
//
// Retention: the parsed tree is dropped after the read. The cache keeps definitions, not trees,
// keyed weakly by the part object, so a definition goes with its package (`table-cache.ts`). It
// also holds at most `MAX_CACHED_TABLE_DEFINITIONS` definitions and `MAX_CACHED_TABLE_CHARGE`
// estimated UTF-16 code units, and drops the oldest first. A definition larger than the charge
// limit is not kept: the next use decodes and parses the part again.

import { XML_HARD_MAX_BYTES } from '@eigenpal/ooxml-core';
import { parseXmlPart, type Element } from '../package/tree.ts';
import { decodeXml, type PackagePart } from '../package/package.ts';
import { attr, child, children, textOf } from '../package/query.ts';
import { NS } from '../package/namespaces.ts';
import { decodeXstring } from './xstring.ts';
import { countTableWork } from './table-work.ts';
import { BoundedWeakCache } from './table-cache.ts';
import { listAmbiguity } from '../table-edit/list-children.ts';
import type {
  FilterColumnInfo,
  FilterCriterion,
  FilterInfo,
  FilterOwner,
  SortInfo,
  StoredTableFormula,
  TableAreaValues,
  TableColumnInfo,
  TableInfo,
  TableProblemCode,
  TableRange,
  TotalsRowFunction,
} from './table-types.ts';

// Defined as `true` in the package build, so each work probe below is dead code there
// (`table-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The most table definitions that the cache keeps. */
export const MAX_CACHED_TABLE_DEFINITIONS = 256;
/** The most estimated UTF-16 code units of the definitions that the cache keeps. */
export const MAX_CACHED_TABLE_CHARGE = 4 * 1024 * 1024;

/** What one table part says, before the sheet context. */
export interface TableDefinition {
  /**
   * The table, with an empty `relId`, no overlap, the style without the workbook style, and the
   * filter buttons of the table alone. Undefined when the part is unreadable or invalid.
   */
  readonly table?: TableInfo;
  /** The problems of the part alone, each once. */
  readonly problems: readonly TableProblemCode[];
  /** The largest differential format id of the part, or -1. */
  readonly maxDxf: number;
  /** `@name` and `@displayName` as the file wrote them, for the formula scope. */
  readonly rawNames: readonly string[];
  /** The estimated UTF-16 code units that the definition holds. */
  readonly charge: number;
}

// ---------------------------------------------------------------- schema reads

const isSpace = (c: number) => c === 32 || c === 9 || c === 10 || c === 13;

/** The XML Schema `collapse` of the ends of a value (the inner text of a number has none). */
function collapse(raw: string): string {
  let a = 0;
  let b = raw.length;
  while (a < b && isSpace(raw.charCodeAt(a))) a += 1;
  while (b > a && isSpace(raw.charCodeAt(b - 1))) b -= 1;
  return raw.slice(a, b);
}

/**
 * An `xsd:unsignedInt`: undefined when absent, null when the value does not hold the type. An
 * optional `+` and any number of leading zeros are allowed; a `-` is not, as the schema validator
 * refuses `-0` for this type. One pass over the characters that exist, with no copy: the value
 * overflows on its significant digits only. No regex, no `Number()`.
 */
export function readUnsigned(raw: string | undefined): number | null | undefined {
  if (raw === undefined) return undefined;
  let a = 0;
  let b = raw.length;
  while (a < b && isSpace(raw.charCodeAt(a))) a += 1;
  while (b > a && isSpace(raw.charCodeAt(b - 1))) b -= 1;
  if (a < b && raw.charCodeAt(a) === 43) a += 1;
  if (a >= b) return null;
  let n = 0;
  for (let i = a; i < b; i += 1) {
    const c = raw.charCodeAt(i);
    if (c < 48 || c > 57) return null;
    n = n * 10 + (c - 48);
    if (n > 0xffffffff) return null;
  }
  return n;
}

/**
 * An `xsd:boolean`: undefined when absent, null when the value does not hold the type. The
 * whitespace collapses before the length check, so padding of any length around `false` reads as
 * `false`, as the schema validator reads it. The comparison copies at most five characters.
 */
export function readBoolean(raw: string | undefined): boolean | null | undefined {
  if (raw === undefined) return undefined;
  const s = collapse(raw);
  if (s === '1' || s === 'true') return true;
  if (s === '0' || s === 'false') return false;
  return null;
}

/** The problems of one read, each once. */
type Problems = Set<TableProblemCode>;

function num(el: Element, name: string, problems: Problems): number | undefined {
  const v = readUnsigned(attr(el, name));
  if (v === null) problems.add('bad-attribute');
  return v ?? undefined;
}

function flag(el: Element, name: string, fallback: boolean, problems: Problems): boolean {
  const v = readBoolean(attr(el, name));
  if (v === null) problems.add('bad-attribute');
  return v ?? fallback;
}

function xstring(el: Element, name: string): string | undefined {
  const raw = attr(el, name);
  return raw === undefined ? undefined : decodeXstring(raw);
}

/** The last row and the last column of the grid, one-based (18.17.5.1). */
const LAST_ROW = 1048576;
const LAST_COLUMN = 16384;

const isAsciiLetter = (c: number) => (c >= 65 && c <= 90) || (c >= 97 && c <= 122);
const isDecimalDigit = (c: number) => c >= 48 && c <= 57;
/**
 * The value of the decimal digits of `s` from `i` to `end`, or -1 when a character is not a
 * digit or there is no digit. Leading zeros are allowed (`digit-sequence`, 18.17.2.3.1). The
 * value stops at `LAST_ROW + 1`, so a long text never overflows.
 */
function digitValue(s: string, i: number, end: number): number {
  if (i >= end) return -1;
  let n = 0;
  for (let k = i; k < end; k += 1) {
    const c = s.charCodeAt(k);
    if (!isDecimalDigit(c)) return -1;
    n = Math.min(n * 10 + (c - 48), LAST_ROW + 1);
  }
  return n;
}

/**
 * One cell of an A1 reference in `s` from `i` to `end` (18.17.2.3.1): an optional `$`, one to
 * three column letters in any case ("Column letters are not case-sensitive"), an optional `$`,
 * and the row digits, which can have leading zeros (`digit-sequence`). Zero-based
 * `[row, column]` in the grid (18.17.5.1), or undefined. No copy of the text.
 */
function areaCell(s: string, i: number, end: number): readonly [number, number] | undefined {
  if (i < end && s.charCodeAt(i) === 36 /* $ */) i += 1;
  let column = 0;
  let letters = 0;
  while (i < end && isAsciiLetter(s.charCodeAt(i))) {
    letters += 1;
    if (letters > 3) return undefined;
    column = column * 26 + ((s.charCodeAt(i) | 0x20) - 96);
    i += 1;
  }
  if (letters === 0 || column > LAST_COLUMN) return undefined;
  if (i < end && s.charCodeAt(i) === 36 /* $ */) i += 1;
  const row = digitValue(s, i, end);
  return row >= 1 && row <= LAST_ROW ? [row - 1, column - 1] : undefined;
}

/**
 * The zero-based bounds of an `ST_Ref` of one area, or undefined. `ST_Ref` (18.18.62) is an
 * `xsd:string`, so its whitespace is kept and a space makes the value invalid. Each end is an A1
 * cell (`areaCell`), so `a1:d6`, `$A$1:$D$6` and `A001:D006` are the area A1:D6. A whole row or
 * column is not a table area. The read is at most two passes over the characters that the
 * attribute holds, with no split and no copy.
 */
export function tableRange(ref: string | undefined): TableRange | undefined {
  if (ref === undefined) return undefined;
  const colon = ref.indexOf(':');
  if (colon !== -1 && ref.indexOf(':', colon + 1) !== -1) return undefined;
  const from = areaCell(ref, 0, colon === -1 ? ref.length : colon);
  if (!from) return undefined;
  const to = colon === -1 ? from : areaCell(ref, colon + 1, ref.length);
  if (!to) return undefined;
  return [
    Math.min(from[0], to[0]),
    Math.min(from[1], to[1]),
    Math.max(from[0], to[0]),
    Math.max(from[1], to[1]),
  ];
}

/** Whether two ranges share a cell. */
export const rangesMeet = (a: TableRange, b: TableRange): boolean =>
  a[0] <= b[2] && b[0] <= a[2] && a[1] <= b[3] && b[1] <= a[3];

const inside = (inner: TableRange, outer: TableRange): boolean =>
  inner[0] >= outer[0] && inner[1] >= outer[1] && inner[2] <= outer[2] && inner[3] <= outer[3];

// ---------------------------------------------------------------- elements

const TOTALS_FUNCTIONS: ReadonlySet<string> = new Set<TotalsRowFunction>([
  'none',
  'sum',
  'min',
  'max',
  'average',
  'count',
  'countNums',
  'stdDev',
  'var',
  'custom',
]);

/** The choice of `CT_FilterColumn` (18.3.2.7), in the SpreadsheetML namespace. */
const CRITERIA: ReadonlyMap<string, FilterCriterion> = new Map([
  ['filters', 'values'],
  ['top10', 'top10'],
  ['customFilters', 'custom'],
  ['dynamicFilter', 'dynamic'],
  ['colorFilter', 'color'],
  ['iconFilter', 'icon'],
  ['extLst', 'extension'],
]);

function criterionOf(fc: Element): FilterCriterion {
  let found: Element | undefined;
  for (const k of fc.children) {
    if (k.type !== 'element') continue;
    if (found) return 'unknown';
    found = k;
  }
  if (!found) return 'none';
  return found.ns === NS.x ? (CRITERIA.get(found.local) ?? 'unknown') : 'unknown';
}

function sortOf(el: Element | undefined, problems: Problems): SortInfo | undefined {
  if (!el) return undefined;
  return {
    range: tableRange(attr(el, 'ref')),
    conditions: children(el, 'x:sortCondition').length,
    columnSort: flag(el, 'columnSort', false, problems),
    caseSensitive: flag(el, 'caseSensitive', false, problems),
  };
}

/**
 * One `x:autoFilter` (`CT_AutoFilter`, 18.3.1.2), without its buttons. An absent or invalid
 * `@ref` records `bad-filter-ref` and leaves the range and each sheet column undefined: the
 * index never puts a filter on a range that the file does not state.
 */
export function readFilter(el: Element, owner: FilterOwner, problems: Problems): FilterInfo {
  const range = tableRange(attr(el, 'ref'));
  if (!range) problems.add('bad-filter-ref');
  const columns: FilterColumnInfo[] = [];
  const seen = new Set<number>();
  for (const fc of children(el, 'x:filterColumn')) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('filterColumns');
    const colId = readUnsigned(attr(fc, 'colId'));
    if (colId === null || colId === undefined || seen.has(colId)) {
      problems.add('bad-filter-column');
      continue;
    }
    seen.add(colId);
    const col = range && colId <= range[3] - range[1] ? range[1] + colId : undefined;
    if (range && col === undefined) problems.add('bad-filter-column');
    const criterion = criterionOf(fc);
    if (criterion === 'unknown') problems.add('unknown-filter-criterion');
    columns.push({
      colId,
      col,
      criterion,
      showButton: flag(fc, 'showButton', true, problems),
      hiddenButton: flag(fc, 'hiddenButton', false, problems),
    });
  }
  const sort = sortOf(child(el, 'x:sortState'), problems);
  // In `@colId` order, which is unique, so a reader can search a column without a second index.
  columns.sort((x, y) => x.colId - y.colId);
  return {
    owner,
    range,
    columns,
    ...(sort ? { sort } : {}),
    extensions: child(el, 'x:extLst') !== undefined,
  };
}

function formulaOf(el: Element | undefined, problems: Problems): StoredTableFormula | undefined {
  if (!el) return undefined;
  return { text: decodeXstring(textOf(el)), array: flag(el, 'array', false, problems) };
}

function areaValues<T>(
  el: Element,
  names: readonly [string, string, string],
  read: (name: string) => T | undefined
): TableAreaValues<T> {
  const header = read(names[0]);
  const data = read(names[1]);
  const totals = read(names[2]);
  return {
    ...(header !== undefined ? { header } : {}),
    ...(data !== undefined ? { data } : {}),
    ...(totals !== undefined ? { totals } : {}),
  };
}

const TABLE_TYPES: ReadonlyMap<string, TableInfo['tableType']> = new Map([
  ['worksheet', 'worksheet'],
  ['queryTable', 'queryTable'],
  ['xml', 'xml'],
] as const);

// ---------------------------------------------------------------- table names

/** A letter of a script other than Latin ASCII: see `isTableName`. */
const OTHER_LETTER = /^\p{L}$/u;
/** A letter, a combining mark or a decimal digit of a script other than Latin ASCII. */
const OTHER_NAME_CHARACTER = /^[\p{L}\p{M}\p{Nd}]$/u;

/** Whether an upper-case name is `A1-column, A1-row` of the grid (18.17.2.3.1). */
function isA1Reference(upper: string): boolean {
  let i = 0;
  let column = 0;
  while (i < upper.length && i < 4 && isAsciiLetter(upper.charCodeAt(i))) {
    column = column * 26 + (upper.charCodeAt(i) - 64);
    i += 1;
  }
  if (i === 0 || i === 4 || column > LAST_COLUMN) return false;
  const row = digitValue(upper, i, upper.length);
  return row >= 1 && row <= LAST_ROW;
}

/**
 * Whether an upper-case name is an `R1C1-reference` of the grid (18.17.2.3.2): an optional row
 * part `R` or `Rn`, then an optional column part `C` or `Cn`, with at least one part. `R` alone
 * and `C` alone name the current row and column. A number is 1 to the last row or column.
 */
function isR1C1Reference(upper: string): boolean {
  let i = 0;
  /** Read an optional part; false when its number is outside the grid. */
  const part = (letter: number, last: number): boolean => {
    if (upper.charCodeAt(i) !== letter) return true;
    i += 1;
    let j = i;
    while (j < upper.length && isDecimalDigit(upper.charCodeAt(j))) j += 1;
    const n = digitValue(upper, i, j);
    i = j;
    return n === -1 || (n >= 1 && n <= last);
  };
  if (!part(82 /* R */, LAST_ROW) || !part(67 /* C */, LAST_COLUMN)) return false;
  return i > 0 && i === upper.length;
}

/** The text with the ASCII letters a to z in upper case and each other character kept. */
function asciiUpper(s: string): string {
  let out = '';
  for (let k = 0; k < s.length; k += 1) {
    const c = s.charCodeAt(k);
    out += c >= 97 && c <= 122 ? String.fromCharCode(c - 32) : s[k];
  }
  return out;
}

/**
 * Whether a table `@displayName` or `@name` holds the restrictions of a defined name (18.5.1.2,
 * `CT_Table`, both `ST_Xstring`). The text is the decoded `ST_Xstring` (22.9.2.19), so
 * `Items_x0020_A` is the name `Items A` and has a space. The rules (18.17.2.5, `name`):
 *
 * - The first character is a letter, `_` or `\`. Each other character is a letter, a decimal
 *   digit, `_` or `.`. A table name has no workbook prefix, so `!` is not allowed.
 * - The name is not `TRUE` or `FALSE`. Names are not case-sensitive, so `true` is refused too.
 * - The name is not a cell reference of the grid (18.17.2.5, 18.17.5.1, 18.2.5): `A1`, `xfd1048576`,
 *   `X0001`, `R1C1` and `R` are refused. `XFE1`, `A0` and `LOGO1000` are names.
 *
 * The `letter` production of 18.17.2.3.1 lists the Latin letters a to z only. The formula
 * tokenizer of the store (`formula/tokenizer.ts`) also reads each code unit above U+007F as a
 * name character, so a formula can name a table such as `Données`. This check accepts a letter of
 * any script (`\p{L}`), and after the first character a combining mark or a decimal digit of any
 * script, and nothing else above U+007F. A no-break space, a symbol, punctuation and an unpaired
 * surrogate are refused. So each name that this check accepts is a name of the tokenizer too.
 *
 * The check does not test the `user-defined-function-name` form of 18.17.2.5. As a production it
 * matches each name of letters, digits and full stops, such as `Table2` in the example of
 * 12.3.21. So it can only mean a function that the workbook defines, which a table part does not
 * list. The 255 characters of the guidance of 18.17.2.5 are a minimum to support, not a limit.
 *
 * The work is three passes over the characters of the name, which the part holds.
 */
export function isTableName(name: string): boolean {
  if (name.length === 0) return false;
  let first = true;
  for (const ch of name) {
    const c = ch.charCodeAt(0);
    const ok =
      c < 128
        ? isAsciiLetter(c) ||
          c === 95 /* _ */ ||
          (first ? c === 92 /* \ */ : isDecimalDigit(c) || c === 46) /* . */
        : (first ? OTHER_LETTER : OTHER_NAME_CHARACTER).test(ch);
    if (!ok) return false;
    first = false;
  }
  const upper = asciiUpper(name);
  if (upper === 'TRUE' || upper === 'FALSE') return false;
  return !isA1Reference(upper) && !isR1C1Reference(upper);
}

const DXF_NAMES = ['headerRowDxfId', 'dataDxfId', 'totalsRowDxfId'] as const;
const BORDER_NAMES = ['headerRowBorderDxfId', 'tableBorderDxfId', 'totalsRowBorderDxfId'] as const;
const STYLE_NAMES = ['headerRowCellStyle', 'dataCellStyle', 'totalsRowCellStyle'] as const;

const sumLength = (values: readonly (string | undefined)[]): number => {
  let n = 0;
  for (const v of values) n += v?.length ?? 0;
  return n;
};

/** Read the `x:table` root of one part. */
function readDefinition(root: Element, partName: string): TableDefinition {
  const problems: Problems = new Set();
  const rawNames = [attr(root, 'name'), attr(root, 'displayName')].filter(
    (n): n is string => n !== undefined
  );
  const done = (table?: TableInfo, maxDxf = -1, charge = 64): TableDefinition => ({
    ...(table ? { table } : {}),
    problems: [...problems],
    maxDxf,
    rawNames,
    charge: charge + sumLength(rawNames),
  });
  const range = tableRange(attr(root, 'ref'));
  const displayName = xstring(root, 'displayName');
  if (!range || displayName === undefined || displayName.length === 0) {
    problems.add('bad-table');
    return done();
  }
  const id = num(root, 'id', problems);
  if (id === undefined || id === 0) problems.add('bad-id');
  // The restrictions of a defined name (18.5.1.2, 18.17.2.5): see `isTableName`. A bad name keeps
  // the table, so no data is lost; the problem tells an editor not to trust the name.
  if (!isTableName(displayName)) problems.add('bad-display-name');
  const headerRowCount = num(root, 'headerRowCount', problems) ?? 1;
  const totalsRowCount = num(root, 'totalsRowCount', problems) ?? 0;
  const [top, left, bottom, right] = range;
  if (headerRowCount + totalsRowCount > bottom - top + 1) problems.add('bad-row-counts');
  const headerRows =
    headerRowCount > 0 ? ([top, Math.min(top + headerRowCount - 1, bottom)] as const) : undefined;
  const totalsRows =
    totalsRowCount > 0
      ? ([Math.max(bottom - totalsRowCount + 1, top), bottom] as const)
      : undefined;
  const firstData = headerRows ? headerRows[1] + 1 : top;
  const lastData = totalsRows ? totalsRows[0] - 1 : bottom;
  const dataRows = firstData <= lastData ? ([firstData, lastData] as const) : undefined;

  let maxDxf = -1;
  const dxfOf = (el: Element) => (name: string) => {
    const v = num(el, name, problems);
    if (v !== undefined && v > maxDxf) maxDxf = v;
    return v;
  };
  const styleOf = (el: Element) => (name: string) => xstring(el, name);

  let charge = 256;
  const columns: TableColumnInfo[] = [];
  const ids = new Set<number>();
  const names = new Set<string>();
  const width = right - left + 1;
  const columnEls = children(child(root, 'x:tableColumns'), 'x:tableColumn');
  if (columnEls.length !== width) problems.add('column-count');
  for (let i = 0; i < columnEls.length && i < width; i += 1) {
    const el = columnEls[i]!;
    const colId = num(el, 'id', problems);
    if (colId === undefined) problems.add('bad-id');
    else {
      if (ids.has(colId)) problems.add('duplicate-column-id');
      ids.add(colId);
    }
    // `@name` is required (`CT_TableColumn`, 18.5.1.3).
    const rawName = xstring(el, 'name');
    if (rawName === undefined) problems.add('bad-column-name');
    const name = rawName ?? '';
    // A column name is unique in its table (18.5.1.3). The index compares exact text.
    if (names.has(name)) problems.add('duplicate-column-name');
    names.add(name);
    const rawFunction = attr(el, 'totalsRowFunction');
    if (rawFunction !== undefined && !TOTALS_FUNCTIONS.has(rawFunction))
      problems.add('bad-attribute');
    const totalsRowFunction = (
      rawFunction !== undefined && TOTALS_FUNCTIONS.has(rawFunction) ? rawFunction : 'none'
    ) as TotalsRowFunction;
    const calculatedFormula = formulaOf(child(el, 'x:calculatedColumnFormula'), problems);
    const totalsRowFormula = formulaOf(child(el, 'x:totalsRowFormula'), problems);
    const totalsRowLabel = xstring(el, 'totalsRowLabel');
    const cellStyle = areaValues(el, STYLE_NAMES, styleOf(el));
    charge +=
      64 +
      sumLength([
        name,
        totalsRowLabel,
        calculatedFormula?.text,
        totalsRowFormula?.text,
        cellStyle.header,
        cellStyle.data,
        cellStyle.totals,
      ]);
    columns.push({
      id: colId,
      name,
      col: left + i,
      ...(calculatedFormula ? { calculatedFormula } : {}),
      totalsRowFunction,
      ...(totalsRowFormula ? { totalsRowFormula } : {}),
      ...(totalsRowLabel !== undefined ? { totalsRowLabel } : {}),
      dxf: areaValues(el, DXF_NAMES, dxfOf(el)),
      cellStyle,
      appliedCellStyle: {},
      extensions: child(el, 'x:extLst') !== undefined,
    });
  }

  const filterEl = child(root, 'x:autoFilter');
  let filter = filterEl ? readFilter(filterEl, { kind: 'table', partName }, problems) : undefined;
  if (filter?.range) {
    const r = filter.range;
    if (!inside(r, range)) problems.add('filter-outside-table');
    else if (!headerRows || r[0] !== headerRows[0]) problems.add('filter-not-on-header');
    else filter = { ...filter, buttons: { row: r[0], left: r[1], right: r[3] } };
  }
  charge += 32 * (filter?.columns.length ?? 0);
  const sort = sortOf(child(root, 'x:sortState'), problems);
  const info = child(root, 'x:tableStyleInfo');
  const styleName = info ? xstring(info, 'name') : undefined;
  const border = areaValues(root, BORDER_NAMES, dxfOf(root));
  const name = xstring(root, 'name');
  // `@name` has the length and character restrictions of `@displayName` (18.5.1.2).
  if (name !== undefined && !isTableName(name)) problems.add('bad-programmatic-name');
  const comment = xstring(root, 'comment');
  const cellStyle = areaValues(root, STYLE_NAMES, styleOf(root));
  // `ST_TableType` (18.18.78): any other value records `bad-attribute` and takes the default.
  const rawType = attr(root, 'tableType');
  const tableType = rawType === undefined ? 'worksheet' : TABLE_TYPES.get(rawType);
  if (tableType === undefined) problems.add('bad-attribute');
  charge += sumLength([
    partName,
    displayName,
    name,
    comment,
    styleName,
    cellStyle.header,
    cellStyle.data,
    cellStyle.totals,
  ]);
  const table: TableInfo = {
    partName,
    relId: '',
    id: id === 0 ? undefined : id,
    ...(name !== undefined ? { name } : {}),
    displayName,
    ...(comment !== undefined ? { comment } : {}),
    tableType: tableType ?? 'worksheet',
    range,
    headerRowCount,
    totalsRowCount,
    totalsRowShown: flag(root, 'totalsRowShown', true, problems),
    insertRow: flag(root, 'insertRow', false, problems),
    ...(headerRows ? { headerRows } : {}),
    ...(dataRows ? { dataRows } : {}),
    ...(totalsRows ? { totalsRows } : {}),
    columns,
    ...(filter ? { filter } : {}),
    ...(sort ? { sort } : {}),
    ...(info
      ? {
          style: {
            ...(styleName !== undefined ? { name: styleName } : {}),
            showFirstColumn: flag(info, 'showFirstColumn', false, problems),
            showLastColumn: flag(info, 'showLastColumn', false, problems),
            showRowStripes: flag(info, 'showRowStripes', false, problems),
            showColumnStripes: flag(info, 'showColumnStripes', false, problems),
            source: styleName === undefined ? 'none' : 'implied',
            rowBands: [1, 1],
            columnBands: [1, 1],
          },
        }
      : {}),
    dxf: {
      ...areaValues(root, DXF_NAMES, dxfOf(root)),
      ...(border.header !== undefined ? { headerBorder: border.header } : {}),
      ...(border.data !== undefined ? { tableBorder: border.data } : {}),
      ...(border.totals !== undefined ? { totalsBorder: border.totals } : {}),
    },
    cellStyle,
    appliedCellStyle: {},
    extensions: child(root, 'x:extLst') !== undefined,
    overlaps: false,
  };
  return done(table, maxDxf, charge);
}

// ---------------------------------------------------------------- bounded cache

const cache = new BoundedWeakCache<object, TableDefinition>(
  MAX_CACHED_TABLE_DEFINITIONS,
  MAX_CACHED_TABLE_CHARGE,
  {
    evicted() {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('definitionEvictions');
    },
    notKept() {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('definitionsNotKept');
    },
  }
);

const UNREADABLE: TableDefinition = Object.freeze({
  problems: Object.freeze(['unreadable-part'] as TableProblemCode[]),
  maxDxf: -1,
  rawNames: Object.freeze([] as string[]),
  charge: 0,
});

/**
 * The `@name` and `@displayName` of each table part read, as the file wrote them, kept weakly
 * with the part object and apart from the bounded definition cache. The formula scope reads every
 * table of the workbook for each package revision. An eviction of a definition therefore never
 * makes it decode an unchanged part again. A changed part is a new object, so its names are read
 * again. The names are text of the part, so they never hold more than the part bytes.
 */
const names = new WeakMap<object, readonly string[]>();

/** The names of a table part for the formula scope, read once for each part object. */
export function tablePartNames(part: PackagePart): readonly string[] {
  return names.get(part) ?? tableDefinition(part).rawNames;
}

/**
 * Where a table part puts its table: the range, the zero-based row of its header row (the last
 * row of `@headerRowCount` rows, the one that shows the column names, `CT_TableColumn`, 18.5.1.3),
 * and its `@displayName`. Kept weakly with the part object as the names are, so the table guard of
 * the store (`table-edit/header-guard.ts`) finds the header rows of a sheet after an edit without
 * a definition read, also past the capacity of the cache. Each place is a few numbers and the
 * display name, so it never holds more than the part bytes.
 */
export interface TablePlace {
  readonly displayName: string;
  readonly range: TableRange;
  readonly headerRow: number | undefined;
  /** `@id` (unique among the tables of the workbook), when valid. */
  readonly id: number | undefined;
  /**
   * Why the columns of the table can depend on the consumer: Markup Compatibility content among
   * the children of `x:table` or `x:tableColumns` (`listAmbiguity`). The index reads only the
   * plain `x:tableColumn` children, so a guard cannot compare such a header row.
   */
  readonly ambiguous: string | undefined;
}

const places = new WeakMap<object, TablePlace | null>();

function placeOf(d: TableDefinition, root: Element | undefined): TablePlace | null {
  if (!d.table || !root) return null;
  const columns = child(root, 'x:tableColumns');
  return Object.freeze({
    displayName: d.table.displayName,
    range: d.table.range,
    headerRow: d.table.headerRows?.[1],
    id: d.table.id,
    ambiguous: listAmbiguity(root) ?? (columns ? listAmbiguity(columns) : undefined),
  });
}

/** The place of the table of a table part, read once for each part object; null: no table. */
export function tablePartPlace(part: PackagePart): TablePlace | null {
  const hit = places.get(part);
  if (hit !== undefined) return hit;
  tableDefinition(part);
  return places.get(part) ?? null;
}

/**
 * The definition of a table part. A part that does not parse, passes a limit of the XML reader,
 * or has a root other than `x:table` in the SpreadsheetML namespace is `unreadable-part`.
 *
 * The key is the part object, not its bytes, because the definition holds the part name. Two
 * parts can share one byte array: a rename that keeps the bytes, or two names for one content.
 * A key of bytes then gives the second part the name of the first. A package revision keeps the
 * part objects that it does not change, so a warm read still finds its definition.
 */
export function tableDefinition(part: PackagePart): TableDefinition {
  const key = part;
  const hit = cache.get(key);
  if (hit) return hit;
  let root: Element | undefined;
  if (part.kind === 'xml') root = part.xml.root;
  else {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('definitionParses');
    const read = parseXmlPart(part.partName, decodeXml(part.bytes), {
      maxBytes: XML_HARD_MAX_BYTES,
    });
    root = read.ok ? read.part.root : undefined;
  }
  const definition =
    root && root.ns === NS.x && root.local === 'table'
      ? readDefinition(root, part.partName)
      : UNREADABLE;
  cache.set(key, definition, definition.charge);
  names.set(key, definition.rawNames);
  places.set(key, placeOf(definition, root));
  return definition;
}

/** @internal The kept definitions and their charge, and a reset, for tests. Not on any entry. */
export function tableDefinitionCacheTestHooks(): {
  stats(): { readonly entries: number; readonly charge: number };
  clear(): void;
} {
  return { stats: () => cache.stats(), clear: () => cache.clear() };
}
