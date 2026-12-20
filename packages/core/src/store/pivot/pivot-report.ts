// What one report part (`x:pivotTableDefinition`, `CT_pivotTableDefinition`, ECMA-376 Part 1,
// 18.10.1.73) says by itself, for the report preview (change `workbook-pivot-tables`, task 1.3).
// The result depends only on the part, so it is kept for each part object in a bounded cache, and
// it is frozen: an unchanged part gives the same object in every revision.
//
// - `x:location` (`CT_Location`, 18.10.1.49): exactly one, with `@ref` (`ST_Ref`) and the
//   `xsd:unsignedInt` offsets and page counts.
// - `x:field/@x` (`CT_Field`, 18.10.1.29) and `x:pageField/@fld` (`CT_PageField`, 18.10.1.62)
//   are `xsd:int`. `x:dataField/@fld` (`CT_DataField`, 18.10.1.22) is an `xsd:unsignedInt`.
// - `@name` and `x:dataField/@name` are `ST_Xstring` (22.9.2.19), decoded.
// - `x:pivotTableStyleInfo/@name` (`CT_PivotTableStyle`, 18.10.1.74) is an `xsd:string`.
// - A field index names an `x:pivotField` (18.10.1.69) by its position in `x:pivotFields`
//   (18.10.1.70). That list and `x:rowFields` (18.10.1.81), `x:colFields` (18.10.1.14),
//   `x:pageFields` (18.10.1.63), and `x:dataFields` (18.10.1.23) hold only their items. A list
//   that holds another element, such as a markup compatibility wrapper, or a repeated list, has
//   no certain positions: the report gets `ambiguous-order` and no fields.

import type { Element } from '../package/tree.ts';
import { attr, child, children, elements } from '../package/query.ts';
import type { PackagePart, XlsxPackage } from '../package/package.ts';
import type { PivotUnreadContent } from './pivot-cache.ts';
import {
  hasPivotType,
  isSml,
  orderedItems,
  readPivotPart,
  storedBytes,
  type PivotPartFailure,
} from './pivot-parts.ts';
import { a1Box, xmlTrim, xsInt, xstringAttr, xsUnsignedInt } from './pivot-lexical.ts';
import { BoundedWeakCache } from './pivot-memo.ts';
import { countPivotWork } from './pivot-work.ts';
import type { PivotLocation, PivotReportFields, PivotReportProblem } from './pivot-preview.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`pivot-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** What the report part says, before its relationships, cache, and output are checked. */
export interface ParsedReport {
  readonly name: string;
  readonly cacheId?: number;
  readonly location?: PivotLocation;
  readonly fields: PivotReportFields;
  readonly style?: string;
  readonly unread: readonly PivotUnreadContent[];
  /** The problems that the part alone shows. */
  readonly problems: readonly PivotReportProblem[];
}

const UNREAD_REPORT: Readonly<Record<string, PivotUnreadContent>> = Object.freeze(
  Object.assign(Object.create(null) as Record<string, PivotUnreadContent>, {
    extLst: 'extension',
    filters: 'filters',
    formats: 'formats',
    conditionalFormats: 'formats',
    chartFormats: 'formats',
    pivotHierarchies: 'olap',
    rowHierarchiesUsage: 'olap',
    colHierarchiesUsage: 'olap',
  })
);

function readLocation(root: Element, problems: PivotReportProblem[]): PivotLocation | undefined {
  const all = children(root, 'x:location');
  const el = all.length === 1 ? all[0] : undefined;
  // `ST_Ref` (18.18.62): every A1 spelling of one range (`a1Box`), with XML whitespace at its
  // ends removed.
  const ref = xmlTrim(attr(el, 'ref'));
  const box = a1Box(ref);
  const [firstHeaderRow, firstDataRow, firstDataCol] = [
    'firstHeaderRow',
    'firstDataRow',
    'firstDataCol',
  ].map((name) => xsUnsignedInt(attr(el, name)));
  if (
    !box ||
    ref === undefined ||
    firstHeaderRow === undefined ||
    firstDataRow === undefined ||
    firstDataCol === undefined
  ) {
    problems.push({ code: 'bad-location' });
    return undefined;
  }
  const height = box[2] - box[0] + 1;
  const width = box[3] - box[1] + 1;
  if (firstHeaderRow >= height || firstDataRow >= height || firstDataCol >= width)
    problems.push({ code: 'location-offset' });
  return Object.freeze({
    ref,
    box: Object.freeze(box) as PivotLocation['box'],
    firstHeaderRow,
    firstDataRow,
    firstDataCol,
    rowPageCount: xsUnsignedInt(attr(el, 'rowPageCount')) ?? 0,
    colPageCount: xsUnsignedInt(attr(el, 'colPageCount')) ?? 0,
  });
}

function parseReport(root: Element): ParsedReport {
  const problems: PivotReportProblem[] = [];
  const unread = new Set<PivotUnreadContent>();
  for (const el of elements(root)) {
    const kind = isSml(el) ? UNREAD_REPORT[el.local] : 'foreign';
    if (kind) unread.add(kind);
  }
  const cacheId = xsUnsignedInt(attr(root, 'cacheId'));
  if (cacheId === undefined) problems.push({ code: 'no-cache-id' });
  const location = readLocation(root, problems);
  const lists = {
    pivotFields: orderedItems(root, 'pivotFields', 'pivotField'),
    rows: orderedItems(root, 'rowFields', 'field'),
    cols: orderedItems(root, 'colFields', 'field'),
    pages: orderedItems(root, 'pageFields', 'pageField'),
    values: orderedItems(root, 'dataFields', 'dataField'),
  };
  let fields: PivotReportFields = NO_FIELDS;
  if (Object.values(lists).some((l) => l === undefined)) problems.push({ code: 'ambiguous-order' });
  else {
    const pivotFields = lists.pivotFields!.length;
    const list = (els: Element[], at: 'x' | 'fld') => els.map((el) => xsInt(attr(el, at)));
    const rows = list(lists.rows!, 'x');
    const cols = list(lists.cols!, 'x');
    const pages = list(lists.pages!, 'fld');
    const values = lists.values!.map((el) => {
      const name = xstringAttr(el, 'name');
      return Object.freeze({
        field: xsUnsignedInt(attr(el, 'fld')) ?? -1,
        ...(name === undefined ? {} : { name }),
      });
    });
    // A negative row or column index names no field (`CT_Field/@x` is `xsd:int`); every other
    // index must name an `x:pivotField`.
    const inRange = (n: number | undefined) => n !== undefined && n >= 0 && n < pivotFields;
    const bad =
      [...rows, ...cols].some((n) => n === undefined || (n >= 0 && !inRange(n))) ||
      pages.some((n) => !inRange(n)) ||
      values.some((v) => !inRange(v.field));
    if (bad) problems.push({ code: 'bad-field-index' });
    const placed = [...rows, ...cols, ...pages].filter(
      (n): n is number => n !== undefined && n >= 0
    );
    if (new Set(placed).size !== placed.length) problems.push({ code: 'duplicate-field' });
    const known = (l: (number | undefined)[]) =>
      Object.freeze(l.filter((n): n is number => n !== undefined));
    fields = Object.freeze({
      pivotFields,
      rows: known(rows),
      cols: known(cols),
      pages: known(pages),
      values: Object.freeze(values),
    });
  }
  const style = attr(child(root, 'x:pivotTableStyleInfo'), 'name');
  return Object.freeze({
    name: xstringAttr(root, 'name') ?? '',
    ...(cacheId === undefined ? {} : { cacheId }),
    ...(location ? { location } : {}),
    fields,
    ...(style === undefined ? {} : { style }),
    unread: Object.freeze([...unread].sort()),
    problems: Object.freeze(problems.map((p) => Object.freeze(p))),
  });
}

export type ReportRead = { readonly parsed: ParsedReport } | { readonly failure: PivotPartFailure };

/** The fields of a report whose field lists do not read. */
export const NO_FIELDS: PivotReportFields = Object.freeze({
  pivotFields: 0,
  rows: Object.freeze([]),
  cols: Object.freeze([]),
  pages: Object.freeze([]),
  values: Object.freeze([]),
});

/**
 * The parsed report parts: at most 4,096 entries and 32 MiB of stored part bytes. An evicted part
 * is read again, and counted.
 */
const parsedReports = new BoundedWeakCache<PackagePart, ReportRead>(4_096, 32 * 1024 * 1024, () => {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('cacheEvictions');
});

const WRONG_TYPE: ReportRead = Object.freeze({ failure: 'wrong-type' as const });

/** What the report part `partName` says. Read once for each part object while it is cached. */
export function reportOf(pkg: XlsxPackage, part: PackagePart): ReportRead {
  // The content type is checked before the cache: a revision can keep the part object and give
  // it another content type.
  if (!hasPivotType(pkg, part, 'pivotTableDefinition')) return WRONG_TYPE;
  const hit = parsedReports.get(part);
  if (hit) return hit;
  if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('tablePartsRead');
  const r = readPivotPart(pkg, part.partName, 'pivotTableDefinition');
  const read: ReportRead = r.ok ? { parsed: parseReport(r.root) } : { failure: r.reason };
  parsedReports.set(part, read, storedBytes(pkg, part.partName) ?? 1);
  return read;
}
