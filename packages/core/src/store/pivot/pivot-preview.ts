// The report preview of core (change `workbook-pivot-tables`, tasks 1.3 and 1.4): each pivot
// table of the workbook, its owner sheet, its cache, its output range, and the state of its
// stored output. Core shows the cells that the file stores. It never evaluates a formula,
// refreshes a cache, reads the source cells or the records, or opens a connection. A stored
// output is never reported as current: a stored range alone does not show that a pivot table
// is current (design, "Roles").
//
// ECMA-376 Part 1:
// - The workbook lists each cache in `x:pivotCaches` (`CT_PivotCaches`, 18.2.18) with
//   `x:pivotCache` (`CT_PivotCache`, 18.2.17): `@cacheId` and `@r:id`, an explicit relationship
//   to the cache definition part (12.3.12).
// - A worksheet relates to each of its reports (12.3.11). The report part relates to its cache
//   definition part (12.3.12, an implicit relationship).
// - `x:pivotTableDefinition` (`CT_pivotTableDefinition`, 18.10.1.73): `@name`, `@cacheId`, and
//   `x:location` (`CT_Location`, 18.10.1.49) with `@ref`, `@firstHeaderRow`, `@firstDataRow`,
//   `@firstDataCol`, `@rowPageCount`, and `@colPageCount`.
// - `x:pivotFields` (18.10.1.70) with `x:pivotField` (`CT_PivotField`, 18.10.1.69),
//   `x:rowFields` (`CT_RowFields`, 18.10.1.81) and `x:colFields` (`CT_ColFields`, 18.10.1.14)
//   with `x:field` (`CT_Field`, 18.10.1.29), `x:pageField` (`CT_PageField`, 18.10.1.62),
//   `x:dataField` (`CT_DataField`, 18.10.1.22), and `x:pivotTableStyleInfo`
//   (`CT_PivotTableStyle`, 18.10.1.74).
// - `x:pivotCacheDefinition/@invalid` (18.10.1.67): the cache needs a refresh.
//
// Work: the preview reads each report part and each cache definition part once for each part
// object while it is cached, and visits only the indexed cells of the rows of each location. A
// location that names the whole grid costs the cells that exist, never the cells that it names.
// Every cache is bounded in entries and bytes, with weak keys (`pivot-memo.ts`). The last result
// of each package is kept, so a warm read costs one lookup. The work counters are in
// `pivot-work.ts`.

import type { Element, XmlPart } from '../package/tree.ts';
import { attr, child, children } from '../package/query.ts';
import { relationshipsOf, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import {
  sharedStringItems,
  sheetByName,
  sheetNameKey,
  sheetsByKey,
  workbookIndex,
  type SheetEntry,
  type WorkbookIndex,
} from '../workbook/workbook-index.ts';
import type { RangeBox } from '../store/clear-range.ts';
import { workbookHasFormula } from '../store/calc.ts';
import { MAX_COLS, MAX_ROWS } from '../cell-ref.ts';
import {
  cacheDefinitionOf,
  sheetsByStatedName,
  sourceSheetState,
  type CacheDefinitionRead,
  type PivotCacheDefinition,
  type PivotUnreadContent,
} from './pivot-cache.ts';
import { decodeXstring } from '../workbook/xstring.ts';
import { PIVOT_RELS, storedBytes, type PivotPartFailure } from './pivot-parts.ts';
import { NO_FIELDS, reportOf, type ParsedReport, type ReportRead } from './pivot-report.ts';
import {
  formulaIn,
  rangeChanged,
  sheetIndexProblems,
  storedCellsIn,
  type StoredCells,
  type CellBudget,
  type StringTables,
} from './pivot-cells.ts';
import { xsBoolean, xsUnsignedInt } from './pivot-lexical.ts';
import { BoundedWeakCache } from './pivot-memo.ts';
import { checkedWorksheets, relationshipIndex } from './pivot-rels.ts';
import { countPivotWork } from './pivot-work.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`pivot-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/**
 * The state of the stored output of a report. Core has no state for a current result: only a
 * verified refresh can confirm one, and core never refreshes. Each unknown leaves the output
 * unverified, never current.
 *
 * - `unverified`: the location holds stored cells, and core has no evidence that they are out
 *   of date. Core cannot confirm that they are current either. A save of the document store
 *   writes `@invalid` on each cache whose source an edit of the session can have changed
 *   (`WorkbookDocumentStore.saveCopy`), so a reopened copy of such a workbook is `stale`. A
 *   package saved without the store (`saveXlsx` of an edited package) holds no such evidence, and
 *   a reopened copy of it is `unverified`.
 * - `stale`: the location holds stored cells, and a reason in `stale` says that they can be out
 *   of date.
 * - `missing`: the location holds no stored cell. Core does not infer the output.
 * - `unavailable`: core cannot find the output range or what it holds: the report part or its
 *   location does not read, more than one worksheet relates to the report part, a cell of the
 *   location holds its result only inside markup compatibility content, or the cell budget
 *   ended before the walk found a stored cell.
 */
export type PivotOutputState = 'unverified' | 'stale' | 'missing' | 'unavailable';

/**
 * Why stored output can be out of date:
 *
 * - `cache-invalid`: the cache states `@invalid="1"`.
 * - `source-edited`: an edit of the session changed a source cell, or a sheet that can hold the
 *   source when the preview cannot resolve the source.
 * - `source-formula`: the source can hold a formula whose result can have changed: the workbook
 *   (`x:calcPr`, 18.2.2) or any worksheet (`x:sheetCalcPr`, 18.3.1.79) asks for a full
 *   calculation on load (`fullCalcOnLoad`), or an edit of the session changed a worksheet or the
 *   workbook part. A sheet's request is for the whole workbook, and a source formula can refer
 *   to any sheet, so a request on any sheet counts. Core evaluates no formula, so it cannot tell
 *   whether the result changed.
 * - `output-edited`: an edit of the session changed a stored cell inside the location.
 */
export type PivotStaleReason =
  'cache-invalid' | 'source-edited' | 'source-formula' | 'output-edited';

/**
 * A problem with a report. Each names what the preview could not verify. A report keeps its
 * parts, and a save writes them unchanged.
 *
 * - `unreadable-part`: the report part does not read (`detail` gives the `PivotPartFailure`).
 * - `bad-location`: the part has no `x:location` or more than one, its `@ref` is not one range,
 *   or a required offset is absent or not an `xsd:unsignedInt`.
 * - `location-offset`: an offset points outside the location range.
 * - `no-cache-id`: `@cacheId` is absent or not an unsigned integer.
 * - `no-cache-relationship`: the report part relates to no cache definition part.
 * - `ambiguous-cache`: the report part relates to more than one cache definition part, or the
 *   workbook lists the report's `@cacheId` for more than one part, so the preview uses none of
 *   them. An `@invalid` flag on any of them still marks the report stale.
 * - `missing-cache`: the related cache definition part is not in the package.
 * - `unreadable-cache`: the cache definition part does not read (`detail` gives the failure).
 * - `unlisted-cache`: the workbook lists no cache definition part with the report's `@cacheId`.
 * - `cache-mismatch`: the workbook lists that cache id for another cache definition part.
 * - `field-count`: the report has another number of `x:pivotField` than its cache has fields.
 * - `ambiguous-order`: a field list of the report holds another element than its items, or is
 *   repeated, so no field index is certain. The report has no fields.
 * - `bad-field-index`: a row, column, page, or value field names no `x:pivotField`.
 * - `duplicate-field`: a field is on the row, column, and page axes more than once.
 * - `overlapping-output`: the location overlaps the location of another report on the sheet.
 * - `shared-part`: more than one worksheet relates to the report part, so its owner sheet is not
 *   certain. The report is `unavailable`, and no cell inside its location has a certain owner.
 * - `ambiguous-sheet`: another sheet has the name of the owner sheet (names compare without
 *   case), or the workbook relationship of the owner sheet is not certain: a repeated id, another
 *   relationship type, or a part that two sheets share. A name does not identify the owner, so
 *   the report is `unavailable`, as for `shared-part`.
 * - `unreadable-output`: the owner sheet holds a row out of order, a repeated row, a wrapped
 *   row, or another cell that its index skips, so the stored cells cannot be counted. The report
 *   is `unavailable`; its location keeps the owner of its cells.
 * - `wrapped-output`: a cell of the location holds an `x:v`, `x:is`, or `x:f` only inside an
 *   element of another namespace, such as `mc:AlternateContent`. The selected content depends
 *   on the reading application (ECMA-376 Part 3, 9.2 and 9.3), so core cannot resolve the stored
 *   result, and the report is `unavailable`. Such an element with no result inside, such as an
 *   ignorable note or an empty `mc:Choice`, holds no stored result.
 * - `work-limit`: the cell budget of the preview ended before the walk of the location did, so
 *   `storedCells` counts only the cells that it visited.
 */
export type PivotReportProblemCode =
  | 'unreadable-part'
  | 'bad-location'
  | 'location-offset'
  | 'no-cache-id'
  | 'no-cache-relationship'
  | 'ambiguous-cache'
  | 'missing-cache'
  | 'unreadable-cache'
  | 'unlisted-cache'
  | 'cache-mismatch'
  | 'field-count'
  | 'ambiguous-order'
  | 'bad-field-index'
  | 'duplicate-field'
  | 'overlapping-output'
  | 'shared-part'
  | 'ambiguous-sheet'
  | 'unreadable-output'
  | 'wrapped-output'
  | 'work-limit';

/** One problem of a report. */
export interface PivotReportProblem {
  /** What the preview could not verify. */
  readonly code: PivotReportProblemCode;
  /** For `unreadable-part` and `unreadable-cache`: why the part did not read. */
  readonly detail?: PivotPartFailure;
}

/** `x:location`, with the bounds of its `@ref`. */
export interface PivotLocation {
  /** `@ref`, as written. */
  readonly ref: string;
  /** The 0-based bounds of `@ref`: top, left, bottom, right. */
  readonly box: RangeBox;
  /** `@firstHeaderRow`: the first header row, as an offset from the top row. */
  readonly firstHeaderRow: number;
  /** `@firstDataRow`: the first data row, as an offset from the top row. */
  readonly firstDataRow: number;
  /** `@firstDataCol`: the first data column, as an offset from the left column. */
  readonly firstDataCol: number;
  /** `@rowPageCount` (default 0): the rows of each page of the filter area. */
  readonly rowPageCount: number;
  /** `@colPageCount` (default 0): the columns of each page of the filter area. */
  readonly colPageCount: number;
}

/** The fields of a report, as `x:pivotField` indexes. */
export interface PivotReportFields {
  /** The number of `x:pivotField` elements. */
  readonly pivotFields: number;
  /**
   * `x:rowFields`. `CT_Field/@x` is an `xsd:int`. A negative value names no
   * `x:pivotField`: the preview keeps it and does not resolve it.
   */
  readonly rows: readonly number[];
  /** `x:colFields`, with the same rule as `rows`. */
  readonly cols: readonly number[];
  /** `x:pageFields`: the filter fields. */
  readonly pages: readonly number[];
  /** `x:dataFields`: the value fields, with their captions. A field can repeat. */
  readonly values: readonly { readonly field: number; readonly name?: string }[];
}

/** One pivot table, as the preview reads it. */
export interface PivotTableReport {
  /** The report part. */
  readonly partName: string;
  /** `@name`. An empty string when the part does not read. */
  readonly name: string;
  /** The worksheet that relates to the report part. */
  readonly sheet: string;
  /** `@cacheId`, when it is an unsigned integer. */
  readonly cacheId?: number;
  /** The cache definition part that the report part relates to. */
  readonly cachePart?: string;
  /** `x:location`, when it reads. */
  readonly location?: PivotLocation;
  /** The state of the stored output. Never current: core cannot confirm a result. */
  readonly state: PivotOutputState;
  /** Why the stored output can be out of date. Empty when `state` is `unverified`. */
  readonly stale: readonly PivotStaleReason[];
  /** The stored cells inside the location that hold a value or a formula. */
  readonly storedCells: number;
  /** The row, column, page, and value fields. */
  readonly fields: PivotReportFields;
  /** `x:pivotTableStyleInfo/@name`. */
  readonly style?: string;
  /** The content of the report part that the preview keeps and does not interpret. */
  readonly unread: readonly PivotUnreadContent[];
  /** What the preview could not verify. A problem never hides or clears the stored output. */
  readonly problems: readonly PivotReportProblem[];
}

/** One cache definition part that the workbook lists or a report relates to. */
export interface PivotCacheEntry {
  /** The cache definition part. */
  readonly partName: string;
  /** The `@cacheId` values that the workbook lists for the part, in order. */
  readonly cacheIds: readonly number[];
  /** The number of reports that relate to the part. */
  readonly reports: number;
  /** The definition, when the part reads. */
  readonly definition?: PivotCacheDefinition;
  /** Why the part did not read. */
  readonly failure?: PivotPartFailure;
}

/**
 * A problem of the workbook's cache list: `duplicate-cache-id` when two `x:pivotCache` have one
 * `@cacheId`; `unlisted-part` when an entry does not relate to a cache definition part of the
 * package: its relationship is absent, external, of another type, or names no part, or the id
 * lookup is not certain (`pivot-rels.ts`): a repeated Id, an `Id` that is not an `xsd:ID`, or an
 * `@r:id` that is not exactly an NCName. An entry whose `@cacheId` is not an
 * `xsd:unsignedInt` is `unlisted-part` with no `cacheId`.
 */
export interface PivotWorkbookProblem {
  /** The kind of problem. */
  readonly code: 'duplicate-cache-id' | 'unlisted-part';
  /** The `@cacheId` of the entry, when it reads. */
  readonly cacheId?: number;
}

/** Every pivot table of a workbook, as the report preview reads it. */
export interface PivotTablePreview {
  /** The reports, in sheet order and then in relationship order. */
  readonly tables: readonly PivotTableReport[];
  /** The cache definition parts that the workbook lists or that a report relates to. */
  readonly caches: readonly PivotCacheEntry[];
  /** The problems of the workbook's cache list (`x:pivotCaches`). */
  readonly problems: readonly PivotWorkbookProblem[];
}

/** Options of {@link pivotTablePreview}. */
export interface PivotTablePreviewOptions {
  /**
   * The package as it was opened. With it, a report whose source or output an edit of the
   * session changed is `stale`. Session feedback needs this option: without it, only what the
   * file states marks a report stale, the `@invalid` flag of its cache, or a `fullCalcOnLoad`
   * request of the workbook or of any sheet over a source that can hold a formula.
   * A copy that the document store saved states `@invalid` on each cache whose source an edit of
   * the session can have changed (`WorkbookDocumentStore.saveCopy`), so its reopen is stale with
   * no opened package. A host that recovers a session keeps the other reasons only when it passes
   * the package that the session first opened: the comparison then reads the cell content, not
   * the part identity.
   */
  readonly opened?: XlsxPackage;
}

/**
 * The cell budget of one preview: the most indexed cells that it visits, over every location and
 * every comparison. A location that the budget does not finish gets the problem `work-limit`,
 * and a comparison that it does not finish marks its reports stale.
 */
const PREVIEW_CELL_BUDGET = 2_000_000;

const EMPTY: PivotTablePreview = Object.freeze({
  tables: Object.freeze([]),
  caches: Object.freeze([]),
  problems: Object.freeze([]),
});

const NO_UNREAD: readonly PivotUnreadContent[] = Object.freeze([]);

const NO_CANDIDATES = Object.freeze({ parts: Object.freeze([]), invalid: false });

/** The last preview of each package: its opened package, its budget, and the result. */
interface PreviewSlot {
  /**
   * The opened package of the preview, or undefined for a preview with none. A reference that
   * the collector cleared matches no call: it is not the same as no opened package.
   */
  readonly opened: WeakRef<XlsxPackage> | undefined;
  readonly budget: number;
  readonly result: PivotTablePreview;
}

/**
 * At most 32 packages keep their last preview, and at most 64 MiB of weight. A result holds the
 * definitions, items, and fields that it read, so its weight is the stored bytes of every report
 * and cache part that it names (`previewWeight`): the cache charges what it keeps alive, even when
 * the parsed part caches have evicted those parts. A heavier result is returned and not kept. An
 * evicted preview is built again.
 */
const previews = new BoundedWeakCache<XlsxPackage, PreviewSlot>(32, 64 * 1024 * 1024, () => {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('cacheEvictions');
});

/** The weight of one entry of a result list: a problem, a cache id, a stale reason, a field. */
const ENTRY_WEIGHT = 32;

/**
 * @internal The weight of a result: the stored bytes of the report and cache parts that it names,
 * for the definitions, items, and fields read from them, and `ENTRY_WEIGHT` for each entry of the
 * lists that the result builds itself (reports, caches, problems, cache ids, stale reasons, field
 * indexes, unread kinds), so a result with many problems weighs more.
 */
export function previewWeight(pkg: XlsxPackage, result: PivotTablePreview): number {
  let entries = 1 + result.problems.length;
  let bytes = 0;
  for (const t of result.tables) {
    bytes += storedBytes(pkg, t.partName) ?? 1;
    const f = t.fields;
    entries +=
      1 +
      t.problems.length +
      t.stale.length +
      t.unread.length +
      f.rows.length +
      f.cols.length +
      f.pages.length +
      f.values.length;
  }
  for (const c of result.caches) {
    bytes += storedBytes(pkg, c.partName) ?? 1;
    entries += 1 + c.cacheIds.length;
  }
  return bytes + entries * ENTRY_WEIGHT;
}

/** The preview of every pivot table of `pkg`. Cached for the last opened package of each. */
export function pivotTablePreview(
  pkg: XlsxPackage,
  options: PivotTablePreviewOptions = {}
): PivotTablePreview {
  return previewWithBudget(pkg, options.opened, PREVIEW_CELL_BUDGET);
}

/**
 * @internal {@link pivotTablePreview} with another cell budget, for the work limit tests. Not on
 * any entry.
 */
export function previewWithBudget(
  pkg: XlsxPackage,
  opened: XlsxPackage | undefined,
  budget: number
): PivotTablePreview {
  const slot = previews.get(pkg);
  if (
    slot &&
    slot.budget === budget &&
    (slot.opened === undefined
      ? opened === undefined
      : opened !== undefined && slot.opened.deref() === opened)
  )
    return slot.result;
  const index = workbookIndex(pkg);
  const result = index ? buildPreview(pkg, index, opened, { left: budget }) : EMPTY;
  previews.set(
    pkg,
    { opened: opened ? new WeakRef(opened) : undefined, budget, result },
    previewWeight(pkg, result)
  );
  return result;
}

const inGrid = (n: number, size: number) => Number.isInteger(n) && n >= 0 && n < size;

/**
 * The report that owns the cell at the 0-based `row` and `col` of `sheet`: the one report whose
 * location holds the cell. `ambiguous` when more than one does, or when a report whose owner
 * sheet is not certain (`shared-part`, `ambiguous-sheet`) holds the cell on any sheet, so a caller never acts on an
 * owner that is not certain. Undefined for a coordinate that is not a cell of the grid. The page
 * field area above a location is not owned.
 */
export function pivotOutputOwner(
  preview: PivotTablePreview,
  sheet: string,
  row: number,
  col: number
): PivotTableReport | 'ambiguous' | undefined {
  if (!inGrid(row, MAX_ROWS) || !inGrid(col, MAX_COLS)) return undefined;
  // Sheet names compare without case, as the workbook compares them.
  const key = sheetNameKey(sheet);
  let found: PivotTableReport | undefined;
  for (const t of preview.tables) {
    const b = t.location?.box;
    if (!b || row < b[0] || row > b[2] || col < b[1] || col > b[3]) continue;
    if (t.problems.some((p) => p.code === 'shared-part' || p.code === 'ambiguous-sheet'))
      return 'ambiguous';
    if (sheetNameKey(t.sheet) !== key) continue;
    if (found) return 'ambiguous';
    found = t;
  }
  return found;
}

/** @internal The parts that the workbook's cache list names, by `@cacheId` and by part. */
export interface ListedCaches {
  /** The distinct cache parts that the entries of each `@cacheId` name, in order (none: undefined). */
  readonly byId: ReadonlyMap<number, ReadonlySet<string | undefined>>;
  /** The distinct `@cacheId` values that name each cache part, in order. */
  readonly idsByPart: ReadonlyMap<string, ReadonlySet<number>>;
  readonly problems: PivotWorkbookProblem[];
}

/**
 * @internal The entries of every `x:pivotCaches` of the workbook. The save copy
 * (`pivot-invalidation.ts`) resolves a report's cache with the same rule as the preview.
 */
export function listedCaches(pkg: XlsxPackage, index: WorkbookIndex): ListedCaches {
  const root = xmlPartOf(pkg, index.mainPart)?.root;
  // One index of the workbook relationships, read once: each entry is one lookup. A lookup that
  // two readers could answer differently (`pivot-rels.ts`) lists no cache part.
  const rels = relationshipIndex(pkg, index.mainPart);
  let visits = rels.visited;
  // Ordered sets: each entry costs one lookup, also when many entries repeat an id or a part.
  const byId = new Map<number, Set<string | undefined>>();
  const idsByPart = new Map<string, Set<number>>();
  const problems: PivotWorkbookProblem[] = [];
  // Every entry of every `x:pivotCaches`: a repeated list or a repeated id keeps all candidates,
  // so the answer never depends on the order of the entries.
  const entries = children(root, 'x:pivotCaches').flatMap((list) => children(list, 'x:pivotCache'));
  for (const el of entries) {
    const cacheId = xsUnsignedInt(attr(el, 'cacheId'));
    const relId = attr(el, 'r:id');
    visits += 1;
    const found = relId === undefined ? undefined : rels.lookup(relId);
    const rel = found?.kind === 'found' ? found.rel : undefined;
    const part =
      rel &&
      !rel.external &&
      rel.type === PIVOT_RELS.cache &&
      rel.target &&
      pkg.parts.has(rel.target)
        ? rel.target
        : undefined;
    if (cacheId === undefined) {
      problems.push({ code: 'unlisted-part' });
      continue;
    }
    const candidates = byId.get(cacheId);
    if (candidates) {
      problems.push({ code: 'duplicate-cache-id', cacheId });
      candidates.add(part);
    } else byId.set(cacheId, new Set([part]));
    if (!part) problems.push({ code: 'unlisted-part', cacheId });
    else {
      const ids = idsByPart.get(part);
      if (ids) ids.add(cacheId);
      else idsByPart.set(part, new Set([cacheId]));
    }
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('relationshipVisits', visits);
  return { byId, idsByPart, problems };
}

/** Whether two boxes share a cell. */
const overlaps = (a: RangeBox, b: RangeBox) =>
  a[0] <= b[2] && b[0] <= a[2] && a[1] <= b[3] && b[1] <= a[3];

/** The worksheet entry and part of a sheet name. */
function sheetPart(pkg: XlsxPackage, index: WorkbookIndex, name: string): XmlPart | undefined {
  const entry = sheetByName(index, name);
  return entry?.kind === 'worksheet' ? xmlPartOf(pkg, entry.partName) : undefined;
}

/**
 * @internal The worksheet part of the one sheet that a decoded source name names
 * (`sheetsByStatedName`), or undefined when no sheet or more than one sheet has the name.
 */
export function sourcePart(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  name: string
): XmlPart | undefined {
  const matches = sheetsByStatedName(index, name);
  const entry = matches.length === 1 ? matches[0]! : undefined;
  return entry?.kind === 'worksheet' ? xmlPartOf(pkg, entry.partName) : undefined;
}

/** Whether any worksheet, the workbook or the shared string table changed. */
function anyWorksheetChanged(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  opened: XlsxPackage,
  before: WorkbookIndex | undefined,
  visit: (sheets: number) => void
): boolean {
  if (!before || before.sheets.length !== index.sheets.length) return true;
  if (xmlPartOf(opened, before.mainPart) !== xmlPartOf(pkg, index.mainPart)) return true;
  // A shared string cell can change without a new index (ECMA-376 Part 1, 18.3.1.96).
  if (xmlPartOf(opened, before.sharedStringsPart) !== xmlPartOf(pkg, index.sharedStringsPart))
    return true;
  let visited = 0;
  const found = index.sheets.some((s, i) => {
    visited += 1;
    const o = before.sheets[i]!;
    return o.name !== s.name || xmlPartOf(opened, o.partName) !== xmlPartOf(pkg, s.partName);
  });
  visit(visited);
  return found;
}

/**
 * Whether a `fullCalcOnLoad` flag asks for a full calculation. A stated value that is not an
 * `xsd:boolean` is an unknown, so it counts as a request: an unknown never promises a current
 * result.
 */
const asksFullCalc = (el: Element | undefined) => {
  const raw = attr(el, 'fullCalcOnLoad');
  return raw !== undefined && xsBoolean(raw) !== false;
};

/**
 * Whether the workbook (`x:calcPr`, `CT_CalcPr`, ECMA-376 Part 1, 18.2.2) or any worksheet
 * (`x:sheetCalcPr`, `CT_SheetCalcPr`, 18.3.1.79) asks for a full calculation on load. A sheet's
 * request is to calculate the workbook, so each sheet counts for every source.
 */
function requestsFullCalc(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  visit: (sheets: number) => void
): boolean {
  if (asksFullCalc(child(xmlPartOf(pkg, index.mainPart)?.root, 'x:calcPr'))) return true;
  let visited = 0;
  const found = index.sheets.some((sheet) => {
    visited += 1;
    const part = sheet.kind === 'worksheet' ? xmlPartOf(pkg, sheet.partName) : undefined;
    return asksFullCalc(child(part?.root, 'x:sheetCalcPr'));
  });
  visit(visited);
  return found;
}

/**
 * The facts of the whole workbook that every cache of one preview shares. Each is computed at
 * most once for each preview, so the work grows with the sheets, not with sheets times caches.
 * The sheets that each visits are counted in `sheetPartsChecked`.
 */
interface WorkbookFacts {
  /** The index of the opened package. */
  readonly before: WorkbookIndex | undefined;
  /** Whether an edit of the session changed a worksheet or the workbook part. */
  changed(): boolean;
  /** Whether the workbook or any worksheet asks for a full calculation on load. */
  fullCalc(): boolean;
  /** Whether any sheet can hold a formula (`workbookHasFormula`, cached for each part). */
  hasFormula(): boolean;
  /** The shared string items of the opened package and of `pkg`, for the comparisons. */
  strings(): StringTables;
}

function workbookFacts(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  opened: XlsxPackage | undefined
): WorkbookFacts {
  const visit = (sheets: number) => {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('sheetPartsChecked', sheets);
  };
  const before = opened ? workbookIndex(opened) : undefined;
  let changed: boolean | undefined;
  let fullCalc: boolean | undefined;
  let hasFormula: boolean | undefined;
  let strings: StringTables | undefined;
  return {
    before,
    strings: () =>
      (strings ??= {
        before: opened && before ? sharedStringItems(opened, before) : [],
        after: sharedStringItems(pkg, index),
      }),
    changed: () =>
      (changed ??= opened ? anyWorksheetChanged(pkg, index, opened, before, visit) : false),
    fullCalc: () => (fullCalc ??= requestsFullCalc(pkg, index, visit)),
    hasFormula() {
      if (hasFormula === undefined) {
        visit(index.sheets.length);
        hasFormula = workbookHasFormula(pkg);
      }
      return hasFormula;
    },
  };
}

/**
 * The stale reasons of one cache's source, the same for every report that shares it. With no
 * certain cache, any worksheet can be the source.
 */
function sourceReasons(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  facts: WorkbookFacts,
  opened: XlsxPackage | undefined,
  cache: PivotCacheDefinition | undefined,
  budget: CellBudget
): readonly PivotStaleReason[] {
  const source = cache?.source;
  if (source?.availability === 'external') return [];
  const resolved = source?.availability === 'workbook' && source.sheet && source.box;
  if (!resolved) {
    if (facts.changed()) return ['source-edited'];
    return facts.fullCalc() && facts.hasFormula() ? ['source-formula'] : [];
  }
  // `source.sheet` is decoded (`ST_Xstring`): it resolves through the decoded names of each
  // revision, never through the names as the file writes them.
  const now = sourcePart(pkg, index, source.sheet!);
  const was = opened && facts.before ? sourcePart(opened, facts.before, source.sheet!) : undefined;
  // A source sheet whose index has problems hides cells: the source is not certain.
  if ((now && sheetIndexProblems(now)) || (was && sheetIndexProblems(was))) {
    if (facts.changed()) return ['source-edited'];
    return facts.fullCalc() && facts.hasFormula() ? ['source-formula'] : [];
  }
  const out: PivotStaleReason[] = [];
  if (opened) {
    if (!was || !now ? was !== now : rangeChanged(was, now, source.box!, budget, facts.strings()))
      out.push('source-edited');
  }
  // A source formula can depend on any cell of the workbook. Core evaluates none, so an edit
  // anywhere, or a stored request for a full calculation, leaves its result unknown.
  if (
    now &&
    !out.includes('source-edited') &&
    (facts.changed() || facts.fullCalc()) &&
    formulaIn(now, source.box!, budget)
  )
    out.push('source-formula');
  return out;
}

/** The stored output of a location that the preview does not walk. */
const NO_STORED: StoredCells = Object.freeze({ count: 0, wrapped: 0, complete: true });

/** The key of the source reasons of a report whose cache is not certain. No part has it. */
const UNBOUND = '';

type CacheSlot = { readonly read: CacheDefinitionRead; reports: number };

function buildPreview(
  pkg: XlsxPackage,
  index: WorkbookIndex,
  opened: XlsxPackage | undefined,
  budget: CellBudget
): PivotTablePreview {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('previews');
  const listed = listedCaches(pkg, index);
  const facts = workbookFacts(pkg, index, opened);
  const sheetState = sourceSheetState(pkg, index);
  const checked = checkedWorksheets(pkg, index);
  const caches = new Map<string, CacheSlot>();
  const cacheOf = (partName: string): CacheSlot => {
    let slot = caches.get(partName);
    if (!slot)
      caches.set(
        partName,
        (slot = { read: cacheDefinitionOf(pkg, partName, sheetState), reports: 0 })
      );
    return slot;
  };
  /** Whether the cache part states `@invalid`, also when the rest of the part is refused. */
  const invalidOf = (partName: string | undefined) => {
    const read = partName === undefined ? undefined : caches.get(partName)?.read;
    return read !== undefined && (read.ok ? read.definition.invalid : read.invalid === true);
  };
  /**
   * The candidates of each `@cacheId`, summarized once for every report that names the id: the
   * distinct parts that the workbook lists for it, and whether any of them states `@invalid`.
   */
  const summaries = new Map<number, { parts: readonly (string | undefined)[]; invalid: boolean }>();
  const candidatesOf = (cacheId: number | undefined) => {
    if (cacheId === undefined) return NO_CANDIDATES;
    let summary = summaries.get(cacheId);
    if (!summary) {
      const parts = [...(listed.byId.get(cacheId) ?? [])];
      if (typeof __XLSX_SHIPPING__ === 'undefined')
        countPivotWork('candidateEntries', parts.length);
      summary = { parts, invalid: parts.some((part) => invalidOf(part)) };
      summaries.set(cacheId, summary);
    }
    return summary;
  };
  for (const part of listed.idsByPart.keys()) cacheOf(part);
  // The sheets of each worksheet part, in tab order: the relationships of a part are read once,
  // however many sheets name it. A part that more than one sheet names has no certain owner, so
  // each report that it relates to is shared (and `checkedWorksheets` leaves its sheets out).
  const sheetsOfPart = new Map<string, SheetEntry[]>();
  for (const sheet of index.sheets) {
    if (sheet.kind !== 'worksheet' || !sheet.partName) continue;
    const list = sheetsOfPart.get(sheet.partName);
    if (list) list.push(sheet);
    else sheetsOfPart.set(sheet.partName, [sheet]);
  }
  const owners = new Map<string, SheetEntry>();
  const shared = new Set<string>();
  const order: [SheetEntry, string][] = [];
  for (const [sheetPartName, sheets] of sheetsOfPart) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('ownerPartsRead');
    const sheet = sheets[0]!;
    for (const rel of relationshipsOf(pkg, sheetPartName)) {
      if (rel.type !== PIVOT_RELS.table || rel.external || !rel.target) continue;
      if (sheets.length > 1) shared.add(rel.target);
      if (owners.has(rel.target)) {
        shared.add(rel.target);
        continue;
      }
      owners.set(rel.target, sheet);
      order.push([sheet, rel.target]);
    }
  }
  const tables: PivotTableReport[] = [];
  const sourceMemo = new Map<string, readonly PivotStaleReason[]>();
  for (const [sheet, partName] of order) {
    const part = pkg.parts.get(partName);
    const read: ReportRead = part ? reportOf(pkg, part) : { failure: 'missing' };
    const report: ParsedReport =
      'parsed' in read
        ? read.parsed
        : {
            name: '',
            fields: NO_FIELDS,
            unread: NO_UNREAD,
            problems: [{ code: 'unreadable-part', detail: read.failure }],
          };
    const problems = [...report.problems];
    const isShared = shared.has(partName);
    if (isShared) problems.push({ code: 'shared-part' });
    // Sheet names compare without case: another sheet with the name, or a workbook relationship
    // that does not name this part as a worksheet, makes the owner not certain.
    // Check both the stored spelling and the decoded x:sheet/@name (CT_Sheet,
    // ECMA-376 Part 1, 18.2.19 and ST_Xstring, 22.9.2.19) before assigning an owner.
    const sameName =
      !checked.has(sheet) ||
      sheetsByKey(index, sheet.name).length > 1 ||
      sheetsByStatedName(index, decodeXstring(sheet.name)).length > 1;
    if (sameName) problems.push({ code: 'ambiguous-sheet' });
    // The implicit relationship to the cache (12.3.11): exactly one is certain. Every related part
    // that the package holds is read, so its `@invalid` counts when the relationship does not.
    const cacheRels = relationshipsOf(pkg, partName).filter(
      (r) => r.type === PIVOT_RELS.cache && !r.external && r.target
    );
    if (cacheRels.length === 0) problems.push({ code: 'no-cache-relationship' });
    if (cacheRels.length > 1) problems.push({ code: 'ambiguous-cache' });
    const cachePart = cacheRels.length === 1 ? cacheRels[0]!.target : undefined;
    const related = [...new Set(cacheRels.map((r) => r.target!))].filter((t) => pkg.parts.has(t));
    if (cacheRels.length > 1) for (const target of related) cacheOf(target).reports += 1;
    let cache: PivotCacheDefinition | undefined;
    if (cachePart) {
      const slot = pkg.parts.has(cachePart) ? cacheOf(cachePart) : undefined;
      if (!slot) problems.push({ code: 'missing-cache' });
      else {
        slot.reports += 1;
        if (slot.read.ok) cache = slot.read.definition;
        else problems.push({ code: 'unreadable-cache', detail: slot.read.reason });
      }
    }
    // Every part that the workbook lists for the report's `@cacheId`.
    const summary = candidatesOf(report.cacheId);
    const candidates = summary.parts;
    let listedPart: string | undefined;
    if (report.cacheId !== undefined) {
      if (candidates.length === 0) problems.push({ code: 'unlisted-cache' });
      else if (candidates.length > 1) {
        if (!problems.some((p) => p.code === 'ambiguous-cache'))
          problems.push({ code: 'ambiguous-cache' });
      } else if ((listedPart = candidates[0]) === undefined)
        problems.push({ code: 'unlisted-cache' });
      else if (cachePart && listedPart !== cachePart) problems.push({ code: 'cache-mismatch' });
    }
    // The cache of a report is certain only when its relationship and the workbook's one entry
    // for its `@cacheId` name the same part (12.3.11, 18.2.17). Otherwise any can be the cache.
    const bound = cachePart !== undefined && listedPart === cachePart;
    const ordered = !report.problems.some((p) => p.code === 'ambiguous-order');
    if (cache && 'parsed' in read && ordered && cache.fields.length !== report.fields.pivotFields)
      problems.push({ code: 'field-count' });
    const sheetXml = xmlPartOf(pkg, sheet.partName);
    // A report whose owner sheet is not certain has no output range that core can read.
    const box = isShared || sameName ? undefined : report.location?.box;
    // A sheet whose index has problems (a row out of order, a wrapped row) hides cells: the
    // stored output cannot be counted, so the report is unavailable. Its location keeps its owner.
    const unreadable = !!(sheetXml && box && sheetIndexProblems(sheetXml));
    if (unreadable) problems.push({ code: 'unreadable-output' });
    const stored =
      sheetXml && box && !unreadable ? storedCellsIn(sheetXml, box, budget) : NO_STORED;
    if (!stored.complete) problems.push({ code: 'work-limit' });
    const wrapped = stored.wrapped > 0;
    if (wrapped) problems.push({ code: 'wrapped-output' });
    const stale: PivotStaleReason[] = [];
    // Any candidate cache that states `@invalid` marks the report stale, also one that is refused:
    // each related part, and each part that the workbook lists for the `@cacheId`.
    if (summary.invalid || related.some((target) => invalidOf(target))) stale.push('cache-invalid');
    if (box) {
      const memo = bound ? cachePart : UNBOUND;
      let reasons = sourceMemo.get(memo);
      if (!reasons)
        sourceMemo.set(
          memo,
          (reasons = sourceReasons(pkg, index, facts, opened, bound ? cache : undefined, budget))
        );
      for (const reason of reasons) stale.push(reason);
      if (opened) {
        const was = facts.before ? sheetPart(opened, facts.before, sheet.name) : undefined;
        if (!was || !sheetXml || rangeChanged(was, sheetXml, box, budget, facts.strings()))
          stale.push('output-edited');
      }
    }
    const state: PivotOutputState =
      !box || unreadable || wrapped || (!stored.complete && stored.count === 0)
        ? 'unavailable'
        : stored.count === 0
          ? 'missing'
          : stale.length > 0
            ? 'stale'
            : 'unverified';
    tables.push({
      partName,
      name: report.name,
      sheet: sheet.name,
      ...(report.cacheId === undefined ? {} : { cacheId: report.cacheId }),
      ...(cachePart ? { cachePart } : {}),
      ...(report.location ? { location: report.location } : {}),
      state,
      stale,
      storedCells: stored.count,
      fields: report.fields,
      ...(report.style === undefined ? {} : { style: report.style }),
      unread: report.unread,
      problems,
    });
  }
  markOverlaps(tables);
  // Every object of the result is frozen, so a caller cannot change what the next read of the
  // cached preview gets. The definitions, locations, and fields are frozen where they are built.
  for (const t of tables) {
    for (const p of t.problems) Object.freeze(p);
    Object.freeze(t.problems);
    Object.freeze(t.unread);
    Object.freeze(t.stale);
    Object.freeze(t);
  }
  const cacheList: PivotCacheEntry[] = [...caches].map(([partName, slot]) =>
    Object.freeze({
      partName,
      cacheIds: Object.freeze([...(listed.idsByPart.get(partName) ?? [])]),
      reports: slot.reports,
      ...(slot.read.ok ? { definition: slot.read.definition } : { failure: slot.read.reason }),
    })
  );
  return Object.freeze({
    tables: Object.freeze(tables),
    caches: Object.freeze(cacheList),
    problems: Object.freeze(listed.problems.map((p) => Object.freeze(p))),
  });
}

/**
 * The most pairs of locations that one preview compares for overlap. Past it, every report of a
 * sheet whose pairs were not all compared gets `overlapping-output`: an unchecked owner is not
 * certain.
 */
const MAX_OVERLAP_PAIRS = 100_000;

/**
 * Compares the locations of `list`, sorted by top row, and adds each report that overlaps
 * another to `marked`. A pair is compared only while their rows can meet. Returns the pairs
 * compared, or undefined when the next pair would pass `left`.
 */
function sweepSheet(
  list: PivotTableReport[],
  marked: Set<PivotTableReport>,
  left: number
): number | undefined {
  list.sort((a, b) => a.location!.box[0] - b.location!.box[0]);
  let pairs = 0;
  for (let i = 0; i < list.length; i += 1) {
    const a = list[i]!;
    for (let j = i + 1; j < list.length; j += 1) {
      const b = list[j]!;
      if (b.location!.box[0] > a.location!.box[2]) break;
      if (pairs >= left) return undefined;
      pairs += 1;
      if (overlaps(a.location!.box, b.location!.box)) {
        marked.add(a);
        marked.add(b);
      }
    }
  }
  return pairs;
}

/** Adds `overlapping-output` to each report whose location overlaps another on its sheet. */
function markOverlaps(tables: PivotTableReport[]): void {
  const bySheet = new Map<string, PivotTableReport[]>();
  for (const t of tables) {
    if (!t.location) continue;
    const list = bySheet.get(t.sheet);
    if (list) list.push(t);
    else bySheet.set(t.sheet, [t]);
  }
  const marked = new Set<PivotTableReport>();
  let pairs = 0;
  for (const list of bySheet.values()) {
    const left = MAX_OVERLAP_PAIRS - pairs;
    const compared = sweepSheet(list, marked, left);
    if (compared === undefined) {
      // The cap ended the sweep: no owner on this sheet is certain.
      pairs += left;
      for (const t of list) marked.add(t);
    } else pairs += compared;
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('overlapPairs', pairs);
  for (const t of marked) (t.problems as PivotReportProblem[]).push({ code: 'overlapping-output' });
}
