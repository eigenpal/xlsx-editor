// The pivot cache definition as the report preview reads it (change `workbook-pivot-tables`,
// task 1.3): the source, the fields with their typed shared items, the records relationship,
// and the refresh preferences. Nothing here reads the source cells or the records, and nothing
// starts a refresh: `refreshOnLoad` is kept and reported, never run.
//
// ECMA-376 Part 1:
// - `x:pivotCacheDefinition` (`CT_PivotCacheDefinition`, 18.10.1.67): `@invalid`, `@saveData`,
//   `@refreshOnLoad`, `@enableRefresh`, `@recordCount`, and `@r:id`, the relationship to the
//   records part (12.3.13).
// - `x:cacheSource` (`CT_CacheSource`, 18.10.1.7): `@type` (`ST_SourceType`, 18.18.75) and
//   `@connectionId`.
// - `x:worksheetSource` (`CT_WorksheetSource`, 18.10.1.95): `@ref` (`ST_Ref`), `@name`,
//   `@sheet`, and `@r:id`.
// - `x:cacheField` (`CT_CacheField`, 18.10.1.3) and `x:sharedItems` (`CT_SharedItems`,
//   18.10.1.90), whose children are `x:m` (`CT_Missing`, 18.10.1.50), `x:n` (`CT_Number`,
//   18.10.1.60), `x:b` (`CT_Boolean`, 18.10.1.2), `x:e` (`CT_Error`, 18.10.1.27), `x:s`
//   (`CT_String`, 18.10.1.85), and `x:d` (`CT_DateTime`, 18.10.1.21).
//
// Positions: a record names a field by its position in `x:cacheFields` (18.10.1.4) and a shared
// item by its position in `x:sharedItems`. A list that holds any other element, such as a markup
// compatibility wrapper, or a repeated list, has no certain positions: the part is refused with
// `ambiguous-order`, never read with the element skipped. `CT_CacheSource` is a choice of at most
// one element, so a repeated or mixed source is `uncertain`. A records relationship id that two
// readers could resolve differently (`pivot-rels.ts`) gives records that are `ambiguous`.
//
// Values: every attribute is read in its schema type's lexical form (`pivot-lexical.ts`), and each
// `ST_Xstring` (22.9.2.19) is decoded. A value that is not of its type reads as `invalid`, never
// as a default. A damaged `@invalid` flag counts as set: an unknown never promises a current
// result. Every returned object is frozen, so a caller cannot change what the next read gets.
//
// Security: the lists come from the elements that exist, never from a stated count
// (`@count`, `@recordCount`). Names are kept as values, never as object keys.

import type { Element } from '../package/tree.ts';
import { attr, child, children, elements } from '../package/query.ts';
import { partOf, xmlPartOf, type PackagePart, type XlsxPackage } from '../package/package.ts';
import { NS } from '../package/namespaces.ts';
import { sheetNameKey, type SheetEntry, type WorkbookIndex } from '../workbook/workbook-index.ts';
import type { RangeBox } from '../store/clear-range.ts';
import { decodeXstring } from '../workbook/xstring.ts';
import {
  hasPivotType,
  isSml,
  orderedItems,
  PIVOT_RELS,
  readPivotPart,
  storedBytes,
  type PivotPartFailure,
} from './pivot-parts.ts';
import {
  a1Box,
  xsBoolean,
  xsDateTime,
  xsDouble,
  xstringAttr,
  xsUnsignedInt,
} from './pivot-lexical.ts';
import { BoundedWeakCache } from './pivot-memo.ts';
import { checkedWorksheets, relationshipIndex } from './pivot-rels.ts';
import { countPivotWork } from './pivot-work.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`pivot-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** One typed item of a cache field or a cache record. */
export type PivotItem =
  /** `x:m`: no value. */
  | { readonly kind: 'missing' }
  /** `x:n`: an `xsd:double`. */
  | { readonly kind: 'number'; readonly value: number }
  /** `x:b`: an `xsd:boolean`. */
  | { readonly kind: 'boolean'; readonly value: boolean }
  /** `x:e`: an error value, as the file writes it. */
  | { readonly kind: 'error'; readonly value: string }
  /** `x:s`: a string. */
  | { readonly kind: 'string'; readonly value: string }
  /**
   * `x:d`: an `xsd:dateTime` whose date exists in the calendar, with the spaces around it
   * removed. It is not converted.
   */
  | { readonly kind: 'date'; readonly value: string }
  /** An item whose required `@v` is absent or not in the lexical form of its type. */
  | { readonly kind: 'invalid' };

/**
 * Content of a pivot part that the preview keeps and does not interpret. A save writes it
 * unchanged, because the part stays as bytes.
 *
 * - `extension`: an `x:extLst` (`CT_ExtensionList`).
 * - `olap`: the hierarchies, measures, dimensions, sets, and tuples of a multidimensional source.
 * - `calculated`: calculated items, members, or fields (`x:cacheField/@formula`).
 * - `grouping`: field groups (`x:fieldGroup`).
 * - `filters`: report filters (`x:filters`).
 * - `formats`: report formats, conditional formats, and chart formats.
 * - `foreign`: an element outside the SpreadsheetML namespace, such as `mc:AlternateContent`.
 */
export type PivotUnreadContent =
  'extension' | 'olap' | 'calculated' | 'grouping' | 'filters' | 'formats' | 'foreign';

/** One field of a cache. */
export interface PivotCacheField {
  /** `@name` (required). An empty string when the file omits it. */
  readonly name: string;
  /** The `x:sharedItems` children, in order. Empty when the field stores its values in records. */
  readonly items: readonly PivotItem[];
}

/**
 * Where a cache takes its data, as the file states it. The preview never reads the source.
 *
 * - `workbook`: a sheet range of this workbook (`@sheet` and `@ref`), on a sheet that exists.
 * - `missing`: a sheet range on a sheet that the workbook does not hold.
 * - `uncertain`: a defined name, a table, a relationship, a consolidation, or a scenario, or a
 *   source element that is repeated or mixed with another. The preview does not resolve these,
 *   so it treats every worksheet as a possible source.
 * - `external`: data outside the workbook (`@type="external"`), through a connection.
 */
export type PivotSourceAvailability = 'workbook' | 'missing' | 'uncertain' | 'external';

/** The source of a cache: `x:cacheSource` and its `x:worksheetSource`. */
export interface PivotCacheSource {
  /** `@type` (`ST_SourceType`), or `unknown` for a value outside the enumeration. */
  readonly type: 'worksheet' | 'external' | 'consolidation' | 'scenario' | 'unknown';
  /** Whether the source is in this workbook, and whether the preview resolves it. */
  readonly availability: PivotSourceAvailability;
  /** `x:worksheetSource/@sheet`. */
  readonly sheet?: string;
  /** `x:worksheetSource/@ref`, as written. */
  readonly ref?: string;
  /** The bounds of `@ref`, when it is one valid range. */
  readonly box?: RangeBox;
  /** `x:worksheetSource/@name`. */
  readonly name?: string;
  /** `x:cacheSource/@connectionId`. The preview never opens the connection. */
  readonly connectionId?: number;
}

/**
 * The records of a cache:
 *
 * - `stored`: the definition relates to a records part that the package holds.
 * - `not-saved`: `@saveData="0"` and no records part. The stored output is the only result.
 * - `absent`: no records part, and `@saveData` does not explain it.
 * - `unavailable`: the records relationship names no part of the package, or is external.
 * - `ambiguous`: the records part that `@r:id` names is not certain: more than one relationship
 *   of the definition part has the id, a relationship of the part has an `Id` that is not an
 *   `xsd:ID`, or `@r:id` is not exactly an NCName. No records are read.
 */
export type PivotRecordsState = 'stored' | 'not-saved' | 'absent' | 'unavailable' | 'ambiguous';

/** One cache definition part, as the preview reads it. */
export interface PivotCacheDefinition {
  /** The cache definition part. */
  readonly partName: string;
  /** `x:cacheSource`, as stated. The preview never reads the source. */
  readonly source: PivotCacheSource;
  /** The `x:cacheField` elements, in order. A report field index names one of them. */
  readonly fields: readonly PivotCacheField[];
  /** Whether the cache has stored records. */
  readonly records: PivotRecordsState;
  /** The records part, when `records` is `stored`. */
  readonly recordsPart?: string;
  /** `@recordCount`, as stated. Nothing allocates from it. */
  readonly statedRecordCount?: number;
  /** `@invalid`: the cache needs a refresh. */
  readonly invalid: boolean;
  /** `@saveData` (default true). */
  readonly saveData: boolean;
  /** `@refreshOnLoad` (default false). Kept and reported. The engine never runs it. */
  readonly refreshOnLoad: boolean;
  /** `@enableRefresh` (default true). */
  readonly enableRefresh: boolean;
  /** The content of the part that the preview keeps and does not interpret. */
  readonly unread: readonly PivotUnreadContent[];
}

/** One `x:m`, `x:n`, `x:b`, `x:e`, `x:s`, or `x:d`, or undefined for another element. */
export function pivotItem(el: Element): PivotItem | undefined {
  if (!isSml(el)) return undefined;
  const v = attr(el, 'v');
  let item: PivotItem;
  switch (el.local) {
    case 'm':
      return MISSING;
    case 'n': {
      const value = xsDouble(v);
      item = value === undefined ? INVALID : { kind: 'number', value };
      break;
    }
    case 'b': {
      const value = xsBoolean(v);
      item = value === undefined ? INVALID : { kind: 'boolean', value };
      break;
    }
    case 'd': {
      const value = xsDateTime(v);
      item = value === undefined ? INVALID : { kind: 'date', value };
      break;
    }
    // `@v` of `x:e` and `x:s` is an `ST_Xstring`: decoded once here.
    case 'e':
    case 's':
      item =
        v === undefined
          ? INVALID
          : { kind: el.local === 'e' ? 'error' : 'string', value: decodeXstring(v) };
      break;
    default:
      return undefined;
  }
  return Object.freeze(item);
}

const MISSING: PivotItem = Object.freeze({ kind: 'missing' });
const INVALID: PivotItem = Object.freeze({ kind: 'invalid' });

const SOURCE_TYPES = new Set(['worksheet', 'external', 'consolidation', 'scenario']);
const OLAP = new Set([
  'cacheHierarchies',
  'kpis',
  'tupleCache',
  'calculatedMembers',
  'dimensions',
  'measureGroups',
  'maps',
]);

/** What the source element states, before the workbook resolves it. */
interface StatedSource {
  readonly type: PivotCacheSource['type'];
  readonly sheet?: string;
  readonly ref?: string;
  readonly box?: RangeBox;
  readonly name?: string;
  /** `x:worksheetSource/@r:id` is present. The preview does not resolve it. */
  readonly related: boolean;
  /** More than one `x:cacheSource`, or more than one element in it: the source is not certain. */
  readonly ambiguous: boolean;
  readonly connectionId?: number;
}

function statedSource(root: Element): StatedSource {
  const all = children(root, 'x:cacheSource');
  const el = all[0];
  // `ST_SourceType` (18.18.75) restricts `xsd:string`, whose whitespace is kept: a padded value
  // is outside the enumeration, so the type is `unknown` and the source is `uncertain`.
  const raw = attr(el, 'type');
  const type =
    raw !== undefined && SOURCE_TYPES.has(raw) ? (raw as PivotCacheSource['type']) : 'unknown';
  const connectionId = xsUnsignedInt(attr(el, 'connectionId'));
  const ws = child(el, 'x:worksheetSource');
  const sheet = xstringAttr(ws, 'sheet');
  const ref = attr(ws, 'ref');
  const name = xstringAttr(ws, 'name');
  // `ST_Ref` (18.18.62): every A1 spelling of one range (`a1Box`). Only XML whitespace at its ends
  // is removed; any other padding leaves no range.
  const box = a1Box(ref);
  const content = elements(el);
  // `CT_CacheSource` is a choice of at most one element (`sml.xsd`). An external source that
  // also states a sheet range or a consolidation contradicts itself.
  const ambiguous =
    all.length !== 1 ||
    content.length > 1 ||
    (type === 'external' && content.some((e) => !isSml(e) || e.local !== 'extLst'));
  return Object.freeze({
    type,
    ...(sheet === undefined ? {} : { sheet }),
    ...(ref === undefined ? {} : { ref }),
    ...(box ? { box: Object.freeze(box) as RangeBox } : {}),
    ...(name === undefined ? {} : { name }),
    related: attr(ws, 'r:id') !== undefined,
    ambiguous,
    ...(connectionId === undefined ? {} : { connectionId }),
  });
}

/**
 * What a source sheet name names: one worksheet whose part is a SpreadsheetML worksheet, no sheet
 * (`missing`), or something the preview cannot read as the source (`uncertain`): more than one
 * sheet with the name (names compare without case), a sheet that is not a worksheet, a sheet
 * whose workbook relationship is not certain (`checkedWorksheets`), or a sheet whose part is
 * absent or has another root.
 */
export type SourceSheetState = 'worksheet' | 'missing' | 'uncertain';

const statedNames = new WeakMap<WorkbookIndex, ReadonlyMap<string, readonly SheetEntry[]>>();

/**
 * The sheets that a decoded sheet name names, such as `CT_WorksheetSource/@sheet` (18.10.1.95),
 * in tab order. `CT_Sheet/@name` (18.2.19) and `CT_WorksheetSource/@sheet` are both `ST_Xstring`
 * (22.9.2.19, sml.xsd), so a name is compared with each sheet name after both are decoded, and
 * names compare without case (`sheetNameKey`). The workbook index keeps each sheet name as the
 * file writes it, and the entries that this returns keep that identity: `Data_x005F_x0041_` in
 * the workbook decodes to `Data_x0041_`, which is not the sheet that the file writes as
 * `Data_x0041_`. The map is built once for each index, in one pass over its sheets.
 */
export function sheetsByStatedName(index: WorkbookIndex, name: string): readonly SheetEntry[] {
  let map = statedNames.get(index);
  if (!map) {
    const built = new Map<string, SheetEntry[]>();
    for (const sheet of index.sheets) {
      const key = sheetNameKey(decodeXstring(sheet.name));
      const list = built.get(key);
      if (list) list.push(sheet);
      else built.set(key, [sheet]);
    }
    if (typeof __XLSX_SHIPPING__ === 'undefined')
      countPivotWork('sheetNamesDecoded', index.sheets.length);
    statedNames.set(index, (map = built));
  }
  return map.get(sheetNameKey(name)) ?? [];
}

/** The state of each source sheet name of `pkg`. The name is decoded (`sheetsByStatedName`). */
export function sourceSheetState(
  pkg: XlsxPackage,
  index: WorkbookIndex
): (name: string) => SourceSheetState {
  const checked = checkedWorksheets(pkg, index);
  return (name) => {
    const matches = sheetsByStatedName(index, name);
    if (matches.length === 0) return 'missing';
    const entry = matches[0]!;
    if (matches.length > 1 || entry.kind !== 'worksheet' || !checked.has(entry)) return 'uncertain';
    const root = xmlPartOf(pkg, entry.partName)?.root;
    return root && root.ns === NS.x && root.local === 'worksheet' ? 'worksheet' : 'uncertain';
  };
}

/**
 * Where the stated source is. Only a sheet range with no name and no relationship resolves to a
 * sheet of this workbook: when `@r:id` is present, the sheet that it relates to can differ from
 * `@sheet`, so every worksheet is a possible source.
 */
function resolveSource(
  stated: StatedSource,
  sheetState: (name: string) => SourceSheetState
): PivotCacheSource {
  let availability: PivotSourceAvailability = 'uncertain';
  if (stated.ambiguous) availability = 'uncertain';
  else if (stated.type === 'external') availability = 'external';
  else if (
    stated.type === 'worksheet' &&
    stated.sheet !== undefined &&
    stated.box &&
    stated.name === undefined &&
    !stated.related
  ) {
    const state = sheetState(stated.sheet);
    availability = state === 'worksheet' ? 'workbook' : state;
  }
  const { related: _related, ambiguous: _ambiguous, ...rest } = stated;
  return Object.freeze({ ...rest, availability });
}

function addUnread(out: Set<PivotUnreadContent>, el: Element): void {
  if (!isSml(el)) out.add('foreign');
  else if (el.local === 'extLst') out.add('extension');
}

/** What a cache definition part says by itself. Cached for each part object. */
interface ParsedCache {
  readonly fields: readonly PivotCacheField[];
  readonly unread: readonly PivotUnreadContent[];
  readonly source: StatedSource;
  readonly relId?: string;
  readonly statedRecordCount?: number;
  readonly invalid: boolean;
  readonly saveData: boolean;
  readonly refreshOnLoad: boolean;
  readonly enableRefresh: boolean;
}

function parseCache(root: Element): ParsedCache | 'ambiguous-order' {
  const unread = new Set<PivotUnreadContent>();
  const fields: PivotCacheField[] = [];
  const fieldEls = orderedItems(root, 'cacheFields', 'cacheField');
  if (!fieldEls) return 'ambiguous-order';
  for (const el of elements(root)) {
    addUnread(unread, el);
    if (!isSml(el)) continue;
    if (OLAP.has(el.local)) unread.add('olap');
    if (el.local === 'calculatedItems' || el.local === 'calculatedMembers')
      unread.add('calculated');
  }
  for (const field of fieldEls) {
    // `CT_SharedItems` is a choice of the six item elements only: any other element hides a
    // position, so the whole part is refused. A repeated `x:sharedItems` is refused too.
    const shared = children(field, 'x:sharedItems');
    if (shared.length > 1) return 'ambiguous-order';
    const items: PivotItem[] = [];
    for (const el of elements(shared[0])) {
      const item = pivotItem(el);
      if (!item) return 'ambiguous-order';
      items.push(item);
    }
    for (const el of elements(field)) {
      addUnread(unread, el);
      if (isSml(el) && el.local === 'fieldGroup') unread.add('grouping');
    }
    if (attr(field, 'formula') !== undefined) unread.add('calculated');
    fields.push(
      Object.freeze({ name: xstringAttr(field, 'name') ?? '', items: Object.freeze(items) })
    );
  }
  const relId = attr(root, 'r:id');
  const statedRecordCount = xsUnsignedInt(attr(root, 'recordCount'));
  return {
    fields: Object.freeze(fields),
    unread: Object.freeze([...unread].sort()),
    source: statedSource(root),
    ...(relId === undefined ? {} : { relId }),
    ...(statedRecordCount === undefined ? {} : { statedRecordCount }),
    // A stated flag that is not an `xsd:boolean` is an unknown: the output is treated as stale.
    invalid: statesInvalid(root),
    saveData: xsBoolean(attr(root, 'saveData')) ?? true,
    refreshOnLoad: xsBoolean(attr(root, 'refreshOnLoad')) ?? false,
    enableRefresh: xsBoolean(attr(root, 'enableRefresh')) ?? true,
  };
}

type CacheRead =
  | { readonly parsed: ParsedCache }
  | { readonly failure: PivotPartFailure; readonly invalid?: true };

/**
 * Whether the root of a cache definition states `@invalid`: set, or a value that is not an
 * `xsd:boolean`. Read also when the rest of the part is refused, so a refused part still marks
 * its reports stale.
 */
const statesInvalid = (root: Element) => {
  const raw = attr(root, 'invalid');
  return raw !== undefined && xsBoolean(raw) !== false;
};

/**
 * The parsed cache parts: at most 4,096 entries and 64 MiB of stored part bytes. An evicted part is
 * read again, and counted.
 */
const parsedCaches = new BoundedWeakCache<PackagePart, CacheRead>(4_096, 64 * 1024 * 1024, () => {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('cacheEvictions');
});

/** The last definition of each parsed cache, so an unchanged definition keeps its identity. */
const lastDefinition = new WeakMap<ParsedCache, PivotCacheDefinition>();

export type CacheDefinitionRead =
  | { readonly ok: true; readonly definition: PivotCacheDefinition }
  /** `invalid` is set when the root states `@invalid`, also for a part refused by its lists. */
  | { readonly ok: false; readonly reason: PivotPartFailure; readonly invalid?: true };

/**
 * The definition of the cache part `partName` in `pkg`. `sheetState` says what a source sheet name
 * names (`sourceSheetState`). The records relationship is resolved against the part, internal
 * targets only. A part object that a revision keeps is not read again, and a definition whose
 * source and records resolve the same way is the same frozen object.
 */
export function cacheDefinitionOf(
  pkg: XlsxPackage,
  partName: string,
  sheetState: (name: string) => SourceSheetState
): CacheDefinitionRead {
  const part = partOf(pkg, partName);
  if (!part) return { ok: false, reason: 'missing' };
  // The content type is checked before the cache: a revision can keep the part object and give
  // it another content type.
  if (!hasPivotType(pkg, part, 'pivotCacheDefinition')) return { ok: false, reason: 'wrong-type' };
  let read = parsedCaches.get(part);
  if (!read) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countPivotWork('cachePartsRead');
    const r = readPivotPart(pkg, part.partName, 'pivotCacheDefinition');
    const parsed = r.ok ? parseCache(r.root) : undefined;
    read = !r.ok
      ? { failure: r.reason }
      : parsed === 'ambiguous-order' || parsed === undefined
        ? { failure: 'ambiguous-order', ...(statesInvalid(r.root) ? { invalid: true } : {}) }
        : { parsed };
    parsedCaches.set(part, read, storedBytes(pkg, part.partName) ?? 1);
  }
  if ('failure' in read)
    return { ok: false, reason: read.failure, ...(read.invalid ? { invalid: true } : {}) };
  const parsed = read.parsed;
  const source = resolveSource(parsed.source, sheetState);
  // The records relationship by id (`pivot-rels.ts`): a lookup that two readers could answer
  // differently leaves the records part not certain.
  const found =
    parsed.relId === undefined
      ? undefined
      : relationshipIndex(pkg, part.partName).lookup(parsed.relId);
  const rel = found?.kind === 'found' ? found.rel : undefined;
  let records: PivotRecordsState;
  let recordsPart: string | undefined;
  if (parsed.relId === undefined) records = parsed.saveData ? 'absent' : 'not-saved';
  else if (found?.kind === 'ambiguous') records = 'ambiguous';
  else if (!rel || rel.external || rel.type !== PIVOT_RELS.records || !rel.target)
    records = 'unavailable';
  else if (!pkg.parts.has(rel.target)) records = 'unavailable';
  else {
    records = 'stored';
    recordsPart = rel.target;
  }
  const last = lastDefinition.get(parsed);
  if (
    last &&
    last.partName === part.partName &&
    last.records === records &&
    last.recordsPart === recordsPart &&
    last.source.availability === source.availability
  )
    return { ok: true, definition: last };
  const definition: PivotCacheDefinition = Object.freeze({
    partName: part.partName,
    source,
    fields: parsed.fields,
    records,
    ...(recordsPart ? { recordsPart } : {}),
    ...(parsed.statedRecordCount === undefined
      ? {}
      : { statedRecordCount: parsed.statedRecordCount }),
    invalid: parsed.invalid,
    saveData: parsed.saveData,
    refreshOnLoad: parsed.refreshOnLoad,
    enableRefresh: parsed.enableRefresh,
    unread: parsed.unread,
  });
  lastDefinition.set(parsed, definition);
  return { ok: true, definition };
}
