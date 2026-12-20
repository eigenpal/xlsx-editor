// The table and filter index of a worksheet (change `workbook-table-editing`, task 1.1): which
// tables and filters own which cells, through which relationships, with their header row,
// stored formulas, and the order of their style regions. It reads; it never writes. Preview
// and the later table edits read this one index.
//
// Format (Transitional schema `sml.xsd`; ECMA-376 Part 1, 18.3.1.2, 18.3.1.92, 18.3.1.94,
// 18.3.1.95, 18.3.2.7, 18.5.1.1, 18.5.1.2, 18.5.1.3, 18.5.1.4, 18.5.1.5, 18.5.1.6, 18.8.40,
// 18.8.41, 18.18.25, 18.18.77, 18.18.78 and 18.18.83):
//
// - The worksheet names each table part in `x:tableParts/x:tablePart/@r:id` (`CT_TableParts`,
//   `CT_TablePart`, 18.3.1.95 and 18.3.1.94). The relationship of the sheet locates the part.
// - The table part root is `x:table` (`CT_Table`, 18.5.1.2). `@ref` includes the totals row
//   when it shows. `@headerRowCount` defaults to 1 and `@totalsRowCount` to 0. `@displayName` is
//   the name that formulas use; it is unique among table names and defined names.
// - `x:tableColumns/x:tableColumn` (`CT_TableColumns`, `CT_TableColumn`, 18.5.1.4 and 18.5.1.3)
//   in sheet column order. `@id` is unique in the table and `@name` is the header caption.
//   `x:calculatedColumnFormula` and `x:totalsRowFormula` (`CT_TableFormula`, 18.5.1.1 and
//   18.5.1.6) hold stored formula text. `@totalsRowFunction` is an `ST_TotalsRowFunction`
//   (18.18.83, default `none`), and `@totalsRowLabel` shows only with `none`.
// - The filter owner is a table when `x:table/x:autoFilter` is present, or the sheet for
//   `x:worksheet/x:autoFilter` (`CT_AutoFilter`, 18.3.1.2). `x:filterColumn/@colId`
//   (`CT_FilterColumn`, 18.3.2.7) is a zero-based offset from the left of the filter range. A
//   column without criteria has no `x:filterColumn`. `x:sortState` (`CT_SortState`, 18.3.1.92)
//   records the last sort.
// - `x:tableStyleInfo` (`CT_TableStyleInfo`, 18.5.1.5) names the table style and the regions
//   that show. The workbook defines a style in `x:tableStyles/x:tableStyle` (`CT_TableStyle`,
//   18.8.40), or the style is one with implied elements. A `x:tableStyleElement`
//   (`CT_TableStyleElement`, 18.8.41) has an `ST_TableStyleType` (18.18.77) and a band `@size`
//   (default 1) for a stripe. 18.8.41 lists the order in which the regions apply
//   (`TABLE_STYLE_ORDER`).
// - A table or column differential format id (`ST_DxfId`, 18.18.25) indexes `x:dxfs`. 18.5.1.2
//   says that a consumer should fail to load an out-of-range id. The engine keeps the file and
//   records the problem instead, so open never refuses a workbook that it can preserve.
// - A column cell style name has precedence over the table cell style name (18.5.1.3).
//
// - Two tables that share a cell leave the owner of that cell ambiguous. The index marks both
//   (`overlaps`), records one problem for each, and gives neither filter buttons. A sheet filter
//   that meets a table gets no buttons either.
//
// One part is read in `table-definition.ts`, the queries of a cell (owner, area, style regions,
// cell style name) are in `table-regions.ts`, and the types in `table-types.ts`.
//
// Security (AGENTS.md, "Security"): a table part is attacker-controlled. The reader keeps it as
// bytes and reads it once per part object with the bounded XML reader into a definition in a
// bounded cache. No count or range that the file states sizes work: `x:tableColumns/@count` and
// `x:tableParts/@count` are never read, the column list is the elements that exist, and a stripe
// size takes part only in arithmetic. A sheet reads at most `MAX_SHEET_TABLES` table parts, so
// the overlap check is bounded. Each problem is recorded once for each part. File-keyed lookups
// use `Map`. The index never evaluates a stored formula (AGENTS.md, "Values").

import type { Element } from '../package/tree.ts';
import {
  CONTENT_TYPES_PART,
  contentTypeOf,
  partOf,
  relationshipsOf,
  relsPartName,
  xmlPartOf,
  type PackagePart,
  type Relationship,
  type XlsxPackage,
} from '../package/package.ts';
import { attr, child, children } from '../package/query.ts';
import { NS } from '../package/namespaces.ts';
import { isNcName } from '../package/xml-names.ts';
import { MAX_ROWS } from '../cell-ref.ts';
import { decodeXstring } from './xstring.ts';
import { styleLists, workbookIndex, type WorkbookIndex } from './workbook-index.ts';
import { countTableWork } from './table-work.ts';
import { BoundedWeakCache } from './table-cache.ts';
import { rangesMeet, readFilter, readUnsigned, tableDefinition } from './table-definition.ts';
import type {
  FilterInfo,
  SheetTables,
  TableInfo,
  TableProblem,
  TableProblemCode,
  TableStyleInfo,
} from './table-types.ts';
import { TABLE_REL, tableContentTypeTest } from './table-types.ts';

export * from './table-types.ts';
export * from './table-regions.ts';
export { tableRange, tableDefinition, type TableDefinition } from './table-definition.ts';

// Defined as `true` in the package build, so each work probe below is dead code there
// (`table-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The most table parts that the index reads for one sheet. More records `too-many-tables`. */
export const MAX_SHEET_TABLES = 1024;

/** Whether a part has the content type of a table part, on a build only. */
function hasTableContentType(
  pkg: XlsxPackage,
  partName: string,
  test: (type: string | undefined) => boolean
): boolean {
  if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('contentTypeReads');
  return test(contentTypeOf(pkg, partName));
}

/** The problems of one build, each once for each code, part and relationship. */
class ProblemList {
  readonly list: TableProblem[] = [];
  private readonly seen = new Set<string>();
  add(code: TableProblemCode, at: { partName?: string; relId?: string } = {}): void {
    const key = `${code}\u0000${at.partName ?? ''}\u0000${at.relId ?? ''}`;
    if (this.seen.has(key)) return;
    this.seen.add(key);
    this.list.push({ code, ...at });
  }
}

// ---------------------------------------------------------------- workbook styles

/** The band sizes of the stripes of a workbook table style, by its name. */
interface StyleBands {
  readonly rowBands: readonly [number, number];
  readonly columnBands: readonly [number, number];
}

/** What the styles part says that the tables need. */
interface StyleFacts {
  readonly bands: ReadonlyMap<string, StyleBands>;
  /** The decoded `x:cellStyle/@name` values (`CT_CellStyle`, `ST_Xstring`). */
  readonly cellStyles: ReadonlySet<string>;
  /** `x:dxfs/x:dxf` elements that exist. */
  readonly dxfCount: number;
}

/** The most styles parts whose facts the cache keeps, and their estimated charge. */
const MAX_CACHED_STYLE_FACTS = 32;
const MAX_CACHED_STYLE_CHARGE = 1024 * 1024;
/** The most sheet indexes of tables that the cache keeps, and their estimated charge. */
export const MAX_CACHED_SHEETS = 64;
export const MAX_CACHED_SHEET_CHARGE = 4 * 1024 * 1024;

const cacheEvents = {
  evicted() {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('cacheEvictions');
  },
  notKept() {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('cacheNotKept');
  },
};
const styleCache = new BoundedWeakCache<object, StyleFacts>(
  MAX_CACHED_STYLE_FACTS,
  MAX_CACHED_STYLE_CHARGE,
  cacheEvents
);
const NO_STYLES: StyleFacts = { bands: new Map(), cellStyles: new Set(), dxfCount: 0 };

/** A stripe band size: `@size` (default 1), clamped to 1 and the row count of the grid. */
function bandSize(el: Element | undefined): number {
  const n = readUnsigned(attr(el, 'size')) ?? 1;
  return Math.min(Math.max(n, 1), MAX_ROWS);
}

function styleFacts(pkg: XlsxPackage, index: WorkbookIndex | undefined): StyleFacts {
  const part = index ? xmlPartOf(pkg, index.stylesPart) : undefined;
  // The root of the Styles part is `x:styleSheet` (18.8.39). A root of another expanded name,
  // such as a foreign namespace with native children, gives no table style and no list.
  if (!index || !part || part.root.ns !== NS.x || part.root.local !== 'styleSheet')
    return NO_STYLES;
  const hit = styleCache.get(part);
  if (hit) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('styleFactsHits');
    return hit;
  }
  if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('styleFactsBuilds');
  const lists = styleLists(pkg, index);
  let charge = 64;
  const bands = new Map<string, StyleBands>();
  for (const style of children(child(part.root, 'x:tableStyles'), 'x:tableStyle')) {
    // `CT_TableStyle/@name` is an `xsd:string` (18.8.40): no `ST_Xstring` escapes.
    const name = attr(style, 'name');
    if (name === undefined || bands.has(name)) continue;
    const byType = new Map<string, Element>();
    for (const e of children(style, 'x:tableStyleElement')) {
      const type = attr(e, 'type');
      if (type !== undefined && !byType.has(type)) byType.set(type, e);
    }
    bands.set(name, {
      rowBands: [bandSize(byType.get('firstRowStripe')), bandSize(byType.get('secondRowStripe'))],
      columnBands: [
        bandSize(byType.get('firstColumnStripe')),
        bandSize(byType.get('secondColumnStripe')),
      ],
    });
    charge += 32 + name.length;
  }
  const cellStyles = new Set<string>();
  for (const el of lists.cellStyles) {
    const name = attr(el, 'name');
    if (name === undefined) continue;
    cellStyles.add(decodeXstring(name));
    charge += 16 + name.length;
  }
  const facts = { bands, cellStyles, dxfCount: lists.dxfs.length };
  styleCache.set(part, facts, charge);
  return facts;
}

function withWorkbookStyle(style: TableStyleInfo, facts: StyleFacts): TableStyleInfo {
  const bands = style.name !== undefined ? facts.bands.get(style.name) : undefined;
  if (!bands) return style;
  return { ...style, source: 'workbook', rowBands: bands.rowBands, columnBands: bands.columnBands };
}

const AREAS = ['header', 'data', 'totals'] as const;

/**
 * The cell style names that apply (18.5.1.2 and 18.5.1.3). A name that the workbook does not
 * define does not apply and records `unknown-cell-style`.
 */
function applyCellStyles(table: TableInfo, facts: StyleFacts, problems: () => void): TableInfo {
  const resolves = (name: string | undefined) => {
    if (name === undefined) return false;
    if (facts.cellStyles.has(name)) return true;
    problems();
    return false;
  };
  const tableApplied: { header?: string; data?: string; totals?: string } = {};
  for (const a of AREAS) if (resolves(table.cellStyle[a])) tableApplied[a] = table.cellStyle[a];
  const columns = table.columns.map((column) => {
    const applied: { header?: string; data?: string; totals?: string } = {};
    for (const a of AREAS) {
      const own = column.cellStyle[a];
      if (own !== undefined) {
        if (resolves(own)) applied[a] = own;
      } else if (tableApplied[a] !== undefined) applied[a] = tableApplied[a];
    }
    return { ...column, appliedCellStyle: applied };
  });
  return { ...table, columns, appliedCellStyle: tableApplied };
}

// ---------------------------------------------------------------- overlaps

/**
 * Which tables share a cell with another table. A sweep by top row compares only the tables
 * whose rows can meet, and each comparison is counted. At most `MAX_SHEET_TABLES` tables.
 */
function overlapping(tables: readonly TableInfo[]): ReadonlySet<number> {
  const order = tables.map((_, i) => i);
  order.sort((a, b) => tables[a]!.range[0] - tables[b]!.range[0] || a - b);
  const found = new Set<number>();
  let active: number[] = [];
  for (const i of order) {
    const r = tables[i]!.range;
    active = active.filter((j) => tables[j]!.range[2] >= r[0]);
    for (const j of active) {
      if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('overlapChecks');
      if (rangesMeet(r, tables[j]!.range)) {
        found.add(i);
        found.add(j);
      }
    }
    active.push(i);
  }
  return found;
}

const withoutButtons = (filter: FilterInfo | undefined): FilterInfo | undefined => {
  if (!filter?.buttons) return filter;
  const { buttons: _buttons, ...rest } = filter;
  return rest;
};

// ---------------------------------------------------------------- the sheet index

/** What a cached sheet index of tables was built from. Each must be the same object. */
interface CacheEntry {
  /**
   * The objects that the build read, held weakly. The key (`x:tableParts`) can outlive the
   * package that built the entry, because a successor revision shares it. A strong reference here
   * would keep the parts of a dropped revision alive. A collected object no longer matches, and
   * the next read builds again.
   */
  readonly autoFilter: WeakRef<Element> | undefined;
  readonly rels: WeakRef<object> | undefined;
  readonly styles: WeakRef<object> | undefined;
  /** `[Content_Types].xml`: a change of the content type of a table part builds again. */
  readonly contentTypes: WeakRef<object> | undefined;
  /** The resolved part name of each `x:tablePart`, when its relationship is internal. */
  readonly targets: readonly (string | undefined)[];
  /** The part of each target, as the build found it, or undefined when it was missing. */
  readonly parts: readonly (WeakRef<PackagePart> | undefined)[];
  readonly result: SheetTables;
}

const weak = <T extends object>(o: T | undefined): WeakRef<T> | undefined =>
  o === undefined ? undefined : new WeakRef(o);

/** Whether a weak dependency still names `now`: both absent, or the same live object. */
const same = <T extends object>(ref: WeakRef<T> | undefined, now: T | undefined): boolean =>
  ref === undefined ? now === undefined : now !== undefined && ref.deref() === now;

const sheetCache = new BoundedWeakCache<Element, CacheEntry>(
  MAX_CACHED_SHEETS,
  MAX_CACHED_SHEET_CHARGE,
  cacheEvents
);
const EMPTY: readonly TableProblem[] = Object.freeze([]);

/** Whether each table part of a cached build is still the same object, without a lookup. */
function sameParts(pkg: XlsxPackage, hit: CacheEntry): boolean {
  for (let i = 0; i < hit.targets.length; i += 1) {
    const name = hit.targets[i];
    if (name === undefined) continue;
    if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('partChecks');
    const ref = hit.parts[i];
    const now = pkg.parts.get(name) ?? (ref ? undefined : partOf(pkg, name));
    if (!same(ref, now)) return false;
  }
  return true;
}

/**
 * The text of an `xsd:ID` after its whitespace collapses: tab, line feed and carriage return are
 * spaces, a run of spaces is one space, and the ends have none. The `@Id` of a `Relationship` is
 * an `xsd:ID` (ECMA-376 Part 2, 6.5.3.4), so `" rIdT1 "` is the id `rIdT1`.
 */
export function collapseId(raw: string): string {
  let out = '';
  let space = false;
  for (let k = 0; k < raw.length; k += 1) {
    const c = raw.charCodeAt(k);
    if (c === 32 || c === 9 || c === 10 || c === 13) {
      space = out.length > 0;
      continue;
    }
    if (space) out += ' ';
    space = false;
    out += raw[k];
  }
  return out;
}

/** Whether a part is a relationship part: its root is `Relationships` (Part 2, 6.5.3.3). */
const isRelationshipsRoot = (
  part: PackagePart | undefined
): part is PackagePart & {
  kind: 'xml';
} => part?.kind === 'xml' && part.xml.root.ns === NS.rel && part.xml.root.local === 'Relationships';

/**
 * The tables and filters of the worksheet part `sheetPart`. The result is cached on the
 * `x:tableParts` element (or the worksheet root without one), and reused while the worksheet
 * part name, the sheet filter, the sheet relationship part, each table part and the styles part
 * are the same. Two worksheet parts can share one immutable root object, so the part name is part
 * of the check. A reuse compares one part for each table and resolves no relationship. So an edit of
 * a cell value reuses it, and a changed table part reads that part again.
 */
export function sheetTables(pkg: XlsxPackage, sheetPart: string): SheetTables {
  const part = xmlPartOf(pkg, sheetPart);
  const root = part?.root;
  if (!part || !root || root.kind !== 'worksheet')
    return { sheetPart, tables: [], problems: EMPTY };
  const tableParts = child(root, 'x:tableParts');
  const autoFilter = child(root, 'x:autoFilter');
  const relsPart = partOf(pkg, relsPartName(part.partName));
  const relsKey = relsPart ? (relsPart.kind === 'xml' ? relsPart.xml : relsPart.bytes) : undefined;
  const index = workbookIndex(pkg);
  const stylesPart = index ? xmlPartOf(pkg, index.stylesPart) : undefined;
  const typesPart = partOf(pkg, CONTENT_TYPES_PART);
  const typesKey = typesPart
    ? typesPart.kind === 'xml'
      ? typesPart.xml
      : typesPart.bytes
    : undefined;
  const key = tableParts ?? root;
  const hit = sheetCache.get(key);
  if (
    hit &&
    hit.result.sheetPart === part.partName &&
    same(hit.autoFilter, autoFilter) &&
    same(hit.rels, relsKey) &&
    same(hit.styles, stylesPart) &&
    same(hit.contentTypes, typesKey) &&
    sameParts(pkg, hit)
  )
    return hit.result;

  if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('sheetBuilds');
  const problems = new ProblemList();
  const refs = children(tableParts, 'x:tablePart');
  const targets: (string | undefined)[] = [];
  const parts: (PackagePart | undefined)[] = [];
  let tables: TableInfo[] = [];
  let charge = 256;
  if (refs.length > MAX_SHEET_TABLES) problems.add('too-many-tables');
  else if (refs.length > 0) {
    // The root of a relationship part is `Relationships` (Part 2, 6.5.3.3). A root of another
    // expanded name has no relationship, even when it holds `Relationship` children.
    const relsRoot = isRelationshipsRoot(relsPart);
    const rels = relsRoot ? relationshipsOf(pkg, part.partName) : [];
    // A relationship id names one relationship (18.3.1.94), and `@Id` is an `xsd:ID` that is
    // unique within the relationship part (ECMA-376 Part 2, 6.5.3.4). Both passes compare the
    // collapsed id, and keep only an id that is an XML NCName, which is the lexical space of
    // `xsd:ID`: no blank id, no inner space, no leading digit or hyphen, and no colon. An id that
    // two relationships share is ambiguous, so neither target is read. The shared reader drops a
    // relationship with an invalid target, so the ids are also counted on the `Relationship`
    // elements of the part as written. `x:tablePart/@r:id` is an `ST_RelationshipId`, an
    // `xsd:string`, so its text is compared as written, and a padded `@r:id` names no id.
    const byId = new Map<string, Relationship | null>();
    for (const r of rels) {
      const id = collapseId(r.id);
      if (isNcName(id) && !byId.has(id)) byId.set(id, r);
    }
    const relElements = relsRoot
      ? children(relsPart.xml.root, { ns: NS.rel, local: 'Relationship' })
      : [];
    if (typeof __XLSX_SHIPPING__ === 'undefined')
      countTableWork('relationshipReads', rels.length + relElements.length);
    const writtenIds = new Set<string>();
    for (const el of relElements) {
      const raw = attr(el, 'Id');
      if (raw === undefined) continue;
      const id = collapseId(raw);
      if (!isNcName(id)) continue;
      if (writtenIds.has(id)) byId.set(id, null);
      else writtenIds.add(id);
    }
    const facts = styleFacts(pkg, index);
    const seenParts = new Set<string>();
    // Many parts can share one `Default` content type: each distinct text is compared once.
    const typeTest = tableContentTypeTest();
    for (const el of refs) {
      // `@r:id` is required (`CT_TablePart`, 18.3.1.94). A missing `@r:id` reads as '', which is
      // not an NCName, so it is never a key of `byId` and the element names no part.
      const relId = attr(el, 'r:id') ?? '';
      const found = byId.get(relId);
      const rel = found ?? undefined;
      const target = rel && !rel.external ? partOf(pkg, rel.target) : undefined;
      targets.push(rel && !rel.external ? rel.target : undefined);
      parts.push(target);
      charge += 64 + (rel?.target?.length ?? 0) + relId.length;
      if (found === null) problems.add('duplicate-relationship-id', { relId });
      else if (!rel) problems.add('missing-part', { relId });
      else if (rel.external) problems.add('external-target', { relId });
      else if (rel.type !== TABLE_REL) problems.add('not-a-table-relationship', { relId });
      else if (!target) problems.add('missing-part', { relId });
      else if (!hasTableContentType(pkg, target.partName, typeTest))
        problems.add('wrong-content-type', { partName: target.partName, relId });
      else if (seenParts.has(target.partName))
        problems.add('duplicate-table-part', { partName: target.partName, relId });
      else {
        seenParts.add(target.partName);
        const definition = tableDefinition(target);
        if (typeof __XLSX_SHIPPING__ === 'undefined') countTableWork('definitionReads');
        const at = { partName: target.partName, relId };
        for (const code of definition.problems) problems.add(code, at);
        const table = definition.table;
        if (!table) continue;
        if (definition.maxDxf >= facts.dxfCount) problems.add('dxf-out-of-range', at);
        // The definition, and the copies of the table and its columns that this index holds.
        charge += definition.charge + 64 * table.columns.length;
        const applied = applyCellStyles(table, facts, () => problems.add('unknown-cell-style', at));
        tables.push({
          ...applied,
          relId,
          ...(table.style ? { style: withWorkbookStyle(table.style, facts) } : {}),
        });
      }
    }
    // `@name` is unique for each table of a sheet (18.5.1.2). The comparison is of exact text.
    const programmatic = new Map<string, TableInfo>();
    for (const t of tables) {
      if (t.name === undefined) continue;
      const first = programmatic.get(t.name);
      if (first)
        problems.add('duplicate-programmatic-name', { partName: t.partName, relId: t.relId });
      else programmatic.set(t.name, t);
    }
    const shared = overlapping(tables);
    if (shared.size > 0)
      tables = tables.map((t, i) => {
        if (!shared.has(i)) return t;
        problems.add('overlapping-tables', { partName: t.partName, relId: t.relId });
        const filter = withoutButtons(t.filter);
        return { ...t, overlaps: true, ...(filter ? { filter } : {}) };
      });
  }

  let filter: FilterInfo | undefined;
  if (autoFilter) {
    const codes = new Set<TableProblemCode>();
    filter = readFilter(autoFilter, { kind: 'sheet' }, codes);
    for (const code of codes) problems.add(code);
    charge += 32 * filter.columns.length;
    const r = filter.range;
    if (r) {
      let meets = false;
      for (const t of tables)
        if (rangesMeet(r, t.range)) {
          meets = true;
          problems.add('sheet-filter-meets-table', { partName: t.partName, relId: t.relId });
        }
      if (!meets) filter = { ...filter, buttons: { row: r[0], left: r[1], right: r[3] } };
    }
  }
  const result: SheetTables = {
    sheetPart: part.partName,
    tables,
    ...(filter ? { filter } : {}),
    problems: problems.list.length ? problems.list : EMPTY,
  };
  charge += 32 * problems.list.length;
  sheetCache.set(
    key,
    {
      autoFilter: weak(autoFilter),
      rels: weak(relsKey),
      styles: weak(stylesPart),
      contentTypes: weak(typesKey),
      targets,
      parts: parts.map(weak),
      result,
    },
    charge
  );
  return result;
}

/**
 * The tables of every worksheet, and the problems across them: a repeated table id or display
 * name, and a display name that is also a defined name. 18.5.1.2 requires a display name that
 * is unique among display names and defined names. The comparison ignores case, as the formula
 * scope compares table names (`formula/references.ts`).
 */
export function workbookTables(pkg: XlsxPackage): {
  readonly sheets: readonly SheetTables[];
  readonly problems: readonly TableProblem[];
} {
  const index = workbookIndex(pkg);
  const sheets: SheetTables[] = [];
  const problems = new ProblemList();
  const ids = new Set<number>();
  const names = new Set<string>();
  const defined = new Set<string>();
  const book = index ? xmlPartOf(pkg, index.mainPart)?.root : undefined;
  for (const d of children(child(book, 'x:definedNames'), 'x:definedName')) {
    const name = attr(d, 'name');
    if (name !== undefined) defined.add(decodeXstring(name).toUpperCase());
  }
  for (const entry of index?.sheets ?? []) {
    if (entry.kind !== 'worksheet' || !entry.partName) continue;
    const st = sheetTables(pkg, entry.partName);
    sheets.push(st);
    for (const t of st.tables) {
      const at = { partName: t.partName, relId: t.relId };
      if (t.id !== undefined) {
        if (ids.has(t.id)) problems.add('duplicate-table-id', at);
        ids.add(t.id);
      }
      const folded = t.displayName.toUpperCase();
      if (names.has(folded)) problems.add('duplicate-table-name', at);
      names.add(folded);
      if (defined.has(folded)) problems.add('table-name-is-defined-name', at);
    }
  }
  return { sheets, problems: problems.list };
}

/**
 * @internal The kept sheet indexes and style facts, their charges, and resets, for tests. Not on
 * any entry.
 */
export function tableSheetCacheTestHooks(): {
  stats(): { readonly entries: number; readonly charge: number };
  clear(): void;
  /** The kept style facts and their charge. */
  styleStats(): { readonly entries: number; readonly charge: number };
  /** Drop the kept style facts, so the next build reads the Styles part again. */
  clearStyleFacts(): void;
} {
  return {
    stats: () => sheetCache.stats(),
    clear: () => sheetCache.clear(),
    styleStats: () => styleCache.stats(),
    clearStyleFacts: () => styleCache.clear(),
  };
}
